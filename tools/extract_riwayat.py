#!/usr/bin/env python3
"""Extract KFGQPC riwayah DOCX packages into structured JSON, verbatim.

Input: official ZIP packages downloaded from qurancomplex.gov.sa.
Output: repo/ staging tree mirroring the tarjuman-riwayat GitHub repo:
  data/riwayat/<id>.json, fonts/riwayat/kfgqpc-<id>-v<ver>.ttf, audit.json
Text is preserved character-for-character from the DOCX runs; only the
explicit line/page breaks become structure. Fonts are copied byte-for-byte.
"""
import collections
import hashlib
import io
import json
import os
import re
import zipfile
import xml.etree.ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
SRC = "/home/hatch/workspace/browser_downloads/sess-2028187849"
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "repo")

RIWAYAT = [
    # id, arabic name, english name, version, expected ayah count, source slug
    ("hafs", "حفص عن عاصم", "Hafs from Asim", "3.0", 6236, "hafs"),
    ("warsh", "ورش عن نافع", "Warsh from Nafi", "3.0", 6214, "warsh"),
    ("qalun", "قالون عن نافع", "Qalun from Nafi", "3.0", 6214, "qalun"),
    ("duri", "الدوري عن أبي عمرو", "al-Duri from Abu Amr", "2.0", 6217, "duri"),
    ("susi", "السوسي عن أبي عمرو", "al-Susi from Abu Amr", "3.0", 6218, "susi"),
    ("shubah", "شعبة عن عاصم", "Shubah from Asim", "3.0", 6236, "shubah"),
    ("bazzi", "البزي عن ابن كثير", "al-Bazzi from Ibn Kathir", "3.0", 6220, "bazzi"),
]

MARKER = re.compile(r"\u00a0?\u06dd?([٠-٩]+)")
DIGITS = {chr(0x660 + i): str(i) for i in range(10)}


def sha256(b):
    return hashlib.sha256(b).hexdigest()


def find_package(rid, version):
    suffix = f"-{rid}-{version}.zip"
    hits = [os.path.join(SRC, f) for f in os.listdir(SRC) if f.endswith(suffix)]
    assert len(hits) == 1, (rid, hits)
    return hits[0]


def paragraphs(docx_bytes):
    with zipfile.ZipFile(io.BytesIO(docx_bytes)) as d:
        root = ET.fromstring(d.read("word/document.xml"))
    paras = []
    for p in root.iter(W + "p"):
        jc = p.find(f"{W}pPr/{W}jc")
        jc = jc.get(W + "val") if jc is not None else None
        events = []
        for el in p.iter():
            if el.tag == W + "t":
                events.append(("t", el.text or ""))
            elif el.tag == W + "tab":
                events.append(("tab",))
            elif el.tag == W + "br":
                events.append(("page",) if el.get(W + "type") == "page" else ("line",))
        paras.append((jc, events))
    return paras


def build_pages(paras):
    """Split into pages/lines on explicit breaks. Empty segments created by
    a break at a paragraph edge are not lines in the printed layout."""
    pages, cur = [[]], None

    def ensure(jc):
        nonlocal cur
        if cur is None:
            cur = {"jc": jc, "parts": []}

    def end_line():
        nonlocal cur
        if cur is not None and "".join(cur["parts"]).strip() != "":
            pages[-1].append(cur)
        cur = None

    for jc, events in paras:
        ensure(jc)
        for ev in events:
            if ev[0] == "t":
                cur["parts"].append(ev[1])
            elif ev[0] == "tab":
                cur["parts"].append("\t")
            elif ev[0] == "line":
                end_line(); ensure(jc)
            elif ev[0] == "page":
                end_line(); pages.append([]); ensure(jc)
        end_line()
    if pages and not pages[-1]:
        pages.pop()
    for pg in pages:
        for ln in pg:
            ln["text"] = "".join(ln.pop("parts"))
    return pages


def extract(rid, name_ar, name_en, version, expected_ayahs, slug):
    pkg_path = find_package(rid, version)
    pkg_bytes = open(pkg_path, "rb").read()
    with zipfile.ZipFile(io.BytesIO(pkg_bytes)) as z:
        docx_name = [n for n in z.namelist() if n.lower().endswith(".docx")][0]
        font_name = [n for n in z.namelist() if n.lower().endswith(".ttf")][0]
        docx_bytes, font_bytes = z.read(docx_name), z.read(font_name)

    pages = build_pages(paragraphs(docx_bytes))

    # Classify lines; basmalah is the line right after a surah title
    # (every surah except 9), whatever its exact vocalisation.
    flat = [(pi + 1, li + 1, ln) for pi, pg in enumerate(pages) for li, ln in enumerate(pg)]
    surah = 0
    surahs = []
    markers_by_surah = collections.defaultdict(list)
    last_marker = 0
    prev_was_title = False
    for page_no, line_no, ln in flat:
        text = ln["text"]
        stripped = text.strip(" \t")
        if stripped.startswith("سُورَةُ"):
            surah += 1
            last_marker = 0
            ln["kind"] = "surah"
            ln["ayahs"] = []
            surahs.append({
                "surah": surah,
                "title": stripped,
                "titlePage": page_no,
                "titleLine": line_no,
                "basmalah": None,
                "ayahCount": 0,
            })
            prev_was_title = True
            continue
        if prev_was_title and surah != 9:
            ln["kind"] = "basmalah"
            surahs[-1]["basmalah"] = {"page": page_no, "line": line_no}
        else:
            ln["kind"] = "text"
        prev_was_title = False

        # Ayah segments: [surah, ayah, start, end] offsets into line text.
        # A chunk ending in marker N is ayah N; a trailing chunk with no
        # marker continues ayah last_marker+1. Unnumbered basmalah has none.
        segs = []
        pos = 0
        for m in MARKER.finditer(text):
            n = int("".join(DIGITS[c] for c in m.group(1)))
            segs.append([surah, n, pos, m.end()])
            markers_by_surah[surah].append(n)
            last_marker = n
            pos = m.end()
        if pos < len(text) and text[pos:].strip() != "":
            if ln["kind"] == "basmalah" and not segs:
                pass  # unnumbered basmalah: not an ayah in this counting
            else:
                segs.append([surah, last_marker + 1, pos, len(text)])
        ln["ayahs"] = segs

    # Audit
    errors = []
    if len(pages) != 604:
        errors.append(f"pages={len(pages)}")
    dist = collections.Counter(len(pg) for pg in pages)
    if dist != collections.Counter({15: 602, 8: 2}):
        errors.append(f"line distribution={sorted(dist.items())}")
    if surah != 114 or len(surahs) != 114:
        errors.append(f"surah titles={surah}")
    total = 0
    for s in surahs:
        ms = markers_by_surah[s["surah"]]
        s["ayahCount"] = len(ms)
        total += len(ms)
        if ms != list(range(1, len(ms) + 1)):
            errors.append(f"surah {s['surah']} marker sequence broken")
        if s["surah"] != 9 and s["basmalah"] is None:
            errors.append(f"surah {s['surah']} basmalah missing")
    if total != expected_ayahs:
        errors.append(f"ayah total={total} expected={expected_ayahs}")
    # No segment may claim an ayah beyond its surah's count.
    counts = {s["surah"]: s["ayahCount"] for s in surahs}
    for page_no, line_no, ln in flat:
        for s_no, a_no, a, b in ln["ayahs"]:
            if a_no > counts[s_no]:
                errors.append(f"p{page_no}l{line_no} segment ayah {s_no}:{a_no} beyond count")
    assert not errors, (rid, errors[:10])

    font_file = f"kfgqpc-{rid}-v{version.replace('.', '')}.ttf"
    data = {
        "schema": 1,
        "id": rid,
        "name": name_ar,
        "nameEn": name_en,
        "version": version,
        "ayahCount": total,
        "source": {
            "publisher": "King Fahd Glorious Quran Printing Complex (KFGQPC)",
            "url": f"https://qurancomplex.gov.sa/fonts/{slug}",
            "packageFile": f"{rid}-{version}.zip",
            "packageSha256": sha256(pkg_bytes),
            "docxFile": os.path.basename(docx_name),
            "fontFile": font_file,
            "fontOriginalName": os.path.basename(font_name),
            "fontSha256": sha256(font_bytes),
            "fontBytes": len(font_bytes),
        },
        "notes": [
            "Text extracted verbatim from the official KFGQPC DOCX; line/page structure from its explicit breaks.",
            "Line ayahs are [surah, ayah, start, end] character offsets into the line text (all BMP, so JS string indices match).",
            "kind=basmalah lines are unnumbered except where the document numbers the Fatiha basmalah.",
        ] + ([
            "Qalun note: the Al-Baqarah title is present in the document as the first line of page 2 (end of the Al-Fatiha body paragraph, after the page break), not as its own paragraph; surahs[1] records its position. No title text was invented or inserted.",
        ] if rid == "qalun" else []),
        "surahs": surahs,
        "pages": [
            {
                "page": pi + 1,
                "firstSurah": next((a[0] for ln in pg for a in ln["ayahs"]), None),
                "lastSurah": next((a[0] for ln in reversed(pg) for a in reversed(ln["ayahs"])), None),
                "lines": [
                    dict(
                        {"kind": ln["kind"], "text": ln["text"], "ayahs": ln["ayahs"]},
                        **({"align": "center"} if ln["jc"] == "center" else {}),
                    )
                    for ln in pg
                ],
            }
            for pi, pg in enumerate(pages)
        ],
    }
    return data, font_bytes, font_file, dist


def main():
    os.makedirs(os.path.join(OUT, "data/riwayat"), exist_ok=True)
    os.makedirs(os.path.join(OUT, "fonts/riwayat"), exist_ok=True)
    audit = {"generated": "2026-12-18", "riwayat": []}
    for rid, ar, en, ver, exp, slug in RIWAYAT:
        data, font_bytes, font_file, dist = extract(rid, ar, en, ver, exp, slug)
        json_path = os.path.join(OUT, "data/riwayat", f"{rid}.json")
        with open(json_path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, separators=(",", ":"))
        font_path = os.path.join(OUT, "fonts/riwayat", font_file)
        with open(font_path, "wb") as f:
            f.write(font_bytes)
        # Byte-for-byte check of the written font against the package member.
        assert sha256(open(font_path, "rb").read()) == data["source"]["fontSha256"]
        entry = {
            "id": rid, "name": ar, "version": ver,
            "pages": len(data["pages"]),
            "lineDistribution": {str(k): v for k, v in sorted(dist.items())},
            "ayahCount": data["ayahCount"],
            "surahTitles": len(data["surahs"]),
            "jsonFile": f"data/riwayat/{rid}.json",
            "jsonBytes": os.path.getsize(json_path),
            "jsonSha256": sha256(open(json_path, "rb").read()),
            "fontFile": f"fonts/riwayat/{font_file}",
            "fontBytes": len(font_bytes),
            "fontSha256": data["source"]["fontSha256"],
            "packageSha256": data["source"]["packageSha256"],
            "sourceUrl": data["source"]["url"],
        }
        audit["riwayat"].append(entry)
        print(rid, entry["jsonBytes"], entry["fontBytes"], entry["ayahCount"])
    with open(os.path.join(OUT, "audit.json"), "w", encoding="utf-8") as f:
        json.dump(audit, f, ensure_ascii=False, indent=1)


if __name__ == "__main__":
    main()
