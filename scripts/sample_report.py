"""Report the fonts in a folder of Word documents, and test a legacy table on them.

For each .docx and .doc file: its format, the fonts its text is set in and
how many characters each holds, and a few example passages per font. For
legacy fonts the passage is shown before and after conversion. At the end,
every character that legacy-font runs contain but the table doesn't map is
listed with its contexts, which is how the table gets checked.

    python3 -I scripts/sample_report.py samples/

Standard library only. The tables come from geo-pdf2epub's legacy.py
(--legacy to point elsewhere) until they move into a shared file.

Fonts are resolved the way Word does for Latin text (w:ascii): the run, its
character style, the paragraph style and its basedOn chain, the document
defaults, then theme fonts. Table styles and numbering are not followed.
For .doc the same chain is read from the binary format: the run's CHPX, its
character style, the paragraph's style, then the stylesheet default.
"""

from __future__ import annotations

import argparse
import bisect
import collections
import importlib.util
import pathlib
import re
import struct
import sys
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field

DEFAULT_LEGACY = pathlib.Path.home() / "Desktop/workspace/geo-pdf2epub/src/geo_pdf2epub/legacy.py"


@dataclass
class Segment:
    """Consecutive text in one font within one paragraph."""

    story: str
    font: str
    text: str


@dataclass
class Document:
    path: pathlib.Path
    format: str
    segments: list[Segment] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)


def add_text(segments: list[Segment], story: str, font: str, text: str, new_para: bool) -> None:
    if not text:
        return
    last = segments[-1] if segments else None
    if last and not new_para and last.font == font and last.story == story:
        last.text += text
    else:
        segments.append(Segment(story, font, text))


# ---------------------------------------------------------------- .docx

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def read_docx(path: pathlib.Path) -> Document:
    doc = Document(path, "docx")
    with zipfile.ZipFile(path) as z:
        names = z.namelist()

        theme = {}
        if "word/theme/theme1.xml" in names:
            t = ET.fromstring(z.read("word/theme/theme1.xml"))
            for kind in ("major", "minor"):
                latin = t.find(f".//{A}{kind}Font/{A}latin")
                if latin is not None:
                    theme[kind] = latin.get("typeface")

        def font_of(rpr: ET.Element | None) -> str | None:
            if rpr is None:
                return None
            rf = rpr.find(f"{W}rFonts")
            if rf is None:
                return None
            th = rf.get(f"{W}asciiTheme")
            if th:
                return theme.get("major" if th.startswith("major") else "minor", f"theme:{th}")
            return rf.get(f"{W}ascii")

        styles: dict[str, tuple[str | None, str | None]] = {}  # id -> (font, basedOn)
        default_style = {}
        doc_default = None
        if "word/styles.xml" in names:
            s = ET.fromstring(z.read("word/styles.xml"))
            doc_default = font_of(s.find(f"{W}docDefaults/{W}rPrDefault/{W}rPr"))
            for st in s.findall(f"{W}style"):
                sid = st.get(f"{W}styleId")
                based = st.find(f"{W}basedOn")
                styles[sid] = (font_of(st.find(f"{W}rPr")), based.get(f"{W}val") if based is not None else None)
                if st.get(f"{W}default") in ("1", "true"):
                    default_style[st.get(f"{W}type")] = sid
        doc_default = doc_default or "Times New Roman"  # Word's default when nothing is set

        def style_font(sid: str | None) -> str | None:
            seen = set()
            while sid and sid not in seen:
                seen.add(sid)
                f, sid_next = styles.get(sid, (None, None))
                if f:
                    return f
                sid = sid_next
            return None

        parts = [("main", "word/document.xml")]
        for n in sorted(names):
            m = re.fullmatch(r"word/(header|footer)\d*\.xml|word/(footnotes|endnotes|comments)\.xml", n)
            if m:
                parts.append((m.group(1) or m.group(2), n))

        for story, part in parts:
            root = ET.fromstring(z.read(part))
            state = {"new_para": True}

            def walk(el: ET.Element, pstyle: str | None) -> None:
                if el.tag == f"{W}p":
                    ps = el.find(f"{W}pPr/{W}pStyle")
                    pstyle = ps.get(f"{W}val") if ps is not None else default_style.get("paragraph")
                    state["new_para"] = True
                if el.tag == f"{W}r":
                    rpr = el.find(f"{W}rPr")
                    rs = rpr.find(f"{W}rStyle") if rpr is not None else None
                    font = (
                        font_of(rpr)
                        or style_font(rs.get(f"{W}val") if rs is not None else default_style.get("character"))
                        or style_font(pstyle)
                        or doc_default
                    )
                    text = []
                    for c in el:
                        if c.tag == f"{W}t":
                            text.append(c.text or "")
                        elif c.tag == f"{W}tab":
                            text.append("\t")
                        elif c.tag in (f"{W}br", f"{W}cr"):
                            text.append("\n")
                        elif c.tag == f"{W}noBreakHyphen":
                            text.append("-")
                        elif c.tag == f"{W}sym":
                            add_text(doc.segments, story, c.get(f"{W}font", "?") + " (w:sym)",
                                     chr(int(c.get(f"{W}char", "3F"), 16)), True)
                    if text:
                        add_text(doc.segments, story, font, "".join(text), state["new_para"])
                        state["new_para"] = False
                for c in el:
                    if c.tag not in (f"{W}t", f"{W}instrText", f"{W}delText", f"{W}rPr", f"{W}pPr"):
                        walk(c, pstyle)

            walk(root, None)
    return doc


# ---------------------------------------------------------------- .doc
# Word 97-2003 binary format ([MS-DOC]) inside an OLE compound file ([MS-CFB]).


def read_cfb(data: bytes) -> dict[str, bytes]:
    """Streams of an OLE compound file by name (root storage only)."""
    if data[:8] != bytes.fromhex("d0cf11e0a1b11ae1"):
        raise ValueError("not an OLE compound file")
    ss = 1 << struct.unpack_from("<H", data, 30)[0]
    mss = 1 << struct.unpack_from("<H", data, 32)[0]
    n_fat, dir_start, _, mini_cutoff, mini_fat_start, n_mini, difat_start, n_difat = struct.unpack_from(
        "<IIIIIIII", data, 44
    )

    def sector(i: int) -> bytes:
        return data[(i + 1) * ss : (i + 2) * ss]

    difat = list(struct.unpack_from("<109I", data, 76))
    s = difat_start
    for _ in range(n_difat):
        words = struct.unpack(f"<{ss // 4}I", sector(s))
        difat += words[:-1]
        s = words[-1]
    fat: list[int] = []
    for i in difat[:n_fat]:
        fat += struct.unpack(f"<{ss // 4}I", sector(i))

    def chain(start: int, table: list[int]) -> list[int]:
        out = []
        while start < 0xFFFFFFFA and len(out) <= len(table):
            out.append(start)
            start = table[start]
        return out

    def read(start: int) -> bytes:
        return b"".join(sector(i) for i in chain(start, fat))

    dirs = read(dir_start)
    entries = []
    for off in range(0, len(dirs), 128):
        e = dirs[off : off + 128]
        nlen = struct.unpack_from("<H", e, 64)[0]
        name = e[: max(nlen - 2, 0)].decode("utf-16-le")
        etype = e[66]
        start, size = struct.unpack_from("<IQ", e, 116)
        entries.append((name, etype, start, size & 0xFFFFFFFF))
    root = next(e for e in entries if e[1] == 5)
    mini_stream = read(root[2])
    mini_fat = list(struct.unpack(f"<{n_mini * ss // 4}I", read(mini_fat_start))) if n_mini else []

    streams = {}
    for name, etype, start, size in entries:
        if etype != 2:
            continue
        if size < mini_cutoff:
            buf = b"".join(mini_stream[i * mss : (i + 1) * mss] for i in chain(start, mini_fat))
        else:
            buf = read(start)
        streams[name] = buf[:size]
    return streams


def sprms(grpprl: bytes):
    """(sprm, operand) pairs of a property list."""
    i = 0
    while i + 2 <= len(grpprl):
        sprm = struct.unpack_from("<H", grpprl, i)[0]
        i += 2
        spra = sprm >> 13
        if spra in (0, 1):
            n = 1
        elif spra in (2, 4, 5):
            n = 2
        elif spra == 3:
            n = 4
        elif spra == 7:
            n = 3
        elif sprm == 0xD608:  # sprmTDefTable: 2-byte length
            n = struct.unpack_from("<H", grpprl, i)[0] + 1
        else:
            n = grpprl[i] + 1 if i < len(grpprl) else 0
            if sprm == 0xC615 and grpprl[i] == 255:  # sprmPChgTabs, long form; rare
                return
        yield sprm, grpprl[i : i + n]
        i += n


SPRM_FTC0 = 0x4A4F  # sprmCRgFtc0: font for ASCII characters
SPRM_ISTD = 0x4A30  # sprmCIstd: character style


def chpx_props(grpprl: bytes) -> tuple[int | None, int | None]:
    ftc = istd = None
    for sprm, op in sprms(grpprl):
        if sprm == SPRM_FTC0:
            ftc = struct.unpack_from("<H", op)[0]
        elif sprm == SPRM_ISTD:
            istd = struct.unpack_from("<H", op)[0]
    return ftc, istd


def read_doc(path: pathlib.Path) -> Document:
    doc = Document(path, "doc")
    streams = read_cfb(path.read_bytes())
    wd = streams["WordDocument"]
    if struct.unpack_from("<H", wd, 0)[0] != 0xA5EC:
        raise ValueError("WordDocument stream has no Word 97+ FIB")
    flags = struct.unpack_from("<H", wd, 0x0A)[0]
    if flags & 0x0100:
        doc.notes.append("encrypted: skipped")
        return doc
    table = streams["1Table" if flags & 0x0200 else "0Table"]

    pos = 32
    csw = struct.unpack_from("<H", wd, pos)[0]
    pos += 2 + csw * 2
    cslw = struct.unpack_from("<H", wd, pos)[0]
    rglw = struct.unpack_from(f"<{cslw}i", wd, pos + 2)
    pos += 2 + cslw * 4
    cb_fclcb = struct.unpack_from("<H", wd, pos)[0]
    fclcb = struct.unpack_from(f"<{cb_fclcb * 2}I", wd, pos + 2)

    def fc_lcb(i: int) -> tuple[int, int]:
        return fclcb[2 * i], fclcb[2 * i + 1]

    # Font names (SttbfFfn).
    fc, lcb = fc_lcb(15)
    fonts = []
    p = fc
    n = struct.unpack_from("<H", table, p)[0]
    p += 4
    for _ in range(n):
        cb = table[p]
        name = table[p + 40 : p + 1 + cb].decode("utf-16-le", "replace").split("\0")[0]
        fonts.append(name)
        p += 1 + cb

    def font_name(ftc: int) -> str:
        return fonts[ftc] if ftc < len(fonts) else f"font#{ftc}"

    # Stylesheet: per style, its font, base style and kind.
    fc, lcb = fc_lcb(1)
    st = table[fc : fc + lcb]
    cb_stshi = struct.unpack_from("<H", st, 0)[0]
    cstd, cb_base = struct.unpack_from("<HH", st, 2)
    default_ftc = struct.unpack_from("<H", st, 2 + 12)[0]
    style_font: dict[int, int | None] = {}
    style_base: dict[int, int] = {}
    p = 2 + cb_stshi
    for istd in range(cstd):
        cb_std = struct.unpack_from("<H", st, p)[0]
        std = st[p + 2 : p + 2 + cb_std]
        p += 2 + cb_std
        if not cb_std:
            continue
        w2, w3 = struct.unpack_from("<HH", std, 2)
        stk, base, cupx = w2 & 0xF, w2 >> 4, w3 & 0xF
        q = cb_base
        cch = struct.unpack_from("<H", std, q)[0]
        q += 2 + cch * 2 + 2
        ftc = None
        for u in range(cupx):
            q += q & 1
            if q + 2 > len(std):
                break
            cb_upx = struct.unpack_from("<H", std, q)[0]
            upx = std[q + 2 : q + 2 + cb_upx]
            q += 2 + cb_upx
            is_chpx = (stk == 1 and u == 1) or (stk == 2 and u == 0)
            if is_chpx:
                ftc = chpx_props(upx)[0]
        style_font[istd] = ftc
        style_base[istd] = base

    def ftc_of_style(istd: int | None) -> int | None:
        seen = set()
        while istd is not None and istd != 0xFFF and istd not in seen:
            seen.add(istd)
            if style_font.get(istd) is not None:
                return style_font[istd]
            istd = style_base.get(istd)
        return None

    def fkp_runs(plc_index: int, kind: str):
        """(fc_start, fc_end, props) from the CHPX or PAPX FKPs."""
        fc, lcb = fc_lcb(plc_index)
        n = (lcb - 4) // 8
        pns = struct.unpack_from(f"<{n}I", table, fc + 4 * (n + 1))
        out = []
        for pn in pns:
            page = wd[(pn & 0x3FFFFF) * 512 : (pn & 0x3FFFFF) * 512 + 512]
            crun = page[511]
            rgfc = struct.unpack_from(f"<{crun + 1}I", page, 0)
            for k in range(crun):
                if kind == "chpx":
                    off = page[4 * (crun + 1) + k] * 2
                    props = chpx_props(page[off + 1 : off + 1 + page[off]]) if off else (None, None)
                else:
                    off = page[4 * (crun + 1) + 13 * k] * 2
                    cb = page[off]
                    start = off + 1 if cb else off + 2
                    props = struct.unpack_from("<H", page, start)[0]
                out.append((rgfc[k], rgfc[k + 1], props))
        out.sort()
        return out

    chp = fkp_runs(12, "chpx")
    pap = fkp_runs(13, "papx")
    chp_starts = [r[0] for r in chp]
    pap_starts = [r[0] for r in pap]

    def lookup(runs, starts, fcpos, default):
        i = bisect.bisect_right(starts, fcpos) - 1
        if i >= 0 and runs[i][0] <= fcpos < runs[i][1]:
            return runs[i][2]
        return default

    # Piece table.
    fc, lcb = fc_lcb(33)
    clx = table[fc : fc + lcb]
    p = 0
    while clx[p] == 1:
        p += 3 + struct.unpack_from("<H", clx, p + 1)[0]
    lcb_pcd = struct.unpack_from("<I", clx, p + 1)[0]
    plc = clx[p + 5 : p + 5 + lcb_pcd]
    npc = (lcb_pcd - 4) // 12
    cps = struct.unpack_from(f"<{npc + 1}I", plc, 0)
    pieces = []
    for k in range(npc):
        fcv = struct.unpack_from("<I", plc, 4 * (npc + 1) + 8 * k + 2)[0]
        compressed = bool(fcv & 0x40000000)
        fcv &= 0x3FFFFFFF
        pieces.append((cps[k], cps[k + 1], fcv // 2 if compressed else fcv, compressed))

    # Stories in CP order: main, footnotes, headers, comments, endnotes, text boxes.
    story_lengths = [("main", rglw[3]), ("footnotes", rglw[4]), ("headers", rglw[5]),
                     ("comments", rglw[7]), ("endnotes", rglw[8]), ("textboxes", rglw[9]),
                     ("header textboxes", rglw[10])]
    bounds = []
    cp = 0
    for name, ln in story_lengths:
        bounds.append((cp, cp + ln, name))
        cp += ln

    field_depth = []  # True while inside a field's code (before its separator)
    for cp0, cp1, fc0, compressed in pieces:
        for i in range(cp1 - cp0):
            cp = cp0 + i
            story = next((b[2] for b in bounds if b[0] <= cp < b[1]), None)
            if story is None:
                continue
            if compressed:
                fcpos = fc0 + i
                ch = bytes([wd[fcpos]]).decode("cp1252", "replace")
            else:
                fcpos = fc0 + 2 * i
                ch = wd[fcpos : fcpos + 2].decode("utf-16-le", "replace")
            o = ord(ch)
            if o == 0x13:
                field_depth.append(True)
                continue
            if o == 0x14:
                if field_depth:
                    field_depth[-1] = False
                continue
            if o == 0x15:
                if field_depth:
                    field_depth.pop()
                continue
            if any(field_depth):
                continue
            if o in (0x0D, 0x07):
                add_text(doc.segments, story, "", "", True)
                doc.segments.append(Segment(story, "\0para", ""))
                continue
            if o < 0x20 and o not in (0x09, 0x0B):
                if o == 0x1E:
                    ch = "-"
                else:
                    continue
            ftc, cistd = lookup(chp, chp_starts, fcpos, (None, None))
            if ftc is None:
                ftc = ftc_of_style(cistd)
            if ftc is None:
                ftc = ftc_of_style(lookup(pap, pap_starts, fcpos, 0))
            if ftc is None:
                ftc = default_ftc
            new_para = bool(doc.segments) and doc.segments[-1].font == "\0para"
            if new_para:
                doc.segments.pop()
            add_text(doc.segments, story, font_name(ftc), ch, new_para)
    doc.segments = [s for s in doc.segments if s.font != "\0para"]
    return doc


# ---------------------------------------------------------------- report


def load_tables(path: pathlib.Path):
    spec = importlib.util.spec_from_file_location("legacy", path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod.table_for


def short(s: str, n: int = 90) -> str:
    s = re.sub(r"\s+", " ", s).strip()
    return s if len(s) <= n else s[: n - 1] + "…"


def examples(segs: list[Segment], k: int) -> list[Segment]:
    """k passages spread through the document, preferring ones with many letters."""
    segs = [s for s in segs if s.text.strip()]
    good = [s for s in segs if sum(c.isalpha() for c in s.text) >= 15] or segs
    if len(good) <= k:
        return good
    return [good[round(i * (len(good) - 1) / (k - 1))] for i in range(k)] if k > 1 else good[:1]


def is_georgian(c: str) -> bool:
    return "Ⴀ" <= c <= "ჿ" or "Ა" <= c <= "Ჿ" or "ⴀ" <= c <= "⴯"


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("folder", type=pathlib.Path)
    ap.add_argument("--legacy", type=pathlib.Path, default=DEFAULT_LEGACY)
    ap.add_argument("--examples", type=int, default=3)
    args = ap.parse_args()
    table_for = load_tables(args.legacy)

    # Unmapped characters in legacy runs, across all files: char -> list of (file, context)
    unmapped: dict[str, list[tuple[str, str]]] = collections.defaultdict(list)
    unmapped_count: collections.Counter[str] = collections.Counter()
    legacy_total = collections.Counter()

    for path in sorted(args.folder.iterdir()):
        if path.suffix.lower() not in (".doc", ".docx") or path.name.startswith("~$"):
            continue
        try:
            doc = read_docx(path) if path.suffix.lower() == ".docx" else read_doc(path)
        except Exception as e:  # report and go on
            print(f"\n## {path.name}\n  could not read: {type(e).__name__}: {e}")
            continue
        print(f"\n## {path.name}\n  format: {doc.format}")
        for n in doc.notes:
            print(f"  note: {n}")
        stories = collections.Counter()
        by_font: dict[str, list[Segment]] = collections.defaultdict(list)
        for s in doc.segments:
            by_font[s.font].append(s)
            stories[s.story] += len(s.text)
        print("  text by part: " + ", ".join(f"{k} {v}" for k, v in stories.most_common()))
        total = sum(len(re.sub(r"\s", "", s.text)) for s in doc.segments) or 1
        print("  fonts (non-space characters, share, of which Georgian Unicode):")
        ranked = sorted(by_font.items(), key=lambda kv: -sum(len(re.sub(r"\s", "", s.text)) for s in kv[1]))
        for font, segs in ranked:
            chars = "".join(s.text for s in segs)
            n = len(re.sub(r"\s", "", chars))
            if not n:
                continue
            geo = sum(is_georgian(c) for c in chars)
            mark = "  [legacy]" if table_for(font) else ""
            print(f"    {font or '?':<28} {n:>7}  {100 * n / total:5.1f}%  geo {geo:>6}{mark}")
        for font, segs in ranked:
            if not sum(len(s.text.strip()) for s in segs):
                continue
            table = table_for(font)
            print(f"  -- {font}")
            for s in examples(segs, args.examples):
                print(f"     [{s.story}] {short(s.text)}")
                if table:
                    print(f"          →  {short(''.join(table.get(c, c) for c in s.text))}")
            if table:
                for s in segs:
                    for i, c in enumerate(s.text):
                        if c.isspace():
                            continue
                        legacy_total[c] += 1
                        if c in table or c.isdigit() or c in ".,;:!?()-–—\"'«»%/[]*+=<>…•§№":
                            continue
                        unmapped_count[c] += 1
                        if len(unmapped[c]) < 6:
                            ctx = s.text[max(0, i - 12) : i] + "⟦" + c + "⟧" + s.text[i + 1 : i + 13]
                            conv = "".join(table.get(x, x) for x in ctx)
                            unmapped[c].append((path.name[:20], f"{short(ctx, 40)}  →  {short(conv, 40)}"))

    print("\n\n# Characters in legacy-font runs that the table leaves as they are")
    print("  (digits and common punctuation omitted; ⟦⟧ marks the character)")
    for c, n in unmapped_count.most_common():
        print(f"\n  {c!r} U+{ord(c):04X}  ×{n}")
        for fname, ctx in unmapped[c]:
            print(f"      {fname:<20} {ctx}")
    print("\n# All characters seen in legacy-font runs, by frequency")
    print("  " + " ".join(f"{c}:{n}" for c, n in legacy_total.most_common()))


if __name__ == "__main__":
    sys.exit(main())
