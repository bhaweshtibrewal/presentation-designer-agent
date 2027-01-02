#!/usr/bin/env python3
"""Check a .pptx file: fonts outside the kit, word count per slide, pictures left of the main text, marks such as [?] or TODO that
are still open (also in tables and notes), tables whose row called Total does not add up, fingerprint.

Usage: deck_check.py deck.pptx [--fonts "Kit Sans,Kit Mono"] [--max-words 60] [--look] [--min-size 12] [--expect <sha256>]

--look also finds what is hard to see while you edit: text that runs out of its box, type under --min-size points, weak contrast
(under 4.5, or 3 for type of 18 points and more or 14 bold: WCAG 2.2, criterion 1.4.3), things off the slide, a slide with no
title and a picture with no alt text. Text widths are worked out for Arial, so a near miss needs your eye. Text that takes its size
or colour from a template is counted and named as not checked.
Slides are taken in the order they are shown. Fonts named by the theme (+mj-lt) are read from the theme.
It does not see: text inside pictures and charts, a column called Total or a total outside a table, the same figure told twice.
Exit 0 when nothing is flagged, 1 when something is, 2 when --expect does not match, 3 when the file cannot be read.
"""
import argparse
import hashlib
import importlib.util
import pathlib
import posixpath
import re
import sys
import xml.etree.ElementTree as ET
import zipfile

NS = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main",
      "a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def fingerprint(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for block in iter(lambda: f.read(65536), b""):
            h.update(block)
    return h.hexdigest()


def slide_names(z):
    """Slides in the order they are shown (the list in presentation.xml), else in file name order."""
    names = [n for n in z.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]
    names.sort(key=lambda n: int(re.search(r"(\d+)", n.rsplit("/", 1)[1]).group(1)))
    try:
        shown = ET.fromstring(z.read("ppt/presentation.xml")).findall("p:sldIdLst/p:sldId", NS)
        target = {r.get("Id"): r.get("Target", "") for r in ET.fromstring(z.read("ppt/_rels/presentation.xml.rels"))}
    except (KeyError, ET.ParseError):
        return names
    order = []
    for s in shown:
        t = target.get(s.get(f"{{{REL}}}id"), "")
        t = t[1:] if t.startswith("/") else posixpath.normpath("ppt/" + t)
        if t in names and t not in order:
            order.append(t)
    return order or names


def theme_fonts(z):
    """{"mj-lt": "Kit Sans", ...}: what +mj-lt and the like stand for in the theme."""
    if "ppt/theme/theme1.xml" not in z.namelist():
        return {}
    out = {}
    for key, part in (("mj", "majorFont"), ("mn", "minorFont")):
        for tag, short in (("latin", "lt"), ("ea", "ea"), ("cs", "cs")):
            el = ET.fromstring(z.read("ppt/theme/theme1.xml")).find(f".//a:{part}/a:{tag}", NS)
            if el is not None and el.get("typeface"):
                out[f"{key}-{short}"] = el.get("typeface")
    return out


def x_of(el):
    off = el.find(".//a:off", NS)
    return int(off.get("x", "0")) if off is not None else 0


def read_slide(xml, theme=None):
    root = ET.fromstring(xml)
    texts, fonts, boxes, pics = [], set(), [], []
    for sp in root.iter(f"{{{NS['p']}}}sp"):
        words = " ".join(t.text or "" for t in sp.iter(f"{{{NS['a']}}}t")).strip()
        if words:
            texts.append(words)
            boxes.append((len(words.split()), x_of(sp)))
    for tag in ("latin", "ea", "cs"):
        for f in root.iter(f"{{{NS['a']}}}{tag}"):
            face = f.get("typeface") or ""
            face = (theme or {}).get(face[1:], "") if face.startswith("+") else face
            if face:
                fonts.add(face)
    for pic in root.iter(f"{{{NS['p']}}}pic"):
        pics.append(x_of(pic))
    title = texts[0] if texts else "(untitled)"
    words = sum(len(t.split()) for t in texts) + sum(len(" ".join(t.text or "" for t in tbl.iter(f"{{{NS['a']}}}t")).split())
                                                     for tbl in root.iter(f"{{{NS['a']}}}tbl"))
    main_x = max(boxes)[1] if boxes else None
    picture_left = bool(pics) and main_x is not None and min(pics) < main_x
    return {"title": title[:60], "words": words, "fonts": fonts, "picture_left": picture_left}


OPEN = re.compile(r"\[\s*\?+\s*\]|\b(?:TODO|TBD|TBC|FIXME|XXX+)\b|(?i:\blorem ipsum\b|\bclick to add (?:text|title|subtitle)\b"
                  r"|\[(?:insert|your|company|client|customer|name|number|date|figure|amount|placeholder)\b[^\]]{0,30}\])")
SCALE = {"": 1, "k": 1e3, "m": 1e6, "mn": 1e6, "million": 1e6, "b": 1e9, "bn": 1e9, "billion": 1e9}


def paragraphs(root):
    return ["".join(t.text or "" for t in p.iter(f"{{{NS['a']}}}t")) for p in root.iter(f"{{{NS['a']}}}p")]


def number(text, comma):
    """(value, size of its last digit) or None. comma: the decimal mark is a comma, as in 1.234,50. A dash or an empty cell is 0."""
    t = re.sub(r"[\s\u00a0\u202f'\u2019$\u20ac\u00a3\u20b9%]|(?i:\b(?:usd|eur|gbp|inr|rs)\b\.?)", "", text)
    if t in ("", "-", "\u2013", "\u2014"):
        return 0.0, 0.0
    minus = t.startswith(("-", "\u2212", "("))
    t = t.strip("()+-\u2212")
    if comma:
        t = t.replace(".", "\0").replace(",", ".").replace("\0", ",")
    m = re.fullmatch(r"(\d{1,3}(?:,\d{2,3})+|\d+)(?:\.(\d+))?(k|mn?|bn?|million|billion)?", t, re.I)
    if not m:
        return None
    scale = SCALE[(m[3] or "").lower()]
    return (-1 if minus else 1) * float(m[1].replace(",", "") + "." + (m[2] or "0")) * scale, scale * 10.0 ** -len(m[2] or "")


def wrong_totals(rows):
    """What is wrong with the rows called Total or Subtotal of one table, by column."""
    out = []
    for c in range(1, max(map(len, rows), default=0)):
        cells = [(r[0].strip(), r[c].strip() if c < len(r) else "") for r in rows]
        head, since, before = cells[0][1] or str(c + 1), [], []
        top = cells[0][1]  # mostly a header such as 2026. In a table without one it is the first number
        for name, text in cells[1:]:
            if not re.match(r"(?:grand |sub-?\s?)?totals?\b|sum\b", name, re.I):
                since.append(text)
                continue
            if len(since) > (1 if before or not re.search(r"\d", top) else 0) and re.search(r"\d", text) and (not text.endswith("%") or re.match(r"100\b", text)):  # 17% can be an average
                good, made = False, None
                for comma in (False, True):
                    total, parts, older = number(text, comma), [number(x, comma) for x in since], [number(x, comma) for x in before]
                    if total is None or None in parts or None in older:
                        continue
                    slack = sum(p[1] for p in parts + older + [total]) / 2 + 1e-6
                    here, everything = sum(p[0] for p in parts), sum(p[0] for p in parts + older)
                    first = number(top, comma) if not before else None
                    good |= min(abs(here - total[0]), abs(everything - total[0]), abs(here + first[0] - total[0]) if first else slack + 1) <= slack
                    made = made if made is not None else here if not older or abs(here - total[0]) < abs(everything - total[0]) else everything
                if made is None and not any(OPEN.search(x) for x in since):
                    out.append(f'column "{head[:30]}": a cell above the total cannot be read as a number, so it was not added up')
                elif made is not None and not good:
                    out.append(f'column "{head[:30]}": the rows make {f"{made:,.2f}".removesuffix(".00")}, the total says {text}')
            top = ""
            before, since = [text] if re.search(r"\d", text) else [], []
    return out


def still_open(z, name):
    """[(kind, what)] for one slide: marks nobody filled (also in its notes) and totals that do not add up."""
    root = ET.fromstring(z.read(name))
    out = [("open", f'"{m[0]}" is still there: {p.strip()[:60]}') for p in paragraphs(root) if (m := OPEN.search(p))]
    rels = name.replace("slides/", "slides/_rels/") + ".rels"
    notes = re.search(r"notesSlides/notesSlide\d+\.xml", z.read(rels).decode("utf-8", "replace")) if rels in z.namelist() else None
    if notes and "ppt/" + notes[0] in z.namelist():
        out += [("open", f'"{m[0]}" is still there in the notes: {p.strip()[:60]}') for p in paragraphs(ET.fromstring(z.read("ppt/" + notes[0]))) if (m := OPEN.search(p))]
    for t in root.iter(f"{{{NS['a']}}}tbl"):
        rows = [[" ".join(paragraphs(c)) for c in r.findall("a:tc", NS)] for r in t.findall("a:tr", NS)]
        out += [("total", w) for w in wrong_totals([r for r in rows if r])]
    return out


def check(path, kit_fonts=(), max_words=60):
    flags, slides = [], []
    with zipfile.ZipFile(path) as z:
        theme = theme_fonts(z)
        for i, name in enumerate(slide_names(z), 1):
            s = read_slide(z.read(name), theme)
            slides.append(s)
            label = f'slide "{s["title"]}" (#{i})'
            if kit_fonts:
                for f in sorted(s["fonts"] - set(kit_fonts)):
                    flags.append(("font", f"{label}: {f}"))
            if s["words"] > max_words:
                flags.append(("wordy", f"{label}: {s['words']} words"))
            if s["picture_left"]:
                flags.append(("layout", f"{label}: picture left of the main text"))
            flags += [(kind, f"{label}: {what}") for kind, what in still_open(z, name)]
    return flags, slides


def _builder():
    """The text measures live in build_deck.py next to this file."""
    spec = importlib.util.spec_from_file_location("build_deck", pathlib.Path(__file__).resolve().with_name("build_deck.py"))
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def _colour(el, scheme):
    """#RRGGBB of the first plain colour in a solidFill, or None when it is changed or comes from elsewhere."""
    fill = el.find("a:solidFill", NS) if el is not None else None
    if fill is None or not len(fill) or len(fill[0]):
        return None
    tag, val = fill[0].tag.rsplit("}", 1)[1], fill[0].get("val", "")
    if tag == "srgbClr":
        return "#" + val
    swap = {"tx1": "dk1", "bg1": "lt1", "tx2": "dk2", "bg2": "lt2"}
    return scheme.get(swap.get(val, val)) if tag == "schemeClr" else None


def look(path, min_size=12.0):
    """(flags, how many text boxes could not be fully checked)."""
    b, flags, unknown = _builder(), [], 0
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        scheme, wide, high = {}, 12192000, 6858000
        if "ppt/theme/theme1.xml" in names:
            for el in ET.fromstring(z.read("ppt/theme/theme1.xml")).find(".//a:clrScheme", NS):
                scheme[el.tag.rsplit("}", 1)[1]] = "#" + (el[0].get("val") if el[0].tag.endswith("srgbClr") else el[0].get("lastClr", "000000"))
        if "ppt/presentation.xml" in names:
            size = ET.fromstring(z.read("ppt/presentation.xml")).find("p:sldSz", NS)
            wide, high = (int(size.get("cx")), int(size.get("cy"))) if size is not None else (wide, high)
        master = ET.fromstring(z.read("ppt/slideMasters/slideMaster1.xml")) if "ppt/slideMasters/slideMaster1.xml" in names else None
        base = _colour(master.find("p:cSld/p:bg/p:bgPr", NS), scheme) if master is not None else None
        for i, name in enumerate(slide_names(z), 1):
            root = ET.fromstring(z.read(name))
            label = f'slide "{read_slide(z.read(name))["title"]}" (#{i})'
            own = root.find("p:cSld/p:bg", NS)
            paper = _colour(own.find("p:bgPr", NS), scheme) if own is not None else base
            tree = root.find("p:cSld/p:spTree", NS)
            inside = {id(x) for g in tree.iter(f"{{{NS['p']}}}grpSp") for x in g.iter()}
            titled, areas = False, []                    # areas: filled shapes so far, text can stand on them
            for el in tree.iter():
                kind = el.tag.rsplit("}", 1)[1]
                if kind not in ("sp", "pic", "graphicFrame"):
                    continue
                said = " ".join("".join(t.text or "" for t in p.iter(f"{{{NS['a']}}}t")) for p in el.iter(f"{{{NS['a']}}}p")).strip()
                ph = el.find(".//p:nvPr/p:ph", NS)
                titled |= ph is not None and ph.get("type") in ("title", "ctrTitle") and bool(said)
                off, ext = el.find(".//a:off", NS), el.find(".//a:ext[@cx]", NS)
                if kind == "graphicFrame":
                    off, ext = el.find("p:xfrm/a:off", NS), el.find("p:xfrm/a:ext", NS)
                placed = off is not None and ext is not None and id(el) not in inside
                x, y, w, h = (int(v) for v in (off.get("x"), off.get("y"), ext.get("cx"), ext.get("cy"))) if placed else (0, 0, 0, 0)
                what = f'"{said[:30]}"' if said else "a picture" if kind == "pic" else "a shape"
                if placed and (x < -9525 or y < -9525 or x + w > wide + 9525 or y + h > high + 9525):
                    flags.append(("off", f"{label}: {what} is partly off the slide"))
                if placed and kind == "pic":
                    areas.append((x, y, w, h, None))
                elif placed and kind == "sp" and not said and el.find("p:spPr/a:solidFill", NS) is not None:
                    areas.append((x, y, w, h, _colour(el.find("p:spPr", NS), scheme)))
                if kind == "pic":
                    if not (el.find("p:nvPicPr/p:cNvPr", NS).get("descr") if el.find("p:nvPicPr/p:cNvPr", NS) is not None else ""):
                        flags.append(("alt", f"{label}: a picture has no alt text"))
                    continue
                if not said:
                    continue
                sizes, sure, weak, need, body = [], True, None, 0.0, el.find("p:txBody/a:bodyPr", NS)
                fill = _colour(el.find("p:spPr", NS), scheme)
                other = el.find("p:spPr", NS) is not None and any(el.find(f"p:spPr/a:{k}", NS) is not None for k in ("gradFill", "blipFill", "pattFill"))
                back = fill or (None if other or (el.find("p:spPr/a:solidFill", NS) is not None) else
                                next((a[4] for a in reversed(areas) if placed and a[0] <= x and a[1] <= y and a[0] + a[2] >= x + w and a[1] + a[3] >= y + h), paper))
                pad = [int(body.get(k, d)) if body is not None else d for k, d in (("lIns", 91440), ("rIns", 91440), ("tIns", 45720), ("bIns", 45720))]
                room = (w - pad[0] - pad[1]) / 12700
                for p in el.iter(f"{{{NS['a']}}}p"):
                    text, biggest, bold = "", 0.0, False
                    for r in list(p.findall("a:r", NS)) + list(p.findall("a:fld", NS)):
                        piece, props = "".join(t.text or "" for t in r.findall("a:t", NS)), r.find("a:rPr", NS)
                        if not piece.strip():
                            continue
                        text += piece
                        pt = int(props.get("sz")) / 100 if props is not None and props.get("sz") else None
                        heavy = props is not None and props.get("b") in ("1", "true")
                        ink = _colour(props, scheme)
                        if pt is None or ink is None or back is None:
                            sure = False
                        if pt:
                            sizes.append(pt)
                            biggest, bold = max(biggest, pt), bold or heavy
                        if ink and back:
                            got, least = b.contrast(ink, back), 3.0 if pt and (pt >= 18 or (pt >= 14 and heavy)) else 4.5
                            if got < least and (weak is None or got < weak[0]):
                                weak = (got, least)
                    if text and biggest and room > 0:
                        before = p.find("a:pPr/a:spcBef/a:spcPts", NS)
                        need += b.lines_needed(text, biggest, room, bold) * biggest * 1.2 + (int(before.get("val")) / 100 if before is not None else 0)
                if sizes and min(sizes) < min_size:
                    flags.append(("small", f"{label}: {what} is {min(sizes):g} pt"))
                if weak:
                    flags.append(("faint", f"{label}: {what} has a contrast of {weak[0]:.1f}, it needs {weak[1]:g}"))
                shrink = body is not None and body.find("a:normAutofit", NS) is not None
                nowrap = body is not None and body.get("wrap") == "none"
                if kind == "sp" and placed and sizes and not shrink and not nowrap:
                    have = (h - pad[2] - pad[3]) / 12700
                    if need > have * 1.02 + 1:
                        flags.append(("spill", f"{label}: {what} needs about {need / have * 100 if have > 0 else 999:.0f}% of its box"))
                elif kind == "sp":
                    sure = False
                unknown += not sure
            if not titled:
                flags.append(("title", f"{label}: no title for screen readers and the outline view"))
    return flags, unknown


MEMBER = "presentation-designer-agent"


def load_profile(path, member=MEMBER):
    """Key: value facts from the crew profile and this member's file beside it (.crew/<member>.md).

    A missing folder or file gives an empty dict, so the script runs the same with no .crew/ at all.
    Only plain keys are read; secrets never belong in these files.
    """
    import os
    import re
    facts = {}
    if not path:
        return facts
    folder = os.path.dirname(os.path.abspath(path))
    for p in (path, os.path.join(folder, member + ".md")):
        try:
            with open(p, encoding="utf-8") as fh:
                for line in fh:
                    m = re.match(r"^([a-z][a-z0-9_]*):[ \t]*(.*?)\s*$", line)
                    if m and m.group(2):
                        facts[m.group(1)] = m.group(2)
        except (OSError, UnicodeDecodeError):
            continue
    return facts


def _choice(*allowed):
    """A cast that accepts one of the allowed words (the first word of the value, any case)."""
    def cast(value):
        word = str(value).split()[0].lower() if str(value).split() else ""
        if word not in allowed:
            raise ValueError(value)
        return word
    return cast


def _pick(cli, facts, key, cast, default):
    """Command-line value first, then the profile key, then the built-in default."""
    if cli is not None:
        return cli
    try:
        return cast(facts[key])
    except (KeyError, ValueError, TypeError):
        return default


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("deck")
    ap.add_argument("--fonts", default=None, help="kit fonts, comma separated (profile key brand_fonts)")
    ap.add_argument("--max-words", type=int, default=None, help="profile key deck_max_words, default 60")
    ap.add_argument("--profile", default=".crew/profile.md", help="crew profile with project facts (default .crew/profile.md; a missing file is fine)")
    ap.add_argument("--look", action="store_true", help="also check spill, type size, contrast, titles and alt text")
    ap.add_argument("--min-size", type=float, default=12.0, help="smallest type in points (default 12, use 24 for a big room)")
    ap.add_argument("--expect")
    a = ap.parse_args(argv)
    facts = load_profile(a.profile)
    a.fonts = _pick(a.fonts, facts, "brand_fonts", str, "")
    a.max_words = _pick(a.max_words, facts, "deck_max_words", int, 60)
    try:
        fp = fingerprint(a.deck)
        with zipfile.ZipFile(a.deck) as z:
            if not slide_names(z):
                raise ValueError("there is no slide in it")
    except (OSError, zipfile.BadZipFile, ValueError) as e:
        why = getattr(e, "strerror", None) or ("it is not a .pptx file" if isinstance(e, zipfile.BadZipFile) else str(e))
        print(f"deck_check: cannot check {a.deck}: {why}", file=sys.stderr)
        return 3
    if a.expect and a.expect != fp:
        print(f"fingerprint changed: expected {a.expect[:12]}, found {fp[:12]}. Read the deck again before editing.")
        return 2
    kit = [f.strip() for f in a.fonts.split(",") if f.strip()]
    flags, slides = check(a.deck, kit, a.max_words)
    unknown = 0
    if a.look:
        more, unknown = look(a.deck, a.min_size)
        flags += more
    for kind, detail in flags:
        print(f"{kind:<7} {detail}")
    if unknown:
        print(f"not checked in full: {unknown} text box(es) take their size, colour or place from a template. Look at those in the PDF.")
    print(f"{len(slides)} slides, {len(flags)} flag(s), fingerprint {fp}")
    return 1 if flags else 0


if __name__ == "__main__":
    sys.exit(main())
