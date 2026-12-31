#!/usr/bin/env python3
"""Build a real PowerPoint file from an outline and a brand kit. Standard library only: no PowerPoint, no install, no network.

Usage: build_deck.py outline.json --out deck.pptx [--kit kit.json]

outline.json is a list of slides. Each has a layout and a title, plus:
  title         text (one line under the title), picture + alt (optional)
  section       nothing more
  text-picture  text (list of lines), picture + alt (optional), "crop": true to fill the frame
  big-number    number, label
  bars          rows [["Before", 9], ["After", 2]], unit
  table         header [..], rows [[..], ..]
  quote         text, who, "consent": true (that person said yes)
  closing       text (the one next step)
Any slide can have "source": where its figures come from.

kit.json changes the look: colours (ink, paper, accent, muted), fonts (heading, body), sizes (title, heading, body, caption) and
footer. What is left out keeps its default. Text that does not fit is made smaller down to a limit. After that nothing is written
and you are told which slide has how much too much. An existing file is never replaced.
Exit 0 built, 1 built with something to look at, 2 not built.
"""
import argparse
import json
import pathlib
import string
import struct
import sys
import zipfile
from xml.sax.saxutils import escape, quoteattr

EMU = 914400
WIDE, HIGH = 12192000, 6858000
KIT = {"colours": {"ink": "#16191D", "paper": "#FFFFFF", "accent": "#1F5FD6", "muted": "#5B6470"},
       "fonts": {"heading": "Arial", "body": "Arial"}, "sizes": {"title": 44, "heading": 32, "body": 24, "caption": 12}, "footer": ""}
SMALLEST = {"title": 32, "heading": 26, "body": 18, "caption": 12}
LAYOUTS = ("title", "section", "text-picture", "big-number", "bars", "table", "quote", "closing")
# Widths of common letters in thousandths of the type size, as in Arial and Helvetica. Other fonts differ a little: look at the PDF.
_W = {278: " !,./:;I[]\\ft", 556: "#$?L_abdeghnopqu" + string.digits, 667: "&ABEKPSVXY", 722: "CDHNRUw", 611: "FTZ", 778: "GOQ", 833: "Mm",
      333: "()-r`", 500: "Jcksvxyz", 222: "ijl", 584: "+<=>~", 355: '"', 191: "'", 889: "%", 944: "W", 389: "*", 1015: "@"}
WIDTH = {ch: w for w, chars in _W.items() for ch in chars}


class BadOutline(Exception):
    pass


def text_width(text, size, bold=False):
    """Points. A safe guess: 4% is added, 7% more for bold."""
    total = sum(WIDTH.get(c, 1000 if ord(c) > 0x2E80 else 610) for c in text)
    return total / 1000 * size * 1.04 * (1.07 if bold else 1)


def lines_needed(text, size, width, bold=False):
    count, used, space = 1, 0.0, text_width(" ", size, bold)
    for word in text.split():
        w = text_width(word, size, bold)
        if used and used + space + w > width:
            count, used = count + 1, w
        else:
            used += (space if used else 0) + w
        while used > width:                       # one word wider than the box breaks inside
            count, used = count + 1, used - width
    return count


def height_needed(paragraphs, size, width, bold=False, gap=0.45):
    lines = sum(lines_needed(p, size, width, bold) for p in paragraphs)
    return lines * size * 1.2 + max(0, len(paragraphs) - 1) * size * gap


def brightness(colour):
    parts = [int(colour[i:i + 2], 16) / 255 for i in (1, 3, 5)]
    r, g, b = (c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4 for c in parts)
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def contrast(one, two):
    a, b = sorted((brightness(one), brightness(two)), reverse=True)
    return (a + 0.05) / (b + 0.05)


def load_kit(path):
    kit = json.loads(json.dumps(KIT))
    if path:
        own = load_json(path)
        if not isinstance(own, dict):
            raise BadOutline("the kit must be one JSON object")
        for part in ("colours", "fonts", "sizes"):
            if not isinstance(own.get(part, {}), dict):
                raise BadOutline(f"kit: {part} must be an object")
            kit[part].update({k: v for k, v in own.get(part, {}).items() if k in kit[part]})
        kit["footer"] = str(own.get("footer", ""))
    for name, c in kit["colours"].items():
        if not (isinstance(c, str) and len(c) == 7 and c[0] == "#" and all(x in "0123456789abcdefABCDEF" for x in c[1:])):
            raise BadOutline(f"kit: colour {name} must look like #1F5FD6")
    for name, s in kit["sizes"].items():
        if isinstance(s, bool) or not isinstance(s, (int, float)) or not SMALLEST[name] <= s <= 200:
            raise BadOutline(f"kit: size {name} must be a number of {SMALLEST[name]} or more")
    c = kit["colours"]
    for name, least in (("ink", 4.5), ("muted", 4.5), ("accent", 3.0)):
        got = contrast(c[name], c["paper"])
        if got < least:
            raise BadOutline(f"kit: {name} on paper has a contrast of {got:.1f}, it needs {least:g}. Pick a darker or lighter one")
    return kit


def load_json(path):
    try:
        return json.loads(pathlib.Path(path).read_text(encoding="utf-8-sig"))
    except OSError as e:
        raise BadOutline(f"cannot read {path}: {e.strerror}") from None
    except (UnicodeDecodeError, json.JSONDecodeError) as e:
        raise BadOutline(f"{path} is not valid JSON" + (f": line {e.lineno}, {e.msg}" if isinstance(e, json.JSONDecodeError) else "")) from None


def picture_size(path):
    """(width, height, file type) of a PNG or JPEG."""
    try:
        data = path.read_bytes()
    except OSError as e:
        raise BadOutline(f"cannot read the picture {path.name}: {e.strerror}") from None
    if data[:8] == b"\x89PNG\r\n\x1a\n" and len(data) > 24:
        return (*struct.unpack(">II", data[16:24]), "png")
    if data[:2] == b"\xff\xd8":
        i = 2
        while i + 9 < len(data) and data[i] == 0xFF:
            if data[i + 1] in range(0xC0, 0xD0) and data[i + 1] not in (0xC4, 0xC8, 0xCC):
                h, w = struct.unpack(">HH", data[i + 5:i + 9])
                return w, h, "jpeg"
            i += 2 + struct.unpack(">H", data[i + 2:i + 4])[0]
    raise BadOutline(f"{path.name} is not a PNG or JPEG picture")


class Slide:
    def __init__(self, kit, where):
        self.kit, self.where, self.shapes, self.picture, self.n = kit, where, [], None, 1

    def fit(self, paragraphs, kind, w, h, bold):
        size = self.kit["sizes"][kind]
        while height_needed(paragraphs, size, w * 72, bold) > h * 72:
            size -= 1
            if size < SMALLEST[kind]:
                least = SMALLEST[kind]
                room = h * 72 / height_needed(paragraphs, least, w * 72, bold)
                words = sum(len(p.split()) for p in paragraphs)
                raise BadOutline(f"{self.where}: the {'title' if bold else 'text'} does not fit even at {least} pt. It has {words} words, there "
                                 f"is room for about {int(words * room)}. Cut it or make two slides")
        return size

    def text(self, paragraphs, kind, box, colour="ink", bold=False, align="l", anchor="t", size=None, title=False, number=False):
        x, y, w, h = box
        font = self.kit["fonts"]["heading" if bold else "body"]
        size = size or self.fit(paragraphs, kind, w, h, bold)
        self.n += 1
        props = (f'<a:rPr lang="en-US" sz="{int(size * 100)}" b="{int(bold)}" dirty="0"><a:solidFill><a:srgbClr val="'
                 f'{self.kit["colours"][colour][1:].upper()}"/></a:solidFill><a:latin typeface={quoteattr(font)}/><a:cs typeface={quoteattr(font)}/></a:rPr>')
        paras = "".join(
            f'<a:p><a:pPr algn="{align}"><a:lnSpc><a:spcPct val="100000"/></a:lnSpc><a:spcBef><a:spcPts val="{int(size * 45) if i else 0}"/></a:spcBef><a:buNone/></a:pPr>'
            + (f'<a:fld id="{{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}}" type="slidenum">{props}<a:t>{escape(p)}</a:t></a:fld>' if number else
               f'<a:r>{props}<a:t>{escape(p)}</a:t></a:r>') + '</a:p>' for i, p in enumerate(paragraphs))
        ph = '<p:ph type="title"/>' if title else ""
        name = "Title" if title else f"Text {self.n}"
        self.shapes.append(
            f'<p:sp><p:nvSpPr><p:cNvPr id="{self.n}" name="{name}"/><p:cNvSpPr{"" if title else " txBox=" + chr(34) + "1" + chr(34)}/><p:nvPr>{ph}</p:nvPr></p:nvSpPr>'
            f'<p:spPr>{frame(x, y, w, h)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
            f'<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="{anchor}"><a:noAutofit/></a:bodyPr><a:lstStyle/>{paras}</p:txBody></p:sp>')

    def block(self, box, colour):
        self.n += 1
        self.shapes.append(
            f'<p:sp><p:nvSpPr><p:cNvPr id="{self.n}" name="Bar {self.n}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>{frame(*box)}'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="{self.kit["colours"][colour][1:].upper()}"/></a:solidFill>'
            f'<a:ln><a:noFill/></a:ln></p:spPr></p:sp>')

    def image(self, path, alt, box, crop):
        w, h, kind = picture_size(path)
        x, y, bw, bh = box
        cut = ""
        if crop:
            over_w, over_h = max(0.0, 1 - (bw / bh) / (w / h)), max(0.0, 1 - (w / h) / (bw / bh))
            cut = f'<a:srcRect l="{int(over_w * 50000)}" r="{int(over_w * 50000)}" t="{int(over_h * 50000)}" b="{int(over_h * 50000)}"/>'
        else:
            scale = min(bw / w, bh / h)
            pw, ph = w * scale, h * scale
            x, y, bw, bh = x + (bw - pw) / 2, y + (bh - ph) / 2, pw, ph
        self.n += 1
        self.picture = (path, kind)
        self.shapes.append(
            f'<p:pic><p:nvPicPr><p:cNvPr id="{self.n}" name="Picture {self.n}" descr={quoteattr(alt)}/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
            f'<p:blipFill><a:blip r:embed="rId2"/>{cut}<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>{frame(x, y, bw, bh)}'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')

    def table(self, header, rows, box):
        x, y, w, h = box
        cols, col_w = len(header), w / len(header)
        size = self.kit["sizes"]["body"]

        def heights(s):
            return [max(lines_needed(c, s, col_w * 72 - 14, i == 0) for c in r) * s * 1.2 + 16 for i, r in enumerate([header] + rows)]
        while sum(heights(size)) > h * 72:
            size -= 1
            if size < 16:
                raise BadOutline(f"{self.where}: the table does not fit at 16 pt. Cut rows or words, or hand it out on paper")
        self.n += 1
        c = self.kit["colours"]
        none = "".join(f'<a:{s} w="0"><a:noFill/></a:{s}>' for s in ("lnL", "lnR", "lnT"))

        # A column of nothing but figures is set to the right, its heading too.
        figures = {k for k in range(1, cols) if all(any(x.isdigit() for x in r[k]) and not any(x.isalpha() for x in r[k]) for r in rows)}

        def cell(text, head, col):
            font = self.kit["fonts"]["heading" if head else "body"]
            return (f'<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="{"r" if col in figures else "l"}"/><a:r><a:rPr lang="en-US" sz="{size * 100}" b="{int(head)}">'
                    f'<a:solidFill><a:srgbClr val="{c["muted" if head else "ink"][1:].upper()}"/></a:solidFill><a:latin typeface={quoteattr(font)}/></a:rPr>'
                    f'<a:t>{escape(text)}</a:t></a:r></a:p></a:txBody><a:tcPr marL="0" marR="177800" marT="91440" marB="91440" anchor="ctr">{none}'
                    f'<a:lnB w="9525"><a:solidFill><a:srgbClr val="{c["muted"][1:].upper()}"/></a:solidFill></a:lnB><a:noFill/></a:tcPr></a:tc>')
        body = "".join(f'<a:tr h="{int(rh * 12700)}">' + "".join(cell(t, i == 0, k) for k, t in enumerate(r)) + '</a:tr>'
                       for i, (r, rh) in enumerate(zip([header] + rows, heights(size))))
        grid = f'<a:gridCol w="{int(col_w * EMU)}"/>' * cols
        self.shapes.append(
            f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{self.n}" name="Table {self.n}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>'
            f'{frame(x, y, w, sum(heights(size)) / 72, "p")}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1"/>'
            f'<a:tblGrid>{grid}</a:tblGrid>{body}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>')


def frame(x, y, w, h, prefix="a"):
    x, y, w, h = (int(round(v * EMU)) for v in (x, y, w, h))
    return f'<{prefix}:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></{prefix}:xfrm>'


def words(slide, key, where, many=False):
    value = slide.get(key)
    items = value if isinstance(value, list) else [value]
    if value in (None, "", []) or not all(isinstance(v, (str, int, float)) and str(v).strip() for v in items) or (len(items) > 1 and not many):
        raise BadOutline(f"{where}: {key} is missing or not plain text")
    return [" ".join(str(v).split()) for v in items]


def lay_out(slide, n, kit, folder, notes):
    if not isinstance(slide, dict) or slide.get("layout") not in LAYOUTS:
        raise BadOutline(f"slide {n}: layout must be one of " + ", ".join(LAYOUTS))
    title = words(slide, "title", f"slide {n}")
    kind, where = slide["layout"], f'slide {n} "{title[0][:40]}"'
    s = Slide(kit, where)
    has_picture = bool(slide.get("picture"))
    if has_picture:
        if kind not in ("title", "text-picture"):
            raise BadOutline(f"{where}: a {kind} slide takes no picture")
        if not str(slide.get("alt") or "").strip():
            raise BadOutline(f"{where}: the picture needs alt, one sentence on what it shows")
    if kind in ("title", "section", "closing"):
        w = 6.0 if has_picture else 10.5
        s.text(title, "title", (0.75, 1.6, w, 2.3), bold=True, anchor="b", title=True)
        if kind != "section" and slide.get("text"):
            s.text(words(slide, "text", where, True), "body", (0.75, 4.2, w, 1.9), colour="muted" if kind == "title" else "ink")
        elif kind == "closing":
            words(slide, "text", where)
    else:
        s.text(title, "heading", (0.75, 0.65, 11.8, 1.15), bold=True, title=True)
    if kind == "text-picture":
        s.text(words(slide, "text", where, True), "body", (0.75, 2.15, 5.7 if has_picture else 9.5, 4.2))
    if has_picture:
        s.image(folder / str(slide["picture"]), str(slide["alt"]).strip(), (7.1, 1.6 if kind == "title" else 2.05, 5.5, 4.5), slide.get("crop") is True)
    if kind == "big-number":
        number = words(slide, "number", where)
        size = 130
        while text_width(number[0], size, True) > 11.8 * 72:
            size -= 2
        if size < 60:
            raise BadOutline(f"{where}: the number is too long. A few characters, the rest goes in label")
        s.text(number, "title", (0.75, 2.2, 11.8, 2.2), colour="accent", bold=True, size=size, anchor="ctr")
        s.text(words(slide, "label", where), "body", (0.75, 4.6, 9.5, 1.5))
    if kind == "bars":
        rows = slide.get("rows")
        if not isinstance(rows, list) or not 2 <= len(rows) <= 6 or not all(
                isinstance(r, list) and len(r) == 2 and isinstance(r[1], (int, float)) and not isinstance(r[1], bool) and r[1] >= 0 for r in rows):
            raise BadOutline(f'{where}: rows must be 2 to 6 pairs like ["Before", 9], with numbers of 0 or more')
        top, unit = max(r[1] for r in rows), " ".join(str(slide.get("unit", "")).split())
        if not top:
            raise BadOutline(f"{where}: every bar is 0")
        step = min(1.1, 4.1 / len(rows))
        for i, (label, value) in enumerate(rows):
            y = 2.2 + i * step
            s.text([str(label)], "body", (0.75, y, 3.0, step * 0.72), anchor="ctr")
            long = 5.6 * value / top                 # bars start at zero, so their lengths compare
            if long:
                s.block((3.9, y, long, step * 0.72), "accent" if i == len(rows) - 1 else "muted")
            s.text([f"{value:,g} {unit}".strip()], "body", (3.9 + long + 0.15, y, 12.55 - 4.05 - long, step * 0.72), bold=True, anchor="ctr")
    if kind == "table":
        header, rows = slide.get("header"), slide.get("rows")
        if not isinstance(header, list) or not 2 <= len(header) <= 6 or not isinstance(rows, list) or not rows or not all(
                isinstance(r, list) and len(r) == len(header) for r in rows):
            raise BadOutline(f"{where}: header needs 2 to 6 names and every row the same number of cells")
        s.table([str(c) for c in header], [[str(c) for c in r] for r in rows], (0.75, 2.1, 11.8, 4.3))
    if kind == "quote":
        if slide.get("consent") is not True:
            raise BadOutline(f'{where}: a quote needs "consent": true. Ask the person first')
        said = words(slide, "text", where)[0].strip('"' + chr(0x201C) + chr(0x201D))
        said = [chr(0x201C) + said + chr(0x201D)]
        size = s.fit(said, "title", 10.5, 3.2, False)
        tall = height_needed(said, size, 10.5 * 72) / 72 + 0.1
        s.text(said, "title", (0.75, 2.2, 10.5, tall), size=size)
        s.text(words(slide, "who", where), "body", (0.75, 2.2 + tall + 0.25, 10.5, 0.7), colour="muted")
    if slide.get("source"):
        s.text(["Source: " + " ".join(str(slide["source"]).split())], "caption", (0.75, 6.45, 10.5, 0.25), colour="muted")
    elif kind in ("big-number", "bars"):
        notes.append(f"{where}: a figure with no source line")
    if n > 1:
        if kit["footer"]:
            s.text([kit["footer"]], "caption", (0.75, 6.95, 8.0, 0.25), colour="muted")
        s.text([str(n)], "caption", (11.55, 6.95, 1.0, 0.25), colour="muted", align="r", number=True)
    return s


NS = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"')
TOP = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
TREE = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"


def rels(*items):
    return (TOP + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + "".join(f'<Relationship Id="{i}" Type="{REL}{t}" Target="{g}"/>' for i, t, g in items) + "</Relationships>")


def theme(kit):
    c, f = {k: v[1:].upper() for k, v in kit["colours"].items()}, kit["fonts"]
    names = (("dk1", c["ink"]), ("lt1", c["paper"]), ("dk2", c["ink"]), ("lt2", c["paper"]), ("accent1", c["accent"]), ("accent2", c["muted"]),
             ("accent3", c["ink"]), ("accent4", c["accent"]), ("accent5", c["muted"]), ("accent6", c["ink"]), ("hlink", c["accent"]), ("folHlink", c["muted"]))
    fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    line = f'<a:ln w="9525">{fill}</a:ln>'
    return (TOP + f'<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Kit"><a:themeElements><a:clrScheme name="Kit">'
            + "".join(f'<a:{n}><a:srgbClr val="{v}"/></a:{n}>' for n, v in names) + '</a:clrScheme><a:fontScheme name="Kit">'
            + "".join(f'<a:{k}><a:latin typeface={quoteattr(v)}/><a:ea typeface=""/><a:cs typeface=""/></a:{k}>' for k, v in (("majorFont", f["heading"]), ("minorFont", f["body"])))
            + f'</a:fontScheme><a:fmtScheme name="Kit"><a:fillStyleLst>{fill * 3}</a:fillStyleLst><a:lnStyleLst>{line * 3}</a:lnStyleLst>'
            + '<a:effectStyleLst>' + '<a:effectStyle><a:effectLst/></a:effectStyle>' * 3 + f'</a:effectStyleLst><a:bgFillStyleLst>{fill * 3}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>')


def package(slides, kit, path):
    title_box = (f'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr>{frame(0.75, 0.65, 11.8, 1.15)}'
                 '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Title</a:t></a:r></a:p></p:txBody></p:sp>')
    paper = '<p:bg><p:bgPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
    level = '<a:lvl1pPr><a:defRPr sz="{}"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="{}"/></a:defRPr></a:lvl1pPr>'
    head, body = kit["sizes"]["heading"] * 100, kit["sizes"]["body"] * 100
    files = {
        "_rels/.rels": rels(("rId1", "officeDocument", "ppt/presentation.xml")),
        "ppt/presentation.xml": TOP + f'<p:presentation {NS}><p:sldMasterIdLst><p:sldMasterId id="{2 ** 31}" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>'
        + "".join(f'<p:sldId id="{256 + i}" r:id="rId{i + 3}"/>' for i in range(len(slides))) + f'</p:sldIdLst><p:sldSz cx="{WIDE}" cy="{HIGH}"/><p:notesSz cx="{HIGH}" cy="9144000"/></p:presentation>',
        "ppt/_rels/presentation.xml.rels": rels(("rId1", "slideMaster", "slideMasters/slideMaster1.xml"), ("rId2", "theme", "theme/theme1.xml"),
                                                *((f"rId{i + 3}", "slide", f"slides/slide{i + 1}.xml") for i in range(len(slides)))),
        "ppt/theme/theme1.xml": theme(kit),
        "ppt/slideMasters/slideMaster1.xml": TOP + f'<p:sldMaster {NS}><p:cSld>{paper}<p:spTree>{TREE}{title_box}</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" '
        f'accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="{2 ** 31 + 1}" r:id="rId1"/></p:sldLayoutIdLst>'
        f'<p:txStyles><p:titleStyle>{level.format(int(head), "+mj-lt")}</p:titleStyle><p:bodyStyle>{level.format(int(body), "+mn-lt")}</p:bodyStyle><p:otherStyle>{level.format(int(body), "+mn-lt")}</p:otherStyle></p:txStyles></p:sldMaster>',
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": rels(("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"), ("rId2", "theme", "../theme/theme1.xml")),
        "ppt/slideLayouts/slideLayout1.xml": TOP + f'<p:sldLayout {NS} type="titleOnly"><p:cSld name="Title only"><p:spTree>{TREE}{title_box}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>',
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": rels(("rId1", "slideMaster", "../slideMasters/slideMaster1.xml")),
    }
    media = {}
    for i, s in enumerate(slides, 1):
        links = [("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml")]
        if s.picture:
            name = f"image{i}.{s.picture[1]}"
            media["ppt/media/" + name] = s.picture[0].read_bytes()
            links.append(("rId2", "image", "../media/" + name))
        files[f"ppt/slides/slide{i}.xml"] = TOP + f'<p:sld {NS}><p:cSld><p:spTree>{TREE}{"".join(s.shapes)}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'
        files[f"ppt/slides/_rels/slide{i}.xml.rels"] = rels(*links)
    kinds = {"ppt/presentation.xml": "presentation.main", "ppt/slideMasters/slideMaster1.xml": "slideMaster", "ppt/slideLayouts/slideLayout1.xml": "slideLayout",
             **{f"ppt/slides/slide{i}.xml": "slide" for i in range(1, len(slides) + 1)}}
    files["[Content_Types].xml"] = (
        TOP + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/>'
        + "".join(f'<Override PartName="/{n}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.{k}+xml"/>' for n, k in kinds.items())
        + '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>')
    with zipfile.ZipFile(path, "x", zipfile.ZIP_DEFLATED) as z:
        for name in ["[Content_Types].xml"] + sorted(n for n in files if n[0] != "["):
            z.writestr(zipfile.ZipInfo(name, (2026, 1, 1, 0, 0, 0)), files[name], zipfile.ZIP_DEFLATED)       # same input, same file
        for name, data in media.items():
            z.writestr(zipfile.ZipInfo(name, (2026, 1, 1, 0, 0, 0)), data)


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("outline")
    ap.add_argument("--out", required=True)
    ap.add_argument("--kit")
    a = ap.parse_args(argv)
    notes = []
    try:
        if pathlib.Path(a.out).suffix.lower() != ".pptx":
            raise BadOutline("--out must end in .pptx")
        if pathlib.Path(a.out).exists():
            raise BadOutline(f"{a.out} exists already. Give a new name")
        kit, outline = load_kit(a.kit), load_json(a.outline)
        if not isinstance(outline, list) or not outline:
            raise BadOutline("the outline must be a JSON list with at least one slide")
        slides = [lay_out(s, n, kit, pathlib.Path(a.outline).parent, notes) for n, s in enumerate(outline, 1)]
        package(slides, kit, a.out)
    except BadOutline as e:
        print(f"build_deck: {e}", file=sys.stderr)
        return 2
    except OSError as e:
        print(f"build_deck: cannot write {a.out}: {e.strerror}", file=sys.stderr)
        return 2
    for n in notes:
        print("look at " + n)
    print(f"Built {a.out}: {len(slides)} slides, 16:9, fonts {', '.join(sorted(set(kit['fonts'].values())))}. Now run deck_check.py --look, then open the PDF.")
    return 1 if notes else 0


if __name__ == "__main__":
    sys.exit(main())
