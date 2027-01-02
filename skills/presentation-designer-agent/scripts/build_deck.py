#!/usr/bin/env python3
"""Build a real PowerPoint file from an outline and a brand kit. Standard library only: no PowerPoint, no install, no network.

Usage: build_deck.py outline.json --out deck.pptx [--look field|stage|page] [--kit kit.json]

Three finished looks:  field  a full field of your colour for the title, the chapters and the one big number. For a pitch
                       stage  black, very large type. For a dark room and people at the back
                       page   headline in a column on the left, detail on the right. For a deck that is sent and read

outline.json is a list of slides. Each has a layout and a title, plus:
  title         text (one line under the title), picture + alt (optional)
  section       picture + alt (optional)
  text-picture  text (list of lines), picture + alt (optional), "crop": true to fill the frame
  big-number    number, label
  bars          rows [["Before", 9], ["After", 2]], unit, highlight (a label, else the last bar)
  line          rows [["Jan", 12], ["Feb", 19], ...] in order of time, unit
  table         header [..], rows [[..], ..], highlight (the first cell of one row)
  quote         text, who, "consent": true (that person said yes)
  closing       text (the one next step)
Any slide can have "source": where its figures come from, and "notes": what you say, for the speaker view.
Bars and lines are real PowerPoint charts: right-click, Edit Data.

kit.json changes a look: look, name (top of the title), logo and logo_on_colour (PNG or JPEG), colours (ink, paper, accent, muted,
tint), fonts (heading, body), sizes (title, heading, body, caption) and footer. What is left out keeps its default. Text that does not
fit is made smaller down to a limit. After that nothing is written and you are told which slide has how much too much. An existing
file is never replaced. Exit 0 built, 1 built with something to look at, 2 not built.
"""
import argparse
import io
import json
import pathlib
import string
import struct
import sys
import zipfile
from xml.sax.saxutils import escape, quoteattr

EMU = 914400
WIDE, HIGH = 12192000, 6858000
LOOKS = {
    "field": {"colours": {"ink": "#1B1512", "paper": "#FFFFFF", "accent": "#C2351B", "muted": "#6A5F5A", "tint": "#F8EDE8"},
              "sizes": {"title": 60, "heading": 34, "body": 24, "caption": 12}},
    "stage": {"colours": {"ink": "#FFFFFF", "paper": "#000000", "accent": "#FFD23F", "muted": "#A3A8AE", "tint": "#1C1E21"},
              "sizes": {"title": 76, "heading": 44, "body": 30, "caption": 14}},
    "page": {"colours": {"ink": "#12201B", "paper": "#FFFFFF", "accent": "#0E5E4C", "muted": "#55635D", "tint": "#E7EFEB"},
             "sizes": {"title": 50, "heading": 28, "body": 20, "caption": 12}}}
SMALLEST = {"title": 32, "heading": 24, "body": 18, "caption": 12}
LAYOUTS = ("title", "section", "text-picture", "big-number", "bars", "line", "table", "quote", "closing")
W, H = 13.333, 7.5
# Where things stand, in inches: x, y, width, height. "+" is the same place when the slide has a picture.
PLACES = {
    "field": {"heading": (0.7, 0.6, 10.6, 1.35), "text": (4.6, 2.45, 8.0, 3.8), "text+": (0.7, 2.45, 5.6, 3.8), "picture": (6.9, 2.3, W - 6.9, H - 2.3),
              "chart": (0.6, 2.3, 12.0, 3.95), "table": (0.7, 2.35, 11.9, 3.9), "source": (0.7, 6.5, 6.0, 0.25), "foot": (0.7, 6.95),
              "number": (0.6, 1.75, 12.1, 3.5), "label": (0.7, 5.3, 9.5, 1.05), "quote": (0.7, 1.9, 11.4, 3.5)},
    "stage": {"heading": (0.7, 0.65, 11.9, 1.75), "heading+": (0.7, 0.65, 5.9, 2.75), "text": (0.7, 2.75, 10.8, 3.5), "text+": (0.7, 3.6, 5.7, 2.7), "picture": (7.1, 0, W - 7.1, H),
              "chart": (0.6, 2.6, 12.0, 3.65), "table": (0.7, 2.6, 11.9, 3.7), "source": (0.7, 6.45, 6.0, 0.3), "foot": (0.7, 6.95),
              "number": (0.6, 1.5, 12.1, 3.9), "label": (0.7, 5.35, 10.5, 1.0), "quote": (0.7, 1.9, 11.6, 3.5)},
    "page": {"heading": (0.6, 0.65, 3.55, 4.4), "text": (5.05, 0.68, 7.6, 5.9), "text+": (5.05, 4.75, 7.6, 1.95), "picture": (5.05, 0.7, 7.65, 3.75),
             "chart": (4.9, 0.7, 7.9, 5.9), "table": (5.05, 0.6, 7.65, 6.1), "source": (0.6, 5.75, 3.35, 0.85), "foot": (0.6, 6.95),
             "number": (4.95, 1.3, 7.8, 2.9), "label": (5.05, 4.3, 7.4, 1.6), "quote": (5.05, 0.68, 7.6, 4.2)}}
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


def balanced(text, size, width):
    """The narrowest box that keeps the number of lines, so the lines of a headline come out about equal."""
    lines, narrow = lines_needed(text, size, width * 72, True), width
    while lines > 1 and narrow > width * 0.55 and lines_needed(text, size, (narrow - 0.1) * 72, True) == lines:
        narrow -= 0.1
    return min(width, narrow + 0.15)


def brightness(colour):
    parts = [int(colour[i:i + 2], 16) / 255 for i in (1, 3, 5)]
    r, g, b = (c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4 for c in parts)
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def contrast(one, two):
    a, b = sorted((brightness(one), brightness(two)), reverse=True)
    return (a + 0.05) / (b + 0.05)


def mix(one, two, part):
    """part of colour one laid over colour two."""
    return "#" + "".join(f"{round(int(one[i:i + 2], 16) * part + int(two[i:i + 2], 16) * (1 - part)):02X}" for i in (1, 3, 5))


def load_kit(path, look=None):
    own = load_json(path) if path else {}
    if not isinstance(own, dict):
        raise BadOutline("the kit must be one JSON object")
    look = look or own.get("look") or "field"
    if look not in LOOKS:
        raise BadOutline("the look must be one of " + ", ".join(LOOKS))
    kit = {"look": look, "fonts": {"heading": "Arial", "body": "Arial"}, **json.loads(json.dumps(LOOKS[look]))}
    for part in ("colours", "fonts", "sizes"):
        if not isinstance(own.get(part, {}), dict):
            raise BadOutline(f"kit: {part} must be an object")
        kit[part].update({k: v for k, v in own.get(part, {}).items() if k in kit[part]})
    kit["footer"], kit["name"] = str(own.get("footer", "")), str(own.get("name", ""))
    c = kit["colours"]
    for name, value in c.items():
        if not (isinstance(value, str) and len(value) == 7 and value[0] == "#" and all(x in "0123456789abcdefABCDEF" for x in value[1:])):
            raise BadOutline(f"kit: colour {name} must look like #1F5FD6")
    if "tint" not in own.get("colours", {}) and own.get("colours"):
        c["tint"] = mix(c["accent"], c["paper"], 0.09 if brightness(c["paper"]) > 0.5 else 0.16)
    for name, s in kit["sizes"].items():
        if isinstance(s, bool) or not isinstance(s, (int, float)) or not SMALLEST[name] <= s <= 200:
            raise BadOutline(f"kit: size {name} must be a number of {SMALLEST[name]} or more")
    for name, least in (("ink", 4.5), ("muted", 4.5), ("accent", 3.0)):
        got = contrast(c[name], c["paper"])
        if got < least:
            raise BadOutline(f"kit: {name} on paper has a contrast of {got:.1f}, it needs {least:g}. Pick a darker or lighter one")
    if min(contrast(c["ink"], c["tint"]), contrast(c["muted"], c["tint"])) < 4.5:
        raise BadOutline("kit: ink and muted need a contrast of 4.5 on tint too. Take a tint closer to paper")
    kit["on"] = max(("paper", "ink"), key=lambda n: contrast(c[n], c["accent"]))   # text on a field of the accent
    if contrast(c[kit["on"]], c["accent"]) < 4.5:
        raise BadOutline("kit: neither ink nor paper can be read on the accent colour. Make the accent a little darker or lighter")
    kit["soft"] = next(m for m in (mix(c[kit["on"]], c["accent"], x / 100) for x in range(78, 101)) if contrast(m, c["accent"]) >= 4.5)
    kit["quiet"] = mix(c["muted"], c["paper"], 0.45)
    kit["logos"] = {}
    for key in ("logo", "logo_on_colour"):
        if own.get(key):
            f = pathlib.Path(path).parent / str(own[key])
            picture_size(f)
            kit["logos"][key] = f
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
        self.kit, self.where, self.shapes, self.n, self.ground = kit, where, [], 1, "paper"
        self.pictures, self.chart, self.notes = [], None, []

    def ink(self, name):
        """The XML of a colour by its job. On a field of the accent, text turns to the colour that can be read there."""
        k = self.kit
        if self.ground == "accent" and name in ("ink", "accent", "muted"):
            name = "soft" if name == "muted" else k["on"]
        theme_name = {"ink": "tx1", "paper": "bg1", "accent": "accent1", "muted": "accent2", "tint": "bg2"}.get(name)
        return f'<a:schemeClr val="{theme_name}"/>' if theme_name else f'<a:srgbClr val="{k[name][1:].upper()}"/>'

    def fit(self, paragraphs, kind, w, h, bold, gap=0.45, grow=1.0):
        size = int(self.kit["sizes"][kind] * grow)
        while height_needed(paragraphs, size, w * 72, bold, gap) > h * 72:
            size -= 1
            if size < SMALLEST[kind]:
                least = SMALLEST[kind]
                room = h * 72 / height_needed(paragraphs, least, w * 72, bold, gap)
                words = sum(len(p.split()) for p in paragraphs)
                raise BadOutline(f"{self.where}: the {'title' if bold else 'text'} does not fit even at {least} pt. It has {words} words, there "
                                 f"is room for about {int(words * room)}. Cut it or make two slides")
        return size

    def text(self, paragraphs, kind, box, colour="ink", bold=False, align="l", anchor="t", size=None, title=False, number=False, gap=0.45, grow=1.0):
        x, y, w, h = box
        font = self.kit["fonts"]["heading" if bold else "body"]
        size = size or self.fit(paragraphs, kind, w, h, bold, gap, grow)
        if title:                                  # no single word on the last line of a headline
            w = balanced(paragraphs[0], size, w)
        self.n += 1
        tight = f' spc="{-int(size * 2)}"' if size >= 26 and bold else ""   # large type set as tight as a poster
        props = (f'<a:rPr lang="en-US" sz="{int(size * 100)}" b="{int(bold)}"{tight} dirty="0"><a:solidFill>'
                 f'{self.ink(colour)}</a:solidFill><a:latin typeface={quoteattr(font)}/><a:cs typeface={quoteattr(font)}/></a:rPr>')
        paras = "".join(
            f'<a:p><a:pPr algn="{align}"><a:lnSpc><a:spcPct val="{90000 if tight else 100000}"/></a:lnSpc><a:spcBef><a:spcPts val="{int(size * 100 * gap) if i else 0}"/></a:spcBef><a:buNone/></a:pPr>'
            + (f'<a:fld id="{{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}}" type="slidenum">{props}<a:t>{escape(p)}</a:t></a:fld>' if number else
               f'<a:r>{props}<a:t>{escape(p)}</a:t></a:r>') + '</a:p>' for i, p in enumerate(paragraphs))
        ph = '<p:ph type="title"/>' if title else ""
        name = "Title" if title else f"Text {self.n}"
        self.shapes.append(
            f'<p:sp><p:nvSpPr><p:cNvPr id="{self.n}" name="{name}"/><p:cNvSpPr{"" if title else " txBox=" + chr(34) + "1" + chr(34)}/><p:nvPr>{ph}</p:nvPr></p:nvSpPr>'
            f'<p:spPr>{frame(x, y, w, h)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
            f'<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="{anchor}"><a:noAutofit/></a:bodyPr><a:lstStyle/>{paras}</p:txBody></p:sp>')

    def block(self, box, colour, name="Panel", quarter=None):
        """A filled area. quarter 0 to 3: a quarter of a disc with its corner top left, top right, bottom right or bottom left."""
        self.n += 1
        shape = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        flip = ""
        if quarter is not None:
            flip = ' flipH="1"' if quarter == 1 else ' flipH="1" flipV="1"' if quarter == 2 else ' flipV="1"' if quarter == 3 else ""
            w, h = int(box[2] * EMU), int(box[3] * EMU)
            shape = (f'<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="{w}" h="{h}"><a:moveTo><a:pt x="0" y="0"/></a:moveTo>'
                     f'<a:lnTo><a:pt x="{w}" y="0"/></a:lnTo><a:cubicBezTo><a:pt x="{w}" y="{int(h * 0.5523)}"/><a:pt x="{int(w * 0.5523)}" y="{h}"/><a:pt x="0" y="{h}"/></a:cubicBezTo><a:close/></a:path></a:pathLst></a:custGeom>')
        self.shapes.append(
            f'<p:sp><p:nvSpPr><p:cNvPr id="{self.n}" name="{name} {self.n}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>{frame(*box).replace("<a:xfrm>", f"<a:xfrm{flip}>")}'
            f'{shape}<a:solidFill>{colour if colour[0] == "<" else self.ink(colour)}</a:solidFill><a:ln><a:noFill/></a:ln></p:spPr></p:sp>')

    def pattern(self, x, cols, seed):
        """Tiles of quarter discs down the right edge of a cover with no picture. The same title gives the same tiles."""
        side, n = H / 4, sum(ord(ch) * (i + 1) for i, ch in enumerate(seed))
        c = self.kit["colours"]
        plain = {k: f'<a:srgbClr val="{v[1:].upper()}"/>' for k, v in (("deep", mix(c["accent"], c["ink"], 0.45)), ("light", mix(c["accent"], c["paper"], 0.3)))}
        plain.update({"accent": '<a:schemeClr val="accent1"/>', "tint": '<a:schemeClr val="bg2"/>'})
        pairs = [("accent", "tint"), ("tint", "accent"), ("light", "deep"), ("deep", "accent"), ("accent", "light"), ("tint", "light")]
        for i in range(cols * 4):
            col, row = i // 4, i % 4
            n = (n * 0x41C64E6D + 12345) % 2 ** 31                # the same small random row for the same title
            back, front = pairs[(n >> 16) % 6]
            box = (x + col * side, row * side, min(side, W - x - col * side), side)
            self.block(box, plain[back], "Pattern")
            self.block(box, plain[front], "Pattern", (n >> 20) % 4)

    def image(self, path, alt, box, crop, left=False):
        w, h, kind = picture_size(path)
        x, y, bw, bh = box
        cut = ""
        if crop:
            over_w, over_h = max(0.0, 1 - (bw / bh) / (w / h)), max(0.0, 1 - (w / h) / (bw / bh))
            cut = f'<a:srcRect l="{int(over_w * 50000)}" r="{int(over_w * 50000)}" t="{int(over_h * 50000)}" b="{int(over_h * 50000)}"/>'
        else:
            scale = min(bw / w, bh / h)
            pw, ph = w * scale, h * scale
            x, y, bw, bh = x + (0 if left else (bw - pw) / 2), y + (bh - ph) / 2, pw, ph
        self.n += 1
        if (path, kind) not in self.pictures:
            self.pictures.append((path, kind))
        link = f"rId{self.pictures.index((path, kind)) + 10}"
        self.shapes.append(
            f'<p:pic><p:nvPicPr><p:cNvPr id="{self.n}" name="Picture {self.n}" descr={quoteattr(alt)}/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
            f'<p:blipFill><a:blip r:embed="{link}"/>{cut}<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>{frame(x, y, bw, bh)}'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')

    def table(self, header, rows, box, chosen=""):
        x, y, w, h = box
        cols, size = len(header), self.kit["sizes"]["body"]
        longest = [max(text_width(r[k], 20, True) for r in [header] + rows) + 24 for k in range(cols)]
        least = max(sum(longest) * 0.12, 60)
        part = [max(v, least) for v in longest]
        col = [w * v / sum(part) for v in part]

        def heights(s):
            return [max(lines_needed(c, s, col[k] * 72 - 14 - (8 if chosen else 0), i == 0 or bool(chosen)) for k, c in enumerate(r)) * s * 1.2 + 16 for i, r in enumerate([header] + rows)]
        def broken(s):
            return any(lines_needed(c, s, col[k] * 72 - 14 - (8 if chosen else 0), i == 0 or bool(chosen)) > 1 for i, r in enumerate([header] + rows) for k, c in enumerate(r))
        while size > 16 and broken(size):          # a cell on two lines is worse than slightly smaller type
            size -= 1
        while sum(heights(size)) > h * 72:
            size -= 1
            if size < 14:
                raise BadOutline(f"{self.where}: the table does not fit at 14 pt. Cut rows or words, or hand it out on paper")
        self.n += 1
        none = "".join(f'<a:{s} w="0"><a:noFill/></a:{s}>' for s in ("lnL", "lnR", "lnT"))

        # A column of nothing but figures is set to the right, its heading too.
        figures = {k for k in range(1, cols) if all(any(x.isdigit() for x in r[k]) and not any(x.isalpha() for x in r[k]) for r in rows)}

        def cell(text, head, k, strong):
            font = self.kit["fonts"]["heading" if head else "body"]
            return (f'<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="{"r" if k in figures else "l"}"/><a:r><a:rPr lang="en-US" sz="{size * 100}" b="{int(head or strong)}">'
                    f'<a:solidFill>{self.ink("muted" if head else "ink")}</a:solidFill><a:latin typeface={quoteattr(font)}/></a:rPr>'
                    f'<a:t>{escape(text)}</a:t></a:r></a:p></a:txBody><a:tcPr marL="{101600 if chosen else 0}" marR="177800" marT="91440" marB="91440" anchor="ctr">{none}'
                    f'<a:lnB w="9525"><a:solidFill>{self.ink("quiet")}</a:solidFill></a:lnB>' + (f'<a:solidFill>{self.ink("tint")}</a:solidFill>' if strong else "<a:noFill/>") + '</a:tcPr></a:tc>')
        body = "".join(f'<a:tr h="{int(rh * 12700)}">' + "".join(cell(t, i == 0, k, i > 0 and bool(chosen) and r[0] == chosen) for k, t in enumerate(r)) + '</a:tr>'
                       for i, (r, rh) in enumerate(zip([header] + rows, heights(size))))
        grid = "".join(f'<a:gridCol w="{int(v * EMU)}"/>' for v in col)
        self.shapes.append(
            f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{self.n}" name="Table {self.n}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>'
            f'{frame(x, y, w, sum(heights(size)) / 72, "p")}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1"/>'
            f'<a:tblGrid>{grid}</a:tblGrid>{body}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>')


def frame(x, y, w, h, prefix="a"):
    x, y, w, h = (int(round(v * EMU)) for v in (x, y, w, h))
    return f'<{prefix}:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{min(w, WIDE - x)}" cy="{min(h, HIGH - y)}"/></{prefix}:xfrm>'


def label_format(values, unit):
    places = max(len(f"{v:.2f}".rstrip("0").split(".")[1]) for v in values)
    number = "#,##0" + ("." + "0" * places if places else "")
    return f'"{unit}"{number}' if unit in MONEY else number + (f'" {unit}"' if unit and unit != "%" else '"%"' if unit else "")


def workbook(rows, unit):
    """The small spreadsheet behind a chart, so that Edit Data opens it."""
    cells = [["", unit or "Value"]] + rows
    sheet = "".join(f'<row r="{i}"><c r="A{i}" t="inlineStr"><is><t>{escape(str(a))}</t></is></c>' + (f'<c r="B{i}" t="inlineStr"><is><t>{escape(str(b))}</t></is></c>' if i == 1 else f'<c r="B{i}"><v>{b}</v></c>') + "</row>"
                    for i, (a, b) in enumerate(cells, 1))
    main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    kind = "application/vnd.openxmlformats-officedocument.spreadsheetml."
    files = {"[Content_Types].xml": TOP + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
             f'<Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="{kind}sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="{kind}worksheet+xml"/></Types>',
             "_rels/.rels": rels(("rId1", "officeDocument", "xl/workbook.xml")), "xl/_rels/workbook.xml.rels": rels(("rId1", "worksheet", "worksheets/sheet1.xml")),
             "xl/workbook.xml": TOP + f'<workbook xmlns="{main}" xmlns:r="{REL[:-1]}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
             "xl/worksheets/sheet1.xml": TOP + f'<worksheet xmlns="{main}"><sheetData>{sheet}</sheetData></worksheet>'}
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for name, text in files.items():
            z.writestr(zipfile.ZipInfo(name, (2026, 1, 1, 0, 0, 0)), text, zipfile.ZIP_DEFLATED)
    return out.getvalue()


def chart_xml(s, kind, rows, unit, chosen):
    """A native chart. No grid and no value axis: each value stands beside its mark."""
    n, font = len(rows), s.kit["fonts"]["body"]
    size = max(14, int(s.kit["sizes"]["body"] * 0.8))

    def type_(colour, bold=0, pt=size):
        return (f'<c:txPr><a:bodyPr wrap="none"/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="{pt * 100}" b="{bold}"><a:solidFill>{s.ink(colour)}</a:solidFill><a:latin typeface={quoteattr(font)}/></a:defRPr></a:pPr>'
                '<a:endParaRPr lang="en-US"/></a:p></c:txPr>')

    def shows(value):
        return "".join(f'<c:{k} val="{v}"/>' for k, v in (("showLegendKey", 0), ("showVal", value), ("showCatName", 0), ("showSerName", 0), ("showPercent", 0), ("showBubbleSize", 0)))
    code = f'<c:numFmt formatCode={quoteattr(label_format([v for _, v in rows], unit))} sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>'
    data = (f'<c:cat><c:strRef><c:f>Sheet1!$A$2:$A${n + 1}</c:f><c:strCache><c:ptCount val="{n}"/>' + "".join(f'<c:pt idx="{i}"><c:v>{escape(str(a))}</c:v></c:pt>' for i, (a, _) in enumerate(rows))
            + f'</c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>Sheet1!$B$2:$B${n + 1}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="{n}"/>'
            + "".join(f'<c:pt idx="{i}"><c:v>{b}</c:v></c:pt>' for i, (_, b) in enumerate(rows)) + '</c:numCache></c:numRef></c:val>')
    name = f'<c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>{escape(unit or "Value")}</c:v></c:pt></c:strCache></c:strRef></c:tx>'
    if kind == "bars":
        pick = next((i for i, (a, _) in enumerate(rows) if str(a) == chosen), n - 1)
        body = (f'<c:barChart><c:barDir val="bar"/><c:grouping val="clustered"/><c:varyColors val="0"/><c:ser>{name}<c:spPr><a:solidFill>{s.ink("quiet")}</a:solidFill></c:spPr><c:invertIfNegative val="0"/>'
                f'<c:dPt><c:idx val="{pick}"/><c:invertIfNegative val="0"/><c:bubble3D val="0"/><c:spPr><a:solidFill>{s.ink("accent")}</a:solidFill></c:spPr></c:dPt>'
                f'<c:dLbls>{code}{type_("ink", 1, int(size * 1.15))}<c:dLblPos val="outEnd"/>{shows(1)}</c:dLbls>{data}</c:ser><c:gapWidth val="{55 if n > 2 else 40}"/><c:axId val="1"/><c:axId val="2"/></c:barChart>')
        turn, side, below = "maxMin", "l", "b"
    else:
        ends = "".join(f'<c:dLbl><c:idx val="{i}"/>{code}{type_("ink", 1, int(size * (1.5 if i else 1)))}<c:dLblPos val="t"/>{shows(1)}</c:dLbl>' for i in (0, n - 1))
        stroke = f'<c:spPr><a:ln w="50800" cap="rnd"><a:solidFill>{s.ink("accent")}</a:solidFill><a:round/></a:ln></c:spPr>'
        body = (f'<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/><c:ser>{name}{stroke}<c:marker><c:symbol val="none"/></c:marker>'
                f'<c:dPt><c:idx val="{n - 1}"/><c:marker><c:symbol val="circle"/><c:size val="14"/><c:spPr><a:solidFill>{s.ink("accent")}</a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:marker><c:bubble3D val="0"/>{stroke}</c:dPt>'
                f'<c:dLbls>{ends}{shows(0)}</c:dLbls>{data}<c:smooth val="0"/></c:ser><c:marker val="1"/><c:axId val="1"/><c:axId val="2"/></c:lineChart>')
        turn, side, below = "minMax", "b", "l"
    edge = "<a:noFill/>" if kind == "bars" else f'<a:solidFill>{s.ink("quiet")}</a:solidFill>'
    ticks = '<c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/>'
    return (TOP + f'<c:chartSpace xmlns:c="{CHART}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{REL[:-1]}"><c:roundedCorners val="0"/><c:chart><c:autoTitleDeleted val="1"/>'
            f'<c:plotArea><c:layout/>{body}<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="{turn}"/></c:scaling><c:delete val="0"/><c:axPos val="{side}"/>{ticks}'
            f'<c:tickLblPos val="low"/><c:spPr><a:ln w="9525">{edge}</a:ln></c:spPr>{type_("ink" if kind == "bars" else "muted")}<c:crossAx val="2"/><c:crosses val="autoZero"/><c:auto val="0"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="1"/></c:catAx>'
            f'<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/><c:max val="{max(v for _, v in rows) * 1.18:g}"/><c:min val="0"/></c:scaling><c:delete val="1"/><c:axPos val="{below}"/>{ticks}<c:tickLblPos val="none"/><c:crossAx val="1"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>'
            '<c:spPr><a:noFill/></c:spPr></c:plotArea><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>')


def words(slide, key, where, many=False):
    value = slide.get(key)
    items = value if isinstance(value, list) else [value]
    if value in (None, "", []) or not all(isinstance(v, (str, int, float)) and str(v).strip() for v in items) or (len(items) > 1 and not many):
        raise BadOutline(f"{where}: {key} is missing or not plain text")
    return [" ".join(str(v).split()) for v in items]


def cover(s, slide, kind, title, where, folder, has_picture):
    """Title, section and closing: one field, one very large sentence."""
    look = s.kit["look"]
    s.ground = {"field": "accent", "stage": "paper" if kind == "title" else "accent", "page": "paper" if kind == "title" else "accent"}[look]
    split = {"field": 8.1, "stage": 7.3, "page": 7.708}[look]
    tiles = look == "page" and not has_picture and kind != "closing"
    if has_picture:
        s.image(folder / str(slide["picture"]), str(slide["alt"]).strip(), (split, 0, W - split, H), True)
    elif tiles:
        s.pattern(split if kind == "title" else W - H / 4, 3 if kind == "title" else 1, title[0])
    elif look == "stage" and kind == "title":         # a quarter disc in the corner, as large as the headline leaves room for
        size = s.fit(title, "title", 11.9, 4.3, True)
        disc = max(1.9, min(4.6, H - 0.65 - height_needed(title, size, balanced(title[0], size, 11.9) * 72, True) / 72 - 0.25))
        s.block((W - disc, H - disc, disc, disc), "accent", "Disc", 2)
    wide = split - 1.4 if has_picture or (tiles and kind == "title") else 10.2 if tiles else 11.9
    text = words(slide, "text", where, True) if kind == "closing" or (kind == "title" and slide.get("text")) else []
    if look == "stage" and kind != "section":
        s.text(title, "title", (0.7, 0.65, wide, 4.3), bold=True, title=True)
        if text:
            s.text(text, "body", (0.7, 4.7 if kind == "title" else 5.35, wide if has_picture or kind == "closing" else 7.6, 1.45), colour="muted" if kind == "title" else "ink", anchor="b")
    elif kind == "section":
        s.text(title, "title", (0.7, 0.65 if look == "field" else 2.4, wide, 4.4), bold=True, title=True, anchor="t" if look == "field" else "b")
    else:
        s.text(title, "title", (0.7, 1.5, wide, 3.75), bold=True, anchor="b", title=True)
        if text:
            s.text(text, "body", (0.7, 5.5, min(wide, 9.6), 1.35), colour="muted" if kind == "title" else "ink")
    if kind == "title":
        key = "logo_on_colour" if s.ground == "accent" else "logo"
        y = 0.55 if look != "stage" else 6.65
        if key in s.kit["logos"]:
            w, h, _ = picture_size(s.kit["logos"][key])
            tall = min(0.55, 2.6 * h / w)
            s.image(s.kit["logos"][key], s.kit["name"] or "Logo", (0.7, y, tall * w / h, tall), False)
        elif s.kit["name"]:
            s.text([s.kit["name"]], "body", (0.7, y, min(wide, 6.0), 0.4), bold=True, size=18)


def chart_rows(slide, where, kind):
    rows, most = slide.get("rows"), 6 if kind == "bars" else 24
    if not isinstance(rows, list) or not 2 <= len(rows) <= most or not all(
            isinstance(r, list) and len(r) == 2 and isinstance(r[1], (int, float)) and not isinstance(r[1], bool) and 0 <= r[1] < float("inf") for r in rows):
        raise BadOutline(f'{where}: rows must be 2 to {most} pairs like ["Before", 9], with numbers of 0 or more')
    if not max(r[1] for r in rows):
        raise BadOutline(f"{where}: every value is 0")
    return [[" ".join(str(a).split()), b] for a, b in rows], " ".join(str(slide.get("unit", "")).split())


def lay_out(slide, n, kit, folder, notes):
    if not isinstance(slide, dict) or slide.get("layout") not in LAYOUTS:
        raise BadOutline(f"slide {n}: layout must be one of " + ", ".join(LAYOUTS))
    title = words(slide, "title", f"slide {n}")
    kind, where = slide["layout"], f'slide {n} "{title[0][:40]}"'
    s, look, at = Slide(kit, where), kit["look"], PLACES[kit["look"]]
    has_picture = bool(slide.get("picture"))
    if has_picture:
        if kind not in ("title", "section", "text-picture"):
            raise BadOutline(f"{where}: a {kind} slide takes no picture")
        if not str(slide.get("alt") or "").strip():
            raise BadOutline(f"{where}: the picture needs alt, one sentence on what it shows")
    if slide.get("notes"):
        s.notes = words(slide, "notes", where, True)
    chosen = " ".join(str(slide.get("highlight", "")).split())
    if chosen and chosen not in [" ".join(str(r[0]).split()) for r in slide.get("rows") or [] if isinstance(r, list) and r]:
        raise BadOutline(f'{where}: highlight "{chosen}" is not the first cell of a row')
    if kind in ("title", "section", "closing"):
        cover(s, slide, kind, title, where, folder, has_picture)
    else:
        if look != "page":
            s.ground = {"big-number": "accent", "quote": "tint" if look == "field" else "paper"}.get(kind, "paper")
        else:
            s.block((0, 0, 4.35, H), "tint")
        if has_picture and look != "page":            # the picture stands on a tinted area that runs to the edge
            s.block(at["picture"], "tint")
        quiet_title = kind in ("big-number", "quote") and look != "page"
        s.text(title, "heading", at.get("heading+", at["heading"]) if has_picture else at["heading"], bold=True, title=True,
               size=26 if quiet_title and text_width(title[0], 26, True) < 10.6 * 72 else None, colour="muted" if quiet_title else "ink")
    if kind == "text-picture":
        s.text(words(slide, "text", where, True), "body", at["text+" if has_picture else "text"], gap=0.8, grow=1.0 if has_picture else 1.2)
        if has_picture:
            x, y, w, h = at["picture"]
            crop = slide.get("crop") is True
            s.image(folder / str(slide["picture"]), str(slide["alt"]).strip(), (x, y, w, h) if crop or look == "page" else (x + 0.45, y + 0.45, w - 0.9, h - 0.9), crop, look == "page")
    if kind == "big-number":
        number, box, size = words(slide, "number", where), at["number"], 300 if look != "page" else 190
        while text_width(number[0], size, True) > box[2] * 72 or size * 1.2 > box[3] * 72:
            size -= 2
        if size < 60:
            raise BadOutline(f"{where}: the number is too long. A few characters, the rest goes in label")
        s.text(number, "title", box, colour="accent", bold=True, size=size, anchor="b")
        s.text(words(slide, "label", where), "body", at["label"])
    if kind in ("bars", "line"):
        rows, unit = chart_rows(slide, where, kind)
        x, y, w, h = at["chart"]
        if kind == "bars":
            h = min(h, (1.3 if look == "page" else 0.95) * len(rows) + 0.7)
        told = ", ".join(f"{a} {b:,g}{' ' + unit if unit else ''}" for a, b in rows)
        s.n += 1
        s.chart = (chart_xml(s, kind, rows, unit, chosen), workbook(rows, unit))
        s.shapes.append(f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{s.n}" name="Chart {s.n}" descr={quoteattr(("Bar" if kind == "bars" else "Line") + " chart: " + told)}/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>{frame(x, y, w, h, "p")}'
                        f'<a:graphic><a:graphicData uri="{CHART}"><c:chart xmlns:c="{CHART}" r:id="rId3"/></a:graphicData></a:graphic></p:graphicFrame>')
    if kind == "table":
        header, rows = slide.get("header"), slide.get("rows")
        if not isinstance(header, list) or not 2 <= len(header) <= 6 or not isinstance(rows, list) or not rows or not all(
                isinstance(r, list) and len(r) == len(header) for r in rows):
            raise BadOutline(f"{where}: header needs 2 to 6 names and every row the same number of cells")
        s.table([str(c) for c in header], [[" ".join(str(c).split()) for c in r] for r in rows], at["table"], chosen)
    if kind == "quote":
        if slide.get("consent") is not True:
            raise BadOutline(f'{where}: a quote needs "consent": true. Ask the person first')
        said = words(slide, "text", where)[0].strip('"' + chr(0x201C) + chr(0x201D))
        said = [chr(0x201C) + said + chr(0x201D)]
        x, y, w, h = at["quote"]
        size = min(s.fit(said, "title", w, h, True), 40 if look == "page" else 200)
        tall = height_needed(said, size, w * 72, True) / 72 + 0.1
        s.text(said, "title", (x, y, w, tall), size=size, bold=True)
        s.text(words(slide, "who", where), "body", (x, y + tall + 0.3, w, 0.8), colour="muted" if look != "stage" else "accent")
    if slide.get("source"):
        x, y, w, h = at["source"]
        s.text(["Source: " + " ".join(str(slide["source"]).split())], "caption", (x, y, w if look == "page" or has_picture else 11.0, h), colour="muted", anchor="b")
    elif kind in ("big-number", "bars", "line") or kind == "table" and any(c.isdigit() for r in slide["rows"] for x in r[1:] for c in str(x)):
        notes.append(f"{where}: a figure with no source line")
    if n > 1 and kind not in ("section", "closing"):
        x, y = at["foot"]
        s.text([str(n)], "caption", (x, y, 0.5, 0.3), colour="muted", number=True)
        if kit["footer"]:
            s.text([kit["footer"]], "caption", (x + 0.5, y, 2.8 if look == "page" else 5.6, 0.3), colour="muted")
    return s


NS = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"')
TOP = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
TREE = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"


CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart"
MONEY = ("$", "\u20ac", "\u00a3", "\u00a5", "\u20b9")   # signs that stand before the number


def rels(*items):
    return (TOP + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + "".join(f'<Relationship Id="{i}" Type="{REL}{t}" Target="{g}"/>' for i, t, g in items) + "</Relationships>")


def theme(kit):
    c, f = {k: v[1:].upper() for k, v in kit["colours"].items()}, kit["fonts"]
    names = (("dk1", c["ink"]), ("lt1", c["paper"]), ("dk2", c["ink"]), ("lt2", c["tint"]), ("accent1", c["accent"]), ("accent2", c["muted"]),
             ("accent3", c["ink"]), ("accent4", c["accent"]), ("accent5", c["muted"]), ("accent6", c["ink"]), ("hlink", c["accent"]), ("folHlink", c["muted"]))
    fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    line = f'<a:ln w="9525">{fill}</a:ln>'
    return (TOP + f'<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Kit"><a:themeElements><a:clrScheme name="Kit">'
            + "".join(f'<a:{n}><a:srgbClr val="{v}"/></a:{n}>' for n, v in names) + '</a:clrScheme><a:fontScheme name="Kit">'
            + "".join(f'<a:{k}><a:latin typeface={quoteattr(v)}/><a:ea typeface=""/><a:cs typeface=""/></a:{k}>' for k, v in (("majorFont", f["heading"]), ("minorFont", f["body"])))
            + f'</a:fontScheme><a:fmtScheme name="Kit"><a:fillStyleLst>{fill * 3}</a:fillStyleLst><a:lnStyleLst>{line * 3}</a:lnStyleLst>'
            + '<a:effectStyleLst>' + '<a:effectStyle><a:effectLst/></a:effectStyle>' * 3 + f'</a:effectStyleLst><a:bgFillStyleLst>{fill * 3}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>')


def notes_xml(paragraphs=None):
    """The notes master (no paragraphs) or the notes of one slide."""
    def box(n, name, lock, kind, idx, place, text):
        where = frame(*place) + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' if place and not paragraphs else ""
        return (f'<p:sp><p:nvSpPr><p:cNvPr id="{n}" name="{name}"/><p:cNvSpPr><a:spLocks noGrp="1"{lock}/></p:cNvSpPr><p:nvPr><p:ph type="{kind}" idx="{idx}"/></p:nvPr></p:nvSpPr>'
                f'<p:spPr>{where}</p:spPr>{text}</p:sp>')
    said = "".join(f'<a:p><a:r><a:rPr lang="en-US"/><a:t>{escape(p)}</a:t></a:r></a:p>' for p in paragraphs or ["Notes"])
    tree = (TREE + box(2, "Slide", ' noRot="1" noChangeAspect="1"', "sldImg", 2, (0.75, 0.75, 6.0, 3.375), "")
            + box(3, "Notes", "", "body", 1 if paragraphs else 3, (0.75, 4.5, 6.0, 4.6), f"<p:txBody><a:bodyPr/><a:lstStyle/>{said}</p:txBody>"))
    if paragraphs:
        return TOP + f'<p:notes {NS}><p:cSld><p:spTree>{tree}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>'
    same = [f"accent{i}" for i in range(1, 7)] + ["hlink", "folHlink"]
    colours = " ".join(f'{a}="{b}"' for a, b in [("bg1", "lt1"), ("tx1", "dk1"), ("bg2", "lt2"), ("tx2", "dk2"), *((x, x) for x in same)])
    return TOP + (f'<p:notesMaster {NS}><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree>{tree}</p:spTree></p:cSld><p:clrMap {colours}/>'
                  '<p:notesStyle><a:lvl1pPr><a:defRPr sz="1400"><a:solidFill><a:srgbClr val="1A1A1A"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></p:notesStyle></p:notesMaster>')


def package(slides, kit, path):
    spoken = any(s.notes for s in slides)
    title_box = (f'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr>{frame(0.75, 0.65, 11.8, 1.15)}'
                 '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Title</a:t></a:r></a:p></p:txBody></p:sp>')
    paper = '<p:bg><p:bgPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
    level = '<a:lvl1pPr><a:defRPr sz="{}"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="{}"/></a:defRPr></a:lvl1pPr>'
    head, body = kit["sizes"]["heading"] * 100, kit["sizes"]["body"] * 100
    files = {
        "_rels/.rels": rels(("rId1", "officeDocument", "ppt/presentation.xml")),
        "ppt/presentation.xml": TOP + f'<p:presentation {NS}><p:sldMasterIdLst><p:sldMasterId id="{2 ** 31}" r:id="rId1"/></p:sldMasterIdLst>' + (f'<p:notesMasterIdLst><p:notesMasterId r:id="rId{len(slides) + 3}"/></p:notesMasterIdLst>' if spoken else "") + "<p:sldIdLst>"
        + "".join(f'<p:sldId id="{256 + i}" r:id="rId{i + 3}"/>' for i in range(len(slides))) + f'</p:sldIdLst><p:sldSz cx="{WIDE}" cy="{HIGH}"/><p:notesSz cx="{HIGH}" cy="9144000"/></p:presentation>',
        "ppt/_rels/presentation.xml.rels": rels(("rId1", "slideMaster", "slideMasters/slideMaster1.xml"), ("rId2", "theme", "theme/theme1.xml"),
                                                *((f"rId{i + 3}", "slide", f"slides/slide{i + 1}.xml") for i in range(len(slides))),
                                                *([(f"rId{len(slides) + 3}", "notesMaster", "notesMasters/notesMaster1.xml")] if spoken else [])),
        "ppt/theme/theme1.xml": theme(kit),
        "ppt/slideMasters/slideMaster1.xml": TOP + f'<p:sldMaster {NS}><p:cSld>{paper}<p:spTree>{TREE}{title_box}</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" '
        f'accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="{2 ** 31 + 1}" r:id="rId1"/></p:sldLayoutIdLst>'
        f'<p:txStyles><p:titleStyle>{level.format(int(head), "+mj-lt")}</p:titleStyle><p:bodyStyle>{level.format(int(body), "+mn-lt")}</p:bodyStyle><p:otherStyle>{level.format(int(body), "+mn-lt")}</p:otherStyle></p:txStyles></p:sldMaster>',
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": rels(("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"), ("rId2", "theme", "../theme/theme1.xml")),
        "ppt/slideLayouts/slideLayout1.xml": TOP + f'<p:sldLayout {NS} type="titleOnly"><p:cSld name="Title only"><p:spTree>{TREE}{title_box}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>',
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": rels(("rId1", "slideMaster", "../slideMasters/slideMaster1.xml")),
    }
    media, kinds, known = {}, {}, {}
    if spoken:
        files["ppt/notesMasters/notesMaster1.xml"], files["ppt/theme/theme2.xml"] = notes_xml(), theme(kit)
        files["ppt/notesMasters/_rels/notesMaster1.xml.rels"] = rels(("rId1", "theme", "../theme/theme2.xml"))
        kinds["ppt/notesMasters/notesMaster1.xml"] = "notesMaster"
    for i, s in enumerate(slides, 1):
        links = [("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml")]
        for k, (source, kind) in enumerate(s.pictures):
            name = known.setdefault(source, f"image{len(known) + 1}.{kind}")
            media["ppt/media/" + name] = source.read_bytes()
            links.append((f"rId{k + 10}", "image", "../media/" + name))
        if s.notes:
            files[f"ppt/notesSlides/notesSlide{i}.xml"] = notes_xml(s.notes)
            files[f"ppt/notesSlides/_rels/notesSlide{i}.xml.rels"] = rels(("rId1", "notesMaster", "../notesMasters/notesMaster1.xml"), ("rId2", "slide", f"../slides/slide{i}.xml"))
            kinds[f"ppt/notesSlides/notesSlide{i}.xml"] = "notesSlide"
            links.append(("rId2", "notesSlide", f"../notesSlides/notesSlide{i}.xml"))
        if s.chart:
            files[f"ppt/charts/chart{i}.xml"], media[f"ppt/embeddings/chart{i}.xlsx"] = s.chart
            files[f"ppt/charts/_rels/chart{i}.xml.rels"] = rels(("rId1", "package", f"../embeddings/chart{i}.xlsx"))
            links.append(("rId3", "chart", f"../charts/chart{i}.xml"))
        ground = {"paper": "bg1", "tint": "bg2", "accent": "accent1"}[s.ground]
        files[f"ppt/slides/slide{i}.xml"] = TOP + (f'<p:sld {NS}><p:cSld><p:bg><p:bgPr><a:solidFill><a:schemeClr val="{ground}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree>{TREE}{"".join(s.shapes)}</p:spTree></p:cSld>'
                                                   '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>')
        files[f"ppt/slides/_rels/slide{i}.xml.rels"] = rels(*links)
    kinds = {**kinds, "ppt/presentation.xml": "presentation.main", "ppt/slideMasters/slideMaster1.xml": "slideMaster", "ppt/slideLayouts/slideLayout1.xml": "slideLayout",
             **{f"ppt/slides/slide{i}.xml": "slide" for i in range(1, len(slides) + 1)}}
    files["[Content_Types].xml"] = (
        TOP + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/>'
        '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>'
        + "".join(f'<Override PartName="/{n}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.{k}+xml"/>' for n, k in kinds.items())
        + "".join(f'<Override PartName="/{n}" ContentType="application/vnd.openxmlformats-officedocument.{"theme" if "/theme/" in n else "drawingml.chart"}+xml"/>'
                  for n in sorted(files) if n.startswith(("ppt/theme/theme", "ppt/charts/chart"))) + '</Types>')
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
    ap.add_argument("--look", choices=list(LOOKS), help="field, stage or page (default: the look in the kit, else field)")
    a = ap.parse_args(argv)
    notes = []
    try:
        if pathlib.Path(a.out).suffix.lower() != ".pptx":
            raise BadOutline("--out must end in .pptx")
        if pathlib.Path(a.out).exists():
            raise BadOutline(f"{a.out} exists already. Give a new name")
        kit, outline = load_kit(a.kit, a.look), load_json(a.outline)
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
    print(f"Built {a.out}: {len(slides)} slides, look {kit['look']}, fonts {', '.join(sorted(set(kit['fonts'].values())))}. Now run deck_check.py --look, then open the PDF.")
    return 1 if notes else 0


if __name__ == "__main__":
    sys.exit(main())
