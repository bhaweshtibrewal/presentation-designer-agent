#!/usr/bin/env python3
"""Check a .pptx file: fonts outside the kit, word count per slide, pictures left of the main text, fingerprint.

Usage: deck_check.py deck.pptx [--fonts "Kit Sans,Kit Mono"] [--max-words 60] [--expect <sha256>]
Exit 0 when clean, 1 when something is flagged, 2 when --expect does not match.
"""
import argparse
import hashlib
import re
import sys
import xml.etree.ElementTree as ET
import zipfile

NS = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main",
      "a": "http://schemas.openxmlformats.org/drawingml/2006/main"}


def fingerprint(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for block in iter(lambda: f.read(65536), b""):
            h.update(block)
    return h.hexdigest()


def slide_names(z):
    names = [n for n in z.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]
    return sorted(names, key=lambda n: int(re.search(r"(\d+)", n.rsplit("/", 1)[1]).group(1)))


def x_of(el):
    off = el.find(".//a:off", NS)
    return int(off.get("x", "0")) if off is not None else 0


def read_slide(xml):
    root = ET.fromstring(xml)
    texts, fonts, boxes, pics = [], set(), [], []
    for sp in root.iter(f"{{{NS['p']}}}sp"):
        words = " ".join(t.text or "" for t in sp.iter(f"{{{NS['a']}}}t")).strip()
        if words:
            texts.append(words)
            boxes.append((len(words.split()), x_of(sp)))
    for tag in ("latin", "ea", "cs"):
        for f in root.iter(f"{{{NS['a']}}}{tag}"):
            if f.get("typeface") and not f.get("typeface").startswith("+"):
                fonts.add(f.get("typeface"))
    for pic in root.iter(f"{{{NS['p']}}}pic"):
        pics.append(x_of(pic))
    title = texts[0] if texts else "(untitled)"
    words = sum(len(t.split()) for t in texts)
    main_x = max(boxes)[1] if boxes else None
    picture_left = bool(pics) and main_x is not None and min(pics) < main_x
    return {"title": title[:60], "words": words, "fonts": fonts, "picture_left": picture_left}


def check(path, kit_fonts=(), max_words=60):
    flags, slides = [], []
    with zipfile.ZipFile(path) as z:
        for i, name in enumerate(slide_names(z), 1):
            s = read_slide(z.read(name))
            slides.append(s)
            label = f'slide "{s["title"]}" (#{i})'
            if kit_fonts:
                for f in sorted(s["fonts"] - set(kit_fonts)):
                    flags.append(("font", f"{label}: {f}"))
            if s["words"] > max_words:
                flags.append(("wordy", f"{label}: {s['words']} words"))
            if s["picture_left"]:
                flags.append(("layout", f"{label}: picture left of the main text"))
    return flags, slides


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
    ap.add_argument("--expect")
    a = ap.parse_args(argv)
    facts = load_profile(a.profile)
    a.fonts = _pick(a.fonts, facts, "brand_fonts", str, "")
    a.max_words = _pick(a.max_words, facts, "deck_max_words", int, 60)
    fp = fingerprint(a.deck)
    if a.expect and a.expect != fp:
        print(f"fingerprint changed: expected {a.expect[:12]}, found {fp[:12]}. Read the deck again before editing.")
        return 2
    kit = [f.strip() for f in a.fonts.split(",") if f.strip()]
    flags, slides = check(a.deck, kit, a.max_words)
    for kind, detail in flags:
        print(f"{kind:<7} {detail}")
    print(f"{len(slides)} slides, {len(flags)} flag(s), fingerprint {fp}")
    return 1 if flags else 0


if __name__ == "__main__":
    sys.exit(main())
