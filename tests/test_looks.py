"""The three looks, native charts and speaker notes."""
import io
import json
import pathlib
import re
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile

ROOT = pathlib.Path(__file__).resolve().parents[1]
PITCH = ROOT / "examples" / "pitch"
sys.path.insert(0, str(ROOT / "skills/presentation-designer-agent/scripts"))
import build_deck as B  # noqa: E402
import deck_check as D  # noqa: E402

ROWS = [["Jan", 9], ["Feb, late", 1234.5], ['The "third"', 0]]


def build(outline, kit=None, look=None, body=lambda p: None):
    with tempfile.TemporaryDirectory() as t:
        d = pathlib.Path(t)
        for f in PITCH.glob("*.png"):
            (d / f.name).write_bytes(f.read_bytes())
        (d / "o.json").write_text(json.dumps(outline))
        (d / "k.json").write_text(json.dumps(kit or {}))
        code = B.main([str(d / "o.json"), "--out", str(d / "x.pptx"), "--kit", str(d / "k.json")] + (["--look", look] if look else []))
        return code, body(d / "x.pptx") if code < 2 else None


def read(path):
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}


def test_every_look_builds_the_pitch_with_no_flag():
    outline = json.loads((PITCH / "outline.json").read_text())
    for look in B.LOOKS:
        assert build(outline, look=look, body=lambda p: (D.look(p), D.check(p, ["Arial"])[0])) == (0, (([], 0), []))


def test_long_headlines_pictures_and_full_tables_stay_inside_in_every_look():
    long = "Accounting for people who would rather repair bicycles than sort receipts on a Sunday evening"
    pic = {"picture": "booking.png", "alt": "a booking page"}
    outline = [{"layout": "title", "title": long, "text": ["For four investors", "12 May"], **pic}, {"layout": "title", "title": long}, {"layout": "section", "title": "Next", **pic},
               {"layout": "section", "title": long}, {"layout": "text-picture", "title": long, "text": ["Short.", "A longer line about the shop."], "crop": True, **pic},
               {"layout": "big-number", "title": long, "number": "1,234,567", "label": "receipts", "source": "Count"},
               {"layout": "table", "title": "Six by six", "header": list("abcdef"), "rows": [["Shop", "1,200", "9.5", "7", "99", "second visit"]] * 6, "source": "Shop books"},
               {"layout": "closing", "title": long, "text": "Reply by Friday."}]
    for look in B.LOOKS:
        assert build(outline, look=look, body=lambda p: D.look(p)[0]) == (0, []), look


def test_charts_are_native_and_carry_their_own_sheet():
    for kind in ("bars", "line"):
        code, files = build([{"layout": kind, "title": "t", "rows": ROWS, "unit": "$", "source": "s", "highlight": "Jan"}], body=read)
        assert code == 0
        chart = files["ppt/charts/chart1.xml"].decode()
        ET.fromstring(chart)
        assert ("barChart" if kind == "bars" else "lineChart") in chart and "Edit" not in chart and '<c:min val="0"/>' in chart
        assert re.search(r"formatCode='\"\$\"#,##0\.0'", chart)
        if kind == "bars":
            assert '<c:dPt><c:idx val="0"/>' in chart                 # the bar named in highlight
        with zipfile.ZipFile(io.BytesIO(files["ppt/embeddings/chart1.xlsx"])) as z:
            sheet = z.read("xl/worksheets/sheet1.xml").decode()
        assert "<v>1234.5</v>" in sheet and "Feb, late" in sheet
        assert "Feb, late 1,234.5" in files["ppt/slides/slide1.xml"].decode()       # said in the alt text too


def test_notes_reach_the_speaker_view_and_stay_off_the_slide():
    code, files = build([{"layout": "section", "title": "t", "notes": ["Say this & wait", "Then go on"]}, {"layout": "section", "title": "u"}], body=read)
    assert code == 0 and b"Say this &amp; wait" in files["ppt/notesSlides/notesSlide1.xml"] and b"wait" not in files["ppt/slides/slide1.xml"]
    assert "ppt/notesSlides/notesSlide2.xml" not in files and b"notesMasterIdLst" in files["ppt/presentation.xml"]
    assert b"notesMaster" not in build([{"layout": "section", "title": "u"}], body=read)[1]["ppt/presentation.xml"]


def test_every_part_is_declared_and_every_link_leads_somewhere():
    outline = json.loads((PITCH / "outline.json").read_text())
    files = build(outline, look="page", body=read)[1]
    types = files["[Content_Types].xml"].decode()
    for n in files:
        assert f'PartName="/{n}"' in types or f'Extension="{n.rsplit(".", 1)[1]}"' in types, n
        if n.endswith(".rels") and n != "_rels/.rels":
            base = pathlib.PurePosixPath(n).parent.parent
            for target in re.findall(r'Target="([^"]+)"', files[n].decode()):
                parts = []
                for x in (base / target).parts:
                    parts = parts[:-1] if x == ".." else parts + [x]
                assert "/".join(parts) in files, (n, target)
    for n in re.findall(r'PartName="/([^"]+)"', types):
        assert n in files, n


def test_kit_colours_logo_and_bad_values():
    logo = {"logo_on_colour": "booking.png", "name": "Acme", "colours": {"accent": "#1F5FD6"}}
    files = build([{"layout": "title", "title": "t"}], kit=logo, body=read)[1]
    assert b"1F5FD6" in files["ppt/theme/theme1.xml"] and b'descr="Acme"' in files["ppt/slides/slide1.xml"]
    for kit in ({"look": "neon"}, {"logo": "no.png"}, {"colours": {"tint": "#777777"}}, {"colours": {"accent": "blue"}}):
        assert build([{"layout": "section", "title": "t"}], kit=kit)[0] == 2, kit
    assert build([{"layout": "bars", "title": "t", "rows": ROWS, "highlight": "Mars"}])[0] == 2
    assert build([{"layout": "line", "title": "t", "rows": [["a", 0], ["b", 0]]}])[0] == 2


def test_contrast_is_measured_on_the_shape_behind_the_text():
    def change(p):
        q = p.with_name("y.pptx")
        with zipfile.ZipFile(p) as a, zipfile.ZipFile(q, "w") as b:
            for n in a.namelist():
                b.writestr(n, a.read(n).replace(b'<a:solidFill><a:schemeClr val="bg2"/></a:solidFill><a:ln>', b'<a:solidFill><a:srgbClr val="303030"/></a:solidFill><a:ln>'))
        return {k for k, _ in D.look(q)[0]}
    assert build([{"layout": "text-picture", "title": "t", "text": "a"}], look="page", body=change)[1] == {"faint"}
