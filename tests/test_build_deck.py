import json
import pathlib
import subprocess
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET

ROOT = pathlib.Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "skills" / "presentation-designer-agent" / "scripts"
PITCH = ROOT / "examples" / "pitch"
sys.path.insert(0, str(SCRIPTS))
import build_deck as B  # noqa: E402
import deck_check as D  # noqa: E402


def build(outline, *args, raw=None, body=None):
    """Returns (result, body(path of the deck) or None)."""
    with tempfile.TemporaryDirectory() as tmp:
        t = pathlib.Path(tmp)
        (t / "o.json").write_bytes(raw if raw is not None else json.dumps(outline).encode("utf-8"))
        r = subprocess.run([sys.executable, "-I", str(SCRIPTS / "build_deck.py"), "o.json", "--out", "d.pptx", *args], capture_output=True,
                           text=True, cwd=tmp, timeout=60)
        assert "Traceback" not in r.stderr, r.stderr
        if r.returncode == 2:
            assert not (t / "d.pptx").exists() and r.stderr.startswith("build_deck:")
            return r, None
        return r, body(t / "d.pptx") if body else None


def test_bad_outlines_stop_and_write_nothing():
    ok = {"layout": "section", "title": "Part one"}
    for outline, word in (([], "at least one"), ({}, "list"), ([{"title": "x"}], "layout"), ([{"layout": "section"}], "title is missing"),
                          ([ok, {"layout": "text-picture", "title": "t"}], "text is missing"),
                          ([{"layout": "text-picture", "title": "t", "text": "a", "picture": "p.png"}], "alt"),
                          ([{"layout": "text-picture", "title": "t", "text": "a", "picture": "p.png", "alt": "a"}], "cannot read the picture"),
                          ([{"layout": "quote", "title": "t", "text": "a", "who": "b"}], "consent"),
                          ([{"layout": "bars", "title": "t", "rows": [["a", "1,234.50"], ["b", 2]]}], "rows"),
                          ([{"layout": "table", "title": "t", "header": ["a", "b"], "rows": [["1"]]}], "same number"),
                          ([{"layout": "text-picture", "title": "t", "text": ["word " * 90] * 4}], "does not fit")):
        r, _ = build(outline)
        assert r.returncode == 2 and word in r.stderr, (outline, r.stderr)
    assert "not valid JSON" in build(None, raw=b"")[0].stderr
    assert build(None, raw=b"\xff\xfe\x00")[0].returncode == 2


def test_one_slide_with_marks_amounts_and_dates():
    text = 'Paid 1,234.50 & "counted" <twice>, on 2027-03-01'
    r, title = build([{"layout": "section", "title": text}], body=lambda p: D.check(p)[1][0]["title"])
    assert r.returncode == 0 and title == text[:60]


def test_a_figure_without_a_source_is_named():
    r, _ = build([{"layout": "big-number", "title": "We grow", "number": "140", "label": "shops"}])
    assert r.returncode == 1 and "no source line" in r.stdout


def test_faint_colours_are_refused():
    with tempfile.TemporaryDirectory() as tmp:
        kit = pathlib.Path(tmp, "k.json")
        kit.write_text('{"colours": {"muted": "#B8C0CA"}}', encoding="utf-8")
        r, _ = build([{"layout": "section", "title": "t"}], "--kit", str(kit))
    assert r.returncode == 2 and "contrast" in r.stderr
    assert abs(B.contrast("#000000", "#FFFFFF") - 21) < 1e-9


def test_an_existing_deck_is_never_replaced():
    r = subprocess.run([sys.executable, "-I", str(SCRIPTS / "build_deck.py"), "outline.json", "--out", "pitch.pptx"], capture_output=True, text=True,
                       cwd=PITCH, timeout=60)
    assert r.returncode == 2 and "exists already" in r.stderr


def test_the_example_deck_is_what_the_outline_builds():
    with tempfile.TemporaryDirectory() as tmp:
        out = pathlib.Path(tmp, "d.pptx")
        assert B.main([str(PITCH / "outline.json"), "--kit", str(PITCH / "kit.json"), "--out", str(out)]) == 0
        with zipfile.ZipFile(out) as a, zipfile.ZipFile(PITCH / "pitch.pptx") as b:
            assert a.namelist() == b.namelist()
            for n in a.namelist():
                assert a.read(n) == b.read(n), n
                if n.endswith((".xml", ".rels")):
                    ET.fromstring(a.read(n))
        assert D.look(out) == ([], 0) and D.check(out, ["Arial"])[0] == []


def _damage(change):
    d = pathlib.Path(tempfile.mkdtemp()) / "x.pptx"
    with zipfile.ZipFile(PITCH / "pitch.pptx") as a, zipfile.ZipFile(d, "w") as b:
        for n in a.namelist():
            b.writestr(n, change(n, a.read(n)))
    return [k for k, _ in D.look(d)[0]], D.look(d)[1]


def test_look_finds_each_fault():
    def on(slide, old, new):
        def change(n, data):
            if n == f"ppt/slides/slide{slide}.xml":
                assert old in data, old
                return data.replace(old, new)
            return data
        return change
    assert _damage(on(2, b"from memory.", b"from memory. " + b"She writes it down twice. " * 30))[0] == ["spill"]
    assert "alt" in _damage(on(3, b' descr="', b' title="'))[0]
    assert _damage(on(9, b'<p:ph type="title"/>', b""))[0] == ["title"]
    assert "small" in _damage(on(6, b'sz="1200"', b'sz="900"'))[0]
    assert "faint" in _damage(on(4, b'<a:schemeClr val="accent2"/>', b'<a:srgbClr val="B8C0CA"/>'))[0]
    assert "off" in _damage(on(2, b'<a:off x="4206240" y="2240280"/>', b'<a:off x="9206240" y="2240280"/>'))[0]


def test_text_from_a_template_is_said_to_be_unchecked():
    faults, unknown = _damage(lambda n, d: d.replace(b' sz="2800"', b"") if n == "ppt/slides/slide2.xml" else d)
    assert faults == [] and unknown == 1


def test_a_file_that_is_no_deck():
    with tempfile.TemporaryDirectory() as tmp:
        p = pathlib.Path(tmp, "a.pptx")
        p.write_bytes(b"")
        assert D.main([str(p)]) == 3 and D.main([str(p) + "x"]) == 3


def test_the_shown_runs_are_real():
    r = subprocess.run([sys.executable, "-I", str(SCRIPTS / "deck_check.py"), "pitch.pptx", "--fonts", "Arial", "--look"], capture_output=True,
                       text=True, cwd=PITCH, timeout=60)
    for f in (ROOT / "README.md", ROOT / "skills" / "presentation-designer-agent" / "references" / "worked-example.md"):
        assert r.returncode == 0 and r.stdout.strip() in f.read_text(encoding="utf-8"), f


def test_a_table_of_figures_with_no_source_is_named():
    figures = {"layout": "table", "title": "Costs", "header": ["Item", "2026"], "rows": [["Rent", "1,200"], ["Total", "1,200"]]}
    r, _ = build([figures])
    assert r.returncode == 1 and "no source line" in r.stdout
    r, _ = build([dict(figures, rows=[["Rent", "yes"], ["Staff", "no"]])])
    assert r.returncode == 0, r.stdout
