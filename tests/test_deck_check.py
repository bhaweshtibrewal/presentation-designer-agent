import pathlib
import sys
import tempfile
import zipfile

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[1] / "skills" / "presentation-designer-agent" / "scripts"))
import deck_check as D  # noqa: E402

P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'


def sp(text, x, font="Kit Sans"):
    return (f'<p:sp><p:spPr><a:xfrm><a:off x="{x}" y="0"/></a:xfrm></p:spPr><p:txBody><a:p><a:r>'
            f'<a:rPr><a:latin typeface="{font}"/></a:rPr><a:t>{text}</a:t></a:r></a:p></p:txBody></p:sp>')


def pic(x):
    return f'<p:pic><p:spPr><a:xfrm><a:off x="{x}" y="0"/></a:xfrm></p:spPr></p:pic>'


def deck(slides):
    d = tempfile.mkdtemp()
    path = pathlib.Path(d) / "t.pptx"
    with zipfile.ZipFile(path, "w") as z:
        for i, body in enumerate(slides, 1):
            z.writestr(f"ppt/slides/slide{i}.xml", f"<p:sld {P}><p:cSld><p:spTree>{body}</p:spTree></p:cSld></p:sld>")
    return path


def test_clean_deck():
    path = deck([sp("Our plan", 0) + sp("We ship three things this quarter", 0) + pic(6000000)])
    flags, slides = D.check(path, ["Kit Sans"], 60)
    assert flags == [] and slides[0]["title"] == "Our plan"


def test_picture_left_is_flagged():
    path = deck([sp("Title", 0) + pic(0) + sp("Body text with several words here", 5000000)])
    flags, _ = D.check(path, ["Kit Sans"])
    assert [k for k, _ in flags] == ["layout"]


def test_font_outside_kit_and_wordy():
    path = deck([sp("Title", 0, font="Fancy Serif") + sp(" ".join(["word"] * 70), 0)])
    kinds = sorted(k for k, _ in D.check(path, ["Kit Sans"], 60)[0])
    assert kinds == ["font", "wordy"]


def test_slides_sorted_numerically_and_named_by_title():
    path = deck([sp(f"Slide {i}", 0) for i in range(1, 12)])
    _, slides = D.check(path)
    assert [s["title"] for s in slides][9] == "Slide 10"


def test_expect_mismatch_returns_2():
    path = deck([sp("Title", 0)])
    assert D.main([str(path), "--expect", "0" * 64]) == 2
    assert D.main([str(path), "--expect", D.fingerprint(path)]) == 0


def _in_empty_dir(body):
    import os
    import tempfile
    old = os.getcwd()
    with tempfile.TemporaryDirectory() as tmp:
        os.chdir(tmp)
        try:
            assert not os.path.exists(".crew")
            body(tmp)
        finally:
            os.chdir(old)


def test_scripts_run_with_no_crew_folder():
    import os
    import subprocess
    import sys as _sys
    scripts = sorted((pathlib.Path(__file__).resolve().parents[1] / "skills").glob("*/scripts/*.py"))
    assert scripts
    def body(tmp):
        for s in scripts:
            r = subprocess.run([_sys.executable, "-I", str(s), "--help"], capture_output=True, text=True, cwd=tmp,
                               timeout=60)
            assert r.returncode == 0, (s.name, r.stderr)
        assert not os.path.exists(".crew")
    _in_empty_dir(body)


def test_profile_sets_kit_fonts_and_word_limit():
    import contextlib, io, os
    path = deck([sp("Title", 0, font="Brand Sans") + sp(" ".join(["word"] * 70), 0, font="Brand Sans")])
    def body(tmp):
        with contextlib.redirect_stdout(io.StringIO()):
            assert D.main([str(path)]) == 1, "70 words is over the default 60"
        os.makedirs(".crew")
        pathlib.Path(".crew/profile.md").write_text("brand_fonts: Brand Sans\n", encoding="utf-8")
        pathlib.Path(".crew/presentation-designer-agent.md").write_text("deck_max_words: 80\n", encoding="utf-8")
        with contextlib.redirect_stdout(io.StringIO()):
            assert D.main([str(path)]) == 0
            assert D.main([str(path), "--fonts", "Kit Sans"]) == 1, "the flag wins"
    _in_empty_dir(body)


def table(*rows):
    cells = lambda r: "".join(f"<a:tc><a:txBody><a:p><a:r><a:t>{c}</a:t></a:r></a:p></a:txBody></a:tc>" for c in r)
    return "<p:graphicFrame><a:graphic><a:graphicData><a:tbl>" + "".join(f"<a:tr>{cells(r)}</a:tr>" for r in rows) + "</a:tbl></a:graphicData></a:graphic></p:graphicFrame>"


def kinds(*body):
    return [k for k, _ in D.check(deck([sp("Title", 0) + "".join(body)]))[0]]


def test_a_leftover_mark_is_flagged():
    """A blind reader of 2026-12-31: a deck with an open [?] and a total that did not add up passed with 0 flags."""
    for text in ("We have [?] customers", "Revenue: [ ? ]", "TODO: ask Anna", "Price TBD", "Lorem ipsum dolor", "Hello [Your name]", "Sales [insert number]"):
        assert kinds(sp(text, 0)) == ["open"], text
    assert kinds(table(["Year", "Sales"], ["2026", "[?]"])) == ["open"]
    split = sp("x", 0).replace("<a:t>x</a:t></a:r>", "<a:t>We have [</a:t></a:r><a:r><a:t>?] shops</a:t></a:r>")
    assert kinds(split) == ["open"]
    for text in ("What now?", "Read the todo list with me", "See [1] for the source", "Is it done [yes]"):
        assert kinds(sp(text, 0)) == [], text


def test_a_leftover_mark_in_the_notes_is_flagged():
    path = deck([sp("Title", 0)])
    with zipfile.ZipFile(path, "a") as z:
        z.writestr("ppt/slides/_rels/slide1.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r2" Target="../notesSlides/notesSlide7.xml"/></Relationships>')
        z.writestr("ppt/notesSlides/notesSlide7.xml", f"<p:notes {P}><p:cSld><p:spTree>{sp('Say [?] here', 0)}</p:spTree></p:cSld></p:notes>")
    flags = D.check(path)[0]
    assert [k for k, _ in flags] == ["open"] and "in the notes" in flags[0][1], flags


def test_a_total_that_does_not_add_up_is_flagged():
    head = ["Cost", "2026", "2027"]
    path = deck([sp("Costs", 0) + table(head, ["People", "60,000", "70,000"], ["Tools", "30,000", "30,000"], ["Total", "120,000", "100,000"])])
    flags = D.check(path)[0]
    assert flags == [("total", 'slide "Costs" (#1): column "2026": the rows make 90,000, the total says 120,000')], flags
    assert D.main([str(path)]) == 1
    for total in ("€90k", "90 000", "$90,000.00"):
        assert kinds(table(["a", "b"], ["x", "60,000"], ["y", "30,000"], ["Total", total])) == [], total
    assert kinds(table(["x", "60,000"], ["y", "30,000"], ["Total", "90,000"])) == []  # no header line
    assert kinds(table(["a", "b"], ["x", "60.000"], ["y", "30.000"], ["Total", "120.000"])) == ["total"]
    assert kinds(table(["a", "b"], ["x", "$1.2m"], ["y", "$0.8m"], ["Total", "$3m"])) == ["total"]
    assert kinds(table(["a", "b"], ["x", "60%"], ["y", "30%"], ["Total", "100%"])) == ["total"]


def test_totals_that_are_right_or_cannot_be_added_stay_quiet():
    for rows in ([["x", "33.3%"], ["y", "33.3%"], ["z", "33.3%"], ["Total", "100%"]], [["x", "12%"], ["y", "20%"], ["Total", "17%"]], [["x", "5"], ["y", "(2)"], ["Total", "3"]],
                 [["x", "5"], ["y", "-"], ["Total", "5"]], [["x", "5"], ["y", "6"], ["Subtotal", "11"], ["z", "4"], ["Total", "15"]],
                 [["x", "5"], ["y", "6"], ["Total income", "11"], ["z", "1"], ["q", "2"], ["Total costs", "3"]], [["Total", "15"], ["x", "5"]], [["x", "5"], ["y", "6"], ["Total", ""]]):
        assert kinds(table(["a", "b"], *rows)) == [], rows


def test_a_total_with_a_cell_nobody_can_read_is_said():
    assert kinds(table(["a", "b"], ["x", "5 or 6"], ["y", "6"], ["Total", "11"])) == ["total"]


def _with(path, parts):
    """The same deck plus extra parts, such as presentation.xml or a theme."""
    with zipfile.ZipFile(path, "a") as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return path


R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def test_slides_follow_the_presentation_order():
    path = _with(deck([sp("Second in the show", 0), sp("First in the show", 0)]), {
        "ppt/presentation.xml": f'<p:presentation {P} xmlns:r="{R}"><p:sldIdLst><p:sldId id="256" r:id="rId9"/><p:sldId id="257" r:id="rId8"/></p:sldIdLst></p:presentation>',
        "ppt/_rels/presentation.xml.rels": '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'<Relationship Id="rId8" Type="{R}/slide" Target="slides/slide1.xml"/><Relationship Id="rId9" Type="{R}/slide" Target="/ppt/slides/slide2.xml"/></Relationships>'})
    _, slides = D.check(path)
    assert [s["title"] for s in slides] == ["First in the show", "Second in the show"]


def test_theme_fonts_are_read_from_the_theme():
    theme = (f'<a:theme {P}><a:themeElements><a:fontScheme><a:majorFont><a:latin typeface="Kit Sans"/><a:ea typeface=""/></a:majorFont>'
             '<a:minorFont><a:latin typeface="Other Sans"/><a:ea typeface=""/></a:minorFont></a:fontScheme></a:themeElements></a:theme>')
    path = _with(deck([sp("Title", 0, "+mj-lt") + sp("Body", 0, "+mn-lt") + sp("More", 0, "+mn-ea")]), {"ppt/theme/theme1.xml": theme})
    flags, _ = D.check(path, ["Kit Sans"])
    assert [d for _, d in flags] == ['slide "Title" (#1): Other Sans']


def test_words_in_a_table_count():
    cells = "".join(f"<a:tc><a:txBody><a:p><a:r><a:t>{w}</a:t></a:r></a:p></a:txBody></a:tc>" for w in ("one two three", "four five"))
    table = f'<p:graphicFrame><a:graphic><a:graphicData><a:tbl><a:tr>{cells}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>'
    flags, slides = D.check(deck([sp("Plan", 0) + table]), [], 5)
    assert slides[0]["words"] == 6 and slides[0]["title"] == "Plan" and [k for k, _ in flags] == ["wordy"]

