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
