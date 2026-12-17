"""OZ-024: slide numbers in hunk labels and in `docdiff show` (not in textconv)."""
import io
import contextlib

from builders import pptx, shape

from docdiff import cli
from docdiff.diff import diff_documents
from docdiff.loader import load_bytes


def deck(titles, body_for=None):
    slides = []
    for t in titles:
        body = (body_for or {}).get(t, "x")
        slides.append(shape([t], ph="title") + shape([body], ph="body"))
    return pptx(slides)


def test_hunk_label_has_correct_number_after_inserted_slide():
    a = load_bytes(deck(["A", "B", "C", "D"]), "a.pptx")
    b = load_bytes(deck(["A", "N", "B", "C", "D"], {"D": "changed"}), "b.pptx")
    res = diff_documents(a, b)
    assert "Slide 5: D" in [h.section for h in res.hunks]
    assert [h.section for h in res.hunks if h.section] == ["Slide 2: N", "Slide 5: D"]  # OZ-024: inserted slide labels its own hunk
    assert "## Slide: D" in b.text  # dump itself stays number-free


def _run(argv, tmp_path):
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        rc = cli.main(argv)
    return rc, buf.getvalue()


def test_show_numbers_slides_but_git_textconv_does_not(tmp_path):
    p = tmp_path / "d.pptx"
    p.write_bytes(deck(["A", "B", "C"]))
    _, shown = _run(["show", str(p)], tmp_path)
    assert "## Slide 1: A" in shown and "## Slide 3: C" in shown
    import subprocess, sys, os
    env = dict(os.environ, PYTHONPATH=os.path.join(os.path.dirname(__file__), "..", "src"))
    out = subprocess.run([sys.executable, "-m", "docdiff", "show", "--git", str(p)],
                         capture_output=True, text=True, env=env).stdout
    assert "## Slide: A" in out and "## Slide 1" not in out


# ---- OZ-024 / OZ-014: hunk labels follow the first changed (non-blank, non-counter) line ----
def _labels(a, b, name):
    return [h.section for h in diff_documents(load_bytes(a, "a." + name), load_bytes(b, "b." + name)).hunks]


def test_oz024_inserted_slide_hunk_is_labelled_with_new_slide():
    labels = _labels(deck(["A", "B", "C"]), deck(["A", "N", "B", "C"]), "pptx")
    assert "Slide 2: N" in labels
    assert "Slide 1: A" not in labels and "document" not in labels


def test_oz024_deleted_slide_hunk_uses_old_numbering():
    labels = _labels(deck(["A", "B", "C"]), deck(["A", "C"]), "pptx")
    assert "Slide 2: B" in labels
    assert "Slide 1: A" not in labels


def test_oz024_docx_new_heading_section_labels_itself():
    from builders import docx, p
    base = docx(p("Intro", "Heading2") + p("one") + p("two") + p("three") + p("four"))
    new = docx(p("Intro", "Heading2") + p("one") + p("two") + p("three") + p("four")
               + p("Fresh", "Heading2") + p("body"))
    labels = _labels(base, new, "docx")
    assert "Fresh" in labels
    assert "Intro" not in labels
