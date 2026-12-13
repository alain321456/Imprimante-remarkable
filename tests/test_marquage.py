from __future__ import annotations

import json

import pypdfium2 as pdfium
from pypdf import PdfReader

from app import marquage
from conftest import H, LINES, SIZE, line_top, x_of


def _text(path, i):
    return PdfReader(str(path)).pages[i].extract_text()


def test_pages_order_and_content(job):
    out = job / "out.pdf"
    summary = marquage.build(job / "document.pdf", job / "commentaires.json", out)
    r = PdfReader(str(out))
    # p1, comments of p1, p2, comments of p2 (+ the comment without position, after the last page)
    assert len(r.pages) == 4
    assert summary["pages_commentaires"] == [1, 3]
    assert summary["sans_position"] == [5]
    c1 = _text(out, 1)
    assert "Commentaires — page 1" in c1
    assert c1.index("Préciser") < c1.index("Ajouter une figure") < c1.index("je m'en occupe")  # stacked, reply under
    assert "Voir le chapitre 3." in c1
    assert marquage.PAGE_MARK in c1
    c2 = _text(out, 3)
    assert "Insérer un renvoi" in c2 and "résolu" in c2 and "Sans position." in c2
    # original pages keep their text
    assert LINES[0] in _text(out, 0).replace("\n", " ")


def test_resolved_can_be_left_out(job):
    out = job / "out.pdf"
    marquage.build(job / "document.pdf", job / "commentaires.json", out, include_resolved=False)
    assert "Déjà réglé" not in "".join(p.extract_text() for p in PdfReader(str(out)).pages)


def test_highlight_covers_exactly_the_commented_text(job):
    data = json.loads((job / "commentaires.json").read_text(encoding="utf-8"))
    comments = marquage.load_comments(data)
    pdf = pdfium.PdfDocument(str(job / "document.pdf"))
    marks = marquage.compute_marks(pdf, comments)
    m1 = next(m for m in marks[0] if m.n == 1)
    assert len(m1.rects) == 1 and m1.label == "1 · MT"
    from reportlab.pdfbase.pdfmetrics import stringWidth
    line_end = 72 + stringWidth(LINES[0], "Times-Roman", SIZE)
    assert abs(m1.line_end[0] - line_end) < 2  # tag at the end of the line
    x0, y0, x1, y1 = m1.rects[0]
    assert abs(x0 - x_of(0, "l'encéphale")) < 2  # starts on the word
    assert x1 < x_of(0, "et") + 1  # stops before the next word
    assert y0 < H - line_top(0) - SIZE * 0.5 < y1
    m2 = next(m for m in marks[0] if m.n == 2)
    assert len(m2.rects) == 2  # two lines, nothing from line 1 or 4, nor the footer
    assert all(r[1] > H - line_top(4) for r in m2.rects)
    m4 = next(m for m in marks[1] if m.n == 3)  # comment on an insertion point: caret, no highlight
    assert m4.rects == [] and m4.point is not None and m4.label == "3 · P"
    pdf.close()


def test_word_cannot_place_does_not_crash(job):
    data = {"document": "x", "comments": [{"n": 1, "text": "a", "start": None, "end": None}]}
    p = job / "c.json"
    p.write_text(json.dumps(data), encoding="utf-8")
    s = marquage.build(job / "document.pdf", p, job / "o.pdf")
    assert s["sans_position"] == [1]


def test_long_comments_flow_onto_extra_pages(job):
    long = "Texte très long. " * 400
    data = {"document": "x", "comments": [
        {"n": 1, "text": long, "scope": "système", "start": {"page": 1, "x": 80, "y": 72, "size": 12},
         "end": {"page": 1, "x": 120, "y": 72, "size": 12}}]}
    p = job / "c.json"
    p.write_text(json.dumps(data), encoding="utf-8")
    s = marquage.build(job / "document.pdf", p, job / "o.pdf")
    assert len(s["pages_commentaires"]) >= 2
    assert "(suite)" in _text(job / "o.pdf", 2)


def test_run_without_sending_keeps_pdf_and_positions(job, monkeypatch, tmp_path):
    from app import imprimer
    monkeypatch.setattr(imprimer, "DATA", tmp_path / "data")
    out = imprimer.run(job, send=False)
    assert out.exists() and out.with_suffix(".json").exists()
    meta = json.loads(out.with_suffix(".json").read_text(encoding="utf-8"))
    assert meta["resume"]["pages_commentaires"] == [1, 3]
    assert out.name.endswith("Cours BIO.pdf")


def test_pages_keep_word_size_and_layout(job):
    """Same page size as Word, text not moved or scaled: the marks are only drawn on top, in the existing margin."""
    out = job / "out.pdf"
    marquage.build(job / "document.pdf", job / "commentaires.json", out)
    src, dst = pdfium.PdfDocument(str(job / "document.pdf")), pdfium.PdfDocument(str(out))
    for i_src, i_dst in ((0, 0), (1, 2)):
        assert src[i_src].get_size() == dst[i_dst].get_size()
        a, b = marquage.page_chars(src[i_src]), marquage.page_chars(dst[i_dst])
        extra = [(c.left, c.bottom) for c in b if (c.left, c.bottom) not in {(x.left, x.bottom) for x in a}]
        assert {(c.left, c.bottom) for c in a} <= {(c.left, c.bottom) for c in b}  # every original character in place
        assert extra  # the only additions: the tags (number · initials), drawn over the text
    for i in range(len(dst)):
        assert dst[i].get_size() == src[0].get_size()  # comment pages too


def test_highlight_is_under_the_text(job):
    """Text pixels stay as dark as in the original: the yellow is drawn below, not over, the text."""
    out = job / "out.pdf"
    marquage.build(job / "document.pdf", job / "commentaires.json", out)
    a = pdfium.PdfDocument(str(job / "document.pdf"))[0].render(scale=2).to_pil().convert("L")
    b = pdfium.PdfDocument(str(out))[0].render(scale=2).to_pil().convert("L")
    x0, x1 = int(x_of(0, "l'encéphale") * 2), int(x_of(0, "et") * 2) - 4
    y0, y1 = int(line_top(0) * 2), int((line_top(0) + SIZE) * 2)
    darkest = lambda im: im.crop((x0, y0, x1, y1)).getextrema()[0]
    assert darkest(b) <= darkest(a) + 10
    # and the highlight is there (background no longer white)
    assert b.crop((x0, y0, x1, y1)).getextrema()[1] < 255
