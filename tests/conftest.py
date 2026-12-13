"""A fake Word export: a 2-page PDF whose line positions are known, and the comments the macro would write for it."""
from __future__ import annotations

import json
import sys
from pathlib import Path

import pytest
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

W, H = letter
LEFT, TOP, SIZE, LEAD = 72, 72, 12, 16
LINES = [
    "Le système nerveux central comprend l'encéphale et la moelle épinière.",
    "Les neurones transmettent l'influx nerveux par des potentiels d'action.",
    "La myéline accélère la conduction le long de l'axone, de nœud en nœud.",
    "Les cellules gliales soutiennent et protègent les neurones.",
    "La synapse chimique libère des neurotransmetteurs dans la fente.",
    "Le récepteur postsynaptique ouvre alors des canaux ioniques.",
]


def line_top(k: int) -> float:
    """Word-style y (points from the top of the page, top of the line) of line k."""
    return TOP + k * LEAD


def make_pdf(path: Path) -> None:
    cv = canvas.Canvas(str(path), pagesize=letter)
    for _page in range(2):
        for k, t in enumerate(LINES):
            cv.setFont("Times-Roman", SIZE)
            cv.drawString(LEFT, H - line_top(k) - SIZE * 0.85, t)
        cv.setFont("Times-Roman", 9)
        cv.drawString(LEFT, 40, "Pied de page")
        cv.showPage()
    cv.save()


def x_of(k: int, word: str) -> float:
    from reportlab.pdfbase.pdfmetrics import stringWidth
    i = LINES[k].index(word)
    return LEFT + stringWidth(LINES[k][:i], "Times-Roman", SIZE)


def pt(page: int, k: int, word: str, last: bool = False) -> dict:
    """Position of a word's first (or last) character, as the macro writes it."""
    from reportlab.pdfbase.pdfmetrics import stringWidth
    x = x_of(k, word)
    if last:
        x += stringWidth(word[:-1], "Times-Roman", SIZE)
    return {"page": page, "x": round(x, 1), "y": line_top(k), "size": SIZE}


@pytest.fixture
def job(tmp_path: Path) -> Path:
    make_pdf(tmp_path / "document.pdf")
    comments = [
        {"n": 1, "parent": 0, "author": "Marie Tremblay", "initial": "MT", "date": "2026-12-10T09:00:00", "text": "Préciser : cerveau + tronc ?",
         "scope": "l'encéphale", "done": False, "start": pt(1, 0, "l'encéphale"), "end": pt(1, 0, "l'encéphale", True)},
        {"n": 2, "parent": 0, "author": "Paul", "date": "2026-12-11T10:00:00",
         "text": "Ajouter une figure.\nVoir le chapitre 3.", "scope": "La myéline accélère … de nœud en nœud.",
         "done": False, "start": pt(1, 2, "La"), "end": pt(1, 3, "neurones.", True)},
        {"n": 3, "parent": 2, "author": "Marie", "date": "2026-12-12T10:00:00", "text": "D'accord, je m'en occupe.",
         "scope": "", "done": False, "start": pt(1, 2, "La"), "end": pt(1, 3, "neurones.", True)},
        {"n": 4, "parent": 0, "author": "Paul", "date": "", "text": "Insérer un renvoi ici.", "scope": "", "done": False,
         "start": pt(2, 4, "chimique"), "end": pt(2, 4, "chimique")},
        {"n": 5, "parent": 0, "author": "Paul", "date": "", "text": "Déjà réglé.", "scope": "canaux", "done": True,
         "start": pt(2, 5, "canaux"), "end": pt(2, 5, "canaux", True)},
        {"n": 6, "parent": 0, "author": "Paul", "date": "", "text": "Sans position.", "scope": "x", "done": False,
         "start": {"page": -1, "x": -1, "y": -1}, "end": {"page": -1, "x": -1, "y": -1}},
    ]
    (tmp_path / "commentaires.json").write_text(json.dumps({"document": "Cours BIO.docx", "comments": comments},
                                                           ensure_ascii=False), encoding="utf-8")
    return tmp_path
