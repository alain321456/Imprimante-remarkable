"""Build the PDF for the tablet: each original page with a mark where comments are, then a page listing those comments.

Input (written by the Word macro, see word/ImprimanteRemarkable.bas):
  - document.pdf: the Word document exported without markup (no balloons, no tracked-change colours)
  - commentaires.json: {"document": name, "comments": [...]} where each comment has
      n (1-based, document order), parent (n of the parent for a reply, else 0), author, date, text, scope (excerpt),
      done (resolved), start {page, x, y, size}, end {page, x, y, size}
    page = physical page (1-based), x/y = points from the top-left corner of the page (Word's
    wdHorizontal/VerticalPositionRelativeToPage, top of the line), size = font size at that point.

Output: one PDF. Original pages are untouched except for an overlay: the commented text is highlighted in pale yellow, under the text (not dimming it), and an orange
tag « number · initials of the author » sits at the end of the line where the comment starts, in the free space after the
last word (the page size and layout stay those of Word; nothing is moved). After each page that has at
least one comment, a page of the same size lists those comments one above the other (number, author, excerpt, text,
replies). A comment spanning several pages is listed after the page where it starts.
Colours avoid red and blue, which the user keeps for handwritten corrections and comments.
"""
from __future__ import annotations

import io
import json
import textwrap
from dataclasses import dataclass, field
from pathlib import Path

import pypdfium2 as pdfium
from pypdf import PdfReader, PdfWriter
from reportlab.lib.colors import Color
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

HIGHLIGHT = Color(1.0, 0.93, 0.55)  # opaque: drawn UNDER the text, which keeps its full contrast
ORANGE = Color(0.93, 0.45, 0.05)
GREY = Color(0.42, 0.42, 0.42)
LIGHT = Color(0.80, 0.80, 0.80)
PAGE_MARK = "imprimante-remarkable · commentaires"  # lets a later step recognise (and drop) the inserted pages

# ---------------------------------------------------------------------------------------------------------------- fonts
_FONT_CANDIDATES = [  # (regular, bold, italic): Windows first, then Linux (tests)
    ("C:/Windows/Fonts/arial.ttf", "C:/Windows/Fonts/arialbd.ttf", "C:/Windows/Fonts/ariali.ttf"),
    ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
     "/usr/share/fonts/truetype/dejavu/DejaVuSans-Oblique.ttf"),
]
_fonts: tuple[str, str, str] | None = None


def fonts() -> tuple[str, str, str]:
    """Unicode TrueType fonts when available (accents, quotes, symbols), else the PDF base fonts."""
    global _fonts
    if _fonts is None:
        _fonts = ("Helvetica", "Helvetica-Bold", "Helvetica-Oblique")
        for reg, bold, ital in _FONT_CANDIDATES:
            if all(Path(p).exists() for p in (reg, bold, ital)):
                pdfmetrics.registerFont(TTFont("IR-Regular", reg))
                pdfmetrics.registerFont(TTFont("IR-Bold", bold))
                pdfmetrics.registerFont(TTFont("IR-Italic", ital))
                _fonts = ("IR-Regular", "IR-Bold", "IR-Italic")
                break
    return _fonts


# ---------------------------------------------------------------------------------------------------------------- model
@dataclass
class Point:
    page: int
    x: float
    y: float
    size: float = 11.0

    @classmethod
    def parse(cls, d: dict | None) -> "Point | None":
        if not d or int(d.get("page", 0)) < 1 or float(d.get("x", -1)) < 0 or float(d.get("y", -1)) < 0:
            return None  # Word answers -1 when it cannot place a range
        size = float(d.get("size") or 11)
        return cls(int(d["page"]), float(d["x"]), float(d["y"]), size if 3 < size < 200 else 11.0)


@dataclass
class Comment:
    n: int
    author: str
    initials: str
    date: str
    text: str
    scope: str
    done: bool
    start: Point | None
    end: Point | None
    replies: list["Comment"] = field(default_factory=list)


def load_comments(data: dict, include_resolved: bool = True) -> list[Comment]:
    """Top-level comments in document order, each with its replies."""
    tops: dict[int, Comment] = {}
    pending: list[tuple[int, Comment]] = []
    for d in data.get("comments", []):
        author = str(d.get("author") or "")
        c = Comment(int(d["n"]), author, str(d.get("initial") or "").strip() or initials_of(author), str(d.get("date") or ""), _clean(d.get("text")),
                    _clean(d.get("scope")), bool(d.get("done")), Point.parse(d.get("start")), Point.parse(d.get("end")))
        parent = int(d.get("parent") or 0)
        if parent:
            pending.append((parent, c))
        else:
            tops[c.n] = c
    for parent, c in pending:
        if parent in tops:
            tops[parent].replies.append(c)
        else:  # parent unknown (should not happen): show it as a comment of its own
            tops[c.n] = c
    out = sorted(tops.values(), key=lambda c: c.n)
    if not include_resolved:
        out = [c for c in out if not c.done]
    for i, c in enumerate(out, 1):  # number the marks 1..n on the printed copy
        c.n = i
    return out


def initials_of(name: str) -> str:
    words = [w for w in name.replace("-", " ").replace(".", " ").split() if w[:1].isalpha()]
    return "".join(w[0].upper() for w in words[:3])


def label_of(c: "Comment") -> str:
    return f"{c.n} · {c.initials}" if c.initials else str(c.n)


def _clean(s) -> str:
    s = str(s or "").replace("\r\n", "\n").replace("\r", "\n").replace("\x0b", "\n").replace("\x07", "")
    return "\n".join(line.rstrip() for line in s.split("\n")).strip()


# ---------------------------------------------------------------------------------------------------------------- text
@dataclass
class Char:
    i: int
    left: float
    bottom: float
    right: float
    top: float

    @property
    def cx(self) -> float:
        return (self.left + self.right) / 2

    @property
    def cy(self) -> float:
        return (self.bottom + self.top) / 2


def page_chars(page: pdfium.PdfPage) -> list[Char]:
    """Visible characters of a page, in the PDF's text order (PDF coordinates, origin bottom-left)."""
    tp = page.get_textpage()
    out = []
    try:
        for i in range(tp.count_chars()):
            ch = tp.get_text_range(i, 1)
            if not ch or ch.isspace():
                continue
            left, bottom, right, top = tp.get_charbox(i, loose=True)  # loose: full line height, even for « . »
            if right - left <= 0 or top - bottom <= 0:
                continue
            out.append(Char(i, left, bottom, right, top))
    finally:
        tp.close()
    return out


def nearest(chars: list[Char], x: float, y: float) -> int | None:
    """Index in `chars` of the character at the point (PDF coordinates); the vertical distance weighs more."""
    best, best_d = None, None
    for k, c in enumerate(chars):
        dy = 0.0 if c.bottom - 1 <= y <= c.top + 1 else min(abs(y - c.bottom), abs(y - c.top))
        dx = 0.0 if c.left <= x <= c.right else min(abs(x - c.left), abs(x - c.right))
        d = dy * 4 + dx
        if best_d is None or d < best_d:
            best, best_d = k, d
    return best if best_d is not None and best_d < 120 else None


def line_rects(chars: list[Char]) -> list[tuple[float, float, float, float]]:
    """Merge consecutive characters of the same line into rectangles (x0, y0, x1, y1)."""
    rects: list[list[float]] = []
    for c in chars:
        if rects:
            r = rects[-1]
            same_line = abs((r[1] + r[3]) / 2 - c.cy) < max(2.0, (r[3] - r[1]) * 0.45)
            if same_line and c.left >= r[0] - 2:
                r[0], r[1], r[2], r[3] = min(r[0], c.left), min(r[1], c.bottom), max(r[2], c.right), max(r[3], c.top)
                continue
        rects.append([c.left, c.bottom, c.right, c.top])
    return [(r[0] - 0.8, r[1] - 1.2, r[2] + 0.8, r[3] + 1.2) for r in rects]


def word_to_pdf(p: Point, height: float, dx: float | None = None) -> tuple[float, float]:
    """Word gives the left edge of the character and the top of its line; aim inside the character."""
    return p.x + (p.size * 0.25 if dx is None else dx), height - p.y - p.size * 0.55


# ---------------------------------------------------------------------------------------------------------------- marks
@dataclass
class Mark:
    n: int
    label: str
    rects: list[tuple[float, float, float, float]]  # commented text, one rectangle per line (highlighted)
    line_end: tuple[float, float] | None  # (x after the last character, middle) of the line where the comment starts;
    #                                       the tag goes there. None = continuation of a comment from an earlier page
    point: tuple[float, float] | None = None  # comment on an insertion point (empty scope): caret at (x, bottom of line)


def end_of_line(chars: list[Char], ref: Char) -> tuple[float, float]:
    """Right end and vertical middle of the text line holding `ref` (whole line, not only the commented part)."""
    tol = max(2.0, (ref.top - ref.bottom) * 0.45)
    same = [c for c in chars if abs(c.cy - ref.cy) < tol]
    return max(c.right for c in same), ref.cy


def compute_marks(pdf: pdfium.PdfDocument, comments: list[Comment]) -> dict[int, list[Mark]]:
    """Marks per page index (0-based)."""
    marks: dict[int, list[Mark]] = {}
    cache: dict[int, list[Char]] = {}

    def chars_of(idx: int) -> list[Char]:
        if idx not in cache:
            cache[idx] = page_chars(pdf[idx])
        return cache[idx]

    npages = len(pdf)
    for c in comments:
        s = c.start
        if s is None or s.page > npages:
            continue
        e = c.end if c.end is not None and c.end.page >= s.page and c.end.page <= npages else s
        h_start = pdf[s.page - 1].get_size()[1]
        sx, sy = word_to_pdf(s, h_start)
        empty = c.end is None or (e.page == s.page and abs(e.x - s.x) < 0.5 and abs(e.y - s.y) < 0.5 and not c.scope)
        if empty:
            chars = chars_of(s.page - 1)
            near = nearest(chars, sx, sy)
            if near is None:
                marks.setdefault(s.page - 1, []).append(Mark(c.n, label_of(c), [], (s.x + 4, sy), (s.x, sy - s.size * 0.5)))
            else:
                ref = chars[near]
                marks.setdefault(s.page - 1, []).append(
                    Mark(c.n, label_of(c), [], end_of_line(chars, ref), (s.x, ref.bottom)))
            continue
        for pg in range(s.page, e.page + 1):
            idx = pg - 1
            chars = chars_of(idx)
            h = pdf[idx].get_size()[1]
            if not chars:
                continue
            k0 = nearest(chars, sx, sy) if pg == s.page else 0
            if pg == e.page:
                ex, ey = word_to_pdf(e, h, dx=0.6)  # last character may be narrow (« . ») : stay just inside it
                k1 = nearest(chars, ex, ey)
            else:
                k1 = len(chars) - 1
            if k0 is None or k1 is None:
                continue
            if k1 < k0:
                k0, k1 = k1, k0
            # keep only the lines between the first and the last commented line (drops headers, footers, notes that the
            # PDF text order may put in between)
            y_hi = chars[k0].top + 1 if pg == s.page else float("inf")
            y_lo = chars[k1].bottom - 1 if pg == e.page else float("-inf")
            sel = [ch for ch in chars[k0:k1 + 1] if y_lo <= ch.cy <= y_hi]
            rects = line_rects(sel)
            if pg == s.page:
                end = end_of_line(chars, sel[0]) if sel else (sx + 4, sy)
                marks.setdefault(idx, []).append(Mark(c.n, label_of(c), rects, end))
            elif rects:
                marks.setdefault(idx, []).append(Mark(c.n, label_of(c), rects, None))
    return marks


def _badge(cv: canvas.Canvas, x: float, y: float, label: str, r: float = 8) -> float:
    """Badge of the comment list (left edge at x - r)."""
    reg, bold, _ = fonts()
    size = 8.5
    w = max(2 * r, pdfmetrics.stringWidth(label, bold, size) + 6)
    cv.setFillColor(ORANGE)
    cv.roundRect(x - r, y - r, w, 2 * r, r, stroke=0, fill=1)
    cv.setFillColor(Color(1, 1, 1))
    cv.setFont(bold, size)
    cv.drawCentredString(x - r + w / 2, y - size * 0.35, label)
    return w


TAG_SIZE = 7.5  # font size of the tag at the end of the line


def _tag_width(label: str) -> float:
    return pdfmetrics.stringWidth(label, fonts()[1], TAG_SIZE) + 5


def _tag(cv: canvas.Canvas, x: float, y_mid: float, label: str) -> None:
    """Orange tag « n · initials », vertically centred on the line."""
    h = TAG_SIZE + 3
    w = _tag_width(label)
    y0 = y_mid - h / 2
    cv.setFillColor(ORANGE)
    cv.roundRect(x, y0, w, h, 2.2, stroke=0, fill=1)
    cv.setFillColor(Color(1, 1, 1))
    cv.setFont(fonts()[1], TAG_SIZE)
    cv.drawString(x + 2.5, y0 + 2.2, label)


def underlay_page(width: float, height: float, marks: list[Mark]) -> bytes:
    """Highlight of the commented text, merged UNDER the page content so the text is not dimmed."""
    buf = io.BytesIO()
    cv = canvas.Canvas(buf, pagesize=(width, height))
    cv.setFillColor(HIGHLIGHT)
    for m in marks:
        for x0, y0, x1, y1 in m.rects:
            cv.rect(x0, y0, x1 - x0, y1 - y0, stroke=0, fill=1)
    cv.save()
    return buf.getvalue()


def overlay_page(width: float, height: float, marks: list[Mark]) -> bytes:
    """Tags (and carets), merged OVER the page content."""
    buf = io.BytesIO()
    cv = canvas.Canvas(buf, pagesize=(width, height))
    # tags at the end of the line where each comment starts; several on one line go side by side
    placed: list[tuple[float, float, float]] = []  # x0, x1, y
    for m in sorted((m for m in marks if m.line_end is not None), key=lambda m: m.n):
        x, y = m.line_end
        x += 4
        w = _tag_width(m.label)
        while any(abs(y - py) < 6 and x < px1 + 1 and x + w > px0 - 1 for px0, px1, py in placed):
            x = max(px1 for px0, px1, py in placed if abs(y - py) < 6) + 2
        x = min(x, width - w - 2)  # never off the page
        placed.append((x, x + w, y))
        if m.point is not None:  # insertion point: small caret under the spot
            px, py = m.point
            cv.setFillColor(ORANGE)
            p = cv.beginPath()
            p.moveTo(px, py + 3)
            p.lineTo(px - 2.8, py - 1.5)
            p.lineTo(px + 2.8, py - 1.5)
            p.close()
            cv.drawPath(p, stroke=0, fill=1)
        _tag(cv, x, y, m.label)
    cv.save()
    return buf.getvalue()


# ---------------------------------------------------------------------------------------------------------------- pages
def _wrap(text: str, font: str, size: float, width: float) -> list[str]:
    out: list[str] = []
    for para in text.split("\n"):
        if not para.strip():
            out.append("")
            continue
        line = ""
        for word in para.split(" "):
            cand = f"{line} {word}" if line else word
            if pdfmetrics.stringWidth(cand, font, size) <= width:
                line = cand
                continue
            if line:
                out.append(line)
            while pdfmetrics.stringWidth(word, font, size) > width:  # very long word (URL)
                cut = max(1, int(len(word) * width / pdfmetrics.stringWidth(word, font, size)))
                out.append(word[:cut])
                word = word[cut:]
            line = word
        out.append(line)
    return out


def _short_date(d: str) -> str:
    return d[:10] if len(d) >= 10 and d[4] == "-" else d


def comment_pages(width: float, height: float, page_no: int, doc_name: str, comments: list[Comment]) -> bytes:
    """One or more pages listing `comments` one above the other."""
    reg, bold, ital = fonts()
    margin = 54
    body_w = width - 2 * margin - 52
    text_x = margin + 52
    buf = io.BytesIO()
    cv = canvas.Canvas(buf, pagesize=(width, height))
    cont = False

    def header() -> float:
        cv.setFillColor(GREY)
        cv.setFont(bold, 13)
        cv.drawString(margin, height - margin, f"Commentaires — page {page_no}" + (" (suite)" if cont else ""))
        cv.setFont(reg, 8.5)
        cv.drawRightString(width - margin, height - margin, textwrap.shorten(doc_name, 70, placeholder="…"))
        cv.setStrokeColor(LIGHT)
        cv.setLineWidth(0.6)
        cv.line(margin, height - margin - 8, width - margin, height - margin - 8)
        cv.setFillColor(LIGHT)
        cv.setFont(reg, 6)
        cv.drawString(margin, 22, f"{PAGE_MARK} · p. {page_no}")
        return height - margin - 30

    def block_lines(c: Comment) -> list[tuple[str, str, float, Color, float]]:
        """(text, font, size, colour, indent) lines of one comment and its replies."""
        lines: list[tuple[str, str, float, Color, float]] = []
        who = c.author + (f" · {_short_date(c.date)}" if c.date else "") + (" · résolu" if c.done else "")
        lines.append((who, bold, 9.5, GREY, 0))
        if c.scope:
            excerpt = "« " + textwrap.shorten(c.scope.replace("\n", " "), 220, placeholder=" …") + " »"
            lines += [(t, ital, 9.5, GREY, 0) for t in _wrap(excerpt, ital, 9.5, body_w)]
        lines += [(t, reg, 12, Color(0, 0, 0), 0) for t in _wrap(c.text or "(commentaire vide)", reg, 12, body_w)]
        for r in c.replies:
            who = f"↳ {r.author}" + (f" · {_short_date(r.date)}" if r.date else "")
            lines.append(("", reg, 4, GREY, 14))
            lines.append((who, bold, 9.5, GREY, 14))
            lines += [(t, reg, 11, Color(0.15, 0.15, 0.15), 14) for t in _wrap(r.text, reg, 11, body_w - 14)]
        return lines

    y = header()
    bottom = margin + 10
    for c in comments:
        lines = block_lines(c)
        need = sum(s * 1.3 for _, _, s, _, _ in lines[:4])
        if y - need < bottom:  # keep at least the start of a comment together
            cv.showPage()
            cont = True
            y = header()
        _badge(cv, margin + 8, y - 4, label_of(c))
        for k, (t, font, size, col, indent) in enumerate(lines):
            if y - size * 1.3 < bottom:
                cv.showPage()
                cont = True
                y = header()
            cv.setFillColor(col)
            cv.setFont(font, size)
            cv.drawString(text_x + indent, y - size, t)
            y -= size * 1.32 + (3 if k == 0 else 0)
        y -= 10
        cv.setStrokeColor(LIGHT)
        cv.setLineWidth(0.5)
        cv.line(text_x, y, width - margin, y)
        y -= 16
    cv.save()
    return buf.getvalue()


# ---------------------------------------------------------------------------------------------------------------- main
def build(pdf_in: Path, comments_json: Path, pdf_out: Path, include_resolved: bool = True) -> dict:
    """Write the tablet PDF; returns a summary (pages, comments placed, comments listed without a mark)."""
    data = json.loads(comments_json.read_text(encoding="utf-8-sig"))
    comments = load_comments(data, include_resolved)
    doc_name = str(data.get("document") or pdf_in.stem)

    pdf = pdfium.PdfDocument(str(pdf_in))
    try:
        marks = compute_marks(pdf, comments)
    finally:
        pdf.close()

    reader = PdfReader(str(pdf_in))
    writer = PdfWriter()
    by_page: dict[int, list[Comment]] = {}
    unplaced: list[Comment] = []
    for c in comments:
        if c.start is not None and c.start.page <= len(reader.pages):
            by_page.setdefault(c.start.page - 1, []).append(c)
        else:
            unplaced.append(c)

    inserted: list[int] = []
    for idx, page in enumerate(reader.pages):
        w, h = float(page.mediabox.width), float(page.mediabox.height)
        added = writer.add_page(page)
        if marks.get(idx):
            added.merge_page(PdfReader(io.BytesIO(underlay_page(w, h, marks[idx]))).pages[0], over=False)
            added.merge_page(PdfReader(io.BytesIO(overlay_page(w, h, marks[idx]))).pages[0])
        listed = by_page.get(idx, [])
        if idx == len(reader.pages) - 1:
            listed = listed + unplaced  # comments Word could not place: after the last page
        if listed:
            for p in PdfReader(io.BytesIO(comment_pages(w, h, idx + 1, doc_name, listed))).pages:
                writer.add_page(p)
                inserted.append(len(writer.pages) - 1)
    pdf_out.parent.mkdir(parents=True, exist_ok=True)
    tmp = pdf_out.with_suffix(".tmp")
    with tmp.open("wb") as f:
        writer.write(f)
    tmp.replace(pdf_out)
    return {"pages_originales": len(reader.pages), "pages_commentaires": inserted, "commentaires": len(comments),
            "sans_position": [c.n for c in unplaced]}
