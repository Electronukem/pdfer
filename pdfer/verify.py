"""Compare the Word rendering of the .docx with the source PDF: word by word positions,
line breaks, page placement, text content, and a pixel overlay of every page."""
from __future__ import annotations

import difflib
import os
import statistics
from dataclasses import dataclass, field

import numpy as np
import pymupdf
from PIL import Image, ImageFilter

from .extract import BULLETS, _chars, build_rows

TOL = 1.0  # points


@dataclass
class WordPos:
    page: int
    text: str
    x0: float
    x1: float
    base: float
    row: object = None
    word: object = None


@dataclass
class Match:
    src: WordPos
    out: WordPos

    @property
    def dx(self):
        return self.out.x0 - self.src.x0

    @property
    def dx1(self):
        return self.out.x1 - self.src.x1

    @property
    def dy(self):
        return self.out.base - self.src.base

    @property
    def same_page(self):
        return self.out.page == self.src.page


@dataclass
class PageScore:
    page: int
    words: int = 0
    matched: int = 0
    placed: int = 0           # matched and within tolerance
    max_dy: float = 0.0
    mean_dy: float = 0.0
    pixel: float = 1.0
    image: str | None = None


@dataclass
class Result:
    pages: list
    matches: list
    text_ratio: float
    src_pages: int
    out_pages: int
    missing: list = field(default_factory=list)   # source words absent from output
    extra: list = field(default_factory=list)     # output words absent from source
    hlines: dict = field(default_factory=dict)    # output page -> horizontal rules
    out_words: list = field(default_factory=list)  # the rendering's words, as matched

    @property
    def placement(self):
        tot = sum(p.words for p in self.pages)
        return sum(p.placed for p in self.pages) / tot if tot else 1.0

    @property
    def pixel(self):
        return statistics.mean(p.pixel for p in self.pages) if self.pages else 1.0

    @property
    def score(self):
        page_ok = 1.0 if self.src_pages == self.out_pages else 0.5
        return round(100 * (0.45 * self.placement + 0.25 * self.pixel + 0.2 * self.text_ratio + 0.1 * page_ok), 2)


def src_words(pages, layout_rows=None):
    """Source words in visual order, with links back to rows (and through them, paragraphs)."""
    out = []
    for pg in pages:
        rows = list(pg.rows)
        for t in pg.tables:
            for rs in t.cell_rows.values():
                rows.extend(rs)
        rows.sort(key=lambda r: (r.baseline, r.x0))
        for r in rows:
            for w in r.words:
                out.append(WordPos(pg.index, w.text, w.x0, w.x1, r.baseline, r, w))
    return out


def pdf_hlines(path):
    """Horizontal rules per page (y, x0, x1): table borders as Word drew them."""
    from .extract import _paths
    doc = pymupdf.open(path)
    out = {}
    for pno, page in enumerate(doc):
        lines, boxes, _, _ = _paths(page)
        hs = [(ln.y0, ln.x0, ln.x1) for ln in lines if ln.horizontal]
        for b in boxes:
            if b.stroke:
                hs += [(b.rect.y0, b.rect.x0, b.rect.x1), (b.rect.y1, b.rect.x0, b.rect.x1)]
        out[pno] = hs
    doc.close()
    return out


def pdf_words(path):
    doc = pymupdf.open(path)
    out = []
    for pno, page in enumerate(doc):
        chars, _, _ = _chars(page, [])
        rows = build_rows(chars, pno)
        for r in rows:
            for w in r.words:
                out.append(WordPos(pno, w.text, w.x0, w.x1, r.baseline, r, w))
    n = len(doc)
    doc.close()
    return out, n


def _norm(t):
    # bullet glyphs differ by font encoding between producers: compare them as one token
    if len(t) == 1 and (0xE000 <= ord(t) <= 0xF8FF or t in BULLETS or t == "\ufffd"):
        return "\u2022"
    return t.replace("\u00ad", "").replace("‐", "-").replace("‑", "-").strip()


def reading_order(words, regions):
    """Sort words in reading order: top to bottom, but within each two-column region the left
    column first. Lines inside a region are split at the gutter; a line with a word straddling
    the gutter is full width."""
    rows = {}
    for w in words:
        rows.setdefault(id(w.row), []).append(w)
    side = {}
    for key, ws in rows.items():
        w0 = ws[0]
        for (pg, y0, y1, mid) in regions:
            if w0.page == pg and y0 - 25 <= w0.base <= y1 + 25:
                if not any(w.x0 < mid < w.x1 for w in ws):
                    for w in ws:
                        side[id(w)] = (y0, 0 if (w.x0 + w.x1) / 2 < mid else 1)
                break

    def k(w):
        s_ = side.get(id(w))
        if s_ is not None:
            return (w.page, s_[0], s_[1], w.base, w.x0)
        return (w.page, w.base, -1, 0, w.x0)
    return sorted(words, key=k)


def match(src, out):
    a = [_norm(w.text) for w in src]
    b = [_norm(w.text) for w in out]
    sm = difflib.SequenceMatcher(None, a, b, autojunk=False)
    matches, missing, extra = [], [], []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            for k in range(i2 - i1):
                matches.append(Match(src[i1 + k], out[j1 + k]))
        else:
            missing.extend(src[i1:i2])
            extra.extend(out[j1:j2])
            # words split/merged differently (e.g. "co-" + "operate"): pair by position when 1:1
            if tag == "replace" and i2 - i1 == j2 - j1:
                for k in range(i2 - i1):
                    if _norm(src[i1 + k].text).replace("-", "") == _norm(out[j1 + k].text).replace("-", ""):
                        matches.append(Match(src[i1 + k], out[j1 + k]))
    return matches, sm.ratio(), missing, extra


def _gray(page, dpi):
    pix = page.get_pixmap(dpi=dpi, colorspace=pymupdf.csGRAY, alpha=False)
    return Image.frombytes("L", (pix.width, pix.height), pix.samples)


def pixel_compare(src_pdf, out_pdf, report_dir=None, dpi=60):
    s, o = pymupdf.open(src_pdf), pymupdf.open(out_pdf)
    scores, images = [], []
    for i in range(len(s)):
        a = _gray(s[i], dpi)
        if i < len(o):
            b = _gray(o[i], dpi)
            if b.size != a.size:
                b = b.resize(a.size)
        else:
            b = Image.new("L", a.size, 255)
        A = np.asarray(a.filter(ImageFilter.BoxBlur(1)), dtype=np.int16)
        B = np.asarray(b.filter(ImageFilter.BoxBlur(1)), dtype=np.int16)
        ink = (A < 200) | (B < 200)
        diff = (np.abs(A - B) > 60) & ink
        n = int(ink.sum())
        scores.append(1.0 - (int(diff.sum()) / n) if n else 1.0)
        path = None
        if report_dir:
            Araw, Braw = np.asarray(a), np.asarray(b)
            rgb = np.full(Araw.shape + (3,), 255, np.uint8)
            sa, sb = Araw < 160, Braw < 160
            rgb[sa & ~sb] = (220, 40, 40)     # only in the PDF
            rgb[sb & ~sa] = (30, 90, 230)     # only in the Word file
            rgb[sa & sb] = (40, 40, 40)
            ov = Image.fromarray(rgb)
            w, h = a.size
            sheet = Image.new("RGB", (w * 3 + 40, h + 20), (235, 235, 235))
            sheet.paste(a.convert("RGB"), (10, 10))
            sheet.paste(b.convert("RGB"), (w + 20, 10))
            sheet.paste(ov, (2 * w + 30, 10))
            path = os.path.join(report_dir, f"page_{i + 1:03d}.png")
            sheet.save(path)
        images.append(path)
    s.close()
    o.close()
    return scores, images


def verify(src_pdf, out_pdf, pages, report_dir=None, pixels=True, regions=()):
    src = src_words(pages)
    out, n_out = pdf_words(out_pdf)
    if regions:
        src = reading_order(src, regions)
        out = reading_order(out, regions)
    matches, ratio, missing, extra = match(src, out)
    per = {p.index: PageScore(p.index) for p in pages}
    for w in src:
        per[w.page].words += 1
    dys = {i: [] for i in per}
    for m in matches:
        ps = per[m.src.page]
        ps.matched += 1
        if m.same_page:
            dys[m.src.page].append(abs(m.dy))
            if abs(m.dx) <= TOL and abs(m.dy) <= TOL and abs(m.dx1) <= TOL + 0.5:
                ps.placed += 1
    for i, ps in per.items():
        if dys[i]:
            ps.max_dy = max(dys[i])
            ps.mean_dy = statistics.mean(dys[i])
    if pixels:
        scores, images = pixel_compare(src_pdf, out_pdf, report_dir)
        for i, ps in per.items():
            ps.pixel = scores[i]
            ps.image = images[i]
    return Result([per[i] for i in sorted(per)], matches, ratio, len(pages), n_out, missing, extra,
                  pdf_hlines(out_pdf), out)
