"""Read a PDF into a page model: characters grouped into rows/words/segments, ruled tables,
simple shapes (lines, boxes) and figures (images and complex vector art, rendered to PNG)."""
from __future__ import annotations

import statistics
import unicodedata
from dataclasses import dataclass, field

import pymupdf

from . import fonts

BULLETS = set("\u2022\u25cf\u25cb\u25e6\u25aa\u25a0\u25a1\u25ab\u25c6\u25c7\u25ba\u25b8\u25b9\u2023\u2043\u2013-*\u2713\u2714\u27a2\u27a4\u2192")
# Symbol / Wingdings bullet glyphs as Word writes them (Private Use Area code points)
BULLETS |= {chr(c) for c in (0xF0B7, 0xF0A7, 0xF076, 0xF0D8, 0xF0FC, 0xF0A8, 0xF06E, 0xF0E0)}


def hexcolor(c) -> str:
    if c is None:
        return None
    if isinstance(c, int):
        return f"{c:06X}"
    if isinstance(c, (tuple, list)):
        if len(c) == 1:
            c = (c[0],) * 3
        if len(c) == 4:  # CMYK
            k = c[3]
            c = tuple((1 - x) * (1 - k) for x in c[:3])
        return "".join(f"{max(0, min(255, round(v * 255))):02X}" for v in c[:3])
    return "000000"


@dataclass(eq=False)
class Char:
    c: str
    x0: float
    y0: float
    x1: float
    y1: float
    oy: float
    size: float
    family: str
    bold: bool
    italic: bool
    color: str
    font: fonts.FontInfo
    raw_font: str
    sup: int = 0           # 1 superscript, -1 subscript
    underline: bool = False
    strike: bool = False
    link: str | None = None

    @property
    def cx(self):
        return (self.x0 + self.x1) / 2

    @property
    def cy(self):
        return (self.y0 + self.y1) / 2

    def style(self):
        return (self.family, self.bold, self.italic, round(self.size * 2) / 2, self.color,
                self.sup, self.underline, self.strike, self.link)


@dataclass(eq=False)
class Word:
    chars: list

    @property
    def text(self):
        return "".join(c.c for c in self.chars)

    @property
    def x0(self):
        return self.chars[0].x0

    @property
    def x1(self):
        return self.chars[-1].x1


@dataclass(eq=False)
class Segment:
    words: list

    @property
    def x0(self):
        return self.words[0].x0

    @property
    def x1(self):
        return self.words[-1].x1

    @property
    def text(self):
        return " ".join(w.text for w in self.words)


@dataclass(eq=False)
class Row:
    page: int
    chars: list
    baseline: float
    size: float
    words: list = field(default_factory=list)
    segments: list = field(default_factory=list)
    para: object = None
    region: str = "flow"

    @property
    def x0(self):
        return self.words[0].x0

    @property
    def x1(self):
        return self.words[-1].x1

    @property
    def y0(self):
        return min(c.y0 for c in self.chars)

    @property
    def y1(self):
        return max(c.y1 for c in self.chars)

    @property
    def text(self):
        return "\t".join(s.text for s in self.segments)

    def main_char(self):
        """The most common style in the row, as a representative char."""
        counts = {}
        for c in self.chars:
            k = c.style()
            counts[k] = counts.get(k, (0, c))
            counts[k] = (counts[k][0] + 1, c)
        return max(counts.values(), key=lambda t: t[0])[1]


@dataclass
class Line:
    x0: float
    y0: float
    x1: float
    y1: float
    width: float
    color: str

    @property
    def horizontal(self):
        return abs(self.y1 - self.y0) < 0.5

    @property
    def vertical(self):
        return abs(self.x1 - self.x0) < 0.5


@dataclass
class Box:
    rect: pymupdf.Rect
    fill: str | None
    stroke: str | None
    width: float
    radius: float = 0.0


@dataclass
class Figure:
    rect: pymupdf.Rect
    png: bytes
    absorbed: bool


@dataclass
class Table:
    bbox: pymupdf.Rect
    xs: list
    ys: list
    cells: list                 # (r0, c0, r1, c1) grid spans, r1/c1 exclusive
    cell_rows: dict             # (r0, c0) -> list[Row]
    borders: dict               # (r0, c0) -> {"top"/"left"/"bottom"/"right": (width, color) | None}
    shading: dict               # (r0, c0) -> hex
    para: object = None


@dataclass
class PageModel:
    index: int
    width: float
    height: float
    rows: list
    tables: list
    figures: list
    lines: list
    boxes: list
    unknown_chars: int = 0


# ---------------------------------------------------------------- text

def _chars(page, links):
    flags = pymupdf.TEXT_PRESERVE_WHITESPACE | pymupdf.TEXT_MEDIABOX_CLIP
    raw = page.get_text("rawdict", flags=flags)
    chars, rotated, unknown = [], [], 0
    for b in raw["blocks"]:
        if b.get("type") != 0:
            continue
        for ln in b["lines"]:
            dx, dy = ln["dir"]
            horizontal = abs(dy) < 1e-3 and dx > 0
            for sp in ln["spans"]:
                if sp.get("alpha", 255) == 0:
                    continue
                if not horizontal:
                    rotated.append(pymupdf.Rect(sp["bbox"]))
                    continue
                info = fonts.resolve(sp["font"], sp["flags"])
                size = sp["size"]
                color = hexcolor(sp["color"])
                for ch in sp["chars"]:
                    c = ch["c"]
                    if not c:
                        continue
                    if c == "\ufffd":
                        # symbol-font bullets often lack a Unicode mapping
                        lf = sp["font"].lower()
                        if "symbol" in lf:
                            c = chr(0xF0B7)
                        elif "wingding" in lf:
                            c = chr(0xF0A7)
                        else:
                            unknown += 1
                    if "\ufb00" <= c <= "\ufb06":
                        c = unicodedata.normalize("NFKC", c)
                    x0, y0, x1, y1 = ch["bbox"]
                    if x1 - x0 <= 0 and not c.isspace():
                        x1 = x0 + 0.01
                    chars.append(Char(c, x0, y0, x1, y1, ch["origin"][1], size, info.family,
                                      info.bold, info.italic, color, info, sp["font"],
                                      sup=1 if sp["flags"] & 1 else 0))
    for lk in links:
        r = lk["from"]
        for c in chars:
            if r.x0 - 0.5 <= c.cx <= r.x1 + 0.5 and r.y0 - 0.5 <= c.cy <= r.y1 + 0.5:
                c.link = lk["uri"]
    return chars, rotated, unknown


def _dedupe_fake_bold(chars):
    """Text drawn twice with a tiny offset is a fake-bold effect: keep one copy, mark it bold."""
    out, seen = [], {}
    for c in chars:
        key = (c.c, round(c.oy))
        prev = seen.get(key)
        hit = None
        if prev and not c.c.isspace():
            for p in prev:
                if abs(p.x0 - c.x0) < 0.6 and abs(p.oy - c.oy) < 0.6:
                    hit = p
                    break
        if hit:
            hit.bold = True
            continue
        seen.setdefault(key, []).append(c)
        out.append(c)
    return out


def build_rows(chars, page_index, region="flow"):
    """Group characters into visual rows (shared baseline), then words and tab-separated segments."""
    chars = sorted(chars, key=lambda c: (round(c.oy, 1), c.x0))
    rows: list[Row] = []
    for c in chars:
        placed = False
        for r in reversed(rows[-6:]):
            tol = 0.3 * max(r.size, c.size)
            if abs(r.baseline - c.oy) <= tol:
                r.chars.append(c)
                if not c.c.isspace():
                    r.size = max(r.size, c.size)
                placed = True
                break
        if not placed:
            rows.append(Row(page_index, [c], c.oy, c.size if not c.c.isspace() else 0, region=region))
    rows = [r for r in rows if any(not c.c.isspace() for c in r.chars)]
    for r in rows:
        r.size = max(c.size for c in r.chars if not c.c.isspace())
        # baseline of the dominant (largest) text
        big = [c.oy for c in r.chars if not c.c.isspace() and c.size >= r.size - 0.5]
        r.baseline = statistics.median(big)
    rows.sort(key=lambda r: r.baseline)
    rows = _merge_scripts(rows)
    for r in rows:
        _split_words(r)
    return [r for r in rows if r.words]


def _merge_scripts(rows):
    """Fold small raised/lowered text (footnote marks, exponents) into the row it belongs to."""
    out = []
    for r in rows:
        merged = False
        if r.size and len(r.chars) <= 12:
            for o in out[-3:] + []:
                if r.size <= 0.85 * o.size and o.y0 - 1 <= (min(c.y0 for c in r.chars) + max(c.y1 for c in r.chars)) / 2 <= o.y1 + 1:
                    xs0 = min(c.x0 for c in o.chars) - o.size
                    xs1 = max(c.x1 for c in o.chars) + o.size
                    if xs0 <= r.chars[0].x0 <= xs1:
                        for c in r.chars:
                            c.sup = 1 if c.oy < o.baseline - 0.1 * o.size else (-1 if c.oy > o.baseline + 0.1 * o.size else c.sup)
                        o.chars.extend(r.chars)
                        merged = True
                        break
        if not merged:
            out.append(r)
    return out


def _split_words(row: Row):
    row.chars.sort(key=lambda c: c.x0)
    words, cur, prev = [], [], None
    for c in row.chars:
        if c.c.isspace():
            if cur:
                words.append(Word(cur))
                cur = []
            prev = c
            continue
        if cur and prev is not None and not prev.c.isspace():
            gap = c.x0 - prev.x1
            if gap > 0.12 * max(c.size, prev.size):
                words.append(Word(cur))
                cur = []
        cur.append(c)
        prev = c
    if cur:
        words.append(Word(cur))
    row.words = words
    if not words:
        return
    gaps = [words[i + 1].x0 - words[i].x1 for i in range(len(words) - 1)]
    spaces = [c.x1 - c.x0 for c in row.chars if c.c == " " and c.x1 - c.x0 > 0.05 * c.size]
    natural = statistics.median(spaces) if spaces else 0.25 * row.size
    # evenly stretched gaps are justified text, not columns
    uniform = len(gaps) >= 3 and max(gaps) <= 1.35 * min(gaps) + 0.5
    segs, cur = [], [words[0]]
    for i, g in enumerate(gaps):
        size = row.size
        big = not uniform and g > max(0.9 * size, 3.2 * natural)
        bullet_gap = i == 0 and len(words[0].chars) <= 3 and _is_marker(words[0].text) and g > 0.45 * size
        if big or bullet_gap:
            segs.append(Segment(cur))
            cur = []
        cur.append(words[i + 1])
    segs.append(Segment(cur))
    row.segments = segs


def _is_marker(t: str) -> bool:
    import re
    if len(t) == 1 and t in BULLETS:
        return True
    return bool(re.fullmatch(r"(\(?\d{1,3}[.)]|\(?[a-zA-Z][.)]|\(?[ivxlcIVXLC]{1,5}[.)]|\d{1,2}(\.\d{1,2}){1,3}\.?)", t))


def _bullet_marks(chars, marks):
    """Small drawn dots/squares just left of a line of text are list bullets: make them characters."""
    leftover = []
    for r, glyph, color in marks:
        cy = (r.y0 + r.y1) / 2
        right = [c for c in chars if not c.c.isspace() and c.y0 <= cy <= c.y1 and 0 <= c.x0 - r.x1 < 40]
        if not right:
            leftover.append(r)
            continue
        t = min(right, key=lambda c: c.x0)
        chars.append(Char(glyph, r.x0, t.y0, r.x1 + 0.5, t.y1, t.oy, t.size, t.family, False, False,
                          hexcolor(color) if not isinstance(color, str) else color, t.font, t.raw_font))
    return chars, leftover


# ---------------------------------------------------------------- graphics

def _paths(page):
    lines, boxes, complex_rects, marks = [], [], [], []
    for p in page.get_drawings():
        fill = hexcolor(p.get("fill")) if p.get("fill") is not None else None
        stroke = hexcolor(p.get("color")) if p.get("color") is not None else None
        if p["type"] == "f":
            stroke = None
        elif p["type"] == "s":
            fill = None
        if (p.get("fill_opacity") or 1) < 0.05:
            fill = None
        if (p.get("stroke_opacity") or 1) < 0.05:
            stroke = None
        width = p.get("width") or 0
        if fill is None and stroke is None:
            continue
        if fill == "FFFFFF" and stroke in (None, "FFFFFF"):
            continue
        items = p["items"]
        kinds = {it[0] for it in items}
        simple = kinds <= {"re", "l", "qu"}
        prims_l, prims_b = [], []
        if simple:
            for it in items:
                if it[0] == "re" or it[0] == "qu":
                    r = pymupdf.Rect(it[1]) if it[0] == "re" else it[1].rect
                    if it[0] == "qu" and not it[1].is_rectangular:
                        simple = False
                        break
                    if fill and (r.height <= 2.0 or r.width <= 2.0):
                        if r.height <= r.width:
                            y = (r.y0 + r.y1) / 2
                            prims_l.append(Line(r.x0, y, r.x1, y, max(r.height, 0.25), fill))
                        else:
                            x = (r.x0 + r.x1) / 2
                            prims_l.append(Line(x, r.y0, x, r.y1, max(r.width, 0.25), fill))
                        if stroke:
                            prims_b.append(Box(r, None, stroke, width))
                    else:
                        prims_b.append(Box(r, fill, stroke, width))
                else:
                    a, b = it[1], it[2]
                    if abs(a.x - b.x) < 0.5 or abs(a.y - b.y) < 0.5:
                        if stroke:
                            prims_l.append(Line(min(a.x, b.x), min(a.y, b.y), max(a.x, b.x), max(a.y, b.y),
                                                max(width, 0.25), stroke))
                    else:
                        simple = False
                        break
            # a closed path of 4 axis-aligned lines with a fill is a box
            if simple and fill and not prims_b and len(prims_l) >= 3 and all(it[0] == "l" for it in items):
                r = p["rect"]
                prims_b.append(Box(pymupdf.Rect(r), fill, stroke, width))
                prims_l = []
        if not simple:
            r = pymupdf.Rect(p["rect"])
            nc = sum(1 for it in items if it[0] == "c")
            straight = all(it[0] == "c" or (it[0] == "l" and (abs(it[1].x - it[2].x) < 0.5 or abs(it[1].y - it[2].y) < 0.5))
                           for it in items)
            if straight and nc in (4, 8, 12, 16, 24, 32) and r.width > 10 and r.height > 10:
                rad = 0.0
                for it in items:
                    if it[0] == "l" and abs(it[1].y - it[2].y) < 0.5 and abs(it[1].y - r.y0) < 1:
                        rad = max(rad, min(it[1].x, it[2].x) - r.x0)
                rad = min(rad or min(r.width, r.height) * 0.1, min(r.width, r.height) / 2)
                boxes.append(Box(r, fill, stroke, width, radius=rad))
            elif kinds == {"c"} and r.width < 8 and r.height < 8 and abs(r.width - r.height) < 1:
                marks.append((r, "\u2022" if fill else "\u25e6", fill or stroke))
            else:
                complex_rects.append(r)
            continue
        for b in prims_b:
            rr = b.rect
            if b.fill and not b.stroke and rr.width < 7 and abs(rr.width - rr.height) < 0.6:
                marks.append((rr, "\u25aa", b.fill))
            else:
                boxes.append(b)
        lines.extend(prims_l)
    return lines, boxes, complex_rects, marks


def _union_regions(rects, pad=3.0):
    regions = [pymupdf.Rect(r) for r in rects if not r.is_empty]
    changed = True
    while changed:
        changed = False
        out = []
        while regions:
            r = regions.pop()
            grown = pymupdf.Rect(r.x0 - pad, r.y0 - pad, r.x1 + pad, r.y1 + pad)
            i = 0
            while i < len(regions):
                if grown.intersects(regions[i]):
                    r |= regions.pop(i)
                    grown = pymupdf.Rect(r.x0 - pad, r.y0 - pad, r.x1 + pad, r.y1 + pad)
                    changed = True
                else:
                    i += 1
            out.append(r)
        regions = out
    return regions


def _text_free_page(doc, index):
    tmp = pymupdf.open()
    tmp.insert_pdf(doc, from_page=index, to_page=index)
    p = tmp[0]
    p.add_redact_annot(p.rect)
    p.apply_redactions(images=0, graphics=0, text=0)
    return tmp


def _render(page, rect, dpi=220):
    pix = page.get_pixmap(clip=rect, dpi=dpi, alpha=False)
    return pix.tobytes("png")


# ---------------------------------------------------------------- tables

def _covered(lines, x0, y0, x1, y1, tol=1.6):
    """Fraction of the segment (x0,y0)-(x1,y1) covered by drawn lines, and the line style."""
    horizontal = abs(y1 - y0) < abs(x1 - x0)
    length = (x1 - x0) if horizontal else (y1 - y0)
    if length <= 0:
        return 0.0, None
    spans, style = [], None
    for ln in lines:
        if horizontal and ln.horizontal and abs(ln.y0 - y0) <= tol:
            a, b = max(ln.x0, x0), min(ln.x1, x1)
        elif not horizontal and ln.vertical and abs(ln.x0 - x0) <= tol:
            a, b = max(ln.y0, y0), min(ln.y1, y1)
        else:
            continue
        if b > a:
            spans.append((a, b))
            style = (ln.width, ln.color)
    spans.sort()
    tot, end = 0.0, None
    for a, b in spans:
        if end is None or a > end:
            tot += b - a
            end = b
        elif b > end:
            tot += b - end
            end = b
    return tot / length, style


def _cluster(vals, tol=1.2):
    out = []
    for v in sorted(vals):
        if out and v - out[-1][-1] <= tol:
            out[-1].append(v)
        else:
            out.append([v])
    return [sum(g) / len(g) for g in out]


def _tables(page, lines, boxes):
    edges = list(lines)
    for b in boxes:
        if b.stroke:
            r, w, c = b.rect, b.width or 0.5, b.stroke
            edges += [Line(r.x0, r.y0, r.x1, r.y0, w, c), Line(r.x0, r.y1, r.x1, r.y1, w, c),
                      Line(r.x0, r.y0, r.x0, r.y1, w, c), Line(r.x1, r.y0, r.x1, r.y1, w, c)]
    try:
        found = page.find_tables(strategy="lines").tables
    except Exception:
        return [], edges
    tables = []
    for t in found:
        cells = [c for c in t.cells if c]
        if not cells:
            continue
        xs = _cluster([c[0] for c in cells] + [c[2] for c in cells])
        ys = _cluster([c[1] for c in cells] + [c[3] for c in cells])
        bb = pymupdf.Rect(xs[0], ys[0], xs[-1], ys[-1])
        # grid lines must be real rulings; fill edges (e.g. shaded cell insets) are not columns
        vl = [ln for ln in edges if ln.vertical and ln.y1 - ln.y0 > 2 and bb.x0 - 2 <= ln.x0 <= bb.x1 + 2
              and ln.y1 >= bb.y0 - 2 and ln.y0 <= bb.y1 + 2]
        hl = [ln for ln in edges if ln.horizontal and ln.x1 - ln.x0 > 2 and bb.y0 - 2 <= ln.y0 <= bb.y1 + 2
              and ln.x1 >= bb.x0 - 2 and ln.x0 <= bb.x1 + 2]
        xs = [x for i, x in enumerate(xs) if i in (0, len(xs) - 1) or any(abs(ln.x0 - x) < 1.2 for ln in vl)]
        ys = [y for i, y in enumerate(ys) if i in (0, len(ys) - 1) or any(abs(ln.y0 - y) < 1.2 for ln in hl)]
        if len(xs) < 3 or len(ys) < 2:
            continue  # one column: a box, not a table
        interior = xs[1:-1]
        ruled = 0
        for x in interior:
            # only where some cell actually has an edge at x (merged cells have none)
            spans = [(c[1], c[3]) for c in cells if abs(c[0] - x) < 1.2 or abs(c[2] - x) < 1.2]
            tot = sum(b - a for a, b in spans)
            got = sum(_covered(edges, x, a, x, b)[0] * (b - a) for a, b in spans)
            if tot > 0 and got / tot >= 0.6:
                ruled += 1
        if ruled < max(1, (len(interior) + 1) // 2):
            continue  # no real vertical rulings: leave it to tab-stop layout

        def idx(vals, v):
            return min(range(len(vals)), key=lambda i: abs(vals[i] - v))

        spans, seen = [], set()
        for c in cells:
            c0, c1 = idx(xs, c[0]), idx(xs, c[2])
            r0, r1 = idx(ys, c[1]), idx(ys, c[3])
            if c1 <= c0 or r1 <= r0 or (r0, c0) in seen:
                continue
            seen.add((r0, c0))
            spans.append((r0, c0, r1, c1))
        # fill any grid holes with single cells so the grid is complete
        occupied = set()
        for r0, c0, r1, c1 in spans:
            for r in range(r0, r1):
                for c in range(c0, c1):
                    occupied.add((r, c))
        for r in range(len(ys) - 1):
            for c in range(len(xs) - 1):
                if (r, c) not in occupied:
                    spans.append((r, c, r + 1, c + 1))
        borders, shading = {}, {}
        for r0, c0, r1, c1 in spans:
            x0, x1, y0, y1 = xs[c0], xs[c1], ys[r0], ys[r1]
            b = {}
            for side, seg in (("top", (x0, y0, x1, y0)), ("bottom", (x0, y1, x1, y1)),
                              ("left", (x0, y0, x0, y1)), ("right", (x1, y0, x1, y1))):
                cov, style = _covered(edges, *seg)
                b[side] = style if cov >= 0.6 else None
            borders[(r0, c0)] = b
            cell = pymupdf.Rect(x0, y0, x1, y1)
            for bx in boxes:
                if bx.fill and bx.fill != "FFFFFF":
                    inter = pymupdf.Rect(bx.rect) & cell
                    if not inter.is_empty and inter.get_area() >= 0.8 * cell.get_area():
                        shading[(r0, c0)] = bx.fill
        tables.append(Table(bb, xs, ys, sorted(spans), {}, borders, shading))
    return tables, edges


# ---------------------------------------------------------------- page

class PdfError(Exception):
    pass


def extract(path: str, password: str | None = None):
    try:
        doc = pymupdf.open(path)
    except Exception as e:
        raise PdfError(f"cannot open {path}: {e}") from e
    if doc.needs_pass:
        if not password or not doc.authenticate(password):
            raise PdfError("this PDF is password-protected; pass the password with --password")
    if doc.page_count == 0:
        raise PdfError("this PDF has no pages")
    pages = []
    for pno, page in enumerate(doc):
        links = [lk for lk in page.get_links() if lk.get("kind") == pymupdf.LINK_URI and lk.get("uri")]
        chars, rotated, unknown = _chars(page, links)
        chars = _dedupe_fake_bold(chars)
        lines, boxes, complex_rects, marks = _paths(page)
        chars, leftover = _bullet_marks(chars, marks)
        complex_rects += leftover

        # underline / strike-through: thin horizontal rules hugging text
        keep = []
        for ln in lines:
            used = False
            if ln.horizontal and ln.width <= 2.0:
                hits = [c for c in chars if not c.c.isspace() and c.x1 > ln.x0 - 0.5 and c.x0 < ln.x1 + 0.5]
                under = [c for c in hits if c.oy - 0.05 * c.size <= ln.y0 <= c.oy + 0.3 * c.size]
                strike = [c for c in hits if c.oy - 0.5 * c.size <= ln.y0 <= c.oy - 0.12 * c.size]
                for group, attr in ((under, "underline"), (strike, "strike")):
                    if group:
                        x0, x1 = min(c.x0 for c in group), max(c.x1 for c in group)
                        if x1 - x0 >= 0.8 * (ln.x1 - ln.x0) and ln.x1 - ln.x0 >= 0.6 * (x1 - x0):
                            for c in group:
                                setattr(c, attr, True)
                            # spaces between underlined words are underlined too
                            for c in chars:
                                if c.c.isspace() and x0 < c.cx < x1 and abs(c.oy - group[0].oy) < 1:
                                    setattr(c, attr, True)
                            used = True
                            break
            if not used:
                keep.append(ln)
        lines = keep

        tables, edges = _tables(page, lines, boxes)

        # figures: raster images, complex vector art, rotated text
        img_rects = []
        for info in page.get_image_info():
            r = pymupdf.Rect(info["bbox"]) & page.rect
            if r.width > 2 and r.height > 2:
                img_rects.append(r)
        vec_regions = _union_regions(complex_rects + rotated)
        regions = _union_regions(vec_regions + img_rects)
        figures = []
        textfree = None
        for reg in regions:
            reg = reg & page.rect
            if reg.is_empty or reg.width < 2 or reg.height < 2:
                continue
            inside = [c for c in chars if reg.contains(pymupdf.Point(c.cx, c.cy))]
            raster = any(reg.intersects(r) for r in img_rects)
            has_rotated = any(reg.intersects(r) for r in rotated)
            # absorb text into vector art only when it is label-like (charts, diagrams, rotated text)
            absorb = False
            if inside and (has_rotated or not raster):
                sample_rows = build_rows(list(inside), pno)
                widths = [r.x1 - r.x0 for r in sample_rows]
                long_rows = sum(1 for w in widths if w > 0.6 * reg.width)
                label_like = all(len(r.words) <= 4 for r in sample_rows)
                absorb = has_rotated or (label_like and long_rows <= 1 and reg.get_area() < 0.5 * page.rect.get_area())
            if absorb:
                png = _render(page, reg)
                chars = [c for c in chars if c not in set(inside)]
            else:
                if textfree is None:
                    textfree = _text_free_page(doc, pno)
                png = _render(textfree[0], reg)
            figures.append(Figure(reg, png, absorb))
            # lines/boxes entirely inside the figure are part of it
            lines = [ln for ln in lines if not reg.contains(pymupdf.Rect(ln.x0, ln.y0, ln.x1, ln.y1))]
            boxes = [b for b in boxes if not reg.contains(b.rect)]

        # assign table text, consume table rulings and shading
        for t in tables:
            bb = pymupdf.Rect(t.bbox.x0 - 1.5, t.bbox.y0 - 1.5, t.bbox.x1 + 1.5, t.bbox.y1 + 1.5)
            mine = [c for c in chars if t.bbox.contains(pymupdf.Point(c.cx, c.cy))]
            mine_set = set(mine)
            chars = [c for c in chars if c not in mine_set]
            for (r0, c0, r1, c1) in t.cells:
                cell = pymupdf.Rect(t.xs[c0], t.ys[r0], t.xs[c1], t.ys[r1])
                cc = [c for c in mine if cell.contains(pymupdf.Point(c.cx, c.cy))]
                t.cell_rows[(r0, c0)] = build_rows(cc, pno, region="cell")
            lines = [ln for ln in lines if not bb.contains(pymupdf.Rect(ln.x0, ln.y0, ln.x1, ln.y1))]
            boxes = [b for b in boxes if not (bb.contains(b.rect) and (b.fill is None or b.fill in t.shading.values() or not b.stroke))]

        rows = build_rows(chars, pno)
        pages.append(PageModel(pno, page.rect.width, page.rect.height, rows, tables, figures,
                               lines, boxes, unknown))
    meta = doc.metadata or {}
    doc.close()
    return pages, meta
