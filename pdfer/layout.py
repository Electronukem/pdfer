"""Turn the page model into a document layout a person would have made in Word:
real paragraphs (not one box per line), alignment instead of spaces, tab stops for columns,
real lists, named styles, page margins, headers/footers with page-number fields."""
from __future__ import annotations

import re
import statistics
from collections import Counter
from dataclasses import dataclass, field

from . import fonts
from .extract import BULLETS, Row, _is_marker, build_rows

# common margins in points: 0.5in, 0.625in, 0.75in, 2cm, 0.875in, 2.5cm, 1in, 3cm, 1.25in, 1.5in
NICE = [36.0, 45.0, 54.0, 56.7, 63.0, 70.85, 72.0, 85.05, 90.0, 108.0]
COMMON_MULT = [1.0, 1.08, 1.15, 1.2, 1.5, 2.0]
NUM_RE = re.compile(r"[\$€£¥(+\-–]?\s?[\d.,]+%?\)?")


@dataclass(eq=False)
class Para:
    kind: str                       # text | tabs | list | figure | table
    rows: list = field(default_factory=list)
    page: int = 0
    container: str = "body"         # body | header | footer | cell
    align: str = "left"             # left | center | right | both
    left: float = 0.0
    right: float = 0.0
    first: float = 0.0
    tabs: list = field(default_factory=list)   # [(pos, kind)]
    lead_tab: bool = False
    line_rule: str = "multiple"     # multiple | exact
    line: float | None = None       # None: inherit from style
    gap: float = 0.0                # desired space above, from previous element bottom (pt)
    page_break: bool = False
    style: str = "Normal"
    list_key: tuple | None = None
    list_num: int | None = None
    num_id: int | None = None
    char_spacing: float = 0.0
    figure: object = None
    table: object = None            # TableLayout
    marker: object = None           # list marker Word
    pitch: float | None = None
    list_override: bool = False     # list item needs its own indent instead of the list's
    column: int | None = None       # 0/1 inside a two-column region
    region: object = None           # ColumnRegion
    id: int = 0
    # geometry used for gaps and verification
    top_offset: float = 0.0
    bottom_desc: float = 0.0


@dataclass(eq=False)
class CellLayout:
    r0: int
    c0: int
    r1: int
    c1: int
    paras: list
    valign: str = "top"
    borders: dict = field(default_factory=dict)
    shade: str | None = None
    y0: float = 0.0
    y1: float = 0.0


@dataclass(eq=False)
class TableLayout:
    src: object
    xs: list
    ys: list
    cells: list
    pad_l: float = 5.4
    pad_r: float = 5.4
    indent: float = 0.0
    heights: list = field(default_factory=list)
    style_grid: bool = False
    bottom: float = 0.0


@dataclass
class StyleDef:
    name: str
    family: str
    size: float
    bold: bool = False
    italic: bool = False
    color: str = "000000"
    line: float = 1.0
    before: float = 0.0
    after: float = 0.0
    contextual: bool = False
    keep_next: bool = False
    based_on: str | None = "Normal"


@dataclass(eq=False)
class ColumnRegion:
    page: int
    y0: float
    y1: float
    left: tuple       # (x0, x1) of the left column text
    right: tuple      # (x0, x1) of the right column text
    top_ref: float = 0.0


@dataclass
class Anchor:
    page: int
    kind: str          # line | box | figure
    obj: object


@dataclass
class DocLayout:
    page_w: float
    page_h: float
    ml: float
    mr: float
    mt: float
    mb: float
    header_dist: float
    footer_dist: float
    body: list
    header: list
    footer: list
    anchors: list
    styles: dict
    meta: dict
    mode: str
    notes: list
    kern: bool = False


# ------------------------------------------------------------------ helpers

def _snap(v, tol, down_only=False):
    best = None
    for n in NICE:
        d = v - n
        if down_only and d < -0.01:
            continue
        if abs(d) <= tol and (best is None or abs(d) < abs(v - best)):
            best = n
    return best if best is not None else v


def _row_font(row: Row):
    big = [c for c in row.chars if not c.c.isspace() and c.size >= row.size - 0.5]
    return big[0].font if big else row.chars[0].font


def _all_bold(row):
    cs = [c for c in row.chars if not c.c.isspace()]
    return sum(c.bold for c in cs) >= 0.95 * len(cs)


def _para_chars(p):
    for r in p.rows:
        for c in r.chars:
            if not c.c.isspace():
                yield c


def _space_w(row):
    sp = [c.x1 - c.x0 for c in row.chars if c.c == " " and c.x1 > c.x0]
    return statistics.median(sp) if sp else 0.25 * row.size


def _row_align(row, start, L, R):
    C = (L + R) / 2
    if abs(start - L) < 1.5:
        return "left"
    if abs((start + row.x1) / 2 - C) < 2.0:
        return "center"
    if abs(row.x1 - R) < 1.5 and start > C:
        return "right"
    return "left"


def _row_start(p, row):
    if p.kind == "list" and row is p.rows[0]:
        return _list_text_x(row)
    return row.x0


def _list_text_x(row):
    if len(row.segments) >= 2:
        return row.segments[1].x0
    return row.words[1].x0 if len(row.words) > 1 else row.x1


def _classify(row):
    w0 = row.words[0].text
    if len(row.words) >= 2 and _is_marker(w0):
        is_glyph = len(w0) == 1 and w0 in BULLETS
        ambiguous = w0 in ("-", "–", "*") or not is_glyph
        if len(row.segments) >= 2 and len(row.segments[0].words) == 1:
            return "list"
        if is_glyph and not ambiguous:
            return "list"
    if len(row.segments) >= 2:
        return "tabs"
    return "text"


# ------------------------------------------------------------------ grouping

def _continues(p, row, L, R):
    last = p.rows[-1]
    if abs(row.size - last.size) > 0.6:
        return False
    if _all_bold(row) != _all_bold(last) and len(row.words) > 0:
        return False
    dy = row.baseline - last.baseline
    if dy <= 0.5 * row.size or dy > 2.6 * row.size:
        return False
    if len(p.rows) >= 2:
        pitch = p.rows[-1].baseline - p.rows[-2].baseline
        if abs(dy - pitch) > max(1.0, 0.1 * row.size):
            return False
    start = _row_start(p, last)
    al = _row_align(last, start, L, R)
    fw = row.words[0].x1 - row.words[0].x0
    sp = _space_w(last)
    if al == "left":
        wrapped = last.x1 + sp + fw > R - 0.6
    else:
        wrapped = (last.x1 - start) + sp + fw > (R - L) - 0.6
    if not wrapped:
        return False
    # horizontal consistency
    if p.kind == "list":
        return abs(row.x0 - _list_text_x(p.rows[0])) < 1.6 or al != "left"
    if al == "center":
        return abs((row.x0 + row.x1) / 2 - (start + last.x1) / 2) < 2.5
    if len(p.rows) >= 2:
        return abs(row.x0 - last.x0) < 1.6 or al == "right"
    return L - 1 <= row.x0 <= last.x0 + 40


def _tab_votes(tab_rows):
    edges = []
    for r in tab_rows:
        for s in r.segments:
            edges.append((r, s))

    def vote(row, seg):
        lv = sum(1 for r, s in edges if r is not row and abs(s.x0 - seg.x0) < 1.0)
        rv = sum(1 for r, s in edges if r is not row and abs(s.x1 - seg.x1) < 1.0)
        cv = sum(1 for r, s in edges if r is not row and abs((s.x0 + s.x1) / 2 - (seg.x0 + seg.x1) / 2) < 1.0)
        numeric = bool(NUM_RE.fullmatch(seg.text.strip()))
        if rv > lv and rv >= cv:
            return "right"
        if cv > lv and cv > rv:
            return "center"
        if lv > rv:
            return "left"
        return "right" if numeric else "left"
    return vote


def group_rows(rows, L, R, container="body"):
    """Group visual rows into paragraphs within the text column [L, R]."""
    paras: list[Para] = []
    cur = None
    for row in sorted(rows, key=lambda r: r.baseline):
        kind = _classify(row)
        if cur is not None and kind == "text" and cur.kind in ("text", "list") and _continues(cur, row, L, R):
            cur.rows.append(row)
            continue
        cur = Para(kind=kind, rows=[row], page=row.page, container=container)
        paras.append(cur)
    vote = _tab_votes([p.rows[0] for p in paras if p.kind == "tabs"])
    for p in paras:
        _finalize(p, L, R, vote)
    return paras


def _finalize(p, L, R, vote):
    rows = p.rows
    C = (L + R) / 2
    for r in rows:
        r.para = p
    if p.kind == "tabs":
        row = rows[0]
        segs = row.segments
        kinds = [vote(row, s) for s in segs]
        if kinds[0] == "left" and segs[0].x0 - L <= 36:
            p.left = segs[0].x0 - L
            start = 1
        else:
            p.lead_tab = True
            start = 0
        for i in range(start, len(segs)):
            s, k = segs[i], kinds[i]
            pos = {"left": s.x0, "right": s.x1, "center": (s.x0 + s.x1) / 2}[k] - L
            prev_end = (segs[i - 1].x1 - L) if i > 0 else p.left
            if k == "right" and pos - (s.x1 - s.x0) < prev_end + 0.5:
                k, pos = "left", s.x0 - L
            if k == "center" and pos - (s.x1 - s.x0) / 2 < prev_end + 0.5:
                k, pos = "left", s.x0 - L
            p.tabs.append([round(pos, 2), k])
        return
    if p.kind == "list":
        m = rows[0].words[0]
        p.marker = m
        tx = _list_text_x(rows[0])
        p.left = tx - L
        p.first = -(tx - m.x0)
        txt = m.text
        glyph = txt if len(txt) == 1 and txt in BULLETS else None
        mc = m.chars[0]
        if glyph:
            p.list_key = ("bullet", glyph, mc.family, round(m.x0), round(tx))
        else:
            fmt, num = _num_format(txt)
            p.list_key = ("number", fmt, round(m.x0), round(tx))
            p.list_num = num
        if len(rows) >= 2:
            ends = all(abs(r.x1 - R) < 1.2 for r in rows[:-1])
            p.align = "both" if ends and _stretched(rows) else "left"
        p.pitch = statistics.median([rows[i + 1].baseline - rows[i].baseline for i in range(len(rows) - 1)]) if len(rows) > 1 else None
        return
    first = rows[0]
    if len(rows) >= 2:
        body_x = min(r.x0 for r in rows[1:])
        nonlast = rows[:-1]
        ends = all(abs(r.x1 - R) < 1.2 for r in nonlast)
        centered = all(abs((r.x0 + r.x1) / 2 - C) < 2.0 for r in rows) and any(r.x0 > L + 2 for r in rows)
        if centered:
            p.align = "center"
        elif ends and abs(rows[-1].x1 - R) < 1.2 and any(abs(r.x0 - body_x) > 2 for r in rows[1:]):
            p.align = "right"
        elif ends and (_stretched(rows) or len(nonlast) >= 2):
            p.align = "both"
        else:
            p.align = "left"
        p.pitch = statistics.median([rows[i + 1].baseline - rows[i].baseline for i in range(len(rows) - 1)])
    else:
        body_x = first.x0
        cx = (first.x0 + first.x1) / 2
        if abs(cx - C) < 2.5 and first.x0 > L + 3:
            p.align = "center"
        elif abs(first.x1 - R) < 1.5 and first.x0 > C:
            p.align = "right"
        else:
            p.align = "left"
    if p.align in ("left", "both"):
        p.left = body_x - L
        p.first = first.x0 - body_x
    elif p.align == "center":
        off = statistics.mean([(r.x0 + r.x1) / 2 for r in rows]) - C
        if abs(off) > 1.0:
            p.left, p.right = max(0.0, 2 * off), max(0.0, -2 * off)
    elif p.align == "right":
        p.right = R - max(r.x1 for r in rows)
        if abs(p.right) < 0.75:
            p.right = 0.0
    if abs(p.left) < 0.6:
        p.left = 0.0
    if abs(p.first) < 0.6:
        p.first = 0.0


def _stretched(rows):
    """Justified lines have word gaps wider than the last (natural) line."""
    def gaps(r):
        return [r.words[i + 1].x0 - r.words[i].x1 for i in range(len(r.words) - 1)]
    last = gaps(rows[-1])
    natural = statistics.median(last) if last else _space_w(rows[-1])
    first = gaps(rows[0])
    return bool(first) and statistics.mean(first) > 1.12 * natural


def _num_format(t):
    core = t.strip("()")
    pre = "(" if t.startswith("(") else ""
    suf = t[-1] if t[-1] in ".)" else ""
    core = core.rstrip(".)")
    if core.isdigit():
        return (pre + "%1" + suf, "decimal"), int(core)
    if re.fullmatch(r"[ivxlc]+", core):
        return (pre + "%1" + suf, "lowerRoman"), _roman(core)
    if re.fullmatch(r"[IVXLC]+", core) and len(core) > 1 or core in ("I",):
        return (pre + "%1" + suf, "upperRoman"), _roman(core.lower())
    if re.fullmatch(r"[a-z]", core):
        return (pre + "%1" + suf, "lowerLetter"), ord(core) - 96
    if re.fullmatch(r"[A-Z]", core):
        return (pre + "%1" + suf, "upperLetter"), ord(core) - 64
    return (t, "literal"), None


def _roman(s):
    vals = {"i": 1, "v": 5, "x": 10, "l": 50, "c": 100}
    tot = 0
    for i, ch in enumerate(s):
        v = vals[ch]
        tot += -v if i + 1 < len(s) and vals[s[i + 1]] > v else v
    return tot


# ------------------------------------------------------------------ document

def _detect_running(pages):
    """Rows repeated near the top/bottom of most pages become the header/footer."""
    if len(pages) < 2:
        return set(), set()
    H = pages[0].height
    seen = {}
    for pg in pages:
        for r in pg.rows:
            if r.baseline < 0.12 * H or r.baseline > 0.88 * H:
                key = (round(r.baseline), re.sub(r"\d+", "#", r.text))
                seen.setdefault(key, []).append(r)
    need = max(2, (len(pages) + 1) // 2)
    head, foot = set(), set()
    for (y, _), rs in seen.items():
        if len({r.page for r in rs}) >= need:
            for r in rs:
                (head if y < H / 2 else foot).add(r)
    return head, foot


def build(pages, meta, mode="natural"):
    notes = []
    W, H = pages[0].width, pages[0].height
    if any(abs(p.width - W) > 1 or abs(p.height - H) > 1 for p in pages):
        notes.append("Pages have different sizes; the first page size was used for all pages.")

    head_rows, foot_rows = _detect_running(pages)
    flow_rows = [r for pg in pages for r in pg.rows if r not in head_rows and r not in foot_rows]

    # ---- horizontal margins
    lefts = Counter(round(r.x0 * 2) / 2 for r in flow_rows if len(r.words) >= 3)
    if not lefts:
        lefts = Counter(round(r.x0 * 2) / 2 for r in flow_rows) or Counter({72.0: 1})
    ml = _snap(lefts.most_common(1)[0][0], 0.6)
    ml = min(ml, min((r.x0 for r in flow_rows), default=ml))
    max_x1 = max((r.x1 for r in flow_rows), default=W - ml)
    if W - ml >= max_x1 - 0.3 and (W - ml) - max_x1 < 0.15 * W:
        mr = ml
    else:
        cand = W - max_x1 - 0.3
        mr = _snap(cand, 3.0, down_only=True) if cand > 0 else 0.0
    L, R = ml, W - mr

    # ---- body paragraphs per page
    body = []
    anchors = []
    page_paras = []
    for pg in pages:
        rows = [r for r in pg.rows if r not in head_rows and r not in foot_rows]
        items = []
        region = _detect_columns(rows, L, R, pg.index)
        if region is not None:
            inside = [r for r in rows if region.y0 - 0.5 <= (r.y0 + r.y1) / 2 <= region.y1 + 0.5]
            outside = [r for r in rows if r not in inside]
            chars = [c for r in inside for c in r.chars]
            mid = (region.left[1] + region.right[0]) / 2
            lrows = build_rows([c for c in chars if c.cx < mid], pg.index)
            rrows = build_rows([c for c in chars if c.cx >= mid], pg.index)
            # the page model now holds the split rows, so verification follows the columns too
            pg.rows = [r for r in pg.rows if r not in inside] + lrows + rrows
            rows = outside + lrows + rrows
            paras = group_rows(outside, L, R)
            for col, (crow, (cx0, cx1)) in enumerate(((lrows, (L, region.left[1] + 0.3)),
                                                      (rrows, (region.right[0], R)))):
                for p in group_rows(crow, cx0, cx1):
                    p.column, p.region = col, region
                    items.append(((region.y0, col, p.rows[0].y0), p))
            for p in paras:
                items.append(((p.rows[0].y0, -1, 0), p))
        else:
            for p in group_rows(rows, L, R):
                items.append(((p.rows[0].y0, -1, 0), p))
        for t in pg.tables:
            items.append(((t.bbox.y0, -1, 0), _table_layout(t, L)))
        for f in pg.figures:
            band = [r for r in rows if r.y1 > f.rect.y0 + 1 and r.y0 < f.rect.y1 - 1]
            overlaps_table = any(t.bbox.intersects(f.rect) for t in pg.tables)
            in_region = region is not None and f.rect.y1 > region.y0 and f.rect.y0 < region.y1
            if not band and not overlaps_table and not in_region and f.rect.width <= R - L + 2 and f.rect.height < H - 40:
                fp = Para(kind="figure", figure=f, page=pg.index)
                C = (L + R) / 2
                if abs((f.rect.x0 + f.rect.x1) / 2 - C) < 3:
                    fp.align = "center"
                elif abs(f.rect.x1 - R) < 2 and f.rect.x0 > C:
                    fp.align = "right"
                else:
                    fp.left = max(0.0, f.rect.x0 - L)
                items.append(((f.rect.y0, -1, 0), fp))
            else:
                anchors.append(Anchor(pg.index, "figure", f))
        for ln in pg.lines:
            anchors.append(Anchor(pg.index, "line", ln))
        for b in pg.boxes:
            anchors.append(Anchor(pg.index, "box", b))
        if region is not None:
            # content above the region sorts before it, content below after it
            items = [((k[0], k[1], k[2]) if k[1] >= 0 else
                      ((k[0], -1, 0) if k[0] < region.y0 else (region.y1 + k[0], 2, 0)), e) for k, e in items]
        items.sort(key=lambda t: t[0])
        seq = [it[1] for it in items]
        if not seq:
            seq = [Para(kind="empty", page=pg.index)]
        for e in seq:
            e.page = pg.index
        page_paras.append(seq)

    # ---- list numbering continuity
    _assign_lists(page_paras)

    # ---- styles
    styles = _styles(page_paras)

    # ---- line spacing and geometry
    allp = [p for seq in page_paras for p in seq]
    for p in allp:
        _line_geometry(p, styles)
        if p.kind == "table":
            for cell in p.table.cells:
                for cp in cell.paras:
                    _line_geometry(cp, styles)
                _fit_cell_lines(cell, p.table, styles)

    # ---- header / footer
    header = group_rows(sorted(head_rows, key=lambda r: (r.page, r.baseline)), L, R, "header") if head_rows else []
    footer = group_rows(sorted(foot_rows, key=lambda r: (r.page, r.baseline)), L, R, "footer") if foot_rows else []
    # keep the first page's instance only
    if header:
        p0 = min(p.page for p in header)
        header = [p for p in header if p.page == p0]
    if footer:
        p0 = min(p.page for p in footer)
        footer = [p for p in footer if p.page == p0]
    for p in header + footer:
        p.style = "Header" if p.container == "header" else "Footer"
        _line_geometry(p, styles)

    # ---- vertical margins
    tops, bottoms = [], []
    for seq in page_paras:
        if not seq:
            continue
        tops.append(_top(seq[0]))
        bottoms.append(_bottom(seq[-1]))
    mt = _snap(min(tops), 3.0, down_only=True) if tops else 72.0
    bottom = max(bottoms) if bottoms else H - 72
    # Bottom margin: prefer the top margin's value when every page's content fits above it.
    sym = _snap(max(mt, 54.0), 4.0)
    if H - sym >= bottom - 0.25:
        mb = sym
    else:
        mb = _snap(H - bottom - 0.5, 4.0, down_only=True)
        mb = max(0.0, min(mb, H - bottom - 0.25))
    header_dist = max(0.0, min(_top(p) for p in header)) if header else 36.0
    footer_dist = max(0.0, H - max(_bottom(p) for p in footer)) if footer else 36.0

    # ---- page flow: natural merges paragraphs split by page breaks
    continued = set()
    for i, seq in enumerate(page_paras):
        if i == 0 or not seq:
            continue
        prev = next((s for s in reversed(page_paras[:i]) if s), None)
        if prev is None:
            continue
        first = seq[0]
        if mode == "natural":
            last = prev[-1]
            if (last.kind in ("text", "list") and first.kind == "text" and len(first.rows) >= 1
                    and last.region is None and first.region is None
                    and _continues(last, first.rows[0], L, R) is not False
                    and _page_continuation(last, first, L, R, H, mb)):
                last.rows.extend(first.rows)
                for r in first.rows:
                    r.para = last
                seq.pop(0)
                continued.add(i)
                if not seq:
                    continue
                first = seq[0]
                continue
            if (last.kind == "table" and first.kind == "table" and len(last.table.xs) == len(first.table.xs)
                    and all(abs(a - b) < 1.0 for a, b in zip(last.table.xs, first.table.xs))):
                _join_tables(last.table, first.table)
                seq.pop(0)
                continued.add(i)
                continue
            room = (H - mb) - _bottom(last)
            need = _top(first) - mt + (_bottom(first) - _top(first))
            first.page_break = room > need + 2
        else:
            first.page_break = True

    # ---- gaps
    first_seq = True
    for i, seq in enumerate(page_paras):
        if seq and i in continued:
            # this page opens with the rest of a paragraph or table from the previous page
            prev = next(s for s in reversed(page_paras[:i]) if s)[-1]
            _gaps(seq, _bottom(prev))
        else:
            _gaps(seq, mt)
            if seq and not first_seq:
                seq[0].gap = 0.0   # Word ignores space before at the top of a page
        if seq:
            first_seq = False
    _gaps(header, header_dist)
    if footer:
        _gaps(footer, _top(footer[0]))
    for seq in page_paras:
        for p in seq:
            if p.kind == "table":
                for cell in p.table.cells:
                    _cell_gaps(cell, p.table)

    for seq in page_paras + [header, footer]:
        for i, p in enumerate(seq):
            absorb_negative_gap(seq[i - 1] if i else None, p, styles)
            if p.kind == "table":
                for cell in p.table.cells:
                    for j, cp in enumerate(cell.paras):
                        absorb_negative_gap(cell.paras[j - 1] if j else None, cp, styles)
    for seq in page_paras:
        body.extend(seq)
    for i, p in enumerate(body + header + footer):
        p.id = i
    return DocLayout(W, H, ml, mr, mt, mb, header_dist, footer_dist, body, header, footer, anchors,
                     styles, meta, mode, notes)


def _detect_columns(rows, L, R, page):
    """Find a two-column block: a vertical gutter that a run of rows never crosses, with prose
    (several words per line) on both sides. Tab-separated label/value layouts do not qualify."""
    rows = sorted(rows, key=lambda r: r.baseline)
    if len(rows) < 8:
        return None
    W = R - L

    def blocked(r):
        out = []
        for w in r.words:
            a, b = w.x0 - 0.5, w.x1 + 0.5
            if out and a - out[-1][1] < 1.2 * r.size:
                out[-1][1] = max(out[-1][1], b)
            else:
                out.append([a, b])
        return out

    B = [blocked(r) for r in rows]
    best = None
    for x in range(int(L + 0.3 * W), int(L + 0.7 * W) + 1, 2):
        start = None
        for i in range(len(rows) + 1):
            free = i < len(rows) and not any(a <= x <= b for a, b in B[i])
            if free and start is None:
                start = i
            if not free and start is not None:
                run = rows[start:i]
                if len(run) >= 6 and (best is None or len(run) > best[0]):
                    lw = [sum(1 for w in rr.words if w.x1 < x) for rr in run]
                    rw = [sum(1 for w in rr.words if w.x0 > x) for rr in run]
                    if (sum(1 for v in lw if v >= 4) >= 0.3 * len(run)
                            and sum(1 for v in rw if v >= 4) >= 0.3 * len(run)):
                        best = (len(run), x, start, i)
                start = None
    if not best:
        return None
    _, x, i0, i1 = best
    # a short line just above the block (the end of a full-width paragraph) is not column text
    while i1 - i0 > 6 and len(rows[i0].words) < 4:
        i0 += 1
    run = rows[i0:i1]
    lx1 = max(w.x1 for rr in run for w in rr.words if w.x1 < x)
    rx0 = min(w.x0 for rr in run for w in rr.words if w.x0 > x)
    if rx0 - lx1 < 6:
        return None
    return ColumnRegion(page, min(rr.y0 for rr in run), max(rr.y1 for rr in run), (L, lx1), (rx0, R))


def _page_continuation(last, first, L, R, H, mb):
    lr = last.rows[-1]
    fr = first.rows[0]
    if abs(lr.size - fr.size) > 0.6:
        return False
    if last.kind == "list":
        if abs(fr.x0 - _list_text_x(last.rows[0])) > 1.6:
            return False
    elif abs(fr.x0 - (L + last.left)) > 1.6:
        return False
    fw = fr.words[0].x1 - fr.words[0].x0
    if lr.x1 + _space_w(lr) + fw <= R - 0.6:
        return False  # the last line was not full: the paragraph ended there
    return True


def _table_layout(t, L):
    cells = []
    pads_l, pads_r = [], []
    for (r0, c0, r1, c1) in t.cells:
        rows = t.cell_rows.get((r0, c0), [])
        x0, x1 = t.xs[c0], t.xs[c1]
        for r in rows:
            if r.x0 - x0 < 15:
                pads_l.append(r.x0 - x0)
            if x1 - r.x1 < 15:
                pads_r.append(x1 - r.x1)
    pad_l = statistics.median(pads_l) if pads_l else 5.4
    if abs(pad_l - 5.4) < 0.8 or pad_l < 0:
        pad_l = 5.4
    pad_l = round(pad_l, 2)
    pad_r = pad_l
    for (r0, c0, r1, c1) in t.cells:
        rows = t.cell_rows.get((r0, c0), [])
        x0, x1 = t.xs[c0], t.xs[c1]
        paras = group_rows(rows, x0 + pad_l, x1 - pad_r, "cell")
        cl = CellLayout(r0, c0, r1, c1, paras, borders=t.borders.get((r0, c0), {}), shade=t.shading.get((r0, c0)),
                        y0=t.ys[r0], y1=t.ys[r1])
        cells.append(cl)
    tl = TableLayout(t, t.xs, t.ys, cells, pad_l, pad_r, indent=t.xs[0] - L)
    tl.heights = [t.ys[i + 1] - t.ys[i] for i in range(len(t.ys) - 1)]
    tl.bottom = t.ys[-1]
    styles = {v for b in t.borders.values() for v in b.values()}
    tl.style_grid = len(styles) == 1 and None not in styles and all(
        abs(s[0] - 0.5) < 0.15 and s[1] == "000000" for s in styles)
    para = Para(kind="table", table=tl)
    t.para = para
    return para


def _join_tables(a, b):
    """A table that continues on the next page is one table in Word: append b's rows to a."""
    off = len(a.ys) - 1
    for c in b.cells:
        c.r0 += off
        c.r1 += off
        a.cells.append(c)
    a.heights.extend(b.heights)
    # row positions continue past the page; keep a's y grid for its own rows, b's rows follow
    a.ys = a.ys + [a.ys[-1] + sum(b.heights[: i + 1]) for i in range(len(b.heights))]
    a.bottom = b.bottom


def _assign_lists(page_paras):
    seq = [p for s in page_paras for p in s]
    counter = 0
    open_lists = {}
    for i, p in enumerate(seq):
        if p.kind != "list":
            continue
        key = p.list_key
        state = open_lists.get(key)
        cont = False
        if state is not None:
            if key[0] == "bullet":
                cont = True
            elif p.list_num is not None and state["last"] is not None and p.list_num == state["last"] + 1:
                cont = True
        if not cont:
            if key[0] == "number" and (p.list_num is None or key[1][1] == "literal"):
                p.kind = "tabs"   # not a real sequence: keep the literal marker with a tab
                p.tabs = [[round(p.left, 2), "left"]]
                p.left, p.first = p.left + p.first, 0.0
                p.lead_tab = False
                continue
            counter += 1
            state = {"num": counter, "last": None, "start": p.list_num}
            open_lists[key] = state
        p.num_id = state["num"]
        state["last"] = p.list_num
        p.style = "List Paragraph"
    return seq


def _dominant(chars):
    cnt = Counter((c.family, round(c.size * 2) / 2, c.bold, c.italic, c.color) for c in chars)
    return cnt.most_common(1)[0][0] if cnt else ("Calibri", 11.0, False, False, "000000")


def _styles(page_paras):
    body = [p for seq in page_paras for p in seq if p.kind in ("text", "list", "tabs")]
    fam, size, bold, italic, color = _dominant([c for p in body for c in _para_chars(p)])
    normal = StyleDef("Normal", fam, size, bold, italic, color, based_on=None)
    styles = {"Normal": normal}

    # line spacing of body text
    mults = []
    for p in body:
        if p.pitch and p.kind in ("text", "list") and _row_font(p.rows[0]).family == fam \
                and abs(p.rows[0].size - size) < 0.6:
            f = _row_font(p.rows[0])
            mults.append(round(p.pitch / (f.line * p.rows[0].size), 2))
    if mults:
        m = Counter(mults).most_common(1)[0][0]
        for cm in COMMON_MULT:
            if abs(m - cm) <= 0.02:
                m = cm
        normal.line = m

    # headings: short, uniformly styled paragraphs that differ from the body text
    groups = {}
    for p in body:
        if p.kind != "text" or len(p.rows) > 2:
            continue
        cs = list(_para_chars(p))
        if not cs or sum(len(r.words) for r in p.rows) > 20:
            continue
        sig = _dominant(cs)
        if sum(1 for c in cs if (c.family, round(c.size * 2) / 2, c.bold, c.italic, c.color) == sig) < 0.95 * len(cs):
            continue
        f2, s2, b2, i2, c2 = sig
        if sig == (fam, size, bold, italic, color):
            continue
        if s2 >= size + 1 or (b2 and not bold and s2 >= size - 0.1):
            groups.setdefault(sig, []).append(p)
    # a single bold line at body size is a label, not a heading level
    groups = {sig: ps for sig, ps in groups.items() if sig[1] >= size + 1 or len(ps) >= 2}
    order = sorted(groups, key=lambda s: (-s[1], not s[2]))
    level = 1
    for sig in order:
        ps = groups[sig]
        f2, s2, b2, i2, c2 = sig
        name = None
        if level == 1 and len(ps) == 1 and ps[0].page == 0 and ps[0].align == "center" and s2 >= size + 4 and "Title" not in styles:
            name = "Title"
        elif level <= 3:
            name = f"Heading {level}"
            level += 1
        if not name:
            continue
        styles[name] = StyleDef(name, f2, s2, b2, i2, c2, line=normal.line, keep_next=name != "Title")
        for p in ps:
            p.style = name
    styles["List Paragraph"] = StyleDef("List Paragraph", fam, size, bold, italic, color, line=normal.line)
    return styles


def _style_line(p, styles):
    st = styles.get(p.style) or styles["Normal"]
    return st.line


def _line_geometry(p, styles):
    """Decide line spacing and compute where text sits inside its line box (Word's model:
    single line height = winAscent+winDescent; see _place_lines for where the extra space goes)."""
    if p.kind == "figure":
        p.line_rule, p.line = "multiple", 1.0
        p.top_offset = p.figure.rect.height
        p.bottom_desc = 0.0
        return
    if p.kind in ("table", "empty"):
        return
    base = _style_line(p, styles)
    if p.pitch:
        f = _row_font(p.rows[0])
        m = p.pitch / (f.line * max(r.size for r in p.rows))
        snapped = m
        for cm in COMMON_MULT:
            if abs(m - cm) <= 0.012:
                snapped = cm
        if abs(snapped - base) <= 0.012:
            p.line = None
        elif 0.75 <= snapped <= 3.0:
            p.line, p.line_rule = round(snapped, 3), "multiple"
        else:
            p.line, p.line_rule = round(p.pitch, 2), "exact"
    _place_lines(p, base)


def _effective_line(p, base):
    """(rule, value) actually in force for paragraph p."""
    if p.line is None:
        return "multiple", base
    return p.line_rule, p.line


def _place_lines(p, base):
    """Where Word puts text inside its line boxes (measured in Word):
    multiple >= 1: first baseline as with single spacing, the extra goes below each line;
    multiple < 1: the whole line box shrinks proportionally;
    exact: 80% of the difference from the natural height goes above the text, 20% below."""
    rule, v = _effective_line(p, base)
    r0, rl = p.rows[0], p.rows[-1]
    f0, fl = _row_font(r0), _row_font(rl)
    nat0, d0 = f0.line * r0.size, f0.descent * r0.size
    natl, dl = fl.line * rl.size, fl.descent * rl.size
    if rule == "exact":
        p.top_offset = (nat0 - d0) + 0.8 * (v - nat0)
        p.bottom_desc = dl + 0.2 * (v - natl)
    elif v >= 1.0:
        p.top_offset = nat0 - d0
        p.bottom_desc = dl + (v - 1.0) * natl
    else:
        p.top_offset = v * (nat0 - d0)
        p.bottom_desc = v * dl


def _top(p):
    if p.kind == "empty":
        return 0.0
    if p.kind == "figure":
        return p.figure.rect.y0
    if p.kind == "table":
        return p.table.ys[0]
    return p.rows[0].baseline - p.top_offset


def _bottom(p):
    if p.kind == "empty":
        return 0.0
    if p.kind == "figure":
        return p.figure.rect.y1 + p.bottom_desc
    if p.kind == "table":
        return p.table.bottom
    return p.rows[-1].baseline + p.bottom_desc


def absorb_negative_gap(prev, p, styles):
    """Word has no negative paragraph spacing. Close the gap by shrinking the space below the previous
    one-line paragraph (extra line spacing sits below the text), then by compressing this line."""
    if p.gap >= -0.05 or p.kind not in ("text", "tabs", "list") or not p.rows:
        return False
    deficit = -p.gap
    if prev is not None and prev.kind in ("text", "tabs", "list") and prev.rows and len(prev.rows) == 1:
        rule, v = _effective_line(prev, _style_line(prev, styles))
        if rule == "multiple" and v > 1.0:
            f = _row_font(prev.rows[-1])
            nat = f.line * prev.rows[-1].size
            take = min(deficit, (v - 1.0) * nat)
            prev.line, prev.line_rule = round(v - take / nat, 4), "multiple"
            _place_lines(prev, _style_line(prev, styles))
            deficit -= take
    if deficit > 0.05 and len(p.rows) == 1:
        rule, v = _effective_line(p, _style_line(p, styles))
        f = _row_font(p.rows[0])
        asc = (f.line - f.descent) * p.rows[0].size
        if rule == "multiple":
            cur = min(v, 1.0) * asc
            new_m = (cur - deficit) / asc
            if new_m >= 0.85:   # a small squeeze only; bigger deficits are not a spacing problem
                p.line, p.line_rule = round(new_m, 4), "multiple"
                _place_lines(p, _style_line(p, styles))
                deficit = 0.0
    p.gap = round(-deficit, 3) if deficit > 0.05 else 0.0
    return True


def _gaps(seq, top):
    """Space above each element. Inside a two-column region each column starts at the region top;
    after the region, layout continues below the longer column."""
    prev_bottom = top
    cur_region, cur_col, region_top, col_bottoms = None, None, None, []
    for p in seq:
        reg = getattr(p, "region", None)
        if reg is not cur_region:
            if cur_region is not None:
                col_bottoms.append(prev_bottom)
                prev_bottom = max(col_bottoms)
            cur_region, cur_col, col_bottoms = reg, None, []
            region_top = prev_bottom
            if reg is not None:
                reg.top_ref = region_top
        if reg is not None:
            if cur_col is not None and p.column != cur_col:
                col_bottoms.append(prev_bottom)
                prev_bottom = region_top
            cur_col = p.column
        p.gap = round(_top(p) - prev_bottom, 2)
        prev_bottom = _bottom(p)


def _fit_cell_lines(cell, tl, styles):
    """Single-line cell text inherits the style's line spacing; if that cannot fit the row, use single."""
    y0, y1 = cell.y0, cell.y1
    for p in cell.paras:
        if p.kind not in ("text", "list", "tabs") or p.pitch:
            continue
        f = _row_font(p.rows[0])
        size = p.rows[0].size
        h = _style_line(p, styles) * f.line * size
        room = (y1 - y0) if len(cell.paras) == 1 else h
        if h > room - 0.2:
            single = f.line * size
            if single <= room - 0.2:
                p.line, p.line_rule = 1.0, "multiple"
            else:
                p.line, p.line_rule = round(max(room - 0.5, size), 2), "exact"
            _line_geometry(p, styles)


def _cell_gaps(cell, tl):
    y0 = cell.y0
    y1 = cell.y1
    if not cell.paras:
        return
    top_gap = _top(cell.paras[0]) - y0
    bottom_gap = y1 - _bottom(cell.paras[-1])
    if abs(top_gap - bottom_gap) < 1.2 and top_gap > 0.5:
        cell.valign = "center"
        _gaps(cell.paras, _top(cell.paras[0]))
        cell.paras[0].gap = 0.0
    else:
        _gaps(cell.paras, y0)
