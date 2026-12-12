"""Convert, then repeatedly render with Word, measure against the PDF and correct the layout."""
from __future__ import annotations

import html
import json
import os
import shutil
import statistics
import tempfile
import time

import pymupdf
from collections import defaultdict

from . import layout as layout_mod
from . import verify as verify_mod
from . import writer
from .extract import extract

GOOD_ENOUGH = 0.995
P2D_PASSES = 10       # measured corrections converge over 6-10 Word renderings


def _med(v):
    return statistics.median(v) if v else None


class Corrector:
    def __init__(self, lay, res):
        self.lay = lay
        self.res = res
        self.by_row = defaultdict(list)
        self.page_errors = 0
        for m in res.matches:
            if not m.same_page:
                self.page_errors += 1
                continue
            self.by_row[id(m.src.row)].append(m)
        self.changed = 0

    # ---- measurements
    def row_matches(self, row):
        return self.by_row.get(id(row), [])

    def row_dy(self, row):
        return _med([m.dy for m in self.row_matches(row)])

    def first_word_match(self, row, skip_marker=False):
        ms = sorted(self.row_matches(row), key=lambda m: m.src.x0)
        if skip_marker and ms:
            ms = ms[1:] if verify_mod._norm(ms[0].src.text) == verify_mod._norm(row.words[0].text) else ms
        return ms[0] if ms else None

    def elem_dy(self, e, which):
        if e.kind == "figure":
            return None
        if e.kind == "table":
            tl = e.table
            ref = getattr(e, "_ref", None)
            if ref is not None:
                return ref[0] if which == "first" else ref[1]
            vals = []
            if which == "first":
                for c in tl.cells:
                    if c.r0 == 0:
                        for p in c.paras:
                            for row in p.rows:
                                vals += [m.dy for m in self.row_matches(row)]
            else:
                r = len(tl.ys) - 2
                for c in tl.cells:
                    if c.r1 - 1 == r:
                        for p in c.paras:
                            for row in p.rows:
                                vals += [m.dy for m in self.row_matches(row)]
            return _med(vals)
        # a paragraph moves as a whole: use the median over its lines on the relevant page, which
        # also centres the error when the PDF's own line positions are uneven (pixel-snapped)
        page = e.rows[0].page if which == "first" else e.rows[-1].page
        vals = [self.row_dy(r) for r in e.rows if r.page == page]
        vals = [v for v in vals if v is not None]
        return _med(vals)

    def bump(self, obj, attr, delta, tol=0.2):
        if delta is None or abs(delta) < tol:
            return
        setattr(obj, attr, round(getattr(obj, attr) + delta, 3))
        self.changed += 1

    # ---- corrections
    def run(self):
        lay = self.lay
        seqs = []
        cur = []
        for p in lay.body:
            if cur and (p.page_break or p.page != cur[-1].page and not _spans_into(cur[-1], p.page)):
                seqs.append(cur)
                cur = []
            cur.append(p)
        if cur:
            seqs.append(cur)
        seqs = [self._chunks(seq) for seq in seqs]
        self.first_seq = seqs[0][0] if seqs and seqs[0] else None
        # Word drops "space before" at the top of every page except the first, so page-top
        # positions are steered with the top margin and the first page's opening gap.
        # the first line of every later page sits at the top margin, whatever it belongs to
        first_row = {}
        for m in self.res.matches:
            if m.same_page and m.src.page > 0 and getattr(m.src.row.para, "container", "body") not in ("header", "footer"):
                cur = first_row.get(m.src.page)
                if cur is None or m.src.base < cur[0]:
                    first_row[m.src.page] = (m.src.base, m.src.row)
        tops = [self.row_dy(row) for _, row in first_row.values() if self.row_dy(row) is not None]
        dm = _med(tops)
        if dm is not None and abs(dm) > 0.2:
            lay.mt = round(lay.mt - dm, 3)
            if self.first_seq:
                self.first_seq[0].gap = round(self.first_seq[0].gap + dm, 3)
            self.changed += 1
        # glyphs consistently wider than the PDF's: the PDF was set with kerning
        ratios = [(m.out.x1 - m.out.x0) / (m.src.x1 - m.src.x0) for ms in self.by_row.values() for m in ms
                  if len(m.src.text) >= 4 and m.src.x1 - m.src.x0 > 2]
        r_doc = _med(ratios)
        self.width_settle = False
        if r_doc is not None and r_doc > 1.003 and not lay.kern:
            lay.kern = True
            self.changed += 1
            self.width_settle = True   # widths will change: leave wrapping fixes for the next pass
        for p in lay.body:
            if p.kind == "table":
                self.table(p)
            elif p.kind != "figure":
                self.para(p)
        # vertical gaps last, accounting for how this pass's line-spacing edits move each paragraph
        for i, chunks in enumerate(seqs):
            self.vertical_page(chunks, top_ref=0.0 if i == 0 else None)
        if lay.header:
            d = self.elem_dy(lay.header[0], "first")
            if d is not None and abs(d) > 0.12:
                lay.header_dist = max(0.0, lay.header_dist - d)
                self.changed += 1
            self.vertical(lay.header, top_ref=None)
            for p in lay.header:
                self.para(p)
        if lay.footer:
            d = self.elem_dy(lay.footer[-1], "last")
            if d is not None and abs(d) > 0.12:
                lay.footer_dist = max(0.0, lay.footer_dist + d)
                self.changed += 1
            self.vertical(lay.footer, top_ref=None)
            for p in lay.footer:
                self.para(p)
        return self.changed

    @staticmethod
    def _chunks(seq):
        """Split a page's elements into single-column runs and the columns of two-column regions."""
        out, cur = [], []
        for p in seq:
            key = (id(p.region) if p.region is not None else None, p.column)
            if cur and key != (id(cur[-1].region) if cur[-1].region is not None else None, cur[-1].column):
                out.append(cur)
                cur = []
            cur.append(p)
        if cur:
            out.append(cur)
        return out

    def vertical_page(self, chunks, top_ref):
        ref = top_ref
        region_ref, col_ends = None, []
        for k, chunk in enumerate(chunks):
            reg = chunk[0].region
            if reg is None:
                if col_ends:
                    # continue below whichever column reached lower in the PDF
                    e = max(col_ends, key=lambda e: layout_mod._bottom(e))
                    ref = self.elem_dy(e, "last")
                    col_ends = []
                ref = self.vertical(chunk, ref)
            else:
                if chunk[0].column == 0 or region_ref is None:
                    region_ref = ref
                self.vertical(chunk, region_ref)
                col_ends.append(chunk[-1])

    def vertical(self, seq, top_ref):
        prev_dy = top_ref
        prev = None
        for e in seq:
            d = self.elem_dy(e, "first")
            if d is not None and prev_dy is not None:
                self.bump(e, "gap", -(d - prev_dy))
                if prev is None and top_ref == 0.0 and e.gap < 0 and seq is self.first_seq:
                    # opening paragraph sits above the margin: lower the margin rather than squeeze lines
                    self.lay.mt = round(max(0.0, self.lay.mt + e.gap), 3)
                    e.gap = 0.0
                old_bottom = getattr(e, "bottom_desc", 0.0)
                if layout_mod.absorb_negative_gap(prev, e, self.lay.styles):
                    e._pred = getattr(e, "_pred", 0.0) + (e.bottom_desc - old_bottom)
            prev = e
            last = self.elem_dy(e, "last")
            if last is not None:
                prev_dy = last + getattr(e, "_pred", 0.0)
            elif e.kind != "figure":
                prev_dy = None
            e._pred = 0.0
        return prev_dy

    def para(self, p, dx_bias=0.0):
        if not p.rows:
            return
        rows = p.rows
        # line pitch: Word's PDF positions come in 0.12pt steps, so measure first-to-last line
        # and only act on a drift that adds up to more than rounding noise
        if len(rows) >= 2 and p.pitch:
            pitches = []
            # rows whose words all stay together on one line in Word are reliable pitch anchors
            pairs = [(i, r) for i, r in enumerate(rows) if self.row_dy(r) is not None and r.page == rows[0].page
                     and len({id(m.out.row) for m in self.row_matches(r)}) == 1]
            if len(pairs) >= 2:
                (i0, a), (i1, b) = pairs[0], pairs[-1]
                span = (b.baseline + self.row_dy(b)) - (a.baseline + self.row_dy(a))
                if i1 > i0 and abs(span - p.pitch * (i1 - i0)) >= 0.3:
                    pitches.append(span / (i1 - i0))
            out_pitch = _med(pitches)
            if out_pitch and abs(out_pitch - p.pitch) > 0.05 and out_pitch > 0:
                shift = (len(rows) - 1) * (p.pitch - out_pitch)
                if p.line is not None and p.line_rule == "exact":
                    p.line = round(p.line + (p.pitch - out_pitch), 3)
                    shift += 0.2 * (p.pitch - out_pitch)
                else:
                    cur = p.line if p.line is not None else self.lay.styles.get(p.style, self.lay.styles["Normal"]).line
                    p.line, p.line_rule = round(cur * p.pitch / out_pitch, 4), "multiple"
                    if cur >= 1.0:
                        shift += (p.pitch - out_pitch)   # the extra space below the last line grows too
                p._pred = shift
                self.changed += 1
        # glyph width / line wrapping: lines must correspond before positions mean anything
        ms = [m for r in rows for m in self.row_matches(r)]
        ratios = [(m.out.x1 - m.out.x0) / (m.src.x1 - m.src.x0) for m in ms
                  if len(m.src.text) >= 3 and m.src.x1 - m.src.x0 > 2]
        r = _med(ratios)
        wrap_err = self.wrap_errors(p)
        if getattr(self, "width_settle", False):
            if wrap_err:
                return
        elif r is not None and not getattr(p, "cs_locked", False) and (abs(r - 1) > 0.012 or (wrap_err and abs(r - 1) > 0.006)):
            per_char = _med([((m.src.x1 - m.src.x0) - (m.out.x1 - m.out.x0)) / max(1, len(m.src.text)) for m in ms
                             if len(m.src.text) >= 3])
            if per_char:
                step = per_char if abs(per_char) >= 0.05 else (0.05 if per_char > 0 else -0.05)
                p.char_spacing = max(-3.0, min(3.0, round(p.char_spacing + step, 3)))
                self.changed += 1
            if wrap_err:
                return
        elif wrap_err:
            if p.align in ("left", "both") and p.kind in ("text", "list"):
                self.fit_wrap(p, wrap_err)
            return
        # horizontal placement
        if p.kind == "tabs":
            self.tabs(p, dx_bias)
            return
        is_list = p.kind == "list"
        fm0 = self.first_word_match(rows[0], skip_marker=is_list)
        dx0 = fm0.dx - dx_bias if fm0 else None
        body = [self.first_word_match(rw) for rw in rows[1:]]
        dxb = _med([m.dx - dx_bias for m in body if m])
        if p.align in ("left", "both"):
            if len(rows) >= 2 and dxb is not None:
                if abs(dxb) > 0.2:
                    p.left = round(p.left - dxb, 3)
                    self.changed += 1
                    if is_list:
                        p.list_override = True
                if dx0 is not None and abs(dx0 - dxb) > 0.2:
                    p.first = round(p.first - (dx0 - dxb), 3)
                    self.changed += 1
                    if is_list:
                        p.list_override = True
            elif dx0 is not None and abs(dx0) > 0.2:
                p.left = round(p.left - dx0, 3)
                self.changed += 1
                if is_list:
                    p.list_override = True
        elif p.align == "center":
            vals = []
            for rw in rows:
                rm = self.row_matches(rw)
                if rm:
                    a = min(rm, key=lambda m: m.src.x0)
                    b = max(rm, key=lambda m: m.src.x1)
                    vals.append((a.dx + b.dx1) / 2 - dx_bias)
            dc = _med(vals)
            if dc is not None and abs(dc) > 0.25:
                p.left = round(p.left - dc, 3)
                p.right = round(p.right + dc, 3)
                self.changed += 1
        elif p.align == "right":
            vals = []
            for rw in rows:
                rm = self.row_matches(rw)
                if rm:
                    vals.append(max(rm, key=lambda m: m.src.x1).dx1 - dx_bias)
            d1 = _med(vals)
            if d1 is not None and abs(d1) > 0.2:
                p.right = round(p.right + d1, 3)
                self.changed += 1

    def fit_wrap(self, p, wrap_err):
        """Choose the right indent so Word breaks lines where the PDF does. Uses each line's natural
        (unjustified) width as Word measures it: Word's own word widths plus natural spaces."""
        colR = getattr(p, "colR", None)
        if colR is None:
            return
        rows = p.rows
        out_w = {id(m.src.word): m.out.x1 - m.out.x0 for r in rows for m in self.row_matches(r)}
        last_gaps = [rows[-1].words[i + 1].x0 - rows[-1].words[i].x1 for i in range(len(rows[-1].words) - 1)]
        sp = _med(last_gaps) if last_gaps and p.align == "both" else layout_mod._space_w(rows[0])
        if p.align == "left":
            sp = _med([r.words[i + 1].x0 - r.words[i].x1 for r in rows for i in range(len(r.words) - 1)]) or sp

        def width(word):
            return out_w.get(id(word), word.x1 - word.x0)

        lo, hi = -1e9, 1e9
        for i, row in enumerate(rows):
            words = row.words[1:] if (p.kind == "list" and i == 0) else row.words
            if not words:
                continue
            start = words[0].x0
            nat = start + sum(width(w) for w in words) + sp * (len(words) - 1)
            lo = max(lo, nat)
            if i + 1 < len(rows):
                hi = min(hi, nat + sp + width(rows[i + 1].words[0]))
        if lo + 0.3 < hi:
            cur = colR - p.right
            target = min(max(cur, lo + 0.15), hi - 0.15)   # smallest change that breaks lines like the PDF
            new_right = round(colR - target, 2)
            if abs(new_right - p.right) > 0.02:
                p.right = 0.0 if abs(new_right) < 0.05 else new_right
                self.changed += 1
                return
        # no right limit reproduces every break: nudge letter spacing, at most 0.15pt either way
        early, late = wrap_err
        step = -0.05 if early > late else 0.05
        if abs(p.char_spacing + step) <= 0.15 + 1e-9:
            p.char_spacing = round(p.char_spacing + step, 3)
            p.cs_locked = True
            self.changed += 1

    def wrap_errors(self, p):
        ms = sorted((m for r in p.rows for m in self.row_matches(r)), key=lambda m: (m.src.row.baseline, m.src.x0))
        early = late = 0
        for a, b in zip(ms, ms[1:]):
            sb = a.src.row is not b.src.row
            ob = a.out.row is not b.out.row
            if ob and not sb:
                early += 1
            elif sb and not ob:
                late += 1
        return (early, late) if early or late else None

    def tabs(self, p, dx_bias):
        row = p.rows[0]
        segs = row.segments
        start = 0 if p.lead_tab else 1
        word_m = {id(m.src.word): m for m in self.row_matches(row)}
        if not p.lead_tab:
            m = word_m.get(id(segs[0].words[0]))
            if m and abs(m.dx - dx_bias) > 0.2:
                p.left = round(p.left - (m.dx - dx_bias), 3)
                self.changed += 1
        for k in range(start, len(segs)):
            ti = k - start
            if ti >= len(p.tabs):
                break
            pos, kind = p.tabs[ti]
            a = word_m.get(id(segs[k].words[0]))
            b = word_m.get(id(segs[k].words[-1]))
            d = None
            if kind == "left" and a:
                d = a.dx
            elif kind == "right" and b:
                d = b.dx1
            elif kind == "center" and a and b:
                d = (a.dx + b.dx1) / 2
            if d is not None and abs(d - dx_bias) > 0.2:
                p.tabs[ti][0] = round(pos - (d - dx_bias), 3)
                self.changed += 1

    def table_frame(self, e, tdx):
        """Row heights and per-cell text offsets from the borders Word drew (relative measures only:
        the frame and the text are compared with each other, never with an absolute target)."""
        tl = e.table
        src_page = e.page
        if not self.res.hlines or src_page not in self.res.hlines:
            return False
        dys = _frame_dys(tl, src_page, self.res.hlines.get(src_page, []))
        if not dys:
            return False
        one_page = all(r.page == src_page for c in tl.cells for cp in c.paras for r in cp.rows)
        pred = 0.0
        for r in range(len(dys) - 1):
            d = dys[r + 1] - dys[r]
            if abs(d) > 0.2:
                src_h = tl.src.ys[r + 1] - tl.src.ys[r]
                h = round(tl.heights[r] - d, 3)
                new_h = max(1.0, min(src_h + 2.0, max(src_h - 2.0, h)))
                pred += new_h - tl.heights[r]
                tl.heights[r] = new_h
                self.changed += 1
        e._pred = pred if one_page else 0.0
        # text offset inside each cell, relative to its row's border, against the table-wide norm
        rel = {}
        for c in tl.cells:
            if c.r0 < len(dys) and c.paras:
                d = self.elem_dy(c.paras[0], "first")
                if d is not None:
                    rel[id(c)] = d - dys[c.r0]
        norm = _med(list(rel.values()))
        if norm is not None:
            # table top and bottom, expressed like text offsets so they chain with the paragraphs
            bottom = dys[-1] + norm if one_page and len(dys) == len(tl.ys) else None
            e._ref = (dys[0] + norm, bottom if bottom is not None else self._text_last(e))
        for c in tl.cells:
            if id(c) in rel and norm is not None:
                off = rel[id(c)] - norm
                if abs(off) > 0.3:
                    if c.valign == "center":
                        g = c.paras[0].gap - 2.0 * off   # centred text moves half as far
                        if g < 0:
                            c.valign = "top"
                            g = layout_mod._top(c.paras[0]) - c.y0 - off
                        c.paras[0].gap = round(max(0.0, g), 3)
                    else:
                        c.paras[0].gap = round(max(0.0, c.paras[0].gap - off), 3)
                    self.changed += 1
            if len(c.paras) > 1:
                self.vertical(c.paras[1:], top_ref=self.elem_dy(c.paras[0], "last"))
            for p in c.paras:
                self.para(p, dx_bias=tdx)
        return True

    def _text_last(self, e):
        tl = e.table
        r = len(tl.ys) - 2
        vals = [m.dy for c in tl.cells if c.r1 - 1 == r for p in c.paras for row in p.rows
                for m in self.row_matches(row)]
        return _med(vals)

    def table(self, e):
        e._ref = None
        tl = e.table
        dxs = []
        for c in tl.cells:
            for p in c.paras:
                for row in p.rows:
                    dxs += [m.dx for m in self.row_matches(row)]
        tdx = _med(dxs)
        if tdx is not None and abs(tdx) > 0.2:
            tl.indent = round(tl.indent - tdx, 3)
            self.changed += 1
        else:
            tdx = 0.0
        framed = self.table_frame(e, tdx)
        # row heights from successive text offsets (rows the frame did not cover: later pages)
        nrows = len(tl.ys) - 1
        row_dy = []
        for r in range(nrows):
            vals = []
            for c in tl.cells:
                if c.r0 == r:
                    for p in c.paras:
                        if p.rows:
                            v = self.row_dy(p.rows[0])
                            if v is not None:
                                vals.append(v)
            row_dy.append(_med(vals))
        row_page = []
        for r in range(nrows):
            pg = None
            for c in tl.cells:
                if c.r0 == r:
                    for p in c.paras:
                        if p.rows:
                            pg = p.rows[0].page
            row_page.append(pg)
        for r in range(1, nrows):
            if row_page[r] != row_page[r - 1]:
                continue  # a page break sits between these rows
            if framed and row_page[r] == e.page:
                continue  # measured from the borders already
            if row_dy[r] is not None and row_dy[r - 1] is not None:
                d = row_dy[r] - row_dy[r - 1]
                if abs(d) > 0.2:
                    src_h = tl.ys[r] - tl.ys[r - 1] if r < len(tl.ys) else tl.heights[r - 1]
                    centered = any(c.r1 - 1 == r - 1 and c.valign == "center" for c in tl.cells)
                    h = round(tl.heights[r - 1] - d * (2.0 if centered else 1.0), 3)
                    tl.heights[r - 1] = max(1.0, min(src_h + 2.0, max(src_h - 2.0, h)))
                    self.changed += 1
        if framed:
            return
        for c in tl.cells:
            rd = row_dy[c.r0]
            if c.paras and rd is not None and c.valign == "top":
                d = self.elem_dy(c.paras[0], "first")
                if d is not None:
                    self.bump(c.paras[0], "gap", -(d - rd))
            if len(c.paras) > 1:
                self.vertical(c.paras[1:], top_ref=self.elem_dy(c.paras[0], "last"))
            for p in c.paras:
                self.para(p, dx_bias=tdx)


def _frame_dys(tl, src_page, hlines):
    """Offsets of the table's row boundaries on its first page, from the borders Word drew."""
    cells_on = [c for c in tl.cells for cp in c.paras for r in cp.rows[:1] if r.page == src_page]
    if not cells_on:
        return None
    last_row = max(c.r1 for c in cells_on)
    src = [tl.src.ys[i] for i in range(min(last_row, len(tl.src.ys) - 1) + 1)] if tl.src else []
    x0, x1 = tl.xs[0], tl.xs[-1]
    width = x1 - x0
    # borders come in per-cell segments: add up how much of the table width each y covers
    cover = []
    for y, a, b in sorted(hlines):
        seg = max(0.0, min(b, x1) - max(a, x0))
        if seg <= 0:
            continue
        if cover and abs(y - cover[-1][0]) < 0.8:
            cover[-1][1] += seg
        else:
            cover.append([y, seg])
    merged = []
    for y, tot in cover:
        if tot < 0.5 * width:
            continue
        if merged and y - merged[-1] < 1.5:
            continue
        merged.append(y)
    if len(merged) < 2 or len(src) < 2:
        return None
    off = statistics.median([min(merged, key=lambda y: abs(y - sy)) - sy for sy in src])
    dys = []
    for sy in src:
        near = min(merged, key=lambda y: abs(y - (sy + off)))
        if abs(near - (sy + off)) > 3.0:
            return None
        dys.append(near - sy)
    return dys


def _regions(lay):
    seen, out = set(), []
    for p in lay.body:
        r = p.region
        if r is not None and id(r) not in seen:
            seen.add(id(r))
            out.append((r.page, r.y0, r.y1, (r.left[1] + r.right[0]) / 2))
    return out


def _spans_into(p, page):
    """True when element p (a paragraph or table continued across a page break) reaches `page`."""
    if p.kind == "table":
        return any(r.page == page for c in p.table.cells for cp in c.paras for r in cp.rows)
    return any(r.page == page for r in p.rows)


def _attach_columns(lay):
    L, R = lay.ml, lay.page_w - lay.mr
    for p in lay.body + lay.header + lay.footer:
        p.colL, p.colR = L, R
        if p.region is not None:
            p.colL, p.colR = (L, p.region.left[1]) if p.column == 0 else (p.region.right[0], R)
        if p.kind == "table":
            tl = p.table
            for c in tl.cells:
                for cp in c.paras:
                    cp.colL = tl.xs[c.c0] + tl.pad_l
                    cp.colR = tl.xs[c.c1] - tl.pad_r


def _fonts_report(pages):
    subs = {}
    for pg in pages:
        rows = list(pg.rows) + [r for t in pg.tables for rs in t.cell_rows.values() for r in rs]
        for r in rows:
            for c in r.chars:
                if not c.font.exact and not c.c.isspace():
                    subs[c.raw_font.split("+", 1)[-1]] = c.family
    return subs


def _rebuild(word, work, src_pdf, pages, meta, max_iter, log, history):
    """PDFER's own layout engine with the render/measure/correct loop. Returns the best candidate."""
    best = None
    for mode in ("natural", "strict"):
        lay = layout_mod.build(pages, meta, mode)
        _attach_columns(lay)
        mode_best = None
        stall = 0
        for it in range(max_iter):
            d = os.path.join(work, f"rebuild_{mode}_{it}.docx")
            pdf = os.path.join(work, f"rebuild_{mode}_{it}.pdf")
            writer.write(lay, d, len(pages))
            word.to_pdf(d, pdf)
            res = verify_mod.verify(src_pdf, pdf, pages, pixels=False, regions=_regions(lay))
            history.append({"mode": f"rebuild {mode}", "pass": it + 1, "placement": round(res.placement * 100, 2),
                            "text": round(res.text_ratio * 100, 2), "pages": f"{res.out_pages}/{res.src_pages}"})
            log(f"  rebuild ({mode}) pass {it + 1}: {res.placement * 100:5.1f}% of words within "
                f"{verify_mod.TOL:g}pt, text {res.text_ratio * 100:.1f}%, pages {res.out_pages}/{res.src_pages}")
            key = (res.out_pages == res.src_pages, res.placement, res.text_ratio)
            if mode_best is None or key > mode_best[0]:
                mode_best = (key, d, pdf, res, _regions(lay), lay.notes)
                stall = 0
            else:
                stall += 1
            if (res.placement >= GOOD_ENOUGH and res.out_pages == res.src_pages) or stall >= 2:
                break
            if res.text_ratio < 0.8 or res.out_pages > 1.5 * res.src_pages + 1:
                break   # this layout is not converging: stop spending passes on it
            if Corrector(lay, res).run() == 0:
                break
        key, d, pdf, res, regions, lnotes = mode_best
        bias = 0.003 if mode == "natural" else 0.0
        rank = (key[0], key[1] + bias, key[2])
        if best is None or rank > best[0]:
            best = (rank, d, pdf, regions, lnotes, f"rebuild ({mode})")
        page_errs = sum(1 for m in res.matches if not m.same_page)
        if mode == "natural" and key[0] and (key[1] >= 0.98 or page_errs == 0):
            break
    _, d, pdf, regions, lnotes, label = best
    final = verify_mod.verify(src_pdf, pdf, pages, pixels=True, regions=regions)
    return {"docx": d, "pdf": pdf, "res": final, "regions": regions, "notes": lnotes, "engine": label}


def _pdf2docx(word, work, src_pdf, pages, meta, password, log, history):
    """pdf2docx conversion, cleaned up, checked in current Word format and in pdf2docx's own format."""
    from .p2d import (add_furniture, find_edge_furniture, margin_factors, naturalize, run_pdf2docx,
                      strip_rows)

    raw = os.path.join(work, "pdf2docx_raw.docx")
    head, foot = find_edge_furniture(pages)
    settings = {}
    body_pdf = src_pdf
    if head or foot:
        log("  moving text repeated at the page edges into the header/footer")
        rows = {}
        for d_ in (head, foot):
            for pno, rs in d_.items():
                rows.setdefault(pno, []).extend(rs)
        body_pdf = strip_rows(src_pdf, os.path.join(work, "body_only.pdf"), rows, password)
        password = None
        tf, bf = margin_factors(pages, head, foot)
        settings = {"page_margin_factor_top": tf, "page_margin_factor_bottom": bf}
    log("  converting with pdf2docx")
    run_pdf2docx(body_pdf, raw, password=password, **settings)
    if head or foot:
        add_furniture(raw, head, foot, pages[0].height)
    from .p2d import tune

    base = os.path.join(work, "pdf2docx_clean.docx")
    from .p2d import fill_missing_fonts, split_merged_columns

    fill_missing_fonts(raw, body_pdf, password)
    naturalize(raw, base, meta, compat15=True, total_pages=len(pages))

    n_split = split_merged_columns(base, pages)
    if n_split:
        log(f"  gave each table row its own cell in {n_split} merged column(s)")
    from .p2d import fit_pages

    if fit_pages(base, body_pdf, password):
        log("  fitted overfull pages (ruling lines drawn over tables, fixed-height rows)")
    best = None
    cur = base
    worse = 0
    for it in range(P2D_PASSES):
        d = os.path.join(work, f"pdf2docx_{it}.docx")
        shutil.copyfile(cur, d)
        pdf = d[:-5] + ".pdf"
        word.to_pdf(d, pdf)
        res = verify_mod.verify(src_pdf, pdf, pages, pixels=True)
        label = "pdf2docx"
        history.append({"mode": label, "pass": it + 1, "placement": round(res.placement * 100, 2),
                        "text": round(res.text_ratio * 100, 2), "pages": f"{res.out_pages}/{res.src_pages}"})
        log(f"  pdf2docx pass {it + 1}: score {res.score}, {res.placement * 100:5.1f}% of words within "
            f"{verify_mod.TOL:g}pt, pixels {res.pixel * 100:.1f}%, text {res.text_ratio * 100:.1f}%, "
            f"pages {res.out_pages}/{res.src_pages}")
        cand = {"docx": d, "pdf": pdf, "res": res, "regions": [], "notes": [], "engine": label}
        key = (res.out_pages == res.src_pages, res.score)
        if best is None or key > best[0]:
            best = (key, cand)
            worse = 0
        else:
            worse += 1
            if worse >= 2:
                break
        if res.placement >= GOOD_ENOUGH:
            break
        nxt = os.path.join(work, f"pdf2docx_{it + 1}_in.docx")
        shutil.copyfile(d, nxt)
        if tune(nxt, sorted(res.out_words, key=lambda w: (w.page, w.base, w.x0)), res) == 0:
            break
        fit_pages(nxt, body_pdf, password)
        cur = nxt
    return best[1]


def convert(src_pdf, out_docx, report_dir=None, max_iter=6, verify=True, log=print, password=None,
            engine="auto"):
    """engine: 'auto' (pdf2docx, falling back to the rebuild engine when it scores below 95 and keeping
    whichever measures better), 'pdf2docx', or 'rebuild'."""
    t0 = time.time()
    src_pdf, out_docx = os.path.abspath(src_pdf), os.path.abspath(out_docx)
    os.makedirs(os.path.dirname(out_docx), exist_ok=True)
    original_pdf = src_pdf
    log(f"Reading {os.path.basename(src_pdf)}")
    work = tempfile.mkdtemp(prefix="pdfer_")
    try:
        return _convert(src_pdf, original_pdf, out_docx, report_dir, max_iter, verify, log, password, engine,
                        work, t0)
    finally:
        shutil.rmtree(work, ignore_errors=True)


def _convert(src_pdf, original_pdf, out_docx, report_dir, max_iter, verify, log, password, engine, work, t0):
    from .repair import repair_text_layer

    fixed_notes = []
    try:
        fixed, repaired = repair_text_layer(src_pdf, os.path.join(work, "text_repaired.pdf"), password, log)
    except Exception as e:
        fixed, repaired = src_pdf, []
        log(f"  text repair skipped: {e}")
    if repaired:
        log(f"  the PDF's text layer was scrambled in {len(repaired)} fonts; recovered the real characters "
            f"from the font shapes")
        fixed_notes.append("This PDF's text was stored with scrambled character codes (" + ", ".join(repaired) +
                           "). The real characters were recovered by matching each glyph's shape to the "
                           "installed font, so the Word text is correct and searchable.")
        src_pdf, password = fixed, None
    pages, meta = extract(src_pdf, password)
    if repaired:
        meta = dict(meta or {})
        meta.update({k: v for k, v in (pymupdf.open(original_pdf).metadata or {}).items() if v})
    nwords = sum(len(r.words) for pg in pages for r in pg.rows)
    notes = list(fixed_notes)
    if nwords == 0:
        notes.append("This PDF has no text layer (it looks scanned). Pages were placed as images; run OCR first "
                     "for editable text.")
    subs = _fonts_report(pages)
    for k, v in subs.items():
        notes.append(f"Font '{k}' is not installed; Word will show '{v}' (closest match).")
    unknown = sum(p.unknown_chars for p in pages)
    if unknown:
        notes.append(f"{unknown} characters in the PDF have no Unicode mapping and may not copy correctly.")

    if not verify:
        if engine == "rebuild":
            lay = layout_mod.build(pages, meta, "natural")
            _attach_columns(lay)
            writer.write(lay, out_docx, len(pages))
        else:
            from .p2d import fill_missing_fonts, naturalize, run_pdf2docx
            raw = os.path.join(work, "raw.docx")
            run_pdf2docx(src_pdf, raw, password=password)
            fill_missing_fonts(raw, src_pdf, password)
            naturalize(raw, out_docx, meta, total_pages=len(pages))
        log(f"Wrote {out_docx} (not checked)")
        return {"docx": out_docx, "verified": False, "notes": notes}

    from .render import WordRenderer

    history = []
    if True:
        with WordRenderer() as word:
            cands = []
            if engine in ("auto", "pdf2docx"):
                try:
                    cands.append(_pdf2docx(word, work, src_pdf, pages, meta, password, log, history))
                except Exception as e:
                    log(f"  pdf2docx failed: {e}")
            # short documents: always compare both engines; long ones only when pdf2docx falls short
            if engine == "rebuild" or (engine == "auto" and (not cands or cands[0]["res"].score < 95
                                                             or len(pages) <= 10)):
                if cands:
                    log("  trying PDFER's rebuild engine as well")
                try:
                    cands.append(_rebuild(word, work, src_pdf, pages, meta, max_iter, log, history))
                except Exception as e:
                    log(f"  rebuild engine failed: {e}")
            if not cands:
                raise RuntimeError("no conversion succeeded")

            def rank(c):
                r = c["res"]
                return (r.out_pages == r.src_pages, r.score)
            best = max(cands, key=rank)
            if len(cands) > 1:
                log(f"  kept: {best['engine']} (score {best['res'].score})")
            shutil.copyfile(best["docx"], out_docx)
            pdf = best["pdf"]
            if report_dir:
                os.makedirs(os.path.join(report_dir, "pages"), exist_ok=True)
                shutil.copyfile(pdf, os.path.join(report_dir, "word_rendering.pdf"))
            final = verify_mod.verify(src_pdf, pdf, pages, os.path.join(report_dir, "pages") if report_dir else None,
                                      regions=best["regions"])
            mode = best["engine"]
            notes += best["notes"]

    summary = {
        "source": original_pdf, "docx": out_docx, "verified": True, "mode": mode, "engine": mode, "passes": len(history),
        "score": final.score, "placement_pct": round(final.placement * 100, 2),
        "pixel_pct": round(final.pixel * 100, 2), "text_match_pct": round(final.text_ratio * 100, 2),
        "pages_source": final.src_pages, "pages_word": final.out_pages,
        "missing_words": [w.text for w in final.missing][:50], "extra_words": [w.text for w in final.extra][:50],
        "notes": notes, "history": history, "seconds": round(time.time() - t0, 1),
        "per_page": [{"page": p.page + 1, "words": p.words, "placed": p.placed, "pixel_pct": round(p.pixel * 100, 2),
                      "max_dy": round(p.max_dy, 2)} for p in final.pages],
    }
    if report_dir:
        with open(os.path.join(report_dir, "report.json"), "w", encoding="utf8") as fh:
            json.dump(summary, fh, indent=2)
        _html_report(report_dir, summary, final)
    log(f"Done: {out_docx}")
    log(f"  fidelity score {final.score}/100 | words placed {summary['placement_pct']}% | "
        f"pixels {summary['pixel_pct']}% | text {summary['text_match_pct']}% | pages {final.out_pages}/{final.src_pages}")
    for n in summary["notes"]:
        log("  note: " + n)
    return summary


def _html_report(report_dir, s, res):
    rows = "".join(
        f"<tr><td>{p['page']}</td><td>{p['words']}</td><td>{p['placed']}</td>"
        f"<td>{(100 * p['placed'] / p['words']) if p['words'] else 100:.1f}%</td><td>{p['pixel_pct']}%</td>"
        f"<td>{p['max_dy']}</td></tr>" for p in s["per_page"])
    hist = "".join(f"<tr><td>{h['mode']}</td><td>{h['pass']}</td><td>{h['placement']}%</td><td>{h['text']}%</td>"
                   f"<td>{h['pages']}</td></tr>" for h in s["history"])
    imgs = "".join(
        f"<h3>Page {i + 1}</h3><img src='pages/{os.path.basename(p.image)}' alt='page {i + 1} comparison'>"
        for i, p in enumerate(res.pages) if p.image)
    notes = "".join(f"<li>{html.escape(n)}</li>" for n in s["notes"]) or "<li>None</li>"
    diffs = ""
    if s["missing_words"] or s["extra_words"]:
        diffs = (f"<p><b>Text in PDF not found in Word:</b> {html.escape(' '.join(s['missing_words']))}</p>"
                 f"<p><b>Text in Word not found in PDF:</b> {html.escape(' '.join(s['extra_words']))}</p>")
    doc = f"""<!DOCTYPE html><html><head><meta charset="utf-8"><title>Conversion check: {html.escape(os.path.basename(s['source']))}</title>
<style>body{{font:14px/1.45 system-ui,Segoe UI,sans-serif;margin:24px;color:#222;max-width:1400px}}
table{{border-collapse:collapse;margin:8px 0 18px}}td,th{{border:1px solid #ccc;padding:4px 10px;text-align:right}}
th{{background:#f1f3f6}}img{{max-width:100%;border:1px solid #ddd}}.k{{font-size:28px;font-weight:600}}
.grid{{display:flex;gap:28px;margin:10px 0 20px}}.legend span{{display:inline-block;width:12px;height:12px;margin:0 4px 0 12px;vertical-align:-1px}}</style></head><body>
<h1>Conversion check</h1><p>{html.escape(s['source'])} &rarr; {html.escape(s['docx'])}<br>Engine used: {html.escape(s.get('engine', ''))}</p>
<div class="grid"><div><div class="k">{s['score']}</div>fidelity score</div><div><div class="k">{s['placement_pct']}%</div>words within 1pt of the PDF</div>
<div><div class="k">{s['pixel_pct']}%</div>pixel agreement</div><div><div class="k">{s['text_match_pct']}%</div>text identical</div>
<div><div class="k">{s['pages_word']}/{s['pages_source']}</div>pages</div></div>
<p>Each page below shows the PDF, Word's rendering of the .docx, and an overlay. <span class="legend">
<span style="background:#dc2828"></span>only in PDF<span style="background:#1e5ae6"></span>only in Word<span style="background:#282828"></span>both</span></p>
<h2>Notes</h2><ul>{notes}</ul>{diffs}
<h2>Per page</h2><table><tr><th>Page</th><th>Words</th><th>Placed</th><th>Placed %</th><th>Pixels</th><th>Max vertical offset (pt)</th></tr>{rows}</table>
<h2>Attempts</h2><table><tr><th>Engine</th><th>Pass</th><th>Placed</th><th>Text</th><th>Pages</th></tr>{hist}</table>
{imgs}</body></html>"""
    with open(os.path.join(report_dir, "report.html"), "w", encoding="utf8") as fh:
        fh.write(doc)
