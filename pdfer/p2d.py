"""pdf2docx engine (github.com/ArtifexSoftware/pdf2docx) plus a cleanup pass that makes its output
edit like a hand-made document without changing how it looks."""
from __future__ import annotations

import copy
import logging
import os
from collections import Counter

from docx import Document
from docx.oxml.ns import qn

W_T = qn("w:t")
W_RPR = qn("w:rPr")
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def _visible_text_blocks(self, **settings):
    """Replacement for pdf2docx's RawPageFitz._preprocess_text.

    pdf2docx drops a whole text block when any hidden span (render mode 3) overlaps one of its spans
    in the same font. Old Distiller files draw invisible runs of spaces inside body paragraphs, so
    every such paragraph vanished. Here only the hidden spans themselves are removed."""
    import pymupdf

    if settings.get("ocr") == 1:
        raise SystemExit("OCR feature is planned but not implemented yet.")
    raw = self.page_engine.get_text(
        "rawdict", flags=pymupdf.TEXT_MEDIABOX_CLIP | pymupdf.TEXT_CID_FOR_UNKNOWN_UNICODE,
        sort=settings.get("sort"))
    try:
        hidden = [(s["font"], s["bbox"]) for s in self.page_engine.get_texttrace() if s["type"] == 3]
    except SystemError:
        hidden = []

    def is_hidden(span):
        if span.get("alpha", 255) == 0:
            return True
        x0, y0, x1, y1 = span["bbox"]
        for font, (a0, b0, a1, b1) in hidden:
            if font == span["font"] and abs(a0 - x0) < 0.5 and abs(b0 - y0) < 0.5 \
                    and abs(a1 - x1) < 0.5 and abs(b1 - y1) < 0.5:
                return True
        return False

    want_hidden = settings.get("ocr") == 2
    blocks = []
    for block in raw.get("blocks", []):
        if block.get("type", 0) != 0:
            blocks.append(block)
            continue
        lines = []
        for line in block["lines"]:
            spans = [s for s in line["spans"] if is_hidden(s) == want_hidden]
            if spans:
                line["spans"] = spans
                lines.append(line)
        if lines:
            block["lines"] = lines
            blocks.append(block)
    return blocks


def run_pdf2docx(src_pdf, out_docx, password=None, **settings):
    """Convert with pdf2docx. Its progress logging is silenced."""
    from pdf2docx import Converter
    from pdf2docx.page.RawPageFitz import RawPageFitz

    logging.disable(logging.WARNING)
    original = RawPageFitz._preprocess_text
    RawPageFitz._preprocess_text = _visible_text_blocks
    try:
        cv = Converter(src_pdf, password=password)
        try:
            cv.convert(out_docx, **settings)
        finally:
            cv.close()
    finally:
        RawPageFitz._preprocess_text = original
        logging.disable(logging.NOTSET)
    return out_docx


# ------------------------------------------------------------------ cleanup

def _rpr_key(r):
    rpr = r.find(W_RPR)
    if rpr is None:
        return ""
    from lxml import etree
    return etree.tostring(rpr, method="c14n")


def _text_only(r):
    """A run holding only formatting and plain text (no tabs, breaks, drawings, fields)."""
    for child in r:
        if child.tag not in (W_RPR, W_T):
            return False
    return True


def _merge_runs(p):
    """Join neighbouring runs whose formatting is identical: pdf2docx writes one run per PDF line."""
    runs = [c for c in p if c.tag == qn("w:r")]
    prev = None
    merged = 0
    for r in list(p):
        if r.tag != qn("w:r") or not _text_only(r):
            prev = None
            continue
        if prev is not None and _rpr_key(prev) == _rpr_key(r):
            pt = prev.findall(W_T)
            rt = r.findall(W_T)
            if pt and rt:
                text = "".join(t.text or "" for t in pt) + "".join(t.text or "" for t in rt)
                for t in pt[1:]:
                    prev.remove(t)
                pt[0].text = text
                if text != text.strip():
                    pt[0].set(XML_SPACE, "preserve")
                p.remove(r)
                merged += 1
                continue
        prev = r
    return merged


def _attr(el, name):
    return el.get(qn("w:" + name)) if el is not None else None


def _dominant(body):
    """Most common (font, size, colour) by character count."""
    cnt = Counter()
    for r in body.iter(qn("w:r")):
        n = sum(len(t.text or "") for t in r.findall(W_T))
        if not n:
            continue
        rpr = r.find(W_RPR)
        rf = rpr.find(qn("w:rFonts")) if rpr is not None else None
        sz = rpr.find(qn("w:sz")) if rpr is not None else None
        col = rpr.find(qn("w:color")) if rpr is not None else None
        cnt[(_attr(rf, "ascii"), _attr(sz, "val"), _attr(col, "val"))] += n
    return cnt.most_common(1)[0][0] if cnt else (None, None, None)


def _set_normal(doc, font, size, color):
    st = doc.styles["Normal"]
    rpr = st.element.get_or_add_rPr()
    if font:
        rf = rpr.find(qn("w:rFonts"))
        if rf is None:
            rf = rpr.makeelement(qn("w:rFonts"), {})
            rpr.insert(0, rf)
        for a in list(rf.attrib):
            del rf.attrib[a]
        for a in ("ascii", "hAnsi", "eastAsia", "cs"):
            rf.set(qn("w:" + a), font)
    if size:
        for tag in ("w:sz", "w:szCs"):
            e = rpr.find(qn(tag))
            if e is None:
                e = rpr.makeelement(qn(tag), {})
                rpr.append(e)
            e.set(qn("w:val"), size)
    if color and color.upper() not in ("000000", "AUTO"):
        e = rpr.find(qn("w:color"))
        if e is None:
            e = rpr.makeelement(qn("w:color"), {})
            rpr.append(e)
        e.set(qn("w:val"), color)
    # keep the document defaults in step so new styles and text start from the same font
    dd = doc.styles.element.find(qn("w:docDefaults"))
    if dd is not None and font:
        drf = dd.find(qn("w:rPrDefault")).find(qn("w:rPr")).find(qn("w:rFonts"))
        if drf is not None:
            for a in list(drf.attrib):
                del drf.attrib[a]
            for a in ("ascii", "hAnsi", "eastAsia", "cs"):
                drf.set(qn("w:" + a), font)


def _strip_defaults(body, font, size, color):
    """Remove run formatting that only repeats the Normal style (and explicit 'not bold' etc.)."""
    for rpr in body.iter(W_RPR):
        rf = rpr.find(qn("w:rFonts"))
        if rf is not None and font and all(v == font for v in rf.attrib.values()):
            rpr.remove(rf)
        for tag in ("w:sz", "w:szCs"):
            e = rpr.find(qn(tag))
            if e is not None and size and _attr(e, "val") == size:
                rpr.remove(e)
        col = rpr.find(qn("w:color"))
        if col is not None and _attr(col, "val") and (
                _attr(col, "val") == color or (_attr(col, "val") == "000000" and (color in (None, "000000")))):
            rpr.remove(col)
        for tag in ("w:b", "w:i", "w:bCs", "w:iCs"):
            e = rpr.find(qn(tag))
            if e is not None and _attr(e, "val") in ("0", "false"):
                rpr.remove(e)
    # empty rPr elements are noise
    for rpr in list(body.iter(W_RPR)):
        if len(rpr) == 0 and not rpr.attrib and rpr.getparent().tag == qn("w:r"):
            rpr.getparent().remove(rpr)


def _fix_font_names(root):
    """pdf2docx copies PDF font names ('TimesNewRoman,Bold', 'Times', 'ArialMT'); Word has no fonts by
    those names and substitutes others with different sizes. Use the installed family, with the
    style part of the name turned into bold/italic."""
    from . import fonts
    for rf in list(root.iter(qn("w:rFonts"))):
        name = rf.get(qn("w:ascii")) or rf.get(qn("w:hAnsi"))
        if not name:
            continue
        info = fonts.resolve(name)
        if info.family == name and not (info.bold or info.italic):
            continue
        for a in ("ascii", "hAnsi", "eastAsia", "cs"):
            rf.set(qn("w:" + a), info.family)
        rpr = rf.getparent()
        for flag, tag in ((info.bold, "w:b"), (info.italic, "w:i")):
            if flag:
                e = rpr.find(qn(tag))
                if e is None:
                    e = rpr.makeelement(qn(tag), {})
                    # keep schema order: b and i come right after rFonts
                    rf.addnext(e) if tag == "w:b" or rpr.find(qn("w:b")) is None else rpr.find(qn("w:b")).addnext(e)
                elif e.get(qn("w:val")) in ("0", "false"):
                    del e.attrib[qn("w:val")]


def _run_text(r):
    return "".join(t.text or "" for t in r.findall(W_T))


def _run_size(r, default):
    rpr = r.find(W_RPR)
    sz = rpr.find(qn("w:sz")) if rpr is not None else None
    try:
        return int(sz.get(qn("w:val"))) if sz is not None else default
    except (TypeError, ValueError):
        return default


def _fix_scripts(root, default_size):
    """Footnote marks come through as small digits on the baseline: make them real superscripts
    at the surrounding text size, as Word does when you type one."""
    import re
    mark = re.compile(r"[\d\*\u2020\u2021\u00a7]{1,3}")
    letter = re.compile(r"[a-z]")
    for p in root.iter(qn("w:p")):
        runs = [r for r in p if r.tag == qn("w:r") and _run_text(r)]
        for i, r in enumerate(runs):
            t = _run_text(r)
            core = t.rstrip()
            if core != core.lstrip():
                continue
            attached = i > 0 and _run_text(runs[i - 1])[-1:] not in ("", " ", "\t")
            if not (mark.fullmatch(core) or (attached and letter.fullmatch(core))):
                continue
            size = _run_size(r, default_size)
            nb = None
            if attached:
                nb = runs[i - 1]
            elif i + 1 < len(runs):
                nb = runs[i + 1]
            if nb is None:
                continue
            nsize = _run_size(nb, default_size)
            # a mark glued to the next word ("3Ibid.") is a footnote number even when only a little smaller
            leading = (not attached and i == 0 and core == t and mark.fullmatch(core)
                       and _run_text(nb)[:1].isalpha())
            if size > (0.85 if attached else 0.92 if leading else 0.78) * nsize:
                continue
            if r.find(W_RPR) is not None and r.find(W_RPR).find(qn("w:vertAlign")) is not None:
                continue
            if core != t:
                # keep the space after the mark at normal size, in its own run
                tail = copy.deepcopy(r)
                for e in list(tail):
                    if e.tag not in (W_RPR, W_T):
                        tail.remove(e)
                ts = list(tail.iter(W_T))
                for e in ts[1:]:
                    e.getparent().remove(e)
                ts[0].text = t[len(core):]
                ts[0].set(XML_SPACE, "preserve")
                trpr = tail.find(W_RPR)
                for tag in ("w:sz", "w:szCs"):
                    e = trpr.find(qn(tag)) if trpr is not None else None
                    if e is not None:
                        e.set(qn("w:val"), str(nsize))
                wts = list(r.iter(W_T))
                for e in wts[1:]:
                    e.getparent().remove(e)
                wts[0].text = core
                r.addnext(tail)
            rpr = r.find(W_RPR)
            if rpr is None:
                rpr = r.makeelement(W_RPR, {})
                r.insert(0, rpr)
            if rpr.find(qn("w:vertAlign")) is not None:
                continue
            for tag in ("w:sz", "w:szCs"):
                e = rpr.find(qn(tag))
                if e is not None:
                    e.set(qn("w:val"), str(nsize))
            va = rpr.makeelement(qn("w:vertAlign"), {qn("w:val"): "superscript"})
            rpr.append(va)


def _fix_widths(root):
    """pdf2docx writes fractional character widths (w:w="102.14..."), which Word does not define."""
    for e in list(root.iter(qn("w:w"))):
        if e.getparent().tag != W_RPR:
            continue
        try:
            v = float(e.get(qn("w:val")))
        except (TypeError, ValueError):
            e.getparent().remove(e)
            continue
        if 98 <= v <= 102:
            e.getparent().remove(e)
        else:
            e.set(qn("w:val"), str(int(round(v))))


def _dedupe_cell_props(root):
    """pdf2docx repeats w:tcMar once per merged column; Word keeps the first, so the rest are noise
    (and invalid against the schema)."""
    for tcpr in root.iter(qn("w:tcPr")):
        seen = set()
        for child in list(tcpr):
            if child.tag in seen:
                tcpr.remove(child)
            seen.add(child.tag)


def naturalize(src_docx, out_docx, meta=None, compat15=True, total_pages=1):
    """Same look, cleaner document: merged runs, a Normal style that matches the body text,
    current Word format, ordinary document properties."""
    from .writer import _compat15, _finish_package, _office_user

    doc = Document(src_docx)
    parts = [doc.element.body]
    for s in doc.sections:
        for hf in (s.header, s.footer):
            if not hf.is_linked_to_previous:
                parts.append(hf._element)
    for root in parts + [doc.styles.element]:
        _fix_font_names(root)
    font, size, color = _dominant(doc.element.body)
    for part in parts:
        _fix_widths(part)
        _fix_scripts(part, int(size) if size else 22)
        _dedupe_cell_props(part)
    _set_normal(doc, font, size, color)
    for part in parts:
        for p in part.iter(qn("w:p")):
            _merge_runs(p)
        _strip_defaults(part, font, size, color)
        # run merging can leave mergeable neighbours once redundant formatting is gone
        for p in part.iter(qn("w:p")):
            _merge_runs(p)
    if compat15:
        _compat15(doc)
    cp = doc.core_properties
    meta = meta or {}
    author = _office_user() or (meta.get("author") or "").strip()
    cp.author = author
    cp.last_modified_by = author
    cp.title = meta.get("title") or ""
    cp.comments = ""
    import datetime as _dt
    now = _dt.datetime.now(_dt.timezone.utc).replace(microsecond=0, tzinfo=None)
    cp.created = now
    cp.modified = now
    cp.revision = 1
    doc.save(out_docx)
    _finish_package(out_docx, total_pages, doc)
    return out_docx


# ------------------------------------------------------------------ page-edge furniture

def find_edge_furniture(pages, band=0.05):
    """Text repeated near the very top/bottom edge of most pages (licence stamps, running heads and
    page numbers): it belongs in Word's header and footer, not in the body."""
    import re
    if len(pages) < 2:
        return {}, {}
    H = pages[0].height
    seen = {}
    for pg in pages:
        for r in pg.rows:
            if r.baseline < band * H or r.y0 > (1 - band) * H:
                key = (round(r.baseline), re.sub(r"\d+", "#", r.text))
                seen.setdefault(key, []).append(r)
    need = max(2, int(0.6 * len(pages) + 0.5))
    head, foot = {}, {}
    for (y, _), rows in seen.items():
        if len({r.page for r in rows}) >= need:
            for r in rows:
                (head if y < H / 2 else foot).setdefault(r.page, []).append(r)
    return head, foot


def strip_rows(src_pdf, out_pdf, rows_by_page, password=None):
    """Copy of the PDF with the given text rows removed (images and drawings untouched)."""
    import pymupdf
    doc = pymupdf.open(src_pdf)
    if doc.needs_pass:
        doc.authenticate(password or "")
    for pno, rows in rows_by_page.items():
        page = doc[pno]
        for r in rows:
            rect = pymupdf.Rect(min(c.x0 for c in r.chars), min(c.y0 for c in r.chars),
                                max(c.x1 for c in r.chars), max(c.y1 for c in r.chars))
            page.add_redact_annot(rect + (-0.5, -0.5, 0.5, 0.5))
        page.apply_redactions(images=0, graphics=0, text=0)
    doc.save(out_pdf, garbage=1, encryption=pymupdf.PDF_ENCRYPT_NONE)
    doc.close()
    return out_pdf


def margin_factors(pages, head, foot):
    """pdf2docx margin factors that leave room for the header and footer above/below the body."""
    H = pages[0].height
    top_f, bot_f = 0.5, 0.5
    hb = max((max(c.y1 for c in r.chars) for rs in head.values() for r in rs), default=None)
    ft = min((min(c.y0 for c in r.chars) for rs in foot.values() for r in rs), default=None)
    furn = {id(r) for d in (head, foot) for rs in d.values() for r in rs}
    body = [r for pg in pages for r in pg.rows if id(r) not in furn]
    tops = [min(r.y0 for r in pg.rows if id(r) not in furn) for pg in pages if any(id(r) not in furn for r in pg.rows)]
    bots = [max(r.y1 for r in pg.rows if id(r) not in furn) for pg in pages if any(id(r) not in furn for r in pg.rows)]
    if hb is not None and tops:
        ct = min(tops)
        if ct > hb:
            top_f = min(1.0, max(0.5, (hb + 1.5) / ct))
    if ft is not None and bots:
        cb = H - max(bots)
        if cb > H - ft:
            bot_f = min(1.0, max(0.5, (H - ft + 1.5) / cb))
    return top_f, bot_f


def _furniture_para(par, row, left_margin, page_no, right_margin=72.0):
    """One header/footer line built like typed text: runs per style, tabs between columns,
    a PAGE field where the PDF shows the page number."""
    from docx.oxml import OxmlElement
    from docx.shared import Pt, RGBColor
    from docx.text.run import Run

    pf = par.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    pf.left_indent = Pt(row.x0 - left_margin)
    # page-edge text runs into the side margins: let the line use the full page width
    pf.right_indent = Pt(-right_margin + 2)
    pf.tab_stops.clear_all() if hasattr(pf.tab_stops, "clear_all") else None
    for seg_i, seg in enumerate(row.segments):
        if seg_i > 0:
            pf.tab_stops.add_tab_stop(Pt(seg.x0 - left_margin))
            par.add_run().add_tab()
        for wi, w in enumerate(seg.words):
            text = ("" if wi == 0 else " ") + w.text
            c = w.chars[0]
            if w.text.isdigit() and int(w.text) == page_no + 1:
                if wi:
                    par.add_run(" ")
                fld = OxmlElement("w:fldSimple")
                fld.set(qn("w:instr"), " PAGE ")
                r_el = OxmlElement("w:r")
                fld.append(r_el)
                par._p.append(fld)
                run = Run(r_el, par)
                run.text = w.text
            else:
                run = par.add_run(text)
            f = run.font
            f.name = c.family
            f.size = Pt(round(c.size * 2) / 2)
            f.bold = c.bold or None
            f.italic = c.italic or None
            if c.color != "000000":
                f.color.rgb = RGBColor.from_string(c.color)


def add_furniture(docx_path, head, foot, page_h):
    """Put the edge text into the document's header and footer (shared by every page)."""
    from docx.shared import Pt

    doc = Document(docx_path)
    if not head and not foot:
        return
    sec = doc.sections[0]
    lm = sec.left_margin.pt if sec.left_margin is not None else 72.0
    rm = sec.right_margin.pt if sec.right_margin is not None else 72.0
    if head:
        p0 = min(head)
        rows = sorted(head[p0], key=lambda r: r.baseline)
        hdr = sec.header
        hdr.is_linked_to_previous = False
        sec.header_distance = Pt(max(0.0, min(min(c.y0 for c in r.chars) for r in rows)))
        for i, r in enumerate(rows):
            par = hdr.paragraphs[0] if i == 0 else hdr.add_paragraph()
            _furniture_para(par, r, lm, p0, rm)
    if foot:
        p0 = min(foot)
        rows = sorted(foot[p0], key=lambda r: r.baseline)
        ftr = sec.footer
        ftr.is_linked_to_previous = False
        sec.footer_distance = Pt(max(0.0, page_h - max(max(c.y1 for c in r.chars) for r in rows)))
        for i, r in enumerate(rows):
            par = ftr.paragraphs[0] if i == 0 else ftr.add_paragraph()
            _furniture_para(par, r, lm, p0, rm)
    for s in list(doc.sections)[1:]:
        s.header.is_linked_to_previous = True
        s.footer.is_linked_to_previous = True
        s.header_distance = sec.header_distance
        s.footer_distance = sec.footer_distance
    doc.save(docx_path)


# ------------------------------------------------------------------ measured correction

def _doc_paragraphs(doc):
    """Body paragraphs in document order (including those in table cells), with their words."""
    out = []
    for p in doc.element.body.iter(qn("w:p")):
        words = "".join(t.text or "" for t in p.iter(W_T)).split()
        out.append((p, words))
    return out


def _spacing_el(p):
    ppr = p.find(qn("w:pPr"))
    if ppr is None:
        return None
    return ppr.find(qn("w:spacing"))


def _page_map(res):
    """Word page -> the PDF page it shows. A PDF page that overflows in Word pushes every later page
    back by one; pairing pages by the words they hold lets the later pages be corrected in the same
    pass. Only the first Word page of each PDF page is paired (overflow pages are not)."""
    from collections import Counter as _C

    votes = {}
    for m in res.matches:
        votes.setdefault(m.out.page, _C())[m.src.page] += 1
    first = {}
    for op in sorted(votes):
        spg = votes[op].most_common(1)[0][0]
        first.setdefault(spg, op)
    return {op: spg for spg, op in first.items()}


def tune(docx_path, out_pdf_words, res, scale_limit=0.6):
    """Correct line spacing and space-before of pdf2docx paragraphs from one Word rendering.
    Returns the number of paragraphs changed."""
    import difflib
    import statistics
    from .verify import _norm

    doc = Document(docx_path)
    paras = _doc_paragraphs(doc)
    flat, owner, widx = [], [], []
    for i, (p, ws) in enumerate(paras):
        for k, w in enumerate(ws):
            flat.append(_norm(w))
            owner.append(i)
            widx.append(k)
    outw = out_pdf_words
    sm = difflib.SequenceMatcher(None, flat, [_norm(w.text) for w in outw], autojunk=False)
    para_of_out, word_no = {}, {}
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            for k in range(i2 - i1):
                para_of_out[id(outw[j1 + k])] = owner[i1 + k]
                word_no[id(outw[j1 + k])] = widx[i1 + k]
    _map_leftovers(paras, outw, para_of_out, word_no, _norm)
    src_of_out = {id(m.out): m.src for m in res.matches}
    per = {}
    for w in outw:
        pi = para_of_out.get(id(w))
        sw = src_of_out.get(id(w))
        if pi is not None and sw is not None:
            per.setdefault(pi, []).append((sw, w))
    changed = 0
    pmap = _page_map(res)
    sections = list(doc.sections)
    sec_of, _ = _section_of_paragraphs(doc)
    prev_last = None   # (page, dy) of the previous measured paragraph's last line
    table_prev, cell_first = {}, {}
    for pi in sorted(per):
        pairs = per[pi]
        p = paras[pi][0]
        # measure within one output page and one source page (the paragraph may have moved pages)
        op, spg = pairs[0][1].page, pairs[0][0].page
        pairs = [(a, b) for a, b in pairs if b.page == op and a.page == spg]
        rows = {}
        for sw, ow in pairs:
            rows.setdefault(round(ow.base, 1), []).append((sw, ow))
        keys = sorted(rows)
        dys = [statistics.median(sw_ow[1].base - sw_ow[0].base for sw_ow in rows[k]) for k in keys]
        srcb = [statistics.median(sw.base for sw, _ in rows[k]) for k in keys]
        page = (op, spg)
        same_page = pmap.get(op) == spg
        sp = _spacing_el(p)
        # line pitch
        if len(keys) >= 3 and sp is not None and sp.get(qn("w:line")):
            out_pitch = (keys[-1] - keys[0]) / (len(keys) - 1)
            src_pitch = (srcb[-1] - srcb[0]) / (len(keys) - 1)
            if out_pitch > 0 and src_pitch > 0 and abs(out_pitch - src_pitch) * (len(keys) - 1) > 0.4:
                line = int(sp.get(qn("w:line")))
                rule = sp.get(qn("w:lineRule")) or "auto"
                if rule == "auto":
                    ratio = 1 + 0.7 * (max(scale_limit, min(1 / scale_limit, src_pitch / out_pitch)) - 1)
                    sp.set(qn("w:line"), str(max(60, int(round(line * ratio)))))
                else:
                    sp.set(qn("w:line"), str(max(60, int(round(line + 0.7 * (src_pitch - out_pitch) * 20)))))
                changed += 1
        # alignment: justified in the PDF when its full lines all end at one edge with stretched spaces
        ppr = p.find(qn("w:pPr"))
        if ppr is not None and same_page:
            changed += _fit_alignment(ppr, pairs)
        # line breaks: Word should wrap where the PDF does
        if ppr is not None and same_page:
            area = None
            sec = sections[sec_of[pi]] if sec_of[pi] < len(sections) else None
            if sec is not None and p.getparent().tag == qn("w:body") and sec.page_width is not None:
                area = (sec.left_margin.pt, sec.page_width.pt - sec.right_margin.pt)
            changed += _fit_breaks(p, ppr, pairs, area, word_no)
        # space before, relative to the previous paragraph on the same page (the first paragraph of a
        # table cell in a row of fixed height is placed by the table pass below)
        tc = p.getparent()
        in_row = tc.tag == qn("w:tc") and tc.find(qn("w:p")) is p and _row_height_el(tc.getparent()) is not None
        if in_row:
            tbl = tc.getparent().getparent()
            table_prev.setdefault(tbl, prev_last)
            cell_first[p] = (page, dys[0], same_page)
        elif prev_last is not None and prev_last[0] == page and same_page and sp is not None:
            delta = dys[0] - prev_last[1]
            if abs(delta) > 0.3:
                before = int(sp.get(qn("w:before")) or 0)
                sp.set(qn("w:before"), str(max(0, int(round(before - 0.7 * delta * 20)))))
                changed += 1
        elif (sp is not None and op not in pmap and pmap.get(op - 1) == spg and prev_last is not None
              and prev_last[0] == (op - 1, spg)):
            # first paragraph pushed onto an overflow page: its position can't be measured there,
            # so take space off above it until it is back on its page
            before = int(sp.get(qn("w:before")) or 0)
            if before > 0:
                sp.set(qn("w:before"), str(max(0, before - max(120, before // 6))))
                changed += 1
        prev_last = (page, dys[-1])
    changed += _fit_table_rows(table_prev, cell_first)
    changed += _global_offsets(doc, res, per, paras)
    doc.save(docx_path)
    return changed


def _map_leftovers(paras, outw, para_of_out, word_no, norm):
    """Paragraphs the in-order match missed (table cells whose reading order differs from the
    document order, such as a merged cell holding a whole column): find their words in the output
    near where the neighbouring paragraphs ended up."""
    pos = {id(w): j for j, w in enumerate(outw)}
    toks = [norm(w.text) for w in outw]
    mapped_paras = {}
    for w in outw:
        pi = para_of_out.get(id(w))
        if pi is not None:
            mapped_paras.setdefault(pi, []).append(pos[id(w)])
    cursor = 0
    for pi, (p, ws) in enumerate(paras):
        if pi in mapped_paras:
            cursor = max(mapped_paras[pi])
            continue
        words = [norm(w) for w in ws]
        n = len(words)
        if not n or n > 40:
            continue
        best = None
        for j in range(len(outw) - n + 1):
            if toks[j] != words[0] or toks[j:j + n] != words:
                continue
            if any(id(outw[j + k]) in para_of_out for k in range(n)):
                continue
            d = abs(j - cursor)
            if best is None or d < best[0]:
                best = (d, j)
        if best is None or best[0] > 400:
            continue
        j = best[1]
        for k in range(n):
            para_of_out[id(outw[j + k])] = pi
            word_no[id(outw[j + k])] = k
        cursor = j + n - 1


def _row_height_el(tr):
    trpr = tr.find(qn("w:trPr"))
    h = trpr.find(qn("w:trHeight")) if trpr is not None else None
    return h if h is not None and h.get(qn("w:val")) else None


def _fit_table_rows(table_prev, cell_first, damp=0.9):
    """Table rows of fixed height: each row starts where the previous row's height puts it, and the
    text sits inside its cell by the paragraph's space before.  Correct both from the measured rows."""
    import statistics

    changed = 0
    for tbl, prev in table_prev.items():
        rows = []
        for tr in tbl.findall(qn("w:tr")):
            cells = []
            for tc in tr.findall(qn("w:tc")):
                p = tc.find(qn("w:p"))
                if p is not None and p in cell_first and cell_first[p][2]:
                    cells.append((p, cell_first[p][0], cell_first[p][1]))
            rows.append((tr, cells))
        last = prev          # (page, dy) of what comes before the row
        prev_tr = None
        for tr, cells in rows:
            if not cells:
                prev_tr, last = tr, None
                continue
            page = cells[0][1]
            cells = [c for c in cells if c[1] == page]
            row_dy = row_med = statistics.median(c[2] for c in cells)
            # where the row starts: the previous row's height (or, for the first row, the space before)
            if last is not None and last[0] == page and abs(row_dy - last[1]) > 0.3:
                delta = row_dy - last[1]
                h = _row_height_el(prev_tr) if prev_tr is not None else None
                if h is not None:
                    h.set(qn("w:val"), str(max(20, int(round(int(h.get(qn("w:val"))) - damp * delta * 20)))))
                    changed += 1
                elif prev_tr is None:
                    for p, _, _ in cells:
                        sp = _spacing_el(p)
                        if sp is not None:
                            b = int(sp.get(qn("w:before")) or 0)
                            sp.set(qn("w:before"), str(max(0, int(round(b - damp * delta * 20)))))
                    changed += 1
            # each cell's text inside the row, relative to the row's median
            for p, _, dy in cells:
                off = dy - row_med
                sp = _spacing_el(p)
                if sp is not None and abs(off) > 0.3:
                    b = int(sp.get(qn("w:before")) or 0)
                    sp.set(qn("w:before"), str(max(0, int(round(b - damp * off * 20)))))
                    changed += 1
            last = (page, row_med)
            prev_tr = tr
    return changed


def _section_of_paragraphs(doc):
    """Section index of every w:p in document order (same order as _doc_paragraphs), and whether each
    section starts on a new page."""
    W_PPR, W_SECT, W_TYPE = qn("w:pPr"), qn("w:sectPr"), qn("w:type")
    sec_of, starts_page, cur = [], [], 0
    for p in doc.element.body.iter(qn("w:p")):
        sec_of.append(cur)
        ppr = p.find(W_PPR)
        sp = ppr.find(W_SECT) if ppr is not None else None
        if sp is not None:
            cur += 1
    for sp in doc.element.body.iter(W_SECT):
        t = sp.find(W_TYPE)
        starts_page.append(t is None or t.get(qn("w:val")) != "continuous")   # section i's own type
    return sec_of, starts_page


def _para_height(p, default_size=11.0):
    """Height Word gives a header/footer paragraph (single lines only), in points."""
    from . import fonts

    ppr = p.find(qn("w:pPr"))
    sp = ppr.find(qn("w:spacing")) if ppr is not None else None
    sizes, fam = [], "Arial"
    for r in p.iter(qn("w:r")):
        sizes.append(_run_size(r, default_size * 2) / 2)
        rf = r.find(W_RPR)
        f = rf.find(qn("w:rFonts")) if rf is not None else None
        if f is not None and f.get(qn("w:ascii")):
            fam = f.get(qn("w:ascii"))
    single = max(sizes or [default_size]) * fonts.family_metrics(fam).line
    h = single
    if sp is not None:
        line, rule = sp.get(qn("w:line")), sp.get(qn("w:lineRule")) or "auto"
        if line:
            h = single * int(line) / 240 if rule == "auto" else (int(line) / 20 if rule == "exact"
                                                                 else max(single, int(line) / 20))
        h += int(sp.get(qn("w:before")) or 0) / 20 + int(sp.get(qn("w:after")) or 0) / 20
    return h


def _shift_section_top(paras_in_sec, amount):
    """Move a section's first content up by `amount` points, taking the space from the space before
    and the empty spacer paragraphs pdf2docx puts at the top of a page.  Returns what was taken."""
    taken = 0.0
    for p in paras_in_sec[:3]:
        if taken >= amount - 0.05:
            break
        sp = _spacing_el(p)
        if sp is None:
            continue
        before = int(sp.get(qn("w:before")) or 0)
        use = min(before, int(round((amount - taken) * 20)))
        if use > 0:
            sp.set(qn("w:before"), str(before - use))
            taken += use / 20
        empty = not "".join(t.text or "" for t in p.iter(W_T)).strip()
        if empty and sp.get(qn("w:lineRule")) == "exact" and taken < amount - 0.05:
            line = int(sp.get(qn("w:line")) or 0)
            use = min(line - 20, int(round((amount - taken) * 20)))
            if use > 0:
                sp.set(qn("w:line"), str(line - use))
                taken += use / 20
        if not empty:
            break
    return taken


def _global_offsets(doc, res, per, paras):
    """Where the header and footer sit, and where the body starts on each page.  Word starts the body
    at the top margin or below the header, whichever is lower; the top margin is kept just below the
    header so the header and the body can be placed independently."""
    import statistics
    from docx.shared import Pt

    changed = 0
    pmap = _page_map(res)
    sections = list(doc.sections)
    sec0 = sections[0]
    H = sec0.page_height.pt if sec0.page_height is not None else None
    hdr_paras = [p for p in sec0.header._element.iter(qn("w:p"))] if sec0.header_distance is not None else []
    old_hd = sec0.header_distance.pt if sec0.header_distance is not None else 36.0
    hb_old = old_hd + sum(_para_height(p) for p in hdr_paras) if hdr_paras else 0.0
    new_hd = old_hd
    if H:
        head = [m for m in res.matches if pmap.get(m.out.page) == m.src.page and m.src.base < 0.05 * H]
        foot = [m for m in res.matches if pmap.get(m.out.page) == m.src.page and m.src.base > 0.95 * H]
        if head:
            dy = statistics.median(m.dy for m in head)
            dx = statistics.median(m.dx for m in head)
            if abs(dy) > 0.3 and sec0.header_distance is not None:
                new_hd = max(0.0, old_hd - dy)
                for s_ in sections:
                    s_.header_distance = Pt(new_hd)
                changed += 1
            if abs(dx) > 0.3:
                for par in sec0.header.paragraphs:
                    li = par.paragraph_format.left_indent
                    par.paragraph_format.left_indent = Pt((li.pt if li is not None else 0) - dx)
                changed += 1
        if foot:
            dy = statistics.median(m.dy for m in foot)
            dx = statistics.median(m.dx for m in foot)
            if abs(dy) > 0.3 and sec0.footer_distance is not None:
                fd = max(0.0, sec0.footer_distance.pt + dy)
                for s_ in sections:
                    s_.footer_distance = Pt(fd)
                changed += 1
            if abs(dx) > 0.3:
                for par in sec0.footer.paragraphs:
                    li = par.paragraph_format.left_indent
                    par.paragraph_format.left_indent = Pt((li.pt if li is not None else 0) - dx)
                changed += 1
    hb_new = hb_old + (new_hd - old_hd) if hdr_paras else 0.0
    # body top, per section that starts a page: measured on that page's first few lines
    sec_of, starts_page = _section_of_paragraphs(doc)
    by_sec = {}
    for pi in sorted(per):
        by_sec.setdefault(sec_of[pi], []).append(pi)
    sec_paras = {}
    for pi, (p, _) in enumerate(paras):
        sec_paras.setdefault(sec_of[pi], []).append(p)
    for si, pis in by_sec.items():
        if si >= len(sections) or not starts_page[si] or sections[si].top_margin is None:
            continue
        pairs = [pr for pi in pis for pr in per[pi] if pmap.get(pr[1].page) == pr[0].page and
                 (H is None or 0.05 * H <= pr[0].base <= 0.95 * H)]
        if not pairs:
            continue
        page = min(ow.page for _, ow in pairs)
        pairs = [pr for pr in pairs if pr[1].page == page]
        rows = sorted({round(sw.base) for sw, _ in pairs})[:5]
        top = [ow.base - sw.base for sw, ow in pairs if round(sw.base) in rows]
        dy = statistics.median(top)
        if abs(dy) <= 0.3:
            continue
        sec = sections[si]
        old_t = sec.top_margin.pt
        start_old = max(old_t, hb_old)
        want = start_old - 0.9 * dy
        floor = hb_new + 1.0 if hdr_paras else 0.0
        if want >= floor:
            sec.top_margin = Pt(want)
        else:
            sec.top_margin = Pt(floor)
            _shift_section_top(sec_paras.get(si, []), floor - want)
        changed += 1
    return changed


def _run_spacing(r):
    rpr = r.find(W_RPR)
    el = rpr.find(qn("w:spacing")) if rpr is not None else None
    try:
        return int(el.get(qn("w:val"))) if el is not None else 0
    except (TypeError, ValueError):
        return 0


def _set_run_spacing(r, twips):
    rpr = r.find(W_RPR)
    if rpr is None:
        if not twips:
            return
        rpr = r.makeelement(W_RPR, {})
        r.insert(0, rpr)
    el = rpr.find(qn("w:spacing"))
    if not twips:
        if el is not None:
            rpr.remove(el)
        return
    if el is None:
        el = rpr.makeelement(qn("w:spacing"), {})
        # schema order: ... w:spacing comes after the font/size/colour group but before w:w, w:kern,
        # w:position, w:sz; put it before the first of those that is present
        after = [qn(t) for t in ("w:w", "w:kern", "w:position", "w:sz", "w:szCs", "w:highlight", "w:u",
                                 "w:effect", "w:bdr", "w:shd", "w:fitText", "w:vertAlign", "w:rtl", "w:cs",
                                 "w:em", "w:lang", "w:eastAsianLayout", "w:specVanish", "w:oMath")]
        nxt = next((c for c in rpr if c.tag in after), None)
        (nxt.addprevious(el) if nxt is not None else rpr.append(el))
    el.set(qn("w:val"), str(twips))


MAX_CS = 0.3        # most letter spacing added or taken away to match a line break, in points
SQUEEZE_EM, SQUEEZE_WORD, SQUEEZE_SPACE = 0.078, 0.35, 0.235   # Word's justified-line squeeze (measured)


def _add_spacing(p, ranges):
    """Add letter spacing to the characters of the paragraph in each (start, end, twips) range,
    splitting runs where the amount changes."""
    import re

    lim = int(MAX_CS * 20)

    def total(base, add):
        return max(-lim, min(lim, base + add))     # passes add up; keep the total small

    def amount(a):
        for s_, e_, t_ in ranges:
            if s_ <= a < e_:
                return t_
        return 0

    pos = 0
    for r in list(p.iter(qn("w:r"))):
        ts = r.findall(W_T)
        text = "".join(t.text or "" for t in ts)
        if not text:
            continue
        rs, re_ = pos, pos + len(text)
        pos = re_
        cuts = sorted({rs, re_} | {x for a, b, _ in ranges for x in (a, b) if rs < x < re_})
        segs = [(cuts[i], cuts[i + 1]) for i in range(len(cuts) - 1)]
        base = _run_spacing(r)
        if len(segs) == 1 or not _text_only(r) or len(ts) != 1:
            t_ = amount(rs)
            if t_:
                _set_run_spacing(r, total(base, t_))
            continue
        for a, b in segs:
            nr = copy.deepcopy(r)
            t = nr.find(W_T)
            t.text = text[a - rs:b - rs]
            if t.text != t.text.strip():
                t.set(XML_SPACE, "preserve")
            _set_run_spacing(nr, total(base, amount(a)))
            r.addprevious(nr)
        r.getparent().remove(r)


def _fit_alignment(ppr, pairs):
    """Justify a paragraph whose PDF lines are justified, and un-justify one whose PDF lines are ragged.
    Needs three lines or more: the full ones show the edge and the spacing."""
    import statistics
    from . import fonts

    rows = {}
    for sw, _ in pairs:
        rows.setdefault(id(sw.row), []).append(sw)
    rows = [sorted(v, key=lambda w: w.x0) for v in sorted(rows.values(), key=lambda v: v[0].base)]
    full = [r for r in rows[:-1] if len(r) >= 4]
    if len(rows) < 3 or len(full) < 2:
        return 0
    ch = full[0][0].word.chars[0] if full[0][0].word is not None else None
    if ch is None:
        return 0
    space = fonts.space_width(ch.family) * ch.size
    ends = [r[-1].x1 for r in full]
    gaps = [statistics.median(r[j + 1].x0 - r[j].x1 for j in range(len(r) - 1)) for r in full]
    edge = statistics.median(ends)
    at_edge = sum(abs(e - edge) <= 1.0 for e in ends)
    flush = at_edge >= 2 and at_edge >= 0.75 * len(ends)
    varied = max(gaps) - min(gaps) > 0.25 * space
    jc = ppr.find(qn("w:jc"))
    cur = jc.get(qn("w:val")) if jc is not None else "left"
    if flush and varied and cur in ("left", "start"):
        want = "both"
    elif cur == "both" and at_edge < 0.5 * len(ends) and not varied:
        want = "left"
    else:
        return 0
    if jc is None:
        jc = ppr.makeelement(qn("w:jc"), {})
        after = [qn(t) for t in ("w:textDirection", "w:textAlignment", "w:textboxTightWrap",
                                 "w:outlineLvl", "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr", "w:pPrChange")]
        nxt = next((c for c in ppr if c.tag in after), None)
        (nxt.addprevious(jc) if nxt is not None else ppr.append(jc))
    jc.set(qn("w:val"), want)
    return 1


def _fit_breaks(p, ppr, pairs, area=None, word_no=None):
    """Make Word break the paragraph's lines where the PDF does, the way a person would: put the right
    edge where the PDF's justified lines end, then condense or expand the letter spacing by a fraction
    of a point (Font > Advanced > Spacing): for the whole paragraph when one amount works, otherwise for
    the words of each line that needs it.  Lines still wrap on their own, so editing reflows normally.
    `area` is (left, right) of the section's text area on the page, for ragged-right paragraphs."""
    import re
    import statistics
    from . import fonts

    by_src = {}
    for sw, ow in pairs:
        by_src.setdefault(id(sw.row), []).append((sw, ow))
    src_rows = [sorted(v, key=lambda t: t[0].x0) for v in sorted(by_src.values(), key=lambda v: v[0][0].base)]
    if len(src_rows) < 2:
        return 0
    breaks_ok = all(len({id(ow.row) for _, ow in grp}) == 1 for grp in src_rows) and \
        len({id(grp[0][1].row) for grp in src_rows}) == len(src_rows)
    if breaks_ok:
        return 0
    out_rows = {}
    for _, ow in pairs:
        out_rows.setdefault(id(ow.row), []).append(ow)
    ordered = sorted(out_rows.values(), key=lambda v: v[0].base)
    jc = ppr.find(qn("w:jc"))
    justified = jc is not None and jc.get(qn("w:val")) in ("both", "distribute")
    ind = ppr.find(qn("w:ind"))
    right = int(ind.get(qn("w:right")) or 0) if ind is not None else 0
    if justified and len(ordered) >= 2:
        edge = statistics.median(max(w.x1 for w in ws) for ws in ordered[:-1])     # Word's right edge now
        target = statistics.median(max(sw.x1 for sw, _ in grp) for grp in src_rows[:-1])
    elif area is not None:
        edge = target = area[1] - right / 20
    else:
        return 0
    first_start = min(w.x0 for w in ordered[0])
    rest = [min(w.x0 for w in ws) for ws in ordered[1:]]
    body_start = statistics.median(rest) if rest else first_start
    sw0 = src_rows[0][0][0]
    ch = sw0.word.chars[0] if sw0.word is not None else None
    space = fonts.space_width(ch.family) * ch.size if ch is not None else 2.75
    m = 0.15
    size = ch.size if ch is not None else 11.0

    def allow(nspaces, last):
        """How far past the right edge a justified line may run: Word (2013 and later) squeezes the
        spaces to take one more word, by up to 0.08em plus 35% of that word, and at most about a
        quarter of each space (measured)."""
        if not justified or nspaces <= 0:
            return 0.0
        return min(SQUEEZE_EM * size + SQUEEZE_WORD * last, SQUEEZE_SPACE * space * nspaces)

    def window(i):
        """Letter spacing change (points) that keeps source line i whole and pushes the next word down."""
        grp = src_rows[i]
        start = first_start if i == 0 else body_start
        n = sum(len(ow.text) for _, ow in grp) + len(grp) - 1
        nat = start + sum(ow.x1 - ow.x0 for _, ow in grp) + space * (len(grp) - 1)
        last = grp[-1][1]
        hi = (target + allow(len(grp) - 1, last.x1 - last.x0) - m - nat) / max(1, n)
        lo = -1e9
        if i + 1 < len(src_rows):
            w = src_rows[i + 1][0][1]
            n2 = n + 1 + len(w.text)
            lo = (target + allow(len(grp), w.x1 - w.x0) + m - nat - space - (w.x1 - w.x0)) / n2
        return lo, hi

    wins = [window(i) for i in range(len(src_rows))]
    lo = max(a for a, _ in wins)
    hi = min(b for _, b in wins)
    changed = 0
    if abs(edge - target) >= 0.05:
        if ind is None:
            ind = ppr.makeelement(qn("w:ind"), {})
            (jc.addprevious(ind) if jc is not None else ppr.append(ind))
        ind.set(qn("w:right"), str(int(round(right + (edge - target) * 20))))
        changed = 1

    def pick(a, b):
        """Whole twips in (a, b], smallest first; None when there is none within the limit."""
        lim = int(MAX_CS * 20)
        ts = [t for t in range(-lim, lim + 1) if a * 20 < t <= b * 20]
        return min(ts, key=abs) if ts else None

    whole = pick(lo, hi)
    if whole is not None:
        if whole:
            _add_spacing(p, [(0, 10 ** 9, whole)])
            changed = 1
        return changed
    if word_no is None:
        return changed
    # one amount per line
    text = "".join(t.text or "" for t in p.iter(W_T))
    spans = [mm.start() for mm in re.finditer(r"\S+", text)]
    firsts = []
    for grp in src_rows:
        ks = [word_no.get(id(ow)) for _, ow in grp]
        ks = [k for k in ks if k is not None and k < len(spans)]
        firsts.append(min(ks) if ks else None)
    ranges = []
    for i, (a, b) in enumerate(wins):
        if firsts[i] is None or (a < 0 <= b):
            continue
        t = pick(a, b)
        if not t:
            continue
        s0 = spans[firsts[i]]
        nxt = next((f for f in firsts[i + 1:] if f is not None), None)
        s1 = spans[nxt] if nxt is not None else len(text)
        ranges.append((s0, s1, t))
    if ranges:
        _add_spacing(p, ranges)
        _merge_runs(p)
        changed = 1
    return changed


# ------------------------------------------------------------------ merged columns

def _grid_cells(tr):
    """(grid column, tc) for each cell of a table row."""
    out, col = [], 0
    for tc in tr.findall(qn("w:tc")):
        out.append((col, tc))
        pr = tc.find(qn("w:tcPr"))
        span = pr.find(qn("w:gridSpan")) if pr is not None else None
        col += int(span.get(qn("w:val"))) if span is not None else 1
    return out


def _vmerge(tc):
    pr = tc.find(qn("w:tcPr"))
    vm = pr.find(qn("w:vMerge")) if pr is not None else None
    if vm is None:
        return None
    return vm.get(qn("w:val")) or "continue"


def _cell_tokens(tc, norm):
    """The cell's words, each with the run properties of the run it starts in."""
    toks = []
    for p in tc.findall(qn("w:p")):
        for r in p.iter(qn("w:r")):
            rpr = r.find(W_RPR)
            for el in r:
                if el.tag == W_T:
                    for w in (el.text or "").split():
                        toks.append((norm(w), w, rpr))
    return toks


def _find_anchor(rows_by_page, words, after=None):
    """Source rows containing `words` in order and side by side: [(page, baseline, last x1)].
    `after` = (page, baseline): only matches below it on the same page."""
    hits = []
    target = "".join(words)          # spacing may differ (pdf2docx can join "Levinson" and "54")
    for page, rows in rows_by_page.items():
        if after is not None and page != after[0]:
            continue
        for base, ws in rows:
            if after is not None and base <= after[1] + 1:
                continue
            for j in range(len(ws)):
                acc, k = "", j
                while k < len(ws) and len(acc) < len(target):
                    acc += ws[k][0]
                    k += 1
                if acc == target:
                    hits.append((page, base, ws[k - 1][2], ws[j][1]))
                    break
    return hits


def split_merged_columns(docx_path, pages):
    """pdf2docx sometimes writes a table column as one vertically merged cell holding every row's text,
    separated by line breaks, so the entries drift away from their rows.  Where the PDF shows each entry
    on its row's line, give every row its own cell with its own text, as a person would type it.
    Returns the number of cells split."""
    from .verify import _norm, src_words

    rows_by_page = {}
    by_row = {}
    for w in src_words(pages):
        by_row.setdefault((w.page, id(w.row)), (w.page, w.base, []))[2].append(w)
    for page, base, ws in by_row.values():
        ws.sort(key=lambda w: w.x0)
        rows_by_page.setdefault(page, []).append((base, [(_norm(w.text), w.x0, w.x1) for w in ws]))
    for rs in rows_by_page.values():
        rs.sort(key=lambda t: t[0])

    doc = Document(docx_path)
    split = 0
    for tbl in list(doc.element.body.iter(qn("w:tbl"))):
        trs = tbl.findall(qn("w:tr"))
        for ri, tr in enumerate(trs):
            for col, tc in _grid_cells(tr):
                if _vmerge(tc) != "restart" or not _cell_tokens(tc, _norm):
                    continue
                span = [(tr, tc)]
                for tr2 in trs[ri + 1:]:
                    nxt = dict(_grid_cells(tr2)).get(col)
                    if nxt is None or _vmerge(nxt) != "continue":
                        break
                    span.append((tr2, nxt))
                if len(span) >= 2 and _split_one(span, col, rows_by_page, _norm):
                    split += 1
    if split:
        doc.save(docx_path)
    return split


def _split_one(span, col, rows_by_page, norm):
    # 1. where each row's other cells are in the PDF
    anchors = []
    for tr, _ in span:
        words = []
        for c, tc in _grid_cells(tr):
            if c < col and _vmerge(tc) != "continue":
                words += [t[0] for t in _cell_tokens(tc, norm)]
        anchors.append(words)
    found = [None] * len(span)
    first = next((i for i, a in enumerate(anchors) if a), None)
    if first is None:
        return False
    best = None
    for cand in _find_anchor(rows_by_page, anchors[first]):
        got = {first: cand}
        prev = cand
        for i in range(first + 1, len(span)):
            if not anchors[i]:
                continue
            hit = _find_anchor(rows_by_page, anchors[i], (prev[0], prev[1]))
            if hit:
                got[i] = prev = min(hit, key=lambda h: h[1])
        if best is None or len(got) > len(best):
            best = got
    if not best or len(best) < max(2, 0.6 * len(span)):
        return False
    for i, h in best.items():
        found[i] = h
    page = found[first][0]
    left = max(h[2] for h in found if h is not None)            # the column starts right of the anchors
    top = found[first][1] - 2
    last_i = max(i for i, h in enumerate(found) if h is not None)
    bottom = found[last_i][1] + 40
    # 2. the merged column's lines in the PDF
    merged_tc = span[0][1]
    toks = _cell_tokens(merged_tc, norm)
    lines = []
    for base, ws in rows_by_page[page]:
        if top <= base <= bottom:
            words = [w[0] for w in ws if w[1] > left + 1]
            if words:
                lines.append((base, words))
    flat = [w for _, ws in lines for w in ws]
    want = [t[0] for t in toks]
    if flat[:len(want)] != want:
        return False
    used = 0
    kept = []
    for base, ws in lines:
        if used >= len(want):
            break
        kept.append((base, ws))
        used += len(ws)
    # 3. entries must sit on their rows' lines (a quote box spanning rows does not)
    on_row = sum(1 for h in found if h is not None and any(abs(b - h[1]) <= 1.5 for b, _ in kept))
    if on_row < 0.7 * sum(1 for h in found if h is not None):
        return False
    # 4. each PDF line goes to the row whose anchor is at or above it
    ys = [(h[1] if h is not None else None) for h in found]
    per_row = [[] for _ in span]
    k = 0
    for base, ws in kept:
        ri = max((i for i, y in enumerate(ys) if y is not None and y <= base + 1.5), default=0)
        per_row[ri].extend(toks[k:k + len(ws)])
        k += len(ws)
    # 5. rewrite: every row gets its own cell, formatted like the merged one
    template = merged_tc.find(qn("w:p"))
    mar = merged_tc.find(qn("w:tcPr")).find(qn("w:tcMar"))
    for (tr, tc), entry in zip(span, per_row):
        pr = tc.find(qn("w:tcPr"))
        vm = pr.find(qn("w:vMerge"))
        if vm is not None:
            pr.remove(vm)
        if mar is not None and tc is not merged_tc:
            old_mar = pr.find(qn("w:tcMar"))
            if old_mar is not None:
                pr.remove(old_mar)
            # schema order: tcW, gridSpan, vMerge, tcBorders, shd, noWrap, tcMar, ...
            later = [qn(t) for t in ("w:textDirection", "w:tcFitText", "w:vAlign", "w:hideMark")]
            nxt = next((c for c in pr if c.tag in later), None)
            (nxt.addprevious(copy.deepcopy(mar)) if nxt is not None else pr.append(copy.deepcopy(mar)))
        for p in tc.findall(qn("w:p")):
            tc.remove(p)
        p = copy.deepcopy(template)
        for child in list(p):
            if child.tag != qn("w:pPr"):
                p.remove(child)
        ppr = p.find(qn("w:pPr"))
        # line spacing and offset like the row's other cells (the merged cell's were stretched)
        sib = next((c.find(qn("w:p")) for c_, c in _grid_cells(tr) if c is not tc and c_ < col and
                    c.find(qn("w:p")) is not None and c.find(qn("w:p")).find(qn("w:pPr")) is not None), None)
        if ppr is not None and sib is not None:
            ssp = sib.find(qn("w:pPr")).find(qn("w:spacing"))
            sp = ppr.find(qn("w:spacing"))
            if ssp is not None:
                if sp is not None:
                    ppr.replace(sp, copy.deepcopy(ssp))
                else:
                    ppr.append(copy.deepcopy(ssp))
        if ppr is not None:
            jc = ppr.find(qn("w:jc"))
            if jc is not None:
                jc.set(qn("w:val"), "left")
        # runs: consecutive words with the same formatting share a run
        groups = []
        for _, text, rpr in entry:
            key = None if rpr is None else rpr.xml if hasattr(rpr, "xml") else None
            if groups and groups[-1][0] == key:
                groups[-1][2].append(text)
            else:
                groups.append((key, rpr, [text]))
        for gi, (_, rpr, words) in enumerate(groups):
            r = p.makeelement(qn("w:r"), {})
            if rpr is not None:
                r.append(copy.deepcopy(rpr))
            t = r.makeelement(W_T, {})
            t.text = " ".join(words) + (" " if gi + 1 < len(groups) else "")
            if t.text != t.text.strip():
                t.set(XML_SPACE, "preserve")
            r.append(t)
            p.append(r)
        tc.append(p)
    return True


# ------------------------------------------------------------------ pages that overflow

def _has_text(el):
    return any((t.text or "").strip() for t in el.iter(W_T))


def _tbl_width(tbl):
    grid = tbl.find(qn("w:tblGrid"))
    return sum(float(g.get(qn("w:w")) or 0) for g in grid) / 20 if grid is not None else 0.0


def _exact_rows(tbl):
    """Exact row heights (pt) of a table, or None if any row's height is not fixed."""
    out = []
    for tr in tbl.findall(qn("w:tr")):
        h = _row_height_el(tr)
        if h is None or h.get(qn("w:hRule")) != "exact":
            return None
        out.append((h, float(h.get(qn("w:val"))) / 20))
    return out


def _exact_para_height(p):
    """Height of an empty paragraph with exact line spacing, or None if it can't be known exactly."""
    if _has_text(p) or p.find(".//" + qn("w:drawing")) is not None:
        return None
    ppr = p.find(qn("w:pPr"))
    sp = ppr.find(qn("w:spacing")) if ppr is not None else None
    if sp is None or sp.get(qn("w:lineRule")) != "exact":
        return None
    return (int(float(sp.get(qn("w:line")) or 0)) + int(float(sp.get(qn("w:before")) or 0)) +
            int(float(sp.get(qn("w:after")) or 0))) / 20


_PPR_ORDER = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
              "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
              "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
              "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
              "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
              "sectPr", "pPrChange"]


def _insert_ppr_child(ppr, el):
    """Insert a pPr child in schema order."""
    name = el.tag.split("}")[1]
    pos = _PPR_ORDER.index(name)
    for child in ppr:
        cname = child.tag.split("}")[1]
        if cname in _PPR_ORDER and _PPR_ORDER.index(cname) > pos:
            child.addprevious(el)
            return
    ppr.append(el)


def _is_overlay_table(tbl, flow_top, flow_bottom, drawings, left_margin):
    """pdf2docx sometimes builds ruling lines drawn over a table a second time, as a table with borders
    and no text placed after it. Word then needs room for both. True when this text-free table's lines
    sit on the page where the table before it already is (flow_top..flow_bottom)."""
    rows = _exact_rows(tbl)
    if not rows:
        return False
    height = sum(h for _, h in rows)
    tp = tbl.find(qn("w:tblPr"))
    ind_el = tp.find(qn("w:tblInd")) if tp is not None else None
    ind = float(ind_el.get(qn("w:w")) or 0) / 20 if ind_el is not None else 0.0
    x0 = left_margin + ind
    x1 = x0 + _tbl_width(tbl)
    tops, bottoms = [], []
    for d in drawings:
        if d[0] >= x0 - 2 and d[2] <= x1 + 2:
            tops.append(d[1])
            bottoms.append(d[3])
    if not tops:
        return False
    y0, y1 = min(tops), max(bottoms)
    if abs((y1 - y0) - height) > 0.05 * height + 2:
        return False
    overlap = min(y1, flow_bottom) - max(y0, flow_top)
    return overlap > 0.5 * height


def _set_exact(p, twips):
    sp = p.find(qn("w:pPr")).find(qn("w:spacing"))
    sp.set(qn("w:line"), str(max(1, int(twips))))
    sp.set(qn("w:before"), "0")
    sp.set(qn("w:after"), "0")


def _take_room(els, rows, over):
    """Free `over` points on a page of fixed-height content, from empty spacer paragraphs first, so no
    text is cut off. Returns the number of changes."""
    changed = 0
    tables = [i for i, el in enumerate(els) if el.tag == qn("w:tbl")]
    last_tbl = tables[-1] if tables else -1
    # 1. empty spacers after the last table (the section's own paragraph mark stays)
    for el in list(els[last_tbl + 1:-1]):
        if over <= 0:
            break
        h = _exact_para_height(el)
        if h is not None:
            el.getparent().remove(el)
            els.remove(el)
            over -= h
            changed += 1
    # 2. empty spacers above the first table
    for el in els[:tables[0]] if tables else []:
        if over <= 0:
            break
        h = _exact_para_height(el)
        if h is not None and h > 0.1:
            cut = min(h - 0.05, over)
            _set_exact(el, round((h - cut) * 20))
            over -= cut
            changed += 1
    if over <= 0:
        return changed
    # 3. the tallest fixed row: move its content up by shrinking the empty spacers at the top of its
    #    cells, and shorten the row by the same amount
    el_h, h = max(rows, key=lambda r: r[1])
    tr = el_h.getparent().getparent()
    room_in_cells = None
    for tc in tr.findall(qn("w:tc")):
        free = 0.0
        for child in tc:
            if child.tag != qn("w:p"):
                break
            ph = _exact_para_height(child)
            if ph is None:
                break
            free += ph - 0.05
        if _has_text(tc) or tc.find(".//" + qn("w:tbl")) is not None:
            room_in_cells = free if room_in_cells is None else min(room_in_cells, free)
    shift = min(over, room_in_cells or 0.0)
    if shift > 0:
        for tc in tr.findall(qn("w:tc")):
            left = shift
            for child in list(tc):
                if child.tag != qn("w:p") or left <= 0:
                    break
                ph = _exact_para_height(child)
                if ph is None:
                    break
                cut = min(ph - 0.05, left)
                _set_exact(child, round((ph - cut) * 20))
                left -= cut
    # 4. whatever is still over comes off the row (only small amounts)
    cut = shift + max(0.0, over - shift) if over - shift <= 0.03 * h else shift
    if cut > 0:
        el_h.set(qn("w:val"), str(int((h - cut) * 20)))
        changed += 1
    return changed


def fit_pages(docx_path, src_pdf, password=None):
    """Keep each PDF page on one Word page. pdf2docx gives every page its own section; a page whose
    content is fixed-height (a table with exact rows, spacer paragraphs) can still overflow, because
    Word moves the body's bottom up when the footer reaches above the bottom margin. Returns the
    number of changes."""
    import pymupdf

    with pymupdf.open(src_pdf) as pdf:
        if pdf.needs_pass:
            pdf.authenticate(password or "")
        drawings = [[tuple(d["rect"]) for d in pg.get_drawings()] for pg in pdf]
    doc = Document(docx_path)
    body = doc.element.body
    sections = list(doc.sections)
    groups, cur = [], []
    for el in body:
        if el.tag == qn("w:sectPr"):
            continue
        cur.append(el)
        if el.tag == qn("w:p") and el.find(qn("w:pPr") + "/" + qn("w:sectPr")) is not None:
            groups.append(cur)
            cur = []
    if cur:
        groups.append(cur)
    if len(groups) != len(sections) or len(groups) != len(drawings):
        return 0
    changed = 0
    for si, (els, sec) in enumerate(zip(groups, sections)):
        if sec.page_height is None or sec.top_margin is None or sec.bottom_margin is None:
            continue
        left = sec.left_margin.pt if sec.left_margin is not None else 72.0
        y, prev = sec.top_margin.pt, None
        for el in list(els):
            if el.tag == qn("w:p"):
                h = _exact_para_height(el)
                y = y + h if h is not None else None
                continue
            if el.tag != qn("w:tbl") or y is None:
                continue
            rows = _exact_rows(el)
            if rows is None:
                y, prev = None, None
                continue
            h = sum(r[1] for r in rows)
            if prev is not None and not _has_text(el) and _is_overlay_table(el, prev[0], prev[1], drawings[si], left):
                el.getparent().remove(el)
                els.remove(el)
                changed += 1
                continue
            prev = (y, y + h)
            y += h
        # the room Word really gives the body on this page
        hdr = [p for p in sec.header._element.iter(qn("w:p"))] if sec.header_distance is not None else []
        ftr = [p for p in sec.footer._element.iter(qn("w:p"))] if sec.footer_distance is not None else []
        top = max(sec.top_margin.pt, sec.header_distance.pt + sum(_para_height(p) for p in hdr)
                  if hdr and _has_text(sec.header._element) else 0.0)
        bottom = max(sec.bottom_margin.pt, sec.footer_distance.pt + sum(_para_height(p) for p in ftr)
                     if ftr and _has_text(sec.footer._element) else 0.0)
        room = sec.page_height.pt - top - bottom
        empties = [el for el in els if el.tag == qn("w:p") and _exact_para_height(el) is None
                   and not _has_text(el) and el.find(".//" + qn("w:drawing")) is None]
        fixed = all(el in empties or (el.tag == qn("w:p") and _exact_para_height(el) is not None) or
                    (el.tag == qn("w:tbl") and (_exact_rows(el) is not None or
                                                el.find(qn("w:tblPr") + "/" + qn("w:tblpPr")) is not None))
                    for el in els)
        if fixed and empties and any(el.tag == qn("w:tbl") for el in els):
            for el in empties:          # an empty paragraph mark only needs a sliver of height
                ppr = el.find(qn("w:pPr"))
                if ppr is None:
                    ppr = el.makeelement(qn("w:pPr"), {})
                    el.insert(0, ppr)
                sp = ppr.find(qn("w:spacing"))
                if sp is None:
                    sp = ppr.makeelement(qn("w:spacing"), {})
                    _insert_ppr_child(ppr, sp)
                sp.set(qn("w:before"), "0")
                sp.set(qn("w:after"), "0")
                sp.set(qn("w:line"), "20")
                sp.set(qn("w:lineRule"), "exact")
                changed += 1
        used, rows = 0.0, []
        for el in els:
            if el.tag == qn("w:tbl"):
                tp = el.find(qn("w:tblPr"))
                if tp is not None and tp.find(qn("w:tblpPr")) is not None:
                    continue
                r = _exact_rows(el)
                if r is None:
                    used = None
                    break
                rows.extend(r)
                used += sum(h for _, h in r) + 1.0       # borders
            elif el.tag == qn("w:p"):
                h = _exact_para_height(el)
                if h is None:
                    used = None
                    break
                used += h
        if used is None or not rows:
            continue
        over = used - room + 2.0
        if over <= 0:
            continue
        changed += _take_room(els, rows, over)
    if changed:
        doc.save(docx_path)
    return changed


def fill_missing_fonts(docx_path, src_pdf, password=None):
    """pdf2docx writes an empty font name for some text (rotated table cells), so Word shows it in the
    Normal font. Look each such run's words up in the PDF and use the font they are drawn in there."""
    import re

    import pymupdf

    from . import fonts

    doc = Document(docx_path)
    runs = [rf for rf in doc.element.body.iter(qn("w:rFonts")) if not (rf.get(qn("w:ascii")) or rf.get(qn("w:hAnsi")))
            and rf.getparent().getparent().tag == qn("w:r")]
    if not runs:
        return 0
    votes, phrases = {}, {}
    with pymupdf.open(src_pdf) as pdf:
        if pdf.needs_pass:
            pdf.authenticate(password or "")
        for page in pdf:
            for b in page.get_text("dict")["blocks"]:
                for ln in b.get("lines", []):
                    for sp in ln["spans"]:
                        phrases.setdefault(" ".join(sp["text"].split()), Counter())[sp["font"]] += 1
                        for tok in re.findall(r"\S+", sp["text"]):
                            votes.setdefault(tok, Counter())[sp["font"]] += 1
    n = 0
    for rf in runs:
        r = rf.getparent().getparent()
        text = "".join(t.text or "" for t in r.iter(W_T))
        c = Counter(phrases.get(" ".join(text.split()), {}))
        if not c:
            for tok in re.findall(r"\S+", text):
                c.update(votes.get(tok, {}))
        if not c:
            continue
        rpr = rf.getparent()
        style = tuple(e is not None and e.get(qn("w:val")) not in ("0", "false")
                      for e in (rpr.find(qn("w:b")), rpr.find(qn("w:i"))))
        same = Counter({f: k for f, k in c.items()
                        if (fonts.resolve(f).bold, fonts.resolve(f).italic) == style})
        name = (same or c).most_common(1)[0][0]
        for a in ("ascii", "hAnsi", "eastAsia", "cs"):
            rf.set(qn("w:" + a), name)      # the PDF name; naturalize maps it to an installed font
        n += 1
    if n:
        doc.save(docx_path)
    return n
