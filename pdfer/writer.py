"""Write a DocLayout to .docx using ordinary Word constructs (styles, numbering, tab stops,
tables, page-anchored shapes) so the result edits like a hand-made document."""
from __future__ import annotations

import datetime as _dt
import io
import re
import shutil
import tempfile
import zipfile
from collections import Counter

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Emu, Pt, RGBColor

from .layout import StyleDef

EMU = 12700
NS_WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
ALIGN = {"left": None, "center": WD_ALIGN_PARAGRAPH.CENTER, "right": WD_ALIGN_PARAGRAPH.RIGHT,
         "both": WD_ALIGN_PARAGRAPH.JUSTIFY}
TABK = {"left": WD_TAB_ALIGNMENT.LEFT, "right": WD_TAB_ALIGNMENT.RIGHT,
        "center": WD_TAB_ALIGNMENT.CENTER, "decimal": WD_TAB_ALIGNMENT.DECIMAL}
STYLE_IDS = {"Normal": "Normal", "Heading 1": "Heading1", "Heading 2": "Heading2", "Heading 3": "Heading3",
             "Title": "Title", "List Paragraph": "ListParagraph", "Header": "Header", "Footer": "Footer"}


def tw(pt):
    return int(round(pt * 20))


# ------------------------------------------------------------------ styles

def _reset_style(style, keep=("w:keepNext", "w:keepLines", "w:outlineLvl")):
    el = style.element
    for tag in ("w:pPr", "w:rPr"):
        pr = el.find(qn(tag))
        if pr is None:
            continue
        for child in list(pr):
            if child.tag not in {qn(k) for k in keep}:
                pr.remove(child)


def _apply_style(doc, sd: StyleDef, normal: StyleDef):
    try:
        st = doc.styles[sd.name]
    except KeyError:
        from docx.enum.style import WD_STYLE_TYPE
        st = doc.styles.add_style(sd.name, WD_STYLE_TYPE.PARAGRAPH)
        st.base_style = doc.styles["Normal"]
    _reset_style(st)
    f = st.font
    is_normal = sd.name == "Normal"
    if is_normal or sd.family != normal.family:
        f.name = sd.family
        rf = st.element.rPr.find(qn("w:rFonts"))
        rf.set(qn("w:cs"), sd.family)
        rf.set(qn("w:eastAsia"), sd.family)
    if is_normal or sd.size != normal.size:
        f.size = Pt(sd.size)
    if is_normal or sd.bold != normal.bold:
        f.bold = sd.bold
    if is_normal or sd.italic != normal.italic:
        f.italic = sd.italic
    if is_normal or sd.color != normal.color:
        if sd.color != "000000" or not is_normal:
            f.color.rgb = RGBColor.from_string(sd.color)
    pf = st.paragraph_format
    pf.space_before = Pt(sd.before)
    pf.space_after = Pt(sd.after)
    pf.line_spacing = sd.line
    if sd.keep_next:
        pf.keep_with_next = True
    if sd.contextual:
        pPr = st.element.get_or_add_pPr()
        pPr.insert_element_before(OxmlElement("w:contextualSpacing"), "w:mirrorIndents", "w:suppressOverlap",
                                  "w:jc", "w:textDirection", "w:textAlignment", "w:textboxTightWrap",
                                  "w:outlineLvl", "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr", "w:pPrChange")


def _setup_styles(doc, styles, kern=False):
    normal = styles["Normal"]
    # document defaults follow the body font (no theme fonts, no template spacing)
    sroot = doc.styles.element
    dd = sroot.find(qn("w:docDefaults"))
    rpr = dd.find(qn("w:rPrDefault")).find(qn("w:rPr"))
    rf = rpr.find(qn("w:rFonts"))
    for a in list(rf.attrib):
        del rf.attrib[a]
    for a in ("ascii", "hAnsi", "cs", "eastAsia"):
        rf.set(qn("w:" + a), normal.family)
    for tag in ("w:sz", "w:szCs"):
        e = rpr.find(qn(tag))
        if e is not None:
            e.set(qn("w:val"), str(int(round(normal.size * 2))))
    if kern:
        k = OxmlElement("w:kern")
        k.set(qn("w:val"), "16")  # kerning for fonts 8 pt and above
        rpr.insert_element_before(k, "w:position", "w:sz", "w:szCs", "w:highlight", "w:u", "w:effect",
                                  "w:bdr", "w:shd", "w:fitText", "w:vertAlign", "w:rtl", "w:cs", "w:em",
                                  "w:lang", "w:eastAsianLayout", "w:specVanish", "w:oMath")
    ppr = dd.find(qn("w:pPrDefault")).find(qn("w:pPr"))
    sp = ppr.find(qn("w:spacing"))
    sp.set(qn("w:after"), "0")
    sp.set(qn("w:line"), "240")
    _apply_style(doc, normal, normal)
    for name, sd in styles.items():
        if name != "Normal":
            _apply_style(doc, sd, normal)
    for name in ("Header", "Footer"):
        if name not in styles:
            _apply_style(doc, StyleDef(name, normal.family, normal.size, normal.bold, normal.italic,
                                       normal.color, line=1.0), normal)


def plan_style_spacing(layout):
    """Pick style space-before/after values that match most paragraph gaps, as a person would set them."""
    styles = layout.styles
    seqs = _sequences(layout)
    after_by = {}
    for seq in seqs:
        for i in range(1, len(seq)):
            a, b = seq[i - 1], seq[i]
            if a.kind in ("text", "list", "tabs") and b.kind in ("text", "list", "tabs") and not b.page_break:
                after_by.setdefault((a.style, b.style), []).append(round(max(0, b.gap) * 2) / 2)
    nn = after_by.get(("Normal", "Normal"), [])
    normal_after = Counter(nn).most_common(1)[0][0] if nn else 0.0
    styles["Normal"].after = normal_after
    for name, sd in styles.items():
        if name.startswith("Heading") or name == "Title":
            nxt = [g for (a, b), gs in after_by.items() if a == name for g in gs]
            sd.after = Counter(nxt).most_common(1)[0][0] if nxt else 0.0
            prv = [g for (a, b), gs in after_by.items() if b == name for g in gs]
            sd.before = Counter(prv).most_common(1)[0][0] if prv else 0.0
    if "List Paragraph" in styles:
        lp = styles["List Paragraph"]
        inner = after_by.get(("List Paragraph", "List Paragraph"), [])
        lp.after = normal_after
        if inner and Counter(inner).most_common(1)[0][0] == 0 and normal_after > 0:
            lp.contextual = True
        elif inner:
            lp.after = Counter(inner).most_common(1)[0][0]


def _flow_key(p):
    return (id(p.region) if p.region is not None else None, p.column)


def body_sequences(body):
    """Runs of body elements whose spacing chains together: a page break, a column change or a
    section change starts a new run."""
    seqs, cur = [], []
    for p in body:
        if cur and (p.page_break or _flow_key(p) != _flow_key(cur[-1])):
            seqs.append(cur)
            cur = []
        cur.append(p)
    if cur:
        seqs.append(cur)
    return seqs


def _sequences(layout):
    seqs = body_sequences(layout.body)
    seqs.append(layout.header)
    seqs.append(layout.footer)
    for p in layout.body:
        if p.kind == "table":
            for c in p.table.cells:
                seqs.append(c.paras)
    return seqs


def _spacing(seq, styles, in_cell=False):
    """Per-paragraph space before/after overrides that produce each paragraph's gap.
    Word separates two paragraphs by max(space after of the first, space before of the second)."""
    plan = {p: [None, None] for p in seq}
    eff_after = {}

    def st(p):
        return styles.get(p.style, styles["Normal"])

    def set_after(p, v):
        eff_after[p] = v
        plan[p][1] = None if abs(v - st(p).after) <= 0.04 else v

    prev = None
    for p in seq:
        g = max(0.0, p.gap)
        if p.kind == "table":
            if prev is not None and prev.kind != "table":
                set_after(prev, g)
            prev = p
            continue
        s = st(p)
        if prev is None and p.page_break:
            eff_after[p] = s.after
            prev = p
            continue
        if prev is None or prev.kind == "table":
            before = g
        else:
            if s.contextual and prev.style == p.style:
                eff_after[p] = s.after
                prev = p
                continue
            a = eff_after[prev]
            if a > g + 0.04:
                set_after(prev, g)
                a = g
            if abs(a - g) <= 0.04 and s.before <= g + 0.04:
                before = s.before          # the previous paragraph's space after already gives the gap
            else:
                before = g
        if abs(before - s.before) > 0.04:
            plan[p][0] = before
        eff_after[p] = s.after
        prev = p
    if in_cell and prev is not None and prev.kind != "table":
        set_after(prev, 0.0)
    return plan


# ------------------------------------------------------------------ runs

def _tokens(p, total_pages):
    """(text, char) tokens; char carries formatting. Special texts: \\t tab, \\u00ad soft hyphen,
    and ('FIELD', name) for page fields."""
    toks = []
    rows = p.rows
    for ri, row in enumerate(rows):
        segs = row.segments
        start_seg = 0
        if p.kind == "list" and ri == 0:
            # drop the marker word: Word draws it from the numbering definition
            first_words = segs[0].words[1:]
            seg_list = ([first_words] if first_words else []) + [s.words for s in segs[1:]]
        else:
            seg_list = [s.words for s in segs]
        if p.kind == "tabs" and p.lead_tab and ri == 0:
            toks.append(("\t", None))
        if ri > 0 and toks:
            prev_tok = toks[-1]
            first_c = seg_list[0][0].chars[0] if seg_list and seg_list[0] else None
            if prev_tok[0] == "-" and first_c is not None and first_c.c.islower() and len(toks) >= 2 and toks[-2][0].isalpha() and toks[-2][0].islower():
                toks[-1] = ("\u00ad", prev_tok[1])
            elif prev_tok[0] in ("-", "‐"):
                pass
            else:
                toks.append((" ", _space_style(prev_tok[1], first_c)))
        for si, words in enumerate(seg_list):
            if si > 0:
                toks.append(("\t", None))
            for wi, w in enumerate(words):
                if wi > 0:
                    toks.append((" ", _space_style(words[wi - 1].chars[-1], w.chars[0])))
                if p.container in ("header", "footer") and w.text.isdigit() and not any(c.c for c in w.chars if not c.c.isdigit()):
                    n = int(w.text)
                    if n == p.page + 1:
                        toks.append((("FIELD", "PAGE"), w.chars[0]))
                        continue
                    if n == total_pages and total_pages > 1:
                        toks.append((("FIELD", "NUMPAGES"), w.chars[0]))
                        continue
                for c in w.chars:
                    toks.append((c.c, c))
    return toks


def _space_style(a, b):
    if a is None:
        return b
    if b is None:
        return a
    if a.style() == b.style():
        return a
    # prefer the plainer of the two neighbours for the space
    score = lambda c: c.bold + c.italic + c.underline + c.strike + (c.link is not None) + (c.sup != 0)
    if a.underline and b.underline:
        return a
    return a if score(a) <= score(b) else b


def _run_key(c):
    if c is None:
        return None
    return (c.family, c.bold, c.italic, round(c.size * 2) / 2, c.color, c.sup, c.underline, c.strike)


def _format_run(run, c, sd: StyleDef, char_spacing):
    if c is None:
        return
    f = run.font
    if c.family != sd.family:
        f.name = c.family
        rf = run._r.rPr.find(qn("w:rFonts"))
        rf.set(qn("w:cs"), c.family)
    if c.bold != sd.bold:
        f.bold = c.bold
    if c.italic != sd.italic:
        f.italic = c.italic
    size = round(c.size * 2) / 2
    if c.sup:
        f.superscript = c.sup > 0
        f.subscript = c.sup < 0
    elif abs(size - sd.size) > 0.01:
        f.size = Pt(size)
    if c.color != sd.color:
        f.color.rgb = RGBColor.from_string(c.color)
    if c.underline:
        f.underline = True
    if c.strike:
        f.strike = True
    if char_spacing:
        rpr = run._r.get_or_add_rPr()
        sp = OxmlElement("w:spacing")
        sp.set(qn("w:val"), str(int(round(char_spacing * 20))))
        rpr.insert_element_before(sp, "w:w", "w:kern", "w:position", "w:sz", "w:szCs", "w:highlight",
                                  "w:u", "w:effect", "w:bdr", "w:shd", "w:fitText", "w:vertAlign",
                                  "w:rtl", "w:cs", "w:em", "w:lang", "w:eastAsianLayout", "w:specVanish", "w:oMath")


def _emit_runs(par, p, sd, total_pages):
    toks = _tokens(p, total_pages)
    groups = []  # (key, link, [tokens])
    for t, c in toks:
        if t == "\t":
            groups.append(("TAB", None, []))
            continue
        if isinstance(t, tuple):
            groups.append(("FIELD", t[1], [c]))
            continue
        key = _run_key(c)
        link = c.link if c is not None else None
        if groups and groups[-1][0] == key and groups[-1][1] == link and key not in ("TAB", "FIELD"):
            groups[-1][2].append((t, c))
        else:
            groups.append((key, link, [(t, c)]))
    hyperlink, hyper_uri = None, None
    for key, link, items in groups:
        if key == "TAB":
            r = par.add_run()
            r.add_tab()
            hyperlink = None
            continue
        if key == "FIELD":
            fld = OxmlElement("w:fldSimple")
            fld.set(qn("w:instr"), f" {link} ")
            par._p.append(fld)
            from docx.text.run import Run
            r_el = OxmlElement("w:r")
            fld.append(r_el)
            run = Run(r_el, par)
            _format_run(run, items[0], sd, p.char_spacing)
            run.text = str(p.page + 1) if link == "PAGE" else "1"
            hyperlink = None
            continue
        c0 = items[0][1]
        run = par.add_run()
        text = "".join(t for t, _ in items)
        parts = text.split("\u00ad")
        for i, part in enumerate(parts):
            if i > 0:
                run._r.append(OxmlElement("w:softHyphen"))
            if part:
                t_el = OxmlElement("w:t")
                t_el.text = part
                if part != part.strip():
                    t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                run._r.append(t_el)
        _format_run(run, c0, sd, p.char_spacing)
        if link:
            if hyperlink is None or hyper_uri != link:
                rid = par.part.relate_to(link, RT.HYPERLINK, is_external=True)
                hyperlink = OxmlElement("w:hyperlink")
                hyperlink.set(qn("r:id"), rid)
                hyperlink.set(qn("w:history"), "1")
                par._p.append(hyperlink)
                hyper_uri = link
            par._p.remove(run._r)
            hyperlink.append(run._r)
        else:
            hyperlink = None


# ------------------------------------------------------------------ paragraphs

def _emit_para(par, p, styles, plan, total_pages):
    sd = styles.get(p.style, styles["Normal"])
    if p.style != "Normal":
        par.style = p.style
    pf = par.paragraph_format
    al = ALIGN.get(p.align)
    if al is not None:
        pf.alignment = al
    if p.kind != "list":
        if p.left:
            pf.left_indent = Pt(p.left)
        if p.first:
            pf.first_line_indent = Pt(p.first)
    elif getattr(p, "list_override", False):
        pf.left_indent = Pt(p.left)
        pf.first_line_indent = Pt(p.first)
    if p.right:
        pf.right_indent = Pt(p.right)
    for pos, kind in p.tabs:
        pf.tab_stops.add_tab_stop(Pt(pos), TABK[kind])
    if p.line is not None:
        if p.line_rule == "exact":
            pf.line_spacing = Pt(p.line)
            pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        else:
            pf.line_spacing = p.line
    before, after = plan.get(p, (None, None))
    if before is not None:
        pf.space_before = Pt(round(before * 20) / 20)
    if after is not None:
        pf.space_after = Pt(round(after * 20) / 20)
    if p.page_break:
        pf.page_break_before = True
    if p.kind == "list" and p.num_id is not None:
        numPr = par._p.get_or_add_pPr().get_or_add_numPr()
        numPr.get_or_add_ilvl().val = 0
        numPr.get_or_add_numId().val = getattr(p, "word_num_id", p.num_id)
    if p.kind == "empty":
        return
    if p.kind == "figure":
        run = par.add_run()
        r = p.figure.rect
        run.add_picture(io.BytesIO(p.figure.png), width=Emu(int(r.width * EMU)), height=Emu(int(r.height * EMU)))
        return
    _emit_runs(par, p, sd, total_pages)


# ------------------------------------------------------------------ numbering

def _numbering(doc, layout):
    lists = {}
    for p in _all_paras(layout):
        if p.kind == "list" and p.num_id is not None and p.num_id not in lists:
            lists[p.num_id] = p
    if not lists:
        return
    numbering = doc.part.numbering_part.element
    existing = [int(e.get(qn("w:abstractNumId"))) for e in numbering.findall(qn("w:abstractNum"))]
    nums = [int(e.get(qn("w:numId"))) for e in numbering.findall(qn("w:num"))]
    base_abs = max(existing + [0]) + 1
    base_num = max(nums + [0]) + 1
    first_num = numbering.find(qn("w:num"))
    mapping = {}
    for i, (nid, p) in enumerate(sorted(lists.items())):
        aid, numid = base_abs + i, base_num + i
        mapping[nid] = numid
        kind = p.list_key[0]
        mc = p.marker.chars[0]
        text_c = next((c for c in p.rows[0].words[1].chars), mc) if len(p.rows[0].words) > 1 else mc
        rpr = []
        if kind == "bullet":
            glyph = p.list_key[1]
            fmt = "bullet"
            lvl_text, fam = _bullet_glyph(glyph, mc, text_c)
            rpr.append(f'<w:rFonts w:ascii="{fam}" w:hAnsi="{fam}" w:hint="default"/>')
            start = 1
        else:
            (lvl_text, fmt) = p.list_key[1]
            start = p.list_num or 1
            if mc.family != text_c.family:
                rpr.append(f'<w:rFonts w:ascii="{mc.family}" w:hAnsi="{mc.family}" w:hint="default"/>')
            if mc.bold and not text_c.bold:
                rpr.append("<w:b/>")
        if mc.color != text_c.color:
            rpr.append(f'<w:color w:val="{mc.color}"/>')
        if abs(mc.size - text_c.size) > 0.4:
            rpr.append(f'<w:sz w:val="{int(round(mc.size * 2))}"/>')
        left, hang = tw(p.left), tw(-p.first)
        xml = (f'<w:abstractNum xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
               f'w:abstractNumId="{aid}"><w:multiLevelType w:val="hybridMultilevel"/>'
               f'<w:lvl w:ilvl="0"><w:start w:val="{start}"/><w:numFmt w:val="{fmt}"/>'
               f'<w:lvlText w:val="{_xml_attr(lvl_text)}"/><w:lvlJc w:val="left"/>'
               f'<w:pPr><w:ind w:left="{left}" w:hanging="{hang}"/></w:pPr>'
               + (f"<w:rPr>{''.join(rpr)}</w:rPr>" if rpr else "") + "</w:lvl></w:abstractNum>")
        el = parse_xml(xml)
        if first_num is not None:
            first_num.addprevious(el)
        else:
            numbering.append(el)
        num = parse_xml(f'<w:num xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
                        f'w:numId="{numid}"><w:abstractNumId w:val="{aid}"/></w:num>')
        numbering.append(num)
    for p in _all_paras(layout):
        if p.kind == "list" and p.num_id in mapping:
            p.word_num_id = mapping[p.num_id]


# Unicode bullets as symbol-encoded fonts store them (what Word itself writes in list definitions)
_SYMBOL_PUA = {"•": 0xF0B7, "·": 0xF0B7, "●": 0xF0B7}
_WINGDINGS_PUA = {"▪": 0xF0A7, "■": 0xF0A7, "§": 0xF0A7, "✓": 0xF0FC, "✔": 0xF0FC,
                  "ü": 0xF0FC, "Ø": 0xF0D8, "➢": 0xF0D8, "◆": 0xF076, "❖": 0xF076,
                  "q": 0xF071, "¨": 0xF0A8, "n": 0xF06E}


def _bullet_glyph(glyph, mc, text_c):
    """Return (lvlText, font) that draws the source bullet; never a glyph the font lacks."""
    raw = mc.raw_font.lower()
    code = ord(glyph)
    if "symbol" in raw or mc.family == "Symbol":
        if 0xF000 <= code <= 0xF0FF:
            return glyph, "Symbol"
        if glyph in _SYMBOL_PUA:
            return chr(_SYMBOL_PUA[glyph]), "Symbol"
    elif "wingding" in raw or mc.family == "Wingdings":
        if 0xF000 <= code <= 0xF0FF:
            return glyph, "Wingdings"
        if glyph in _WINGDINGS_PUA:
            return chr(_WINGDINGS_PUA[glyph]), "Wingdings"
    if 0xF000 <= code <= 0xF0FF:
        return chr(0xF0B7), "Symbol"
    if mc.family in ("Symbol", "Wingdings", "Webdings"):
        return glyph, text_c.family
    return glyph, mc.family


def _xml_attr(s):
    return s.replace("&", "&amp;").replace('"', "&quot;").replace("<", "&lt;")


def _all_paras(layout):
    for p in layout.body:
        yield p
        if p.kind == "table":
            for c in p.table.cells:
                yield from c.paras
    yield from layout.header
    yield from layout.footer


# ------------------------------------------------------------------ tables

def _border_xml(side, style):
    if style is None:
        return f'<w:{side} w:val="nil"/>'
    w, color = style
    return f'<w:{side} w:val="single" w:sz="{max(2, int(round(w * 8)))}" w:space="0" w:color="{color}"/>'


def _emit_table(doc, p, styles, total_pages):
    tl = p.table
    nrows, ncols = len(tl.ys) - 1, len(tl.xs) - 1
    table = doc.add_table(rows=nrows, cols=ncols)
    if tl.style_grid:
        table.style = doc.styles["Table Grid"]
    table.autofit = False
    tbl = table._tbl
    tblPr = tbl.tblPr
    widths = [tl.xs[i + 1] - tl.xs[i] for i in range(ncols)]
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:w"), str(tw(sum(widths))))
    tblW.set(qn("w:type"), "dxa")
    ind = parse_xml(f'<w:tblInd xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
                    f'w:w="{tw(tl.indent)}" w:type="dxa"/>')
    tblPr.insert_element_before(ind, "w:tblBorders", "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook")
    if abs(tl.pad_l - 5.4) > 0.05:
        mar = parse_xml(f'<w:tblCellMar xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                        f'<w:left w:w="{tw(tl.pad_l)}" w:type="dxa"/><w:right w:w="{tw(tl.pad_r)}" w:type="dxa"/></w:tblCellMar>')
        tblPr.insert_element_before(mar, "w:tblLook")
    for i, gc in enumerate(tbl.tblGrid.findall(qn("w:gridCol"))):
        gc.set(qn("w:w"), str(tw(widths[i])))
    for r, row in enumerate(table.rows):
        row.height = Pt(tl.heights[r])
        row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        for c in range(ncols):
            row.cells[c].width = Pt(widths[c])
    for cell in tl.cells:
        a = table.cell(cell.r0, cell.c0)
        if cell.r1 - cell.r0 > 1 or cell.c1 - cell.c0 > 1:
            a = a.merge(table.cell(cell.r1 - 1, cell.c1 - 1))
        tcPr = a._tc.get_or_add_tcPr()
        if not tl.style_grid:
            b = cell.borders
            xml = ('<w:tcBorders xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                   + _border_xml("top", b.get("top")) + _border_xml("left", b.get("left"))
                   + _border_xml("bottom", b.get("bottom")) + _border_xml("right", b.get("right"))
                   + "</w:tcBorders>")
            tcPr.insert_element_before(parse_xml(xml), "w:shd", "w:noWrap", "w:tcMar", "w:textDirection",
                                       "w:tcFitText", "w:vAlign", "w:hideMark")
        if cell.shade:
            shd = parse_xml(f'<w:shd xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
                            f'w:val="clear" w:color="auto" w:fill="{cell.shade}"/>')
            tcPr.insert_element_before(shd, "w:noWrap", "w:tcMar", "w:textDirection", "w:tcFitText",
                                       "w:vAlign", "w:hideMark")
        if cell.valign == "center":
            a.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        plan = _spacing(cell.paras, styles, in_cell=True)
        for i, cp in enumerate(cell.paras):
            par = a.paragraphs[0] if i == 0 else a.add_paragraph()
            if i == 0 and p.page_break and cell.r0 == 0 and cell.c0 == 0:
                cp.page_break = True
            _emit_para(par, cp, styles, plan, total_pages)
        if not cell.paras:
            par = a.paragraphs[0]
            par.paragraph_format.space_after = Pt(0)
    return table


# ------------------------------------------------------------------ anchored shapes

class _Ids:
    def __init__(self, start=1000):
        self.n = start

    def __call__(self):
        self.n += 1
        return self.n


def _anchor_open(x, y, w, h, z, did, name, behind=True):
    return (f'<wp:anchor xmlns:wp="{NS_WP}" xmlns:a="{NS_A}" xmlns:wps="{NS_WPS}" '
            f'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" '
            f'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            f'distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="{z}" '
            f'behindDoc="{1 if behind else 0}" locked="0" layoutInCell="1" allowOverlap="1">'
            f'<wp:simplePos x="0" y="0"/>'
            f'<wp:positionH relativeFrom="page"><wp:posOffset>{int(x * EMU)}</wp:posOffset></wp:positionH>'
            f'<wp:positionV relativeFrom="page"><wp:posOffset>{int(y * EMU)}</wp:posOffset></wp:positionV>'
            f'<wp:extent cx="{int(w * EMU)}" cy="{int(h * EMU)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>'
            f'<wp:wrapNone/><wp:docPr id="{did}" name="{name} {did}"/><wp:cNvGraphicFramePr/>')


def _shape_xml(kind, geom, fill, stroke, width, x, y, w, h, z, did, radius=0.0, flip=""):
    name = {"line": "Straight Connector", "rect": "Rectangle", "roundRect": "Rectangle: Rounded Corners"}[geom]
    fill_xml = f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>' if fill else "<a:noFill/>"
    if stroke:
        ln = f'<a:ln w="{int(max(width, 0.25) * EMU)}"><a:solidFill><a:srgbClr val="{stroke}"/></a:solidFill></a:ln>'
    else:
        ln = "<a:ln><a:noFill/></a:ln>"
    av = "<a:avLst/>"
    if geom == "roundRect" and min(w, h) > 0:
        av = f'<a:avLst><a:gd name="adj" fmla="val {int(min(50000, radius / min(w, h) * 100000))}"/></a:avLst>'
    cnv = '<wps:cNvCnPr/>' if geom == "line" else "<wps:cNvSpPr/>"
    return (_anchor_open(x, y, w, h, z, did, name)
            + f'<a:graphic><a:graphicData uri="{NS_WPS}"><wps:wsp>{cnv}<wps:spPr>'
            + f'<a:xfrm{flip}><a:off x="0" y="0"/><a:ext cx="{int(w * EMU)}" cy="{int(h * EMU)}"/></a:xfrm>'
            + f'<a:prstGeom prst="{geom}">{av}</a:prstGeom>{fill_xml}{ln}</wps:spPr><wps:bodyPr/></wps:wsp>'
            + "</a:graphicData></a:graphic></wp:anchor>")


def _add_drawing(par, anchor_el, first=True):
    r = OxmlElement("w:r")
    d = OxmlElement("w:drawing")
    d.append(anchor_el)
    r.append(d)
    pPr = par._p.find(qn("w:pPr"))
    if first:
        if pPr is not None:
            pPr.addnext(r)
        else:
            par._p.insert(0, r)
    else:
        par._p.append(r)


def _emit_anchors(doc, layout, page_first_par, ids):
    z = 251650000
    order = {"box": 0, "figure": 1, "line": 2}
    for a in sorted(layout.anchors, key=lambda a: (a.page, order[a.kind])):
        par = page_first_par.get(a.page)
        if par is None:
            continue
        z += 1
        did = ids()
        if a.kind == "box":
            b = a.obj
            r = b.rect
            geom = "roundRect" if b.radius > 0 else "rect"
            xml = _shape_xml("box", geom, b.fill, b.stroke, b.width, r.x0, r.y0, r.width, r.height, z, did, b.radius)
        elif a.kind == "line":
            ln = a.obj
            x, y = ln.x0, ln.y0
            w, h = ln.x1 - ln.x0, ln.y1 - ln.y0
            xml = _shape_xml("line", "line", None, ln.color, ln.width, x, y, w, h, z, did)
        else:
            f = a.obj
            r = f.rect
            inline = doc.part.new_pic_inline(io.BytesIO(f.png), Emu(int(r.width * EMU)), Emu(int(r.height * EMU)))
            graphic = inline.find(qn("a:graphic"))
            xml = _anchor_open(r.x0, r.y0, r.width, r.height, z, did, "Picture") + "</wp:anchor>"
            el = parse_xml(xml)
            el.append(graphic)
            _add_drawing(par, el)
            continue
        _add_drawing(par, parse_xml(xml))


# ------------------------------------------------------------------ document

def write(layout, path, total_pages):
    doc = Document()
    plan_style_spacing(layout)
    _setup_styles(doc, layout.styles, layout.kern)
    _numbering(doc, layout)

    sec = doc.sections[0]
    if layout.page_w > layout.page_h:
        sec.orientation = WD_ORIENT.LANDSCAPE
    sec.page_width = Pt(layout.page_w)
    sec.page_height = Pt(layout.page_h)
    sec.left_margin = Pt(layout.ml)
    sec.right_margin = Pt(layout.mr)
    sec.top_margin = Pt(layout.mt)
    sec.bottom_margin = Pt(layout.mb)
    sec.header_distance = Pt(layout.header_dist)
    sec.footer_distance = Pt(layout.footer_dist)

    styles = layout.styles
    # body, in page sequences so spacing is planned per page
    page_first_par = {}
    seqs = body_sequences(layout.body)
    body = doc.element.body
    prev_kind = None
    last_par = {}          # id(p) -> python-docx paragraph (to attach column breaks / sections)
    for seq in seqs:
        plan = _spacing(seq, styles)
        for p in seq:
            if p.kind == "table":
                if prev_kind == "table":
                    spacer = doc.add_paragraph()
                    spacer.paragraph_format.space_after = Pt(0)
                    spacer.paragraph_format.line_spacing = Pt(1)
                    spacer.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
                t = _emit_table(doc, p, styles, total_pages)
                if p.page not in page_first_par:
                    page_first_par[p.page] = t.cell(0, 0).paragraphs[0]
            else:
                par = doc.add_paragraph()
                _emit_para(par, p, styles, plan, total_pages)
                last_par[id(p)] = par
                if p.page not in page_first_par:
                    page_first_par[p.page] = par
                # every page that this paragraph's rows reach can anchor to it if nothing starts there
                for r in p.rows:
                    page_first_par.setdefault(r.page, par)
            prev_kind = p.kind
    if prev_kind == "table":
        par = doc.add_paragraph()
        par.paragraph_format.space_after = Pt(0)
        par.paragraph_format.line_spacing = Pt(1)
        par.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY

    _emit_columns(doc, layout, last_par)

    # header / footer
    for kind, paras in (("header", layout.header), ("footer", layout.footer)):
        if not paras:
            continue
        hf = sec.header if kind == "header" else sec.footer
        hf.is_linked_to_previous = False
        plan = _spacing(paras, styles)
        for i, p in enumerate(paras):
            par = hf.paragraphs[0] if i == 0 else hf.add_paragraph()
            _emit_para(par, p, styles, plan, total_pages)

    _emit_anchors(doc, layout, page_first_par, _Ids())

    # natural document properties
    cp = doc.core_properties
    meta = layout.meta or {}
    author = _office_user() or (meta.get("author") or "").strip()
    cp.author = author
    cp.last_modified_by = author
    cp.title = meta.get("title") or ""
    cp.subject = meta.get("subject") or ""
    cp.keywords = meta.get("keywords") or ""
    cp.comments = ""
    now = _dt.datetime.now(_dt.timezone.utc).replace(microsecond=0, tzinfo=None)
    cp.created = now
    cp.modified = now
    cp.revision = 1

    _compat15(doc)
    doc.save(path)
    _finish_package(path, total_pages, doc)
    return path


def _cols_xml(region, layout):
    if region is None:
        return '<w:cols w:space="720"/>'
    L, R = layout.ml, layout.page_w - layout.mr
    w1 = region.left[1] - L
    w2 = R - region.right[0]
    space = region.right[0] - region.left[1]
    if abs(w1 - w2) < 1.5:
        return f'<w:cols w:num="2" w:space="{tw(space)}"/>'
    return (f'<w:cols w:num="2" w:space="{tw(space)}" w:equalWidth="0">'
            f'<w:col w:w="{tw(w1)}" w:space="{tw(space)}"/><w:col w:w="{tw(w2)}"/></w:cols>')


def _emit_columns(doc, layout, last_par):
    """Two-column regions become continuous sections with two columns, as a person would set them up,
    with a column break where the PDF's left column ends."""
    body = layout.body
    if not any(p.region is not None for p in body):
        return
    import copy
    W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    base = doc.element.body.find(qn("w:sectPr"))

    def make_sect(region, continuous):
        sp = copy.deepcopy(base)
        for tag in ("w:type", "w:cols"):
            for e in sp.findall(qn(tag)):
                sp.remove(e)
        sp.insert(0, parse_xml(f'<w:type xmlns:w="{W}" w:val="{"continuous" if continuous else "nextPage"}"/>'))
        pgmar = sp.find(qn("w:pgMar"))
        cols = parse_xml(_cols_xml(region, layout).replace("<w:cols", f'<w:cols xmlns:w="{W}"', 1))
        if pgmar is not None:
            pgmar.addnext(cols)
        else:
            sp.append(cols)
        return sp

    def holder(p):
        par = last_par.get(id(p))
        if par is None:          # a table ends the section: Word needs a paragraph to carry it
            par = doc.add_paragraph()
        return par

    # sections: runs of elements sharing a region (None = single column)
    runs, cur = [], []
    for p in body:
        if cur and p.region is not cur[-1].region:
            runs.append(cur)
            cur = []
        cur.append(p)
    runs.append(cur)
    for i, run in enumerate(runs):
        region = run[0].region
        if region is not None:
            right = [p for p in run if p.column == 1]
            if right and any(p.column == 0 for p in run):
                # Word's own column break: first run of the paragraph that opens the next column
                par = last_par.get(id(right[0]))
                if par is not None:
                    r = OxmlElement("w:r")
                    br = OxmlElement("w:br")
                    br.set(qn("w:type"), "column")
                    r.append(br)
                    pPr = par._p.find(qn("w:pPr"))
                    if pPr is not None:
                        pPr.addnext(r)
                    else:
                        par._p.insert(0, r)
            if i > 0:
                # both columns measure from the region top: no space after the paragraph before it
                prev = last_par.get(id(runs[i - 1][-1]))
                if prev is not None:
                    prev.paragraph_format.space_after = Pt(0)
        if i < len(runs) - 1:
            par = holder(run[-1])
            pPr = par._p.get_or_add_pPr()
            pPr.append(make_sect(region, continuous=i > 0))
        else:
            # the document's final section is the body's own sectPr
            for e in base.findall(qn("w:type")) + base.findall(qn("w:cols")):
                base.remove(e)
            base.insert(0, parse_xml(f'<w:type xmlns:w="{W}" w:val="continuous"/>'))
            pgmar = base.find(qn("w:pgMar"))
            cols = parse_xml(_cols_xml(region, layout).replace("<w:cols", f'<w:cols xmlns:w="{W}"', 1))
            pgmar.addnext(cols)


def _office_user():
    """The name Word stamps on documents this user creates (Office > Options > User name)."""
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Office\Common\UserInfo") as k:
            return str(winreg.QueryValueEx(k, "UserName")[0]).strip()
    except Exception:
        return ""


def _compat15(doc):
    settings = doc.settings.element
    for cs in settings.iter(qn("w:compatSetting")):
        if cs.get(qn("w:name")) == "compatibilityMode":
            cs.set(qn("w:val"), "15")
    compat = settings.find(qn("w:compat"))
    if compat is not None:
        for e in list(compat):
            if e.tag == qn("w:useFELayout"):
                compat.remove(e)


def _finish_package(path, total_pages, doc):
    """Drop the template thumbnail and write the app properties Word itself would write."""
    text = "\n".join(p.text for p in doc.paragraphs)
    words = len(text.split())
    chars = len(text.replace(" ", "").replace("\n", ""))
    app = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
           '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
           'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
           f'<Template>Normal.dotm</Template><TotalTime>0</TotalTime><Pages>{total_pages}</Pages>'
           f'<Words>{words}</Words><Characters>{chars}</Characters><Application>Microsoft Office Word</Application>'
           f'<DocSecurity>0</DocSecurity><Lines>{max(1, text.count(chr(10)) + 1)}</Lines>'
           f'<Paragraphs>{len(doc.paragraphs)}</Paragraphs><ScaleCrop>false</ScaleCrop><Company></Company>'
           f'<LinksUpToDate>false</LinksUpToDate><CharactersWithSpaces>{len(text)}</CharactersWithSpaces>'
           '<SharedDoc>false</SharedDoc><HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0000</AppVersion>'
           '</Properties>')
    tmp = tempfile.mktemp(suffix=".docx")
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename == "docProps/thumbnail.jpeg":
                continue
            data = zin.read(item.filename)
            if item.filename == "_rels/.rels":
                data = re.sub(rb'<Relationship [^>]*thumbnail[^>]*/>', b"", data)
            elif item.filename == "docProps/app.xml":
                data = app.encode("utf8")
            elif item.filename == "docProps/core.xml":
                data = data.replace(b"<dc:creator>python-docx</dc:creator>", b"<dc:creator></dc:creator>")
                data = data.replace(b"<cp:lastModifiedBy>python-docx</cp:lastModifiedBy>",
                                    b"<cp:lastModifiedBy></cp:lastModifiedBy>")
                data = data.replace(b"generated by python-docx", b"")
            zout.writestr(item, data)
    shutil.move(tmp, path)
