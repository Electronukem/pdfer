"""Repair a PDF whose text layer is scrambled: subset fonts with custom codes and no ToUnicode map
(common in older Acrobat Distiller files). Acrobat draws them correctly because the glyph shapes are
right, but copied or converted text comes out as gibberish ('#)&1' for 'one.').

Each embedded glyph is identified by matching its outline against the same font installed on this
computer; the resulting code -> character table is written into a temporary copy of the PDF as a
ToUnicode CMap. Page appearance is untouched."""
from __future__ import annotations

import io
import os
import struct
from functools import lru_cache

import pymupdf
from fontTools.ttLib import TTFont

from . import fonts

FONT_DIRS = fonts.FONT_DIRS


# ------------------------------------------------------------------ lenient TrueType cmap

def _cmap_subtables(buf):
    """Parse the font's cmap table tolerantly (subset fonts are often slightly truncated)."""
    try:
        num = struct.unpack(">H", buf[4:6])[0]
        off = None
        for i in range(num):
            tag, _, o, ln = struct.unpack(">4sIII", buf[12 + 16 * i: 28 + 16 * i])
            if tag == b"cmap":
                off = o
        if off is None:
            return {}
        n = struct.unpack(">H", buf[off + 2: off + 4])[0]
        out = {}
        for i in range(n):
            pid, eid, so = struct.unpack(">HHI", buf[off + 4 + 8 * i: off + 12 + 8 * i])
            try:
                out[(pid, eid)] = _parse_subtable(buf, off + so)
            except Exception:
                continue
        return out
    except Exception:
        return {}


def _parse_subtable(buf, p):
    fmt = struct.unpack(">H", buf[p:p + 2])[0]
    m = {}
    if fmt == 0:
        glyphs = buf[p + 6: p + 6 + 256]
        for c, g in enumerate(glyphs):
            if g:
                m[c] = g
    elif fmt == 4:
        segx2 = struct.unpack(">H", buf[p + 6:p + 8])[0]
        seg = segx2 // 2
        ends = struct.unpack(f">{seg}H", buf[p + 14: p + 14 + segx2])
        q = p + 16 + segx2
        starts = struct.unpack(f">{seg}H", buf[q: q + segx2])
        deltas = struct.unpack(f">{seg}h", buf[q + segx2: q + 2 * segx2])
        ro_pos = q + 2 * segx2
        ros = struct.unpack(f">{seg}H", buf[ro_pos: ro_pos + segx2])
        for i in range(seg):
            for c in range(starts[i], ends[i] + 1):
                if c == 0xFFFF:
                    continue
                if ros[i] == 0:
                    g = (c + deltas[i]) & 0xFFFF
                else:
                    gp = ro_pos + 2 * i + ros[i] + 2 * (c - starts[i])
                    if gp + 2 > len(buf):
                        continue
                    g = struct.unpack(">H", buf[gp:gp + 2])[0]
                    if g:
                        g = (g + deltas[i]) & 0xFFFF
                if g:
                    m[c] = g
    elif fmt == 6:
        first, count = struct.unpack(">HH", buf[p + 6:p + 10])
        gl = struct.unpack(f">{count}H", buf[p + 10: p + 10 + 2 * count])
        for i, g in enumerate(gl):
            if g:
                m[first + i] = g
    return m


def _code_to_gid(buf):
    """Codes 0-255 of a symbolic simple TrueType font -> glyph ids, as PDF viewers resolve them."""
    subs = _cmap_subtables(buf)
    out = {}
    for c in range(256):
        g = None
        t = subs.get((3, 0))
        if t:
            for base in (0, 0xF000, 0xF100, 0xF200):
                if base + c in t:
                    g = t[base + c]
                    break
        if g is None and (1, 0) in subs:
            g = subs[(1, 0)].get(c)
        if g is None and (3, 1) in subs:
            g = subs[(3, 1)].get(c)
        if g:
            out[c] = g
    return out


# ------------------------------------------------------------------ glyph outlines

def _outlines(f):
    n = f["maxp"].numGlyphs
    f.setGlyphOrder([f"g{i}" for i in range(n)])
    glyf = f["glyf"]
    out = {}
    for i in range(n):
        try:
            gl = glyf[f"g{i}"]
            if gl.numberOfContours:          # simple (>0) or composite (-1) glyph
                c, e, _ = gl.getCoordinates(glyf)
                out[i] = (tuple(e), tuple(map(tuple, c))) if len(c) else "blank"
            elif gl.numberOfContours == 0:
                out[i] = "blank"
        except Exception:
            continue
    return out


@lru_cache(maxsize=64)
def _installed_glyphs(path):
    """outline -> character for every mapped glyph of an installed font."""
    f = TTFont(path, lazy=True)
    cmap = f.getBestCmap() or {}
    by_name = {}
    for u, gn in sorted(cmap.items()):
        by_name.setdefault(gn, u)
    glyf = f["glyf"]
    exact, rough = {}, {}
    for gn, u in by_name.items():
        gl = glyf[gn]
        if gl.numberOfContours:
            c, e, _ = gl.getCoordinates(glyf)
            if not len(c):
                continue
            key = (tuple(e), tuple(map(tuple, c)))
            exact.setdefault(key, chr(u))
            rough.setdefault(tuple(e), []).append((list(map(tuple, c)), chr(u)))
    return exact, rough, f["head"].unitsPerEm


@lru_cache(maxsize=1)
def _font_files():
    files = []
    for d in FONT_DIRS:
        if os.path.isdir(d):
            files += [os.path.join(d, f) for f in os.listdir(d) if f.lower().endswith(".ttf")]
    return files


@lru_cache(maxsize=256)
def _family_files(family):
    want = fonts._norm(family)
    out = []
    for p in _font_files():
        try:
            f = TTFont(p, lazy=True)
            if fonts._norm(f["name"].getDebugName(1) or "") == want:
                out.append(p)
        except Exception:
            continue
    return out


def _match(sub_outlines, upm, candidates):
    """Best installed font file and gid -> character mapping for a subset font."""
    best = ({}, None)
    for path in candidates:
        exact, rough, fupm = _installed_glyphs(path)
        scale = fupm / upm if upm else 1.0
        found = {}
        for gid, ol in sub_outlines.items():
            if ol == "blank":
                continue
            if scale == 1.0 and ol in exact:
                found[gid] = exact[ol]
                continue
            ends, pts = ol
            cands = rough.get(ends, [])
            bestd, bestc = None, None
            for cpts, ch in cands:
                if len(cpts) != len(pts):
                    continue
                dist = max(max(abs(a[0] * scale - b[0]), abs(a[1] * scale - b[1])) for a, b in zip(pts, cpts))
                if bestd is None or dist < bestd:
                    bestd, bestc = dist, ch
            if bestc is not None and bestd <= 0.02 * fupm:
                found[gid] = bestc
        if len(found) > len(best[0]):
            best = (found, path)
    return best


# ------------------------------------------------------------------ repair

def _needs_map(doc, xref):
    if doc.xref_get_key(xref, "ToUnicode")[0] != "null":
        return False
    sub = doc.xref_get_key(xref, "Subtype")[1]
    if sub != "/TrueType":
        return False
    enc = doc.xref_get_key(xref, "Encoding")
    return enc[0] == "null" or enc[0] == "xref" or "Differences" in str(enc[1])


def _cmap_stream(mapping):
    lines = ["/CIDInit /ProcSet findresource begin", "12 dict begin", "begincmap",
             "/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def",
             "/CMapName /Adobe-Identity-UCS def", "/CMapType 2 def",
             "1 begincodespacerange", "<00> <FF>", "endcodespacerange"]
    items = sorted(mapping.items())
    for i in range(0, len(items), 100):
        chunk = items[i:i + 100]
        lines.append(f"{len(chunk)} beginbfchar")
        for code, ch in chunk:
            lines.append(f"<{code:02X}> <{''.join(f'{b:02X}' for b in ch.encode('utf-16-be'))}>")
        lines.append("endbfchar")
    lines += ["endcmap", "CMapName currentdict /CMap defineresource pop", "end", "end"]
    return "\n".join(lines).encode("ascii")


def repair_text_layer(src_pdf, out_pdf, password=None, log=print):
    """Write a copy of the PDF with recovered ToUnicode maps. Returns (path to use, fonts repaired)."""
    doc = pymupdf.open(src_pdf)
    if doc.needs_pass:
        doc.authenticate(password or "")
    repaired = []
    seen = set()
    # glyph ids exactly as MuPDF resolves each code (covers codes a truncated cmap loses)
    names = {}
    for page in doc:
        for f in page.get_fonts(full=True):
            names.setdefault(f[3].split("+", 1)[-1], set()).add(f[0])
    traced = {}
    for page in doc:
        try:
            for span in page.get_texttrace():
                fname = span["font"]
                if len(names.get(fname, ())) != 1:
                    continue
                m = traced.setdefault(fname, {})
                for ch in span["chars"]:
                    if ch[0] < 256 and ch[1] > 0:
                        m.setdefault(ch[0], ch[1])
        except Exception:
            continue
    for page in doc:
        for f in page.get_fonts(full=True):
            xref, ext, typ, base = f[0], f[1], f[2], f[3]
            if xref in seen or ext != "ttf":
                continue
            seen.add(xref)
            if not _needs_map(doc, xref):
                continue
            try:
                _, _, _, buf = doc.extract_font(xref)
                if not buf:
                    continue
                code_gid = _code_to_gid(buf)
                for code, gid in traced.get(base.split("+", 1)[-1], {}).items():
                    code_gid[code] = gid   # what is actually drawn wins
                sub = TTFont(io.BytesIO(buf), lazy=True)
                upm = sub["head"].unitsPerEm
                outl = _outlines(sub)
            except Exception:
                continue
            info = fonts.resolve(base)
            cands = _family_files(info.family)
            if not cands:
                continue
            gid_char, path = _match(outl, upm, tuple(cands))
            mapping = {}
            for code, gid in code_gid.items():
                if gid in gid_char:
                    mapping[code] = gid_char[gid]
                elif outl.get(gid) == "blank":
                    mapping[code] = " "
            used = [c for c, g in code_gid.items() if g in outl]
            if not used or len(mapping) < 0.6 * len(used):
                continue
            cx = doc.get_new_xref()
            doc.update_object(cx, "<<>>")
            doc.update_stream(cx, _cmap_stream(mapping))
            doc.xref_set_key(xref, "ToUnicode", f"{cx} 0 R")
            repaired.append(base.split("+", 1)[-1])
    if not repaired:
        doc.close()
        return src_pdf, []
    doc.save(out_pdf, garbage=1, encryption=pymupdf.PDF_ENCRYPT_NONE)
    doc.close()
    return out_pdf, repaired
