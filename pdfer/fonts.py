"""Map PDF font names to fonts installed on this machine, with the metrics Word uses for line height."""
from __future__ import annotations

import json
import os
import re
from dataclasses import dataclass
from functools import lru_cache

CACHE = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "pdfer", "fontcache.json")
FONT_DIRS = [
    os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts"),
    os.path.join(os.environ.get("LOCALAPPDATA", ""), "Microsoft", "Windows", "Fonts"),
]

# PDF names (normalized) that have no installed font of that name but a metric-compatible Windows font.
ALIASES = {
    "helvetica": "Arial", "helveticaneue": "Arial", "helv": "Arial", "arialmt": "Arial",
    "liberationsans": "Arial", "nimbussans": "Arial", "nimbussansl": "Arial",
    "times": "Times New Roman", "timesroman": "Times New Roman", "timesnewroman": "Times New Roman",
    "timesnewromanps": "Times New Roman", "liberationserif": "Times New Roman", "nimbusroman": "Times New Roman",
    "tiro": "Times New Roman", "timr": "Times New Roman",
    "courier": "Courier New", "couriernew": "Courier New", "cour": "Courier New",
    "liberationmono": "Courier New", "nimbusmono": "Courier New",
    "symbol": "Symbol", "zapfdingbats": "Wingdings", "dingbats": "Wingdings",
    "carlito": "Calibri", "caladea": "Cambria",
    # the other standard PostScript fonts and the Windows fonts drawn from the same designs
    "palatino": "Palatino Linotype", "palatinolinotype": "Palatino Linotype", "urwpalladiol": "Palatino Linotype",
    "bookman": "Bookman Old Style", "itcbookman": "Bookman Old Style", "urwbookmanl": "Bookman Old Style",
    "newcenturyschlbk": "Century Schoolbook", "centuryschoolbook": "Century Schoolbook",
    "newcenturyschoolbook": "Century Schoolbook", "centuryschl": "Century Schoolbook",
    "avantgarde": "Century Gothic", "itcavantgarde": "Century Gothic", "itcavantgardegothic": "Century Gothic",
    "zapfchancery": "Monotype Corsiva", "itczapfchancery": "Monotype Corsiva",
}
# Acrobat Distiller 2-3 marks subset fonts with six letters glued to the name ("RfmdttPalatino-Roman")
# instead of the standard "ABCDEF+" prefix.
GLUED_SUBSET = re.compile(r"^[A-Z][a-z]{5}(?=[A-Z])")
STYLE_WORDS = ("bolditalic", "boldoblique", "semibold", "demibold", "extrabold", "bold", "black", "heavy",
               "italic", "oblique", "regular", "roman", "book", "medium", "normal", "light")


@dataclass
class FontInfo:
    family: str          # name Word shows (legacy family, name ID 1)
    bold: bool
    italic: bool
    line: float          # single line height / em (winAscent + winDescent)
    ascent: float
    descent: float
    exact: bool          # True when the PDF font itself is installed


def _norm(s: str) -> str:
    return re.sub(r"[^a-z0-9]", "", s.lower())


def _scan() -> dict:
    from fontTools.ttLib import TTCollection, TTFont

    out = {"ps": {}, "family": {}}
    for d in FONT_DIRS:
        if not os.path.isdir(d):
            continue
        for fn in os.listdir(d):
            if not fn.lower().endswith((".ttf", ".otf", ".ttc")):
                continue
            path = os.path.join(d, fn)
            try:
                fonts = TTCollection(path, lazy=True).fonts if fn.lower().endswith(".ttc") else [TTFont(path, lazy=True)]
            except Exception:
                continue
            for f in fonts:
                try:
                    name = f["name"]
                    fam = name.getDebugName(1)
                    sub = (name.getDebugName(2) or "").lower()
                    ps = name.getDebugName(6) or ""
                    upm = f["head"].unitsPerEm
                    os2 = f["OS/2"]
                    asc, desc = os2.usWinAscent / upm, os2.usWinDescent / upm
                except Exception:
                    continue
                if not fam:
                    continue
                rec = {"family": fam, "bold": "bold" in sub, "italic": "italic" in sub or "oblique" in sub,
                       "line": asc + desc, "ascent": asc, "descent": desc}
                if ps:
                    out["ps"].setdefault(_norm(ps), rec)
                key = _norm(fam)
                cur = out["family"].get(key)
                # prefer the regular face for family-level metrics
                if cur is None or (cur["bold"] or cur["italic"]) and not (rec["bold"] or rec["italic"]):
                    out["family"][key] = rec
    return out


@lru_cache(maxsize=1)
def _db() -> dict:
    try:
        stamp = sum(os.path.getmtime(d) for d in FONT_DIRS if os.path.isdir(d))
        if os.path.exists(CACHE):
            with open(CACHE, encoding="utf8") as fh:
                data = json.load(fh)
            if data.get("stamp") == stamp:
                return data
    except Exception:
        stamp = 0
    data = _scan()
    data["stamp"] = stamp
    try:
        os.makedirs(os.path.dirname(CACHE), exist_ok=True)
        with open(CACHE, "w", encoding="utf8") as fh:
            json.dump(data, fh)
    except Exception:
        pass
    return data


def family_metrics(family: str) -> FontInfo:
    rec = _db()["family"].get(_norm(family))
    if rec is None:
        return FontInfo(family, False, False, 1.15, 0.9, 0.25, False)
    return FontInfo(rec["family"], False, False, rec["line"], rec["ascent"], rec["descent"], True)


def installed(family: str) -> bool:
    return _norm(family) in _db()["family"]


@lru_cache(maxsize=4096)
def resolve(pdf_name: str, flags: int = 0) -> FontInfo:
    """Return the Word font for a PDF font name such as 'ABCDEF+TimesNewRomanPS-BoldMT'."""
    db = _db()
    name = pdf_name.split("+", 1)[-1]
    if GLUED_SUBSET.match(name) and _norm(name) not in db["ps"] and _norm(re.split(r"[-,]", name)[0]) not in db["family"]:
        name = GLUED_SUBSET.sub("", name)
    lname = name.lower()
    bold = bool(flags & 16) or any(w in lname for w in ("bold", "black", "heavy", "semibold", "demi"))
    italic = bool(flags & 2) or "italic" in lname or "oblique" in lname

    def build(rec, exact):
        fam = db["family"].get(_norm(rec["family"]), rec)
        return FontInfo(rec["family"], bold or rec["bold"], italic or rec["italic"],
                        fam["line"], fam["ascent"], fam["descent"], exact)

    n = _norm(name)
    if n in db["ps"]:
        return build(db["ps"][n], True)
    for cand in (n, re.sub(r"(psmt|mt|ps|std|pro|lt)$", "", n)):
        if cand in db["family"]:
            return build(db["family"][cand], True)
    base = re.split(r"[-,]", name)[0]
    nb = _norm(base)
    for cand in (nb, re.sub(r"(psmt|mt|ps|std|pro|lt)$", "", nb)):
        if cand in db["family"]:
            return build(db["family"][cand], True)
        stripped = cand
        for w in STYLE_WORDS:
            if stripped.endswith(w) and len(stripped) > len(w):
                stripped = stripped[: -len(w)]
        if stripped in db["family"]:
            return build(db["family"][stripped], True)
        if stripped in ALIASES and installed(ALIASES[stripped]):
            return build(db["family"][_norm(ALIASES[stripped])], False)
        if cand in ALIASES and installed(ALIASES[cand]):
            return build(db["family"][_norm(ALIASES[cand])], False)
    # generic fallback by PDF font flags
    if flags & 8 or "mono" in lname or "courier" in lname:
        fam = "Courier New"
    elif flags & 4 or "serif" in lname and "sans" not in lname or "times" in lname or "roman" in lname:
        fam = "Times New Roman"
    else:
        fam = "Arial"
    rec = db["family"].get(_norm(fam)) or {"family": fam, "bold": False, "italic": False,
                                           "line": 1.15, "ascent": 0.9, "descent": 0.25}
    return build(rec, False)


@lru_cache(maxsize=256)
def space_width(family: str) -> float:
    """Advance width of the space character, in ems, for an installed family (0.25 if unknown)."""
    try:
        from fontTools.ttLib import TTFont
        want = _norm(family)
        for d in FONT_DIRS:
            if not os.path.isdir(d):
                continue
            for fn in os.listdir(d):
                if not fn.lower().endswith(".ttf"):
                    continue
                f = TTFont(os.path.join(d, fn), lazy=True)
                if _norm(f["name"].getDebugName(1) or "") != want or "bold" in (f["name"].getDebugName(2) or "").lower():
                    continue
                gn = f.getBestCmap().get(32)
                return f["hmtx"][gn][0] / f["head"].unitsPerEm
    except Exception:
        pass
    return 0.25
