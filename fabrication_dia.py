"""Nominal diameter-inch takeoff for fabrication; never infer exact welds from BOM."""
import math
import re
from fractions import Fraction

# DN is a nominal size, not the physical outside diameter or mm/25.4.
DN_TO_NPS = dict(zip(
    (6, 8, 10, 15, 20, 25, 32, 40, 50, 65, 80, 90, 100, 125, 150, 200, 250,
     300, 350, 400, 450, 500, 550, 600, 650, 700, 750, 800, 850, 900, 950, 1000, 1050, 1100, 1150, 1200),
    (0.125, 0.25, 0.375, 0.5, 0.75, 1, 1.25, 1.5, 2, 2.5, 3, 3.5, 4, 5, 6, 8, 10,
     12, 14, 16, 18, 20, 22, 24, 26, 28, 30, 32, 34, 36, 38, 40, 42, 44, 46, 48)
))
_SIZE = r'(?:\d+[ -]+\d+/\d+|\d+/\d+|\d+(?:[.,]\d+)?)'
_INCH = r'(?:"|″|”|\bINCH(?:ES)?\b|\bIN\b)'
_TOTAL = re.compile(
    r'\bFAB(?:RICATION)?[ ._-]*(?:DIA(?:METER)?)[ ._-]*(?:INCH(?:ES)?|IN)\b'
    r'(?:[ \t]*TOTAL)?[ \t]*[:=][ \t]*(\d+(?:[.,]\d+)?)(?![\d.,/])', re.I)
_SUMMARY = re.compile(r'^[ \t]*(?:SHOP|FABRICATION)[ \t]+WELD[ \t]+SUMMARY[ \t]*[:=][ \t]*(.+)$', re.I | re.M)
_NON_WELD = re.compile(r'\b(?:THREADED|SCREWED|SCREAWED|NPT|BSPT|BSPP)\b', re.I)


def _inch_value(s):
    s = s.strip().replace(",", ".")
    if re.fullmatch(r'\d+[ -]+\d+/\d+', s):
        whole, frac = re.split(r'[ -]+', s, maxsplit=1)
        val = float(Fraction(whole) + Fraction(frac))
    else:
        val = float(Fraction(s))
    if not math.isfinite(val) or val <= 0:
        raise ValueError("Invalid nominal pipe size")
    return val


def nominal_sizes(text):
    """Read explicit DN or NPS/inch sizes, including reducing-size groups."""
    text = str(text or "")
    # A whole reduction group must be read before its first individual size.
    metric = re.search(r'\bDN\s*(\d+)((?:\s*[xX×]\s*(?:DN\s*)?\d+)+)', text, re.I)
    if metric:
        vals = [int(metric[1])] + [int(n) for n in re.findall(r'\d+', metric[2])]
        return [DN_TO_NPS.get(n) for n in vals]
    group = re.search(r'(?<![\w/])(' + _SIZE + r')\s*(?:' + _INCH + r')?'
                      r'((?:\s*[xX×]\s*' + _SIZE + r'\s*(?:' + _INCH + r')?)+)', text, re.I)
    if group and re.search(_INCH, group[0], re.I):
        vals = re.findall(_SIZE, group[0])
        try:
            return [_inch_value(n) for n in vals]
        except (ValueError, ZeroDivisionError, OverflowError):
            return []
    match = re.search(r'(?<![\w/])(' + _SIZE + r')\s*' + _INCH, text, re.I)
    if not match:
        match = re.search(r'\bNPS\s*(' + _SIZE + r')', text, re.I)
    if match:
        try:
            return [_inch_value(match[1])]
        except (ValueError, ZeroDivisionError, OverflowError):
            return []
    match = re.search(r'\bDN\s*(\d+)\b', text, re.I)
    return [DN_TO_NPS.get(int(match[1]))] if match else []


def read_pdf_fab(text):
    """Only explicit labelled totals or complete, explicitly SHOP weld summaries.

    Example supported summary: SHOP WELD SUMMARY: 2 x DN100; 1 x 2"
    This is not a general weld-symbol or weld-table detector.
    """
    totals = [float(m[1].replace(",", ".")) for m in _TOTAL.finditer(text)]
    summaries = []
    invalid = False
    for m in _SUMMARY.finditer(text):
        terms = []
        for entry in m[1].split(";"):
            term = re.fullmatch(r'\s*(\d+)\s*[xX×]\s*(.+?)\s*', entry)
            sizes = nominal_sizes(term[2]) if term else []
            if not term or len(sizes) != 1 or sizes[0] is None:
                invalid = True
                break
            # Entire size token, not a partially recognised text string.
            if not re.fullmatch(r'(?:DN\s*\d+|NPS\s*' + _SIZE + r'|' + _SIZE + r'\s*' + _INCH + r')',
                                term[2], re.I):
                invalid = True
                break
            terms.append(int(term[1]) * sizes[0])
        else:
            summaries.append(math.fsum(terms))
    values = totals + summaries
    if invalid or any(not math.isfinite(x) for x in values) or (
            values and any(abs(x - values[0]) > 1e-7 for x in values)):
        return None, "REVIEW", "PDF fabrication totals / shop weld summary conflict or unreadable"
    if values:
        return values[0], "PDF", "Explicit fabrication dia-inch total" if totals else "Explicit SHOP WELD SUMMARY"
    return None, "MISSING", "No explicit fabrication dia-inch / shop weld summary"


def _fit_sizes(row):
    desc = row.get("desc", "")
    sizes = nominal_sizes(desc)
    fallback = nominal_sizes(row.get("dn", ""))
    return fallback if len(fallback) > len(sizes) else sizes


def estimate_fab(rows):
    """Fitting-end estimate only, assuming fitting-to-pipe shop connections.

    Cannot identify field welds, direct pipe-to-pipe welds, fitting-to-fitting
    double counts, or unresolved penetrations. No partial value is published
    if a potentially welded component cannot be interpreted.
    """
    terms, unknown = [], []
    contributions = []
    for row in rows:
        kind = row.get("type", "")
        desc = row.get("desc", "")
        item = row.get("no", "?")
        qty = row.get("qty")
        if not isinstance(qty, int) or isinstance(qty, bool) or qty <= 0:
            unknown.append(f"item {item}: quantity")
            continue
        if kind in ("PIPE", "BLIND FLANGE", "GASKET", "BOLT / NUT"):
            continue
        if _NON_WELD.search(desc):
            # A mixed welded/threaded end cannot safely be treated as zero.
            if re.search(r'\b(?:BW|SW|WELD|WELDED|WELDNECK)\b', desc, re.I):
                unknown.append(f"item {item}: mixed end types")
            continue
        if kind == "VALVE" and re.search(r'\bFLANGED\b|\bWAFER\b', desc, re.I):
            continue
        sizes = _fit_sizes(row)
        if not sizes or any(x is None for x in sizes):
            unknown.append(f"item {item}: nominal size")
            continue
        if kind == "ELBOW" and len(sizes) == 1:
            ends = sizes * 2
        elif kind == "TEE" and len(sizes) == 1:
            ends = sizes * 3
        elif kind == "TEE" and len(sizes) == 2:
            ends = [sizes[0], sizes[0], sizes[1]]
        elif kind == "TEE" and len(sizes) == 3:
            ends = sizes
        elif kind == "REDUCER" and len(sizes) == 2:
            ends = sizes
        elif kind in ("FLANGE", "FLANGE (YARD)") and len(sizes) == 1 and not re.search(
                r'\b(?:LAP[ -]?JOINT|LOOSE|BLIND)\b', desc, re.I):
            ends = sizes
        elif kind == "END CLOSURE PLATE" and len(sizes) == 1 and re.search(r'\bCAP\b|\bWELD', desc, re.I):
            ends = sizes
        elif kind == "SLEEVE JOINT" and len(sizes) == 1 and re.search(r'\bWELD', desc, re.I):
            ends = sizes * 2
        elif kind == "VALVE" and len(sizes) == 1 and re.search(r'\b(?:BW|SW|WELDED|WELD[ -]END)\b', desc, re.I):
            ends = sizes * 2
        else:
            unknown.append(f"item {item}: {kind or 'unknown'} connection")
            continue
        value = math.fsum(ends) * qty
        contributions.append(value)
        terms.append(f"item {item}: {qty} x ({'+'.join(f'{x:g}' for x in ends)}) = {value:g}")
    if unknown or not contributions:
        reason = "; ".join(unknown) or "No countable fitting ends; actual welds unknown"
        return None, "REVIEW", reason + ("; known fitting ends: " + "; ".join(terms) if terms else "")
    return math.fsum(contributions), "ESTIMATE", "; ".join(terms) + (
        "; Assumes fitting-to-pipe shop welds; field, pipe-to-pipe and fitting-to-fitting welds not resolved")


def fabrication_dia(meta, rows, allow_estimate=True):
    value, status, detail = meta.get("fab_pdf", (None, "MISSING", "No explicit fabrication total"))
    if status != "MISSING":
        return value, status, detail
    if not allow_estimate:
        return None, "REVIEW", detail + "; estimates disabled"
    if meta.get("part_list_complete") is False:
        return None, "REVIEW", "Part List is incomplete; no reliable fitting estimate"
    return estimate_fab(rows)
