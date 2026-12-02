# -*- coding: utf-8 -*-
"""
SPOOL SKETCH -> SPOOL REYESTRI (Excel, 47 sutun)
==================================================
Spool_bom.parse_pdf nəticəsindən (rows, spools) hər spool üçün reyestr sətri
hazırlayır. Mövcud ÜMUMİ vərəqinin sütun formatını saxlayır.

Dəyişən sahələr (Rev, Blasting, Inside/Outside Treat.) parametr kimi verilir.
Fab Dia INCH PDF-dən və ya açıq işarələnmiş fitting-end təxminindən hesablanır.
Tarix və faktiki istehsal sütunları sketch-dən oxunmur.
"""
import re
import unicodedata
from copy import copy
from collections import defaultdict
from fabrication_dia import fabrication_dia, nominal_sizes
from safe_io import save_workbook
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

HEADERS = [
    'N', 'Block', 'SUB-Block', 'Spool N_', 'SPOOL NOM', 'Rev', 'System', 'System Information',
    'Pipe (DIA)', 'Pipe (SCH)', 'Material', 'TYPE of SPOOLS', 'Pipe length,\n mm',
    'Pipe length 2,\n mm', 'WEIGHT', 'Bend qua', 'Cutting quantity', 'Elbow qua', 'sleevequa',
    'flange qua', 'flange qua 2', 't-joint qua', 'Reducer', 'Fab Dia \nINCH', 'Blasting',
    'Inside Treat.', 'Outside Treat.', 'CHEMICAL CLEANING', 'HOT OIL/DIESEL FLUSHING', 'N2 Purge',
    'Sending Date (Galvanise)', 'Recived Date (Galvanise)', 'Fabrication Date', 'Fabrication Group',
    'Welding date\n(Fabrication)', 'Welder ID', 'GTAW \nDIA INCH', 'Welder ID', 'SMAW \nDIA INCH',
    'FCAW \nDIA INCH', 'İnstallation date', 'İnstallation Dia İnch', 'Line Check.', 'Hydrotest',
    'Chemical &Hot oil flushing', 'Resinstatement', 'REMARKS',
]
COL = {h: i for i, h in enumerate(HEADERS)}

# Sistem kodu -> reyestrdəki adı (ÜMUMİ vərəqindən)
SYSTEM_NAMES = {
    'AP': 'Air-Sounding System', 'SP': 'Air-Sounding System', 'BW': 'Ballast&Bilge System',
    'BG': 'Ballast&Bilge System', 'CO': 'CO2 System', 'CA': 'Compressed Air System',
    'FC': 'Cooling water system', 'FW': 'Domestic Fresh Water System', 'EX': 'Exhaust gas system',
    'FM': 'Fire main system', 'FL': 'Fixed Local Aplication System', 'LO': 'Lubricating Oil System',
    'OB': 'Oily bilge water system', 'DD': 'Open deck drainage system',
    'SW': 'Sea Chests Equipment system', 'SG': 'Sewage and Sanitary Flushing System',
}

DEFAULTS = dict(rev='C01', blasting=None, inside=None, outside=None, fab_estimate=True)


def _dn_key(s):
    """'1 1/2"' -> 1.5, '12"' -> 12 (sıralama üçün)."""
    sizes = nominal_sizes(s)
    return sizes[0] if sizes and sizes[0] is not None else 0


def _fmt_inch(x):
    whole = int(x)
    frac = x - whole
    if abs(frac) < 1e-9:
        return f'{whole}"'
    fr = {0.5: '1/2', 0.25: '1/4', 0.75: '3/4'}.get(round(frac, 2))
    return f'{whole} {fr}"' if fr and whole else f'{x}"'


def _system_code(spool_name):
    m = re.match(r'([A-Z]+)\d', spool_name)
    return m.group(1) if m else ''


def pipe_material(desc):
    rules = (
        ("DUPLEX", r'\b(?:DUPLEX|S31803|S32205|S32750|S32760)\b'),
        ("CuNi", r'\b(?:CUNI|CU-NI|CUNIFE|COPPER[ -]NICKEL)\b'),
        ("SS", r'\b(?:STAINLESS|SS|SUS\d+|TP(?:304|316)L?|A312|A358)\b'),
        ("CS", r'\b(?:CARBON STEEL|CS|A106|A53|A333|API\s*5L)\b'),
        ("COPPER", r'\bCOPPER\b'),
        ("HDPE", r'\b(?:HDPE|PE100)\b'),
        ("PVC", r'\b(?:PVC|UPVC|CPVC)\b'),
        ("GRE", r'\b(?:GRE|GRP|FRP)\b'),
    )
    for name, pattern in rules:
        if re.search(pattern, desc, re.I):
            return name
    return None


def build_row(n, sp, s, rs, cfg):
    """sp: spool adı (P-FWD-SW100-5), s: meta, rs: həmin spoolun parse sətirləri."""
    block = s.get('block') or ''
    spool_n = sp[len(block) + 1:] if block and sp.startswith(block + '-') else sp
    code = _system_code(spool_n)
    row = [None] * len(HEADERS)
    row[COL['N']] = n
    row[COL['Block']] = block
    row[COL['Spool N_']] = spool_n
    row[COL['SPOOL NOM']] = sp
    row[COL['Rev']] = s.get('rev') or cfg['rev']
    row[COL['System']] = code
    row[COL['System Information']] = SYSTEM_NAMES.get(code, s.get('system') or '')
    row[COL['Material']] = None
    row[COL['WEIGHT']] = s.get('weight')
    row[COL['Blasting']] = cfg['blasting']
    row[COL['Inside Treat.']] = cfg['inside']
    row[COL['Outside Treat.']] = cfg['outside']
    row[COL['Bend qua']] = 0
    row[COL['sleevequa']] = 0
    row[COL['Reducer']] = 0
    row[COL['t-joint qua']] = 0

    pipes = [r for r in rs if r['type'] == 'PIPE']
    materials = [pipe_material(p['desc']) for p in pipes]
    known_materials = sorted({m for m in materials if m})
    row[COL['Material']] = ' / '.join(known_materials) or None
    # Boru ölçüləri: DN-ə görə qruplaşdır, böyükdən kiçiyə
    groups = {}
    for p in pipes:
        groups.setdefault(p['dn'], []).append(p)
    dns = sorted(groups, key=_dn_key, reverse=True)

    lengths, sch, dia = [], [], []
    for dn in dns:
        g = groups[dn]
        lengths.append(sum(x['length'] or 0 for x in g))
        dia.append(dn)
        for x in g:
            m = re.search(r'\bSCH(?:EDULE)?\s*[-.]?\s*(\d+S?|STD|XS|XXS)\b', x['desc'], re.I)
            if m and f'Sch-{m.group(1)}' not in sch:
                sch.append(f'Sch-{m.group(1)}')
    row[COL['Pipe (DIA)']] = ' / '.join(dia) if dia else None
    row[COL['Pipe (SCH)']] = ' / '.join(sch) if sch else None
    if len(lengths) > 0:
        row[COL['Pipe length,\n mm']] = lengths[0]
    if len(lengths) > 1:
        row[COL['Pipe length 2,\n mm']] = lengths[1]
    row[COL['Cutting quantity']] = sum(p['qty'] for p in pipes)

    def cnt(t):
        return sum(r['qty'] for r in rs if r['type'] == t)

    row[COL['Elbow qua']] = cnt('ELBOW')
    row[COL['t-joint qua']] = cnt('TEE')
    row[COL['Reducer']] = cnt('REDUCER')
    row[COL['sleevequa']] = cnt('SLEEVE JOINT')

    # Flanşlar: ölçü üzrə (ilk ölçü = böyük boru)
    fl = [r for r in rs if r['type'] in ('FLANGE', 'BLIND FLANGE', 'FLANGE (YARD)')]
    fl_by = {}
    for f in fl:
        fl_by[f['dn']] = fl_by.get(f['dn'], 0) + f['qty']
    fl_keys = sorted(fl_by, key=_dn_key, reverse=True)
    row[COL['flange qua']] = fl_by[fl_keys[0]] if fl_keys else 0
    row[COL['flange qua 2']] = fl_by[fl_keys[1]] if len(fl_keys) > 1 else 0

    row[COL['TYPE of SPOOLS']] = 'Penetration' if any(r['type'] == 'PENETRATION' for r in rs) else 'Midd.sp.'

    # Material: dupleks/paslanmayan flanş varsa qeyd
    notes = [f"Sketch {s['src']} səh.{s['page']}"]
    if not materials or any(m is None for m in materials):
        notes.append('REVIEW: boru materialı tam müəyyən edilməyib')
    if len(known_materials) > 1:
        notes.append('MIXED: bir neçə boru materialı')
    fab, status, detail = fabrication_dia(s, rs, cfg.get('fab_estimate', True))
    row[COL['Fab Dia \nINCH']] = fab
    notes.append(f'FAB DIA [{status}]: {detail}')
    if len(dns) > 2:
        notes.append('Əlavə boru ölçüləri (mm): ' + ', '.join(f'{d}: {v}' for d, v in zip(dns[2:], lengths[2:])))
    if len(fl_keys) > 2:
        notes.append('Əlavə flanş ölçüləri (ea): ' + ', '.join(f'{d}: {fl_by[d]}' for d in fl_keys[2:]))
    if any(p['length'] is None for p in pipes):
        notes.append('REVIEW: boru uzunluğu tam oxunmayıb')
    if any(re.search(r'UNS|S31803|S2550|DUPLEX|STAINLESS', r['desc'], re.I) for r in rs):
        notes.append('DİQQƏT: paslanmayan/dupleks flanş var - material yoxlayın')
    if s.get('hold'):
        notes.append('ON HOLD')
    if s.get('tbc'):
        notes.append('To be confirmed on site')
    row[COL['REMARKS']] = '; '.join(notes)
    return row


def build_rows(rows, spools, cfg=None):
    cfg = {**DEFAULTS, **(cfg or {})}
    by = {}
    for r in rows:
        by.setdefault(r['spool'], []).append(r)
    out = []
    for n, sp in enumerate(sorted(spools, key=lambda k: (spools[k]['src'], spools[k]['page'])), 1):
        out.append(build_row(n, sp, spools[sp], by.get(sp, []), cfg))
    return out


# Match known column names independently of order, case, punctuation and line breaks.
# Unrecognised columns and all production records are preserved.
def _header_key(value):
    s = unicodedata.normalize("NFKD", str(value or "").casefold())
    return "".join(c for c in s if c.isalnum() and not unicodedata.combining(c))


ALIASES = {
    "N": ("No", "№", "Sıra", "Sıra №"),
    "SPOOL NOM": ("SPOOL NO", "SPOOL NUMBER", "SPOOL NAME", "SPOOL ID", "Spool nömrəsi"),
    "Spool N_": ("Spool N", "Local Spool No"),
    "Rev": ("Revision", "Reviziya"),
    "System Information": ("System name", "System description"),
    "Pipe (DIA)": ("Pipe diameter", "Pipe DN", "Pipe DIA"),
    "Pipe (SCH)": ("Pipe schedule", "Pipe SCH", "Schedule"),
    "WEIGHT": ("Weight kg", "Weight (kg)"),
    "Fab Dia \nINCH": ("Fabrication Dia Inch", "Fabrication Diameter Inch", "Fab Diameter Inch",
                        "Fab Dia Inch", "Fab Dia-Inch", "Fabrication Dia-Inch"),
    "REMARKS": ("Remarks", "Notes", "Qeyd", "Qeydlər"),
    "Pipe length,\n mm": ("Pipe length mm", "Pipe length 1 mm", "Pipe length 1"),
    "Pipe length 2,\n mm": ("Pipe length 2 mm", "Pipe length 2"),
}
MANAGED = (
    "Block", "Spool N_", "SPOOL NOM", "Rev", "System", "System Information",
    "Pipe (DIA)", "Pipe (SCH)", "Material", "TYPE of SPOOLS",
    "Pipe length,\n mm", "Pipe length 2,\n mm", "WEIGHT", "Bend qua",
    "Cutting quantity", "Elbow qua", "sleevequa", "flange qua", "flange qua 2",
    "t-joint qua", "Reducer", "Fab Dia \nINCH", "Blasting", "Inside Treat.",
    "Outside Treat.", "REMARKS",
)
_FAB = "Fab Dia \nINCH"
# Exact header names take precedence over aliases; ambiguous duplicate managed
# columns are rejected instead of silently writing to the wrong field.
_HEADER_LOOKUP = {_header_key(h): h for h in dict.fromkeys(HEADERS)}
for _h, _aliases in ALIASES.items():
    for _alias in _aliases:
        _HEADER_LOOKUP.setdefault(_header_key(_alias), _h)


def _mapping(values):
    hits = defaultdict(list)
    for i, v in enumerate(values, 1):
        h = _HEADER_LOOKUP.get(_header_key(v))
        if h:
            hits[h].append(i)
    return hits


def _find_template(wb):
    candidates = []
    for ws in wb.worksheets:
        if ws.title == "MIRNEX Fab Review":
            continue
        for i, values in enumerate(ws.iter_rows(min_row=1, max_row=min(ws.max_row, 25),
                                                values_only=True), 1):
            hits = _mapping(values)
            if "SPOOL NOM" in hits and len(hits) >= 3:
                score = (len(hits), ws.title.casefold() == "ümumi".casefold())
                candidates.append((score, ws, i, hits))
    if not candidates:
        raise ValueError("Reyestr başlığı tapılmadı: SPOOL NOM və digər məlum sütunlar tələb olunur")
    candidates.sort(key=lambda c: c[0], reverse=True)
    if len(candidates) > 1 and candidates[0][0] == candidates[1][0]:
        raise ValueError("Bir neçə eyni uyğun reyestr başlığı tapıldı; yalnız bir reyestr vərəqi saxlayın")
    _, ws, header, hits = candidates[0]
    duplicates = [h for h in ("N",) + MANAGED if len(hits.get(h, [])) > 1]
    if duplicates:
        raise ValueError("Təkrar reyestr başlıqları: " + ", ".join(duplicates))
    # Non-managed duplicates (e.g. Welder ID) are not updated.
    columns = {h: c[0] for h, c in hits.items() if len(c) == 1}
    for h in (_FAB, "REMARKS"):
        if h not in columns:
            col = ws.max_column + 1
            cell = ws.cell(header, col, h)
            prior = ws.cell(header, col - 1)
            if prior.has_style:
                cell._style = copy(prior._style)
            ws.column_dimensions[L(col)].width = 22 if h == _FAB else 70
            columns[h] = col
    return ws, header, columns


def _literal(cell, value):
    cell.value = value
    if isinstance(value, str) and cell.data_type == "f":
        cell.data_type = "s"


def _fab_status(row):
    remarks = row[COL["REMARKS"]] or ""
    m = re.search(r'FAB DIA \[(PDF|ESTIMATE|REVIEW|MISSING)\]', remarks)
    return m[1] if m else "REVIEW"


def _mark_fab(cell, status):
    cell.number_format = '0.##'
    if status == "ESTIMATE":
        cell.fill = PatternFill("solid", fgColor="FFF2CC")
    elif status == "REVIEW":
        cell.fill = PatternFill("solid", fgColor="F8CBAD")
    elif status == "PDF":
        cell.fill = PatternFill("solid", fgColor="E2F0D9")


def _audit(wb, records):
    name = "MIRNEX Fab Review"
    if name in wb.sheetnames:
        old = wb[name]
        if old["A1"].value == "MIRNEX FAB DIA INCH - latest PDF run":
            wb.remove(old)
        else:
            # Never replace an unrelated user sheet.
            i = 2
            while f"MIRNEX Fab Review {i}" in wb.sheetnames:
                i += 1
            name = f"MIRNEX Fab Review {i}"
    ws = wb.create_sheet(name)
    ws.append(["MIRNEX FAB DIA INCH - latest PDF run"])
    ws.append(["PDF = explicitly labelled source; ESTIMATE = fitting assumptions; REVIEW = no value"])
    ws.append(["SPOOL NOM", "PDF calculation", "Status", "Written register value", "Source / method / notes"])
    for row, written, status in records:
        values = [row[COL["SPOOL NOM"]], row[COL[_FAB]], _fab_status(row), written,
                  (row[COL["REMARKS"]] or "") + ("; existing Fab value preserved" if status == "PRESERVED" else "")]
        for j, value in enumerate(values, 1):
            _literal(ws.cell(ws.max_row + 1 if j == 1 else ws.max_row, j), value)
    for cell in ws[3]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
    for i, width in enumerate((28, 19, 16, 25, 105), 1):
        ws.column_dimensions[L(i)].width = width
    ws.freeze_panes = "B4"
    ws.auto_filter.ref = f"A3:E{max(3, ws.max_row)}"


def write_excel(out_path, register_rows, ship='SHIP', source_register=None):
    """Create a register or update recognised headers without moving user data."""
    records = []
    if source_register:
        wb = openpyxl.load_workbook(source_register)
        try:
            ws, header, columns = _find_template(wb)
            keycol = columns["SPOOL NOM"]
            existing = {}
            last, next_n = header, 1
            for i, values in enumerate(ws.iter_rows(min_row=header + 1, values_only=True), header + 1):
                if any(v is not None for v in values):
                    last = i
                name = values[keycol - 1]
                if name is not None and str(name).strip():
                    k = str(name).strip().casefold()
                    if k in existing:
                        raise ValueError(f"Reyestrdə təkrar SPOOL NOM: {name}")
                    existing[k] = i
                if "N" in columns:
                    n = values[columns["N"] - 1]
                    if isinstance(n, (int, float)) and not isinstance(n, bool) and n >= next_n:
                        next_n = int(n) + 1
            updated = added = 0
            for row in register_rows:
                name = row[COL["SPOOL NOM"]]
                key = str(name).strip().casefold()
                fresh = key not in existing
                if fresh:
                    last += 1
                    i = last
                    existing[key] = i
                    added += 1
                    if "N" in columns:
                        ws.cell(i, columns["N"], next_n)
                        next_n += 1
                else:
                    i = existing[key]
                    updated += 1
                for h in MANAGED:
                    if h not in columns or h in (_FAB, "REMARKS"):
                        continue
                    value = row[COL[h]]
                    if value is not None and value != "":
                        _literal(ws.cell(i, columns[h]), value)
                fab = row[COL[_FAB]]
                status = _fab_status(row)
                fab_cell = ws.cell(i, columns[_FAB])
                # Explicit PDF numbers may refresh a previous result. An estimate
                # or an unknown never overwrites an existing manual/verified value.
                if fab_cell.value is not None and (fab is None or status != "PDF"):
                    status = "PRESERVED"
                else:
                    _literal(fab_cell, fab)
                    _mark_fab(fab_cell, status)
                rem = ws.cell(i, columns["REMARKS"])
                new_note = row[COL["REMARKS"]] or ""
                if status == "PRESERVED":
                    new_note += "; Mövcud Fab Dia dəyəri saxlanıldı"
                previous = str(rem.value or "")
                if new_note and new_note not in previous:
                    _literal(rem, (previous + "\n" if previous else "") + new_note)
                records.append((row, fab_cell.value, status))
            _audit(wb, records)
            save_workbook(wb, out_path)
            return dict(updated=updated, added=added)
        finally:
            wb.close()

    wb = openpyxl.Workbook()
    try:
        ws = wb.active
        ws.title = "ÜMUMİ"
        head_fill = PatternFill("solid", fgColor="1F4E78")
        thin = Side(style="thin", color="999999")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        ws.append(HEADERS)
        for c in ws[1]:
            c.fill = head_fill
            c.font = Font(bold=True, color="FFFFFF")
            c.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
            c.border = border
        for i, row in enumerate(register_rows, 2):
            for j, v in enumerate(row, 1):
                c = ws.cell(i, j)
                _literal(c, v)
                c.border = border
            status = _fab_status(row)
            _mark_fab(ws.cell(i, COL[_FAB] + 1), status)
            records.append((row, row[COL[_FAB]], status))
        for i in range(1, len(HEADERS) + 1):
            ws.column_dimensions[L(i)].width = 16
        ws.column_dimensions[L(COL["REMARKS"] + 1)].width = 70
        ws.freeze_panes = "E2"
        ws.auto_filter.ref = f"A1:{L(len(HEADERS))}{max(1, ws.max_row)}"
        _audit(wb, records)
        save_workbook(wb, out_path)
        return dict(updated=0, added=len(register_rows))
    finally:
        wb.close()
