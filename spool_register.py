# -*- coding: utf-8 -*-
"""
SPOOL SKETCH -> SPOOL REYESTRI (Excel, 47 sutun)
==================================================
Spool_bom.parse_pdf nəticəsindən (rows, spools) hər spool üçün reyestr sətri
hazırlayır. Mövcud ÜMUMİ vərəqinin sütun formatını saxlayır.

Dəyişən sahələr (Rev, Blasting, Inside/Outside Treat.) parametr kimi verilir.
Fab Dia INCH, tarix və istehsal sütunları BOŞ qalır (sketch-dən oxunmur).
"""
import re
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

DEFAULTS = dict(rev='C01', blasting='V', inside='HDG', outside='HDG')


def _dn_key(s):
    """'1 1/2"' -> 1.5, '12"' -> 12 (sıralama üçün)."""
    m = re.match(r'(\d+)(?: (\d)/(\d))?"', s or '')
    if m:
        return int(m.group(1)) + (int(m.group(2)) / int(m.group(3)) if m.group(2) else 0)
    m = re.match(r'(\d)/(\d)"', s or '')
    return int(m.group(1)) / int(m.group(2)) if m else 0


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
    row[COL['Rev']] = cfg['rev']
    row[COL['System']] = code
    row[COL['System Information']] = SYSTEM_NAMES.get(code, s.get('system') or '')
    row[COL['Material']] = 'CS'
    row[COL['WEIGHT']] = s.get('weight')
    row[COL['Blasting']] = cfg['blasting']
    row[COL['Inside Treat.']] = cfg['inside']
    row[COL['Outside Treat.']] = cfg['outside']
    row[COL['Bend qua']] = 0
    row[COL['sleevequa']] = 0
    row[COL['Reducer']] = 0
    row[COL['t-joint qua']] = 0

    pipes = [r for r in rs if r['type'] == 'PIPE']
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
            m = re.search(r'SCH\s*(\d+)', x['desc'], re.I)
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
    notes = [f"Sketch {s['src']} səh.{s['page']}", 'Material CS qəbul edilib - təsdiqləyin']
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


def write_excel(out_path, register_rows, ship='SHIP', source_register=None):
    """Yeni fayl yaradır və ya mövcud reyestrin ÜMUMİ vərəqini yeniləyir.

    source_register verilərsə: eyni SPOOL NOM olan sətirlər yenilənir (istehsal
    sütunları toxunulmadan qalır), yeni spoollar sonuna əlavə olunur.
    """
    if source_register:
        wb = openpyxl.load_workbook(source_register)
        ws = wb['ÜMUMİ'] if 'ÜMUMİ' in wb.sheetnames else wb.worksheets[0]
        def norm_header(v):
            return ' '.join(str(v or '').split()).casefold()
        for i, h in enumerate(HEADERS, 1):
            actual = ws.cell(1, i).value
            if norm_header(actual) != norm_header(h):
                raise ValueError(f'Reyestr sütunları uyğun deyil: {L(i)}1 = {actual!r}; gözlənilən {h!r}')
        existing = {}
        last, next_n = 1, 1
        for r, values in enumerate(ws.iter_rows(min_row=2, values_only=True), 2):
            if any(v is not None for v in values):
                last = r
            v = values[COL['SPOOL NOM']]
            if v:
                if v in existing:
                    raise ValueError(f'Reyestrdə təkrar SPOOL NOM: {v}')
                existing[v] = r
            number = values[COL['N']]
            if isinstance(number, (int, float)) and not isinstance(number, bool) and number >= next_n:
                next_n = int(number) + 1
        updated = added = 0
        for row in register_rows:
            name = row[COL['SPOOL NOM']]
            if name in existing:
                r = existing[name]
                for key in ('Block', 'Spool N_', 'SPOOL NOM', 'Rev', 'System', 'System Information',
                            'Pipe (DIA)', 'Pipe (SCH)', 'Material', 'TYPE of SPOOLS',
                            'Pipe length,\n mm', 'Pipe length 2,\n mm', 'WEIGHT', 'Bend qua',
                            'Cutting quantity', 'Elbow qua', 'sleevequa', 'flange qua', 'flange qua 2',
                            't-joint qua', 'Reducer', 'Blasting', 'Inside Treat.', 'Outside Treat.',
                            'REMARKS'):
                    ws.cell(r, COL[key] + 1).value = row[COL[key]]
                updated += 1
            else:
                last += 1
                new_row = list(row)
                new_row[COL['N']] = next_n
                next_n += 1
                for i, v in enumerate(new_row):
                    ws.cell(last, i + 1).value = v
                existing[name] = last
                added += 1
        save_workbook(wb, out_path)
        return dict(updated=updated, added=added)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'ÜMUMİ'
    head_fill = PatternFill('solid', fgColor='1F4E78')
    thin = Side(style='thin', color='999999')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws.append(HEADERS)
    for c in ws[1]:
        c.fill = head_fill
        c.font = Font(bold=True, color='FFFFFF')
        c.alignment = Alignment(wrap_text=True, horizontal='center', vertical='center')
        c.border = border
    for row in register_rows:
        ws.append(row)
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for c in row:
            c.border = border
    for i in range(1, len(HEADERS) + 1):
        ws.column_dimensions[L(i)].width = 16
    ws.column_dimensions[L(COL['REMARKS'] + 1)].width = 70
    ws.freeze_panes = 'E2'
    save_workbook(wb, out_path)
    return dict(updated=0, added=len(register_rows))
