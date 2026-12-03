#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SPOOL SKETCH  ->  SIFARIS BOM (Excel)         [Baku Shipyard, Piping]
=======================================================================

ISIN MAHIYYETI
  Her gemi ucun spool sketch PDF-i (Part List + Cut List olan cizgi) verilir.
  Bu proqram butun spool-larin Part List cedvellerini oxuyur, eyni movqeleri
  cemleyir ve sifaris ucun Excel BOM hazirlayir: boru, elbow, tee, reducer,
  flans, blind flans, end closure plate, sleeve joint, coupling ve s.

QAYDALAR (butun cizgilere eyni)
  1. BUTUN UZUNLUQLAR MILLIMETRLE (mm). Metre'ye cevirme YOXDUR.
  2. Boru uzunlugu = Part List "Total" sutunu (mm) cemi. Her spool ucun
     Cut List cemi ile muqayise olunur (sheet "Check").
  3. Hec bir ededi proqram "tapmir": oxuna bilmeyen / taninmayan setir
     "REVIEW" kimi qeyd olunur ve sheet "Warnings"-e yazilir.
  4. ON HOLD ve "To be confirmed on site" olan spool-larin miqdari ayrica
     gosterilir (sifarisden evvel statusu deqiqlesdirilmelidir).
  5. Excel-de cemler FORMULDUR (SUMIFS) - "Spool detail" deyisse BOM yenilenir.
  6. 1st batch / 2nd batch sutunlari 0-dir; evvelki sifarisleri el ile yazin.

ISLETMEK
  pip install pdfplumber openpyxl
  python spool_bom.py  sketch.pdf  -o BOM.xlsx  --ship H128
  (birden cox PDF vermek olar; arqument vermesen fayl secme penceresi acilir)

  ON HOLD askarlanmasi ucun "pdftotext" (poppler) lazimdir; yoxdursa proqram
  xeberdarliq verir ve ON HOLD sutunu "UNKNOWN" olur (qalan hisseler isleyir).
"""
import tempfile
import argparse
import collections
import datetime
import os
import re
import shutil
import subprocess
import sys
import traceback

from safe_io import save_workbook, is_network_path
from fabrication_dia import read_pdf_fab

if sys.stdout is None:
    sys.stdout = open(os.devnull, 'w')
if sys.stderr is None:
    sys.stderr = open(os.devnull, 'w')

try:
    import pdfplumber
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as L
except ImportError:
    sys.exit("Lazimi kitabxanalar yoxdur. Isledin:  pip install pdfplumber openpyxl")

# ----------------------------------------------------------------------------
# AYARLAR (lazim olsa duzeltmek ucun)
# ----------------------------------------------------------------------------
# Description tezelemeleri: (regex, evez). Cizgi proqraminin pozuq yazilisi ucun.
TEXT_FIXES = [
    (r'\bSCREAWED\b', 'SCREWED'),
    (r'\b30 00#', '3000#'),
    (r'ASTM(?=[A-Z]\d)', 'ASTM '),       # ASTMA106 -> ASTM A106
    (r'\s+,', ','),                      # "SW ," -> "SW,"
    (r',(?=\S)', ', '),                  # ",ASTM" -> ", ASTM"
]
# Tip tanima (ardicilliq vacibdir). Taninmayan = OTHER (REVIEW).
TYPE_RULES = [
    ('PENETRATION', r'^BULKHEADS?\s+PENETRATION|PENETRATION'),
    ('PIPE', r'^PIPE\b'),
    ('ELBOW', r'^(ELL|ELBOW)\b'),
    ('TEE', r'^TEE\b'),
    ('REDUCER', r'^-?\s*REDUCER\b'),
    ('BLIND FLANGE', r'^BLIND\s+FLANGE'),
    ('FLANGE (YARD)', r'^FLANGE,?\s+YARD'),
    ('FLANGE', r'^(WELDNECK\s+)?FLANGE\b'),
    ('END CLOSURE PLATE', r'^(END\s+CLOSURE|CAP\b)'),
    ('SLEEVE JOINT', r'SLEEVE\s+JOINT'),
    ('COUPLING / OLET', r'CPLG|COUPLING|THREDOLET|WELDOLET|SOCKOLET'),
    ('VALVE', r'^VALVE\b'),
    ('GASKET', r'^GASKET\b'),
    ('BOLT / NUT', r'^(BOLT|NUT|STUD)\b'),
]
TYPE_ORDER = ['PIPE', 'ELBOW', 'TEE', 'REDUCER', 'FLANGE', 'BLIND FLANGE', 'FLANGE (YARD)',
              'END CLOSURE PLATE', 'SLEEVE JOINT', 'COUPLING / OLET', 'VALVE', 'GASKET',
              'BOLT / NUT', 'OTHER']

# ----------------------------------------------------------------------------
# YARDIMCI FUNKSIYALAR
# ----------------------------------------------------------------------------

def normalize(desc):
    s = re.sub(r'\s+', ' ', desc).strip()
    # tek simvollu tokenlerin (>=3) birlesmesi: "P N 1 0" -> "PN10"
    s = re.sub(r'(?<![\w/])((?:[A-Za-z0-9\-] ){2,}[A-Za-z0-9\-])(?![\w/"])',
               lambda m: m.group(1).replace(' ', ''), s)
    for pat, rep in TEXT_FIXES:
        s = re.sub(pat, rep, s)
    return re.sub(r'\s+', ' ', s).strip()


def classify(desc):
    for name, pat in TYPE_RULES:
        if re.search(pat, desc, re.I):
            return name
    return 'OTHER'


def dn_of(desc, typ):
    if typ == 'REDUCER':
        m = re.search(r'(\d+(?: \d/\d)?|\d/\d)"\s*[xX]\s*(\d+(?: \d/\d)?|\d/\d)"', desc)
        return f'{m.group(1)}" x {m.group(2)}"' if m else ''
    m = re.search(r'FOR\s+(\d+(?: \d/\d)?)"', desc) if typ == 'END CLOSURE PLATE' else None
    if not m:
        m = re.search(r'(\d+(?: \d/\d)?|\d/\d)"', desc)
    if m:
        return m.group(1) + '"'
    m = re.search(r'DN\s*(\d+)', desc)
    return f'DN{m.group(1)}' if m else ''


def dn_num(s):
    m = re.match(r'(\d+)(?: (\d)/(\d))?"', s or '')
    if m:
        return int(m.group(1)) + (int(m.group(2)) / int(m.group(3)) if m.group(2) else 0)
    m = re.match(r'(\d)/(\d)"', s or '')
    return int(m.group(1)) / int(m.group(2)) if m else 9999


def cluster(ws, tol=3):
    lines = []
    for w in sorted(ws, key=lambda w: (w['top'], w['x0'])):
        if lines and abs(lines[-1][0] - w['top']) <= tol:
            lines[-1][1].append(w)
        else:
            lines.append([w['top'], [w]])
    return lines


def hold_pages(pdf_path):
    """ON HOLD yazisi olan sehife nomreleri (pdftotext ile). None = bilinmir."""
    exe = shutil.which('pdftotext')
    if not exe:
        return None
    out = subprocess.run([exe, '-layout', pdf_path, '-'], capture_output=True, text=True,
                         encoding='utf-8', errors='ignore').stdout
    return {i + 1 for i, t in enumerate(out.split('\f')) if re.search(r'ON\s*HOLD', t, re.I)}


# ----------------------------------------------------------------------------
# PDF OXUMA
# ----------------------------------------------------------------------------

def part_header(words):
    """Locate one ordered Part List header, even when the table moves down the page."""
    columns = collections.defaultdict(list)
    for word in words:
        columns[word['text'].casefold().rstrip('.')].append(word)
    candidates = []
    for number in columns['no']:
        def right_on_row(word, left):
            return word['x0'] > left['x0'] and abs(word['top'] - number['top']) < 5
        for size in columns['size']:
            if not right_on_row(size, number):
                continue
            for qty in columns['qtytotal'] + columns['qty']:
                if not right_on_row(qty, size):
                    continue
                if qty['text'].casefold() == 'qty':
                    totals = [w for w in columns['total'] if right_on_row(w, qty)]
                    if not totals:
                        continue
                    qty = dict(qty, x1=min(w['x1'] for w in totals))
                candidates.append((number, size, qty))
    return candidates[0] if len(candidates) == 1 else None


def parse_pdf(path, warnings, progress_callback=None, page_range=None):
    """PDF-i PyMuPDF (yoxdursa pdfplumber) ile oxuyur."""
    src = os.path.basename(path)
    rows, spools = [], {}

    # PyMuPDF (fitz) eyni PDF-i pdfplumber-den xeyli suretli oxuyur.
    # Qurasdirilmayibsa kohne, yoxlanmis pdfplumber usulu qalir.
    try:
        import fitz
        use_fitz = True
    except ImportError:
        use_fitz = False

    if use_fitz:
        document = fitz.open(path)
        total_pages = len(document)
        page_source = document
    else:
        document = pdfplumber.open(path)
        total_pages = len(document.pages)
        page_source = document.pages

    try:
        if progress_callback:
            progress_callback('PDF sehifeleri oxunur', 0, total_pages)

        indices = range(total_pages) if page_range is None else page_range
        for pi in indices:
            page = page_source[pi]

            if use_fitz:
                # FitZ soz koordinatlarini pdfplumber-in istifade etdiyi formata ceviririk.
                raw_words = page.get_text('words', sort=False)
                ws = []
                rotation = page.rotation
                page_width, page_height = page.rect.width, page.rect.height
                for w in raw_words:
                    x0, y0, x1, y1, word = w[:5]
                    if rotation == 270:
                        x0, x1, top, bottom = y0, y1, page_height - x1, page_height - x0
                    elif rotation == 90:
                        x0, x1, top, bottom = page_width - y1, page_width - y0, x0, x1
                    elif rotation == 180:
                        x0, x1, top, bottom = page_width - x1, page_width - x0, page_height - y1, page_height - y0
                    else:
                        top, bottom = y0, y1
                    ws.append(dict(x0=x0, top=top, x1=x1, bottom=bottom, text=word))
                # Sozlerden koordinat sirasi ile metn qururuq; belece cedvel sutunlari qarismir.
                lines = cluster(ws, tol=3)
                txt = '\n'.join(' '.join(w['text'] for w in sorted(line[1], key=lambda z: z['x0']))
                                  for line in lines)
            else:
                # Bir defe sozleri cixaririq; extract_text() ikinci defe butun sehifeni
                # emal etdiyinden onu cagirmiriq. Metni soz koordinatlarindan qururuq.
                ws = page.extract_words(x_tolerance=3, y_tolerance=3)
                lines_for_text = cluster(ws, tol=3)
                txt = '\n'.join(
                    ' '.join(w['text'] for w in sorted(line[1], key=lambda z: z['x0']))
                    for line in lines_for_text
                )
            header = part_header(ws)
            msp = re.search(r'SPOOL\s*:\s*(\S+)', txt)
            if not (header and msp):
                if pi > 0 or msp or any(w['text'].lower() in ('no', 'qty', 'qtytotal') for w in ws):
                    warnings.append((src, pi + 1, 'Part List / SPOOL tapilmadi - sehife kecildi (yoxlayin)'))
                if progress_callback:
                    progress_callback('PDF sehifeleri oxunur', pi + 1, total_pages)
                continue
            sp = msp.group(1)

            def g(pat, cast=str):
                m = re.search(pat, txt)
                return cast(m.group(1)) if m else None

            # ON HOLD statusu sehifenin oz metninden yoxlanir; pdftotext teleb olunmur.
            meta = dict(src=src, page=pi + 1,
                        system=re.sub(r'\s+[A-H]$', '', (g(r'SYSTEM\s*:\s*(.+)') or '').strip()),
                        weight=g(r'WEIGHT\s*:\s*([\d.]+)', float),
                        cls=g(r'CLASS\s*:\s*(\S+)'), block=g(r'BLOCK\s*:\s*(\S+)') or '',
                        tbc='confirmed on site' in txt.lower(),
                        hold=bool(re.search(r'ON\s*HOLD', txt, re.I)))
            # Register-only metadata; BOM grouping/quantities unchanged.
            meta['fab_pdf'] = read_pdf_fab(txt)
            meta['rev'] = g(r'\bREV(?:ISION)?\.?\s*:\s*([A-Za-z0-9][A-Za-z0-9._-]*)')
            if not meta['block'] or not meta['cls']:
                warnings.append((src, pi + 1, f'{sp}: BLOCK / CLASS oxunmadi (REVIEW)'))
            xn, size_word, q = header
            ytop = q['top'] + 8
            nb = [w for w in ws if w['text'] == 'NOTES' and w['x0'] > xn['x0'] - 28 and w['top'] > ytop]
            ybot = min([w['top'] for w in nb]) if nb else ytop + 200
            region = [w for w in ws if xn['x0'] - 8 <= w['x0'] <= q['x1'] + 10 and ytop <= w['top'] < ybot]
            region = [w for w in region if not (re.fullmatch(r'[A-H]', w['text']) and w['x0'] > q['x1'] - 5)]
            xsize = size_word['x0']
            xqty = q['x0']
            nums = sorted([w for w in region if xn['x0'] - 6 <= w['x0'] <= xn['x1'] + 4
                           and re.fullmatch(r'\d+', w['text'])], key=lambda w: w['top'])
            items = []
            for i, n in enumerate(nums):
                top = n['top']
                nxt = nums[i + 1]['top'] if i + 1 < len(nums) else ybot
                band = [w for w in region if top - 10 <= w['top'] < nxt - 10]
                rowl = sorted([w for w in band if abs(w['top'] - top) < 5 and w['x0'] < xqty - 10
                               and w['x0'] > xn['x1'] + 4], key=lambda w: w['x0'])
                sizex1 = max([w['x1'] for w in rowl if w['text'] == 'mm'] or [xsize + 30])
                qw = sorted([w for w in band if w['x0'] >= xqty - 10 and abs(w['top'] - top) < 5
                            and re.fullmatch(r'\d+', w['text'])],
                            key=lambda w: w['x0'])
                qty = qw[0]['text'] if qw else None
                tot = qw[1]['text'] if len(qw) > 1 else None
                dw = [w for w in band if w['x0'] > sizex1 - 4 and w['x0'] < xqty - 5
                      and top - 12 < w['top'] < top + 22]
                dw = [w for w in dw if not (abs(w['top'] - top) < 5 and re.fullmatch(r'\d+', w['text'])
                                            and w['x1'] <= sizex1)]
                desc = ' '.join(' '.join(x['text'] for x in sorted(l[1], key=lambda w: w['x0']))
                                for l in cluster(dw))
                if not (qty and qty.isdigit() and desc.strip()):
                    warnings.append((src, pi + 1, f'{sp} item {n["text"]}: QTY / Description oxunmadi (REVIEW)'))
                    continue
                items.append(dict(no=int(n['text']), raw=desc, qty=int(qty),
                                  total=int(tot) if tot and tot.isdigit() else None))

            if not items:
                warnings.append((src, pi + 1, f'{sp}: Part List setirleri oxunmadi (REVIEW)'))
            nos = sorted(i['no'] for i in items)
            meta['part_list_complete'] = bool(items) and len(items) == len(nums) and nos == list(range(1, len(nos) + 1))
            if nos != list(range(1, len(nos) + 1)):
                warnings.append((src, pi + 1, f'{sp}: setir nomreleri ardicil deyil {nos} - Part List\'i gozle yoxlayin'))
            for it in items:
                d = normalize(it['raw'])
                typ = classify(d)
                if typ == 'OTHER':
                    warnings.append((src, pi + 1, f'{sp} item {it["no"]}: taninmayan movqe "{d}" (REVIEW)'))
                if typ == 'PIPE' and it['total'] is None:
                    warnings.append((src, pi + 1, f'{sp} item {it["no"]}: boru ucun Total oxunmadi'))
                rows.append(dict(spool=sp, page=pi + 1, src=src, no=it['no'], type=typ, desc=d, raw=it['raw'],
                                 dn=dn_of(d, typ), qty=it['qty'],
                                 length=it['total'] if typ == 'PIPE' else None))

            # Cut List
            cuts = []
            cut_words = [w for w in ws if w['text'] == 'Cut']
            hd = [w for w in ws if w['text'] == 'Length' and cut_words and w['top'] < cut_words[0]['top']]
            if hd:
                yh, xl = hd[0]['top'], hd[0]['x0']
                hs = [w for w in ws if w['text'] == '#' and abs(w['top'] - yh) < 4]
                if hs:
                    xh = hs[0]['x0']
                    letters = [w for w in ws if re.fullmatch(r'[A-Z]', w['text']) and abs(w['x0'] - xh) < 8
                               and yh - 400 < w['top'] < yh]
                    for w in ws:
                        if (re.fullmatch(r'\d+', w['text']) and abs(w['x0'] - xl) < 25 and w['x0'] > xh + 5
                                and yh - 400 < w['top'] < yh):
                            lt = [x for x in letters if abs(x['top'] - w['top']) < 8]
                            if lt:
                                cuts.append(int(w['text']))
            meta['cuts'] = cuts
            if sp in spools:
                raise ValueError(f'{sp}: duplicate spool in {src}, pages {spools[sp]["page"]} and {pi + 1}. Select one revision or check multi-page drawings.')
            spools[sp] = meta
            if progress_callback:
                progress_callback('PDF sehifeleri oxunur', pi + 1, total_pages)
    finally:
        document.close()
    return rows, spools


# ----------------------------------------------------------------------------
# PARALEL OXUMA (eyni parse_pdf kodu; sehifeler bir nece prosesde bolunur)
# ----------------------------------------------------------------------------

class Cancelled(Exception):
    pass


def merge_spool_results(rows, spools, new_rows, new_spools):
    """Reject ambiguous duplicate spool IDs before changing totals or metadata."""
    duplicates = sorted(spools.keys() & new_spools.keys())
    if duplicates:
        details = ', '.join(f'{k} ({spools[k]["src"]}:{spools[k]["page"]} / '
                            f'{new_spools[k]["src"]}:{new_spools[k]["page"]})' for k in duplicates[:10])
        raise ValueError(f'Duplicate spool IDs: {details}. Select one revision or check multi-page drawings.')
    rows.extend(new_rows)
    spools.update(new_spools)


def count_pages(path):
    try:
        import fitz
        with fitz.open(path) as d:
            return len(d)
    except ImportError:
        with pdfplumber.open(path) as d:
            return len(d.pages)


def _parse_chunk(path, start, end):
    w = []
    r, s = parse_pdf(path, w, page_range=range(start, end))
    return r, s, w


def parse_pdf_parallel(path, warnings, progress_callback=None, workers=None, cancel=None):
    """parse_pdf ile eyni netice; boyuk PDF-leri bir nece prosessorda oxuyur."""
    if is_network_path(path):
        if cancel is not None and cancel.is_set():
            raise Cancelled()
        if progress_callback:
            progress_callback('Şəbəkə PDF-i köçürülür', 0, 0)
        with tempfile.TemporaryDirectory() as folder:
            local = os.path.join(folder, os.path.basename(path))
            shutil.copyfile(path, local)
            return _parse_local(local, warnings, progress_callback, workers, cancel)
    return _parse_local(path, warnings, progress_callback, workers, cancel)


def _parse_local(path, warnings, progress_callback, workers, cancel):
    import concurrent.futures as cf
    total = count_pages(path)
    workers = max(1, min(workers or min(8, max(1, (os.cpu_count() or 2) - 1)), total or 1, 61))
    if cancel is not None and cancel.is_set():
        raise Cancelled()
    if workers <= 1 or total < 20:
        def checked_progress(phase, cur, tot):
            if cancel is not None and cancel.is_set():
                raise Cancelled()
            if progress_callback:
                progress_callback(phase, cur, tot)
        return parse_pdf(path, warnings, checked_progress)
    src = os.path.basename(path)
    n_chunks = min(total, workers * 3)
    size = -(-total // n_chunks)
    ranges = [(a, min(a + size, total)) for a in range(0, total, size)]
    results = [None] * len(ranges)
    done_pages = 0
    if progress_callback:
        progress_callback('PDF sehifeleri oxunur', 0, total)
    with cf.ProcessPoolExecutor(max_workers=workers) as ex:
        futs = {ex.submit(_parse_chunk, path, a, b): i for i, (a, b) in enumerate(ranges)}
        try:
            for f in cf.as_completed(futs):
                if cancel is not None and cancel.is_set():
                    raise Cancelled()
                i = futs[f]
                results[i] = f.result()
                done_pages += ranges[i][1] - ranges[i][0]
                if progress_callback:
                    progress_callback('PDF sehifeleri oxunur', done_pages, total)
        except BaseException:
            ex.shutdown(wait=False, cancel_futures=True)
            raise
    rows, spools = [], {}
    for (r, sp, w) in results:
        merge_spool_results(rows, spools, r, sp)
        warnings.extend(w)
    return rows, spools


def summarize(rows, spools):
    """Excel BOM ile eyni qruplasdirma: (bom_siyahisi, spool_siyahisi). Interfeys onizlemesi ucun."""
    agg = {}
    dn = {}
    for r in rows:
        if r['type'] == 'PENETRATION':
            continue
        s = spools[r['spool']]
        k = (r['type'], r['desc'], s['block'], 'Class ' + str(s['cls']))
        dn[k] = r['dn']
        a = agg.setdefault(k, dict(mm=0, ea=0, pcs=0, hold=0, tbc=0))
        if r['type'] == 'PIPE':
            v = r['length'] or 0
            a['mm'] += v
            a['pcs'] += r['qty']
            if s['hold']:
                a['hold'] += v
            if s['tbc']:
                a['tbc'] += v
        else:
            a['ea'] += r['qty']
            if s['hold']:
                a['hold'] += r['qty']
            if s['tbc']:
                a['tbc'] += r['qty']
    keys = sorted(agg, key=lambda k: (TYPE_ORDER.index(k[0]), dn_num(dn[k].split(' x ')[0]), k[1], k[2]))
    bom = [dict(no=i + 1, type=k[0], desc=k[1], area=k[2], cls=k[3], **agg[k]) for i, k in enumerate(keys)]
    by_spool = collections.defaultdict(list)
    for r in rows:
        by_spool[r['spool']].append(r)
    sl = []
    for sp, s in sorted(spools.items(), key=lambda kv: (kv[1]['src'], kv[1]['page'])):
        part_rows = by_spool[sp]
        pr = [r for r in part_rows if r['type'] == 'PIPE']
        mm = sum(r['length'] or 0 for r in pr)
        pcs = sum(r['qty'] for r in pr)
        cuts = s['cuts']
        ok = (bool(part_rows) and all(r['length'] is not None for r in pr)
              and abs(mm - sum(cuts)) <= len(cuts) and pcs == len(cuts))
        sl.append(dict(spool=sp, page=s['page'], system=s['system'].split('/')[-1].strip() or s['system'],
                       area=s['block'], cls='Class ' + str(s['cls']), weight=s['weight'], mm=mm,
                       cut_mm=sum(cuts), pcs=pcs, cut_pcs=len(cuts), ok=ok, hold=s['hold'], tbc=s['tbc'],
                       src=s['src']))
    return bom, sl


# ----------------------------------------------------------------------------
# EXCEL
# ----------------------------------------------------------------------------
AR = 'Arial'
F = Font(name=AR, size=10)
FB = Font(name=AR, size=10, bold=True)
FH = Font(name=AR, size=10, bold=True, color='FFFFFF')
FIN = Font(name=AR, size=10, color='0000FF', bold=True)
FILL_H = PatternFill('solid', fgColor='1F3864')
FILL_HOLD = PatternFill('solid', fgColor='FFF2CC')
FILL_BAD = PatternFill('solid', fgColor='F8CBAD')
thin = Side(style='thin', color='999999')
BD = Border(left=thin, right=thin, top=thin, bottom=thin)
CTR = Alignment(horizontal='center', vertical='center', wrap_text=True)
LFT = Alignment(horizontal='left', vertical='center', wrap_text=True)


def header(ws, row, heads, widths):
    for i, (h, w) in enumerate(zip(heads, widths), 1):
        c = ws.cell(row=row, column=i, value=h)
        c.font, c.fill, c.alignment, c.border = FH, FILL_H, CTR, BD
        ws.column_dimensions[L(i)].width = w
    ws.row_dimensions[row].height = 30


def yn(v):
    return 'UNKNOWN' if v is None else ('Yes' if v else 'No')


def build_excel(rows, spools, warnings, out, ship, sources, progress=None):
    wb = Workbook()
    # ---- Spool detail
    wd = wb.active
    wd.title = 'Spool detail'
    header(wd, 1, ['Spool', 'Page', 'System', 'Area', 'Class', 'Item', 'Type', 'Description', 'DN',
                   'QTY (ea / pcs)', 'Length (mm) - pipe only', 'ON HOLD', 'TBC on site', 'Source file',
                   'Description (raw, as read)'],
           [18, 7, 12, 9, 9, 6, 19, 70, 10, 10, 14, 10, 11, 30, 60])
    det = []
    for r in sorted(rows, key=lambda r: (r['src'], r['page'], r['no'])):
        s = spools[r['spool']]
        sysn = s['system'].split('/')[-1].strip() or s['system']
        det.append([r['spool'], r['page'], sysn, s['block'], 'Class ' + str(s['cls']), r['no'], r['type'],
                    r['desc'], r['dn'], r['qty'], r['length'], yn(s['hold']), yn(s['tbc']), r['src'], r['raw']])
    detail_styles = {}
    center = Alignment(horizontal='center', vertical='center')
    for i, row in enumerate(det, 2):
        if progress and i % 256 == 2:
            progress("Material sətirləri", i - 2, len(det))
        for j, v in enumerate(row, 1):
            c = wd.cell(row=i, column=j, value=v)
            left = j in (8, 15)
            shade = 'review' if row[6] == 'OTHER' else 'hold' if row[11] == 'Yes' and j >= 12 else ''
            key = (left, shade)
            if key not in detail_styles:
                c.font, c.border = F, BD
                c.alignment = LFT if left else center
                if shade:
                    c.fill = FILL_BAD if shade == 'review' else FILL_HOLD
                # Workbook-local style arrays are shared only after all attributes are set.
                detail_styles[key] = c._style
            else:
                c._style = detail_styles[key]
    ND = len(det) + 1
    wd.freeze_panes = 'A2'
    wd.auto_filter.ref = f'A1:O{ND}'
    D = lambda col: f"'Spool detail'!${col}$2:${col}${ND}"

    if progress:
        progress("BOM və yoxlama cədvəlləri", len(det), len(det))
    # ---- BOM
    wsb = wb.create_sheet('BOM', 0)
    wsb['A1'] = f'{ship} - MATERIAL ORDER LIST (BOM)'
    wsb['A1'].font = Font(name=AR, size=13, bold=True)
    wsb['A2'] = ('Menbe: ' + ', '.join(sources) + '. Miqdarlar BIR gemi ucundur. BUTUN UZUNLUQLAR mm-DIR. '
                 'Cemler "Spool detail" vereqinden formulla hesablanir. Hazirlanma tarixi: '
                 + datetime.date.today().isoformat())
    wsb['A2'].font = Font(name=AR, size=9, italic=True)
    heads = ['No', 'Description', 'QTY(mm)', 'QTY(ea)', '1st batch', '2nd batch', 'Area', 'Class',
             'BV Certificate', 'of which ON HOLD (mm / ea)', 'of which TBC on site (mm / ea)',
             'Cut pieces (pipe)', 'Type']
    header(wsb, 4, heads, [5, 78, 12, 10, 10, 10, 10, 10, 13, 16, 16, 12, 19])
    uniq = {}
    for r in det:
        if r[6] == 'PENETRATION':
            continue
        uniq[(r[6], r[7], r[3], r[4])] = r[8]
    keys = sorted(uniq, key=lambda k: (TYPE_ORDER.index(k[0]), dn_num(uniq[k].split(' x ')[0]), k[1], k[2]))
    r0 = 5
    for i, k in enumerate(keys):
        r = r0 + i
        typ, desc, area, cls = k
        wsb.cell(row=r, column=1, value=i + 1)
        wsb.cell(row=r, column=2, value=desc)
        crit = f"{D('H')},$B{r},{D('D')},$G{r},{D('E')},$H{r},{D('G')},$M{r}"
        if typ == 'PIPE':
            wsb.cell(row=r, column=3, value=f"=SUMIFS({D('K')},{crit})")
            wsb.cell(row=r, column=10, value=f"=SUMIFS({D('K')},{crit},{D('L')},\"Yes\")")
            wsb.cell(row=r, column=11, value=f"=SUMIFS({D('K')},{crit},{D('M')},\"Yes\")")
            wsb.cell(row=r, column=12, value=f"=SUMIFS({D('J')},{crit})")
        else:
            wsb.cell(row=r, column=4, value=f"=SUMIFS({D('J')},{crit})")
            wsb.cell(row=r, column=10, value=f"=SUMIFS({D('J')},{crit},{D('L')},\"Yes\")")
            wsb.cell(row=r, column=11, value=f"=SUMIFS({D('J')},{crit},{D('M')},\"Yes\")")
        wsb.cell(row=r, column=5, value=0)
        wsb.cell(row=r, column=6, value=0)
        wsb.cell(row=r, column=7, value=area)
        wsb.cell(row=r, column=8, value=cls)
        wsb.cell(row=r, column=13, value=typ)
        for j in range(1, 14):
            c = wsb.cell(row=r, column=j)
            c.font, c.border = F, BD
            c.alignment = LFT if j == 2 else Alignment(horizontal='center', vertical='center')
            if j in (3, 4, 5, 6, 10, 11, 12):
                c.number_format = '#,##0;-#,##0;-'
            if j in (5, 6):
                c.font = FIN
            if typ == 'OTHER':
                c.fill = FILL_BAD
    rl = r0 + len(keys) - 1
    r = rl + 2
    wsb.cell(row=r, column=2, value='TOTAL pipe length (mm)').font = FB
    c = wsb.cell(row=r, column=3, value=f'=SUM(C{r0}:C{rl})')
    c.font, c.number_format = FB, '#,##0'
    wsb.cell(row=r + 1, column=2, value='TOTAL fittings / flanges / plates (ea)').font = FB
    c = wsb.cell(row=r + 1, column=4, value=f'=SUM(D{r0}:D{rl})')
    c.font, c.number_format = FB, '#,##0'
    notes = [
        'BUTUN UZUNLUQLAR MILLIMETRLE (mm). Metre\'ye cevirme aparilmayib.',
        '1st / 2nd batch (mavi) = evvel sifaris olunanlar, el ile yazilir.',
        'ON HOLD / TBC sutunlari: sketch-de "ON HOLD" ve ya "To be confirmed on site" olan spool-larin miqdari.',
        'Flanslar ucun gasket ve bolt/nut sketch-lerde gosterilmir - Construction Standard-a gore ayrica elave olunmalidir.',
        'Cemlerin duzgunluyu ucun sheet "Check"-e baxin (hamisi OK olmalidir). Qirmizi setir = taninmayan movqe (REVIEW).',
    ]
    for i, n in enumerate(notes):
        c = wsb.cell(row=r + 3 + i, column=2, value=f'{i + 1}. {n}')
        c.font, c.alignment = Font(name=AR, size=9), LFT
    wsb.freeze_panes = 'C5'
    wsb.auto_filter.ref = f'A4:M{rl}'

    # ---- Spools
    wsp = wb.create_sheet('Spools')
    header(wsp, 1, ['Spool', 'Page', 'System', 'Area', 'Class', 'Weight (kg)', 'Pipe length (mm)',
                    'Part lines', 'ON HOLD', 'TBC on site', 'Source file'],
           [18, 7, 12, 9, 9, 12, 16, 11, 10, 12, 30])
    sl = sorted(spools.items(), key=lambda kv: (kv[1]['src'], kv[1]['page']))
    for i, (sp, s) in enumerate(sl, 2):
        sysn = s['system'].split('/')[-1].strip() or s['system']
        vals = [sp, s['page'], sysn, s['block'], 'Class ' + str(s['cls']), s['weight'],
                f"=SUMIFS({D('K')},{D('A')},A{i})", f"=COUNTIFS({D('A')},A{i})",
                yn(s['hold']), yn(s['tbc']), s['src']]
        for j, v in enumerate(vals, 1):
            c = wsp.cell(row=i, column=j, value=v)
            c.font, c.border, c.alignment = F, BD, Alignment(horizontal='center')
            if j == 6:
                c.number_format = '#,##0.0'
            if j == 7:
                c.number_format = '#,##0'
            if s['hold'] and j in (9, 10):
                c.fill = FILL_HOLD
    NS = len(sl) + 1
    wsp.cell(row=NS + 1, column=1, value='TOTAL').font = FB
    for col, fmt in ((6, '#,##0.0'), (7, '#,##0')):
        c = wsp.cell(row=NS + 1, column=col, value=f'=SUM({L(col)}2:{L(col)}{NS})')
        c.font, c.number_format = FB, fmt
    wsp.freeze_panes = 'A2'

    # ---- Check
    wc = wb.create_sheet('Check')
    header(wc, 1, ['Spool', 'Page', 'Part List pipe total (mm)', 'Cut List sum (mm) - from drawing',
                   'Part List pipe pcs', 'Cut List pcs', 'Difference (mm)', 'Status'],
           [18, 7, 22, 26, 16, 14, 16, 10])
    for i, (sp, s) in enumerate(sl, 2):
        vals = [sp, s['page'], f"=SUMIFS({D('K')},{D('A')},A{i})", sum(s['cuts']),
                f"=SUMIFS({D('J')},{D('A')},A{i},{D('G')},\"PIPE\")", len(s['cuts']),
                f'=C{i}-D{i}',
                f'=IF(AND(ABS(G{i})<=F{i},E{i}=F{i},COUNTIF({D("A")},A{i})>0,'
                f'COUNTIFS({D("A")},A{i},{D("G")},"PIPE",{D("K")},"")=0),"OK","CHECK")']
        for j, v in enumerate(vals, 1):
            c = wc.cell(row=i, column=j, value=v)
            c.font = FIN if j in (4, 6) else F
            c.border, c.alignment = BD, Alignment(horizontal='center')
    wc.cell(row=NS + 2, column=1, value='Spools with CHECK').font = FB
    wc.cell(row=NS + 2, column=3, value=f'=COUNTIF(H2:H{NS},"CHECK")').font = FB
    wc.cell(row=NS + 3, column=1, value='BOM pipe total - Detail pipe total (mm)').font = FB
    wc.cell(row=NS + 3, column=3, value=f"=SUM(BOM!C{r0}:C{rl})-SUM({D('K')})").font = FB
    wc.cell(row=NS + 4, column=1, value='BOM pieces - Detail pieces (ea, pipe & penetration excluded)').font = FB
    wc.cell(row=NS + 4, column=3, value=(f"=SUM(BOM!D{r0}:D{rl})-(SUM({D('J')})"
                                          f"-SUMIFS({D('J')},{D('G')},\"PIPE\")"
                                          f"-SUMIFS({D('J')},{D('G')},\"PENETRATION\"))")).font = FB
    wc.cell(row=NS + 5, column=1, value='Unrecognised lines (OTHER)').font = FB
    wc.cell(row=NS + 5, column=3, value=f"=COUNTIF({D('G')},\"OTHER\")").font = FB
    wc.cell(row=NS + 6, column=1, value='CONTROL RESULT (hamisi 0 / OK)').font = FB
    wc.cell(row=NS + 6, column=3, value=(f'=IF(AND(C{NS + 2}=0,C{NS + 3}=0,C{NS + 4}=0,C{NS + 5}=0,C{NS + 7}=0),'
                                          f'"OK","ERROR")')).font = FB
    wc.cell(row=NS + 7, column=1, value='Parser warnings (review before ordering)').font = FB
    wc.cell(row=NS + 7, column=3, value=sum(w[0] != '-' for w in warnings)).font = FB
    wc.cell(row=NS + 8, column=1, value=('Tolerans: cizgi proqrami Part List-i yuvarlaqlasdirir, ona gore her kesim '
                                          'parcasi ucun 1 mm-e qeder ferq OK sayilir. Boru parca sayi da uygun olmalidir.')
            ).font = Font(name=AR, size=9, italic=True)
    wc.freeze_panes = 'A2'

    # ---- Warnings
    ww = wb.create_sheet('Warnings')
    header(ww, 1, ['Source file', 'Page', 'Message'], [30, 8, 120])
    if not warnings:
        warnings = [('-', '-', 'Xeberdarliq yoxdur.')]
    for i, w in enumerate(warnings, 2):
        for j, v in enumerate(w, 1):
            c = ww.cell(row=i, column=j, value=v)
            c.font, c.border, c.alignment = F, BD, LFT
    save_workbook(wb, out, notify=(lambda stage: progress(stage, 0, 0)) if progress else None)


# ----------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description='Spool sketch PDF -> BOM Excel (mm)')
    ap.add_argument('pdf', nargs='*', help='spool sketch PDF fayl(lar)i')
    ap.add_argument('-o', '--out', help='cixis .xlsx')
    ap.add_argument('--ship', default='SHIP', help='gemi nomresi, meselen H128')
    a = ap.parse_args()
    pdfs = a.pdf
    if not pdfs:
        try:
            import tkinter as tk
            from tkinter import filedialog
            root = tk.Tk()
            root.withdraw()
            pdfs = list(filedialog.askopenfilenames(title='Spool sketch PDF sec',
                                                    filetypes=[('PDF', '*.pdf')]))
            root.destroy()
        except Exception:
            pdfs = []
    if not pdfs:
        sys.exit('PDF secilmedi.')
    missing = [p for p in pdfs if not os.path.isfile(p)]
    if missing:
        sys.exit('Fayl tapilmadi: ' + ', '.join(missing))
    out = a.out or os.path.splitext(pdfs[0])[0] + '_BOM_mm.xlsx'
    warnings, rows, spools = [], [], {}
    for p in pdfs:
        print('Oxunur:', p)
        r, s = parse_pdf(p, warnings)
        merge_spool_results(rows, spools, r, s)
    if not rows:
        sys.exit('Part List tapilmadi - PDF formati uygun deyil.')
    build_excel(rows, spools, warnings, out, a.ship, [os.path.basename(p) for p in pdfs])
    pipe = sum(r['length'] or 0 for r in rows if r['type'] == 'PIPE')
    print(f'\nSpool: {len(spools)} | movqe setri: {len(rows)} | boru cemi: {pipe} mm')
    _, spool_summary = summarize(rows, spools)
    bad = [s['spool'] for s in spool_summary if not s['ok']]
    print('Cut List ile uygunsuz spool:', bad if bad else 'YOX (hamisi OK)')
    print('Xeberdarliq sayi:', len([w for w in warnings if w[0] != '-']))
    for w in warnings:
        print('  !', *w)
    print('Excel:', out)
    print('Excel-i achin -> sheet "Check" -> CONTROL RESULT = OK olmalidir.')


if __name__ == '__main__':
    try:
        main()
    except SystemExit:
        raise
    except Exception:
        print('\nPROQRAMDA XETA BASH VERDI:', flush=True)
        traceback.print_exc()
        input('Baglamaq ucun Enter basin...')
