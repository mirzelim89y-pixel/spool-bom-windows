"""Local, one-click preliminary system takeoff.

OCR reads outlined/scanned PDFs; nothing is sent to a cloud service. Schematic
geometry is not a physical route. The result separates evidence from a clearly
labelled planning scenario and never represents a final purchase quantity.
"""
import csv
import io
import math
import os
import re
import shutil
import statistics
import subprocess
import sys
import tempfile
from collections import defaultdict
from pathlib import Path

import fitz
from PIL import Image, ImageOps
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from safe_io import save_workbook

PAIR = r'(\d{1,4}(?:[.,]\d{1,3})?)\s*[xX×]\s*(\d{1,2}(?:[.,]\d{1,3})?)'
SIZE_RE = re.compile(r'(?<![\d.,])' + PAIR + r'(?![\d.,])')
TAG_RE = re.compile(r'\b([A-Z]{1,5}[0-9O]{2,5})\s*[-–—~:=]\s*' + PAIR + r'(?![\d.,])', re.I)
WARNING = "PRELIMINARY / NOT FOR PROCUREMENT OR FABRICATION — REVIEW OCR AND ROUTING"


def num(s):
    return float(s.replace(",", "."))


def pair(a, b):
    od, wall = num(a), num(b)
    return (od, wall) if 4 <= od <= 1500 and 0.3 <= wall < od / 2 and wall <= 80 else None


def find_ocr():
    candidates = []
    bundled = Path(getattr(sys, "_MEIPASS", Path(__file__).parent))
    if os.name == "nt":
        candidates += [bundled / "ocr" / "tesseract.exe",
                       Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "Tesseract-OCR" / "tesseract.exe",
                       Path(os.environ.get("LOCALAPPDATA", "")) / "Programs" / "Tesseract-OCR" / "tesseract.exe"]
    else:
        candidates += [bundled / "ocr" / "tesseract"]
    explicit = os.environ.get("MIRNEX_TESSERACT")
    if explicit:
        candidates.insert(0, Path(explicit))
    for candidate in candidates:
        if candidate.is_file():
            return str(candidate)
    return shutil.which("tesseract")


def image_for(page, width=4800, rotation=0):
    scale = min(width / max(page.rect.width, page.rect.height), 8)
    pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), colorspace=fitz.csGRAY, alpha=False)
    image = Image.frombytes("L", (pix.width, pix.height), pix.samples)
    if rotation:
        image = image.rotate(rotation, expand=True)
    return ImageOps.autocontrast(image)


def ocr_words(image, exe, mode=11):
    if not exe:
        return "", []
    with tempfile.TemporaryDirectory(prefix="mirnex-ocr-") as folder:
        path = Path(folder) / "page.png"
        image.save(path)
        command = [exe, str(path), "stdout", "-l", "eng", "--psm", str(mode), "tsv"]
        env = dict(os.environ)
        env["OMP_THREAD_LIMIT"] = "2"
        data = Path(exe).parent / "tessdata"
        if data.is_dir():
            env["TESSDATA_PREFIX"] = str(data)
        result = subprocess.run(command, capture_output=True, timeout=100, env=env,
                                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        if result.returncode:
            raise RuntimeError("OCR: " + result.stderr.decode("utf-8", "replace")[-300:])
    rows = []
    lines = defaultdict(list)
    for r in csv.DictReader(io.StringIO(result.stdout.decode("utf-8", "replace")), delimiter="\t"):
        text = (r.get("text") or "").strip()
        if not text:
            continue
        try:
            x, y, w, h = (int(r[k]) for k in ("left", "top", "width", "height"))
            confidence = float(r["conf"])
        except (KeyError, ValueError):
            continue
        if confidence < 20:
            continue
        rows.append((text, x, y, w, h, confidence))
        lines[tuple(r.get(k) for k in ("block_num", "par_num", "line_num"))].append(text)
    return "\n".join(" ".join(words) for words in lines.values()), rows


def ga_dimensions(text, words=()):
    patterns = {
        "LOA": r'\b(?:Length\s+OA|Length\s+overall|Overall\s+length|LOA)\b',
        "LBP": r'\b(?:Length\s+between\s+PP|Length\s+between\s+perpendiculars|LBP|LPP)\b',
        "Breadth": r'\b(?:Breadth|Beam)\b',
        "Depth": r'\b(?:Moulded\s+depth|Depth)\b',
    }
    found = {}
    lines = text.splitlines()
    for name, pattern in patterns.items():
        for i, line in enumerate(lines):
            m = re.search(pattern, line, re.I)
            if not m:
                continue
            # Numeric text on the same line or the preceding isolated value
            # (typical bilingual General Data table).
            after = line[m.end():]
            before = line[:m.start()]
            for candidate in (after, before, lines[i-1] if i else ""):
                if re.search(r'\b(?:speed|power|draft|rails|passengers)\b', candidate, re.I):
                    continue
                value = re.search(r'(?<![\d.,])(\d{1,6}(?:[.,]\d{1,3})?)\s*(mm|m/m|m\b)', candidate, re.I)
                if value:
                    v = num(value[1]) / (1000 if value[2].lower() == "mm" else 1)
                    limits = (10, 600) if name in ("LOA", "LBP") else (1, 100)
                    if limits[0] <= v <= limits[1]:
                        found[name] = v
                        break
            if name in found:
                break
    # Use the aligned numeric cell if OCR split columns into different blocks.
    for name, pattern in patterns.items():
        if name in found:
            continue
        for i, word in enumerate(words):
            # English labels can be multiple words, in the same row.
            t, x, y, w, h, c = word
            near = sorted((z for z in words if abs((z[2]+z[4]/2)-(y+h/2)) < max(6, h*.6)
                           and x-3 <= z[1] <= x+max(450, w*8)), key=lambda z:z[1])
            if not re.match(pattern, " ".join(z[0] for z in near), re.I):
                continue
            candidates = []
            for z in words:
                if z[1]+z[3] > x or abs((z[2]+z[4]/2)-(y+h/2)) >= max(7,h*.65):
                    continue
                m = re.fullmatch(r'(\d{1,6}(?:[.,]\d{1,3})?)(mm|m)?', z[0], re.I)
                if m:
                    v = num(m[1]) / (1000 if m[2] and m[2].lower()=="mm" else 1)
                    lo, hi = (10,600) if name in ("LOA","LBP") else (1,100)
                    if lo <= v <= hi:
                        candidates.append((x-z[1], v))
            if candidates:
                found[name] = min(candidates)[1]
                break
    if "LOA" in found and "LBP" in found and found["LBP"] > found["LOA"]:
        found.pop("LBP")
    return found


def frame_pitch(text, words, image_width, length_m):
    """Explicit spacing first; otherwise a rough GA axis/overall span fit."""
    m = re.search(r'\b(?:frame\s+spacing|frame\s+pitch)\s*[:=]?\s*(\d{3,4})\s*mm\b', text, re.I)
    if m and 200 <= int(m[1]) <= 2000:
        return int(m[1])/1000, "GA explicit frame spacing"
    if not length_m or not words or not image_width:
        return None, ""
    numeric = []
    for t, x, y, w, h, c in words:
        if re.fullmatch(r'-?\d{1,3}', t) and c >= 35:
            v = int(t)
            if -30 <= v <= 500 and v % 5 == 0 and h <= image_width*.015:
                numeric.append((x+w/2, y+h/2, v, h))
    if len(numeric) < 10:
        return None, ""
    best = []
    # A frame axis is a long monotonically labelled horizontal row.
    for anchor in numeric:
        band = sorted((a for a in numeric if abs(a[1]-anchor[1]) <= max(8,anchor[3]*.85)), key=lambda a:a[0])
        chain = []
        for a in band:
            if not chain:
                chain.append(a)
            elif 5 <= a[2]-chain[-1][2] <= 25 and a[0]-chain[-1][0] > image_width*.006:
                chain.append(a)
            elif len(chain) < 3:
                chain = [a]
        if len(chain) > len(best):
            best = chain
    if len(best) < 10 or best[-1][2]-best[0][2] < 50:
        return None, ""
    slopes = [(b[0]-a[0])/(b[2]-a[2]) for a,b in zip(best,best[1:])]
    slope = statistics.median(slopes)
    if slope <= 0 or sum(abs(s-slope) < slope*.25 for s in slopes) < len(slopes)*.75:
        return None, ""
    # GA frame axis spans the drawing. Approximate hull drawn width as 90% of
    # sheet width; this is a declared envelope assumption, not a measured scale.
    pitch = length_m*slope/(image_width*.90)
    if not .25 <= pitch <= 1.5:
        return None, ""
    return pitch, f"GA frame labels {best[0][2]}–{best[-1][2]}; average pitch inferred with 90% sheet-width hull assumption"


def schedule_rows(text):
    material = "REVIEW"
    rows = []
    for line in text.splitlines():
        if re.search(r'\b(?:copper|cu-ni|cuni)\b', line, re.I):
            material = "CuNi" if re.search(r'cu-ni|cuni',line,re.I) else "Copper"
        elif re.search(r'\b(?:steel\s+seamless\s+pipe|API\s*5L|carbon\s+steel)\b', line,re.I):
            material = "API 5L Grade B" if re.search(r'API\s*5L\s*Grade\s*B', line,re.I) else "Steel (verify grade)"
        elif re.search(r'\b(?:stainless|duplex)\b',line,re.I):
            material = "Stainless / duplex (verify)"
        for m in SIZE_RE.finditer(line):
            size = pair(*m.groups())
            if size:
                rows.append((size,material))
    return rows


def tagged_rows(text):
    rows = []
    for m in TAG_RE.finditer(text):
        size = pair(m[2], m[3])
        if size:
            tag = re.sub(r'(?<=\d)O|O(?=\d)', '0', m[1].upper())
            # OCR may turn the first zero after letters into O.
            tag = re.sub(r'^([A-Z]+)O(?=\d)', r'\g<1>0', tag)
            rows.append((tag,size))
    return rows


def frame_range(text):
    # Do not interpret arbitrary valve/item numbers as frame numbers.
    vals = []
    for m in re.finditer(r'(?<![\d-])(\d{1,3})(?:\s*[-–]\s*(\d{1,3}))?\s*(?:wn\.\s*/\s*)?(?:fr\.?|frame)\b', text,re.I):
        vals.append(int(m[1]))
        if m[2]:
            vals.append(int(m[2]))
    return (min(vals),max(vals)) if len(vals) >= 3 and max(vals)-min(vals)>=20 else None


def table_text(image, exe):
    # A common pipe schedule has a left/middle description column and a narrow
    # quantity column. Preserve the original full OCR and add a contrast-enhanced
    # crop only when a piping-description heading has been identified.
    w,h=image.size
    crop=image.crop((int(w*.17),int(h*.15),int(w*.70),int(h*.68))).convert("L")
    crop=crop.point(lambda x: 0 if x < 245 else 255)
    # Remove horizontal rules; OCR of faint CAD stroke text improves.
    pix=crop.load()
    cw,ch=crop.size
    for y in range(ch):
        if sum(pix[x,y]==0 for x in range(0,cw,4)) > .70*((cw+3)//4):
            crop.paste(255,(0,y,cw,y+1))
    return ocr_words(crop,exe,6)[0]


def estimate_pages(dimensions, pitch, pitch_note, schedules, diagrams):
    """Generate a transparent scenario; missing / conflicting sizes stay unknown.

    Main-side spans use observed frame ranges. Other tagged runs are a budget
    sensitivity model: one representative local run per distinct tag, at B/2
    (B/4..B), not a traced path. Never call this a complete system quantity.
    """
    mats = defaultdict(set)
    sources = defaultdict(set)
    confirmed = defaultdict(set)
    for page, size, material in schedules:
        mats[size].add(material)
        sources[size].add(page)
    tags = defaultdict(set)
    side_spans = []
    for page,text in diagrams:
        tr = tagged_rows(text)
        for tag,size in tr:
            tags[tag].add(size)
            sources[size].add(page)
        side = "Port" if re.search(r'\bPort\s+side\b',text,re.I) else (
            "Starboard" if re.search(r'\bStarboard\b',text,re.I) else "")
        frames=frame_range(text)
        if side and frames and pitch and tr:
            by=defaultdict(set)
            for tag,size in tr:
                by[size].add(tag)
            choices=[s for s,ids in by.items() if len(ids)>=2]
            if choices:
                size=max(choices)
                side_spans.append((side,page,size,frames,pitch*(frames[1]-frames[0]),by[size]))
    conflicts = {tag for tag, sizes in tags.items() if len(sizes)!=1}
    # Deduplicate by exact size and tag, do not silently repair OCR sizes.
    for tag,sizes in tags.items():
        if tag not in conflicts:
            confirmed[next(iter(sizes))].add(tag)
    base = defaultdict(float)
    used = set()
    detail=[]
    sides=set()
    for side,page,size,frames,length,ids in side_spans:
        if side in sides or not ids or any(t in conflicts for t in ids) or used.intersection(ids):
            continue
        sides.add(side)
        used.update(ids)
        base[size]+=length
        detail.append((size, f"{side} frame-span scenario", page,
                       length, f"FR {frames[0]}–{frames[1]} × {pitch:.3f} m; assumes one axial trunk of this size. {pitch_note}"))
    local = defaultdict(set)
    for size,ids in confirmed.items():
        local[size]=ids-used
    breadth=dimensions.get("Breadth")
    rows=[]
    for size in sorted(sources):
        ids=local[size]
        trunk=base.get(size,0.0)
        count=len(confirmed.get(size,set()))
        if breadth and ids:
            central=trunk+len(ids)*breadth/2
            low=trunk+len(ids)*breadth/4
            high=trunk+len(ids)*breadth
            status="SCENARIO — tagged runs; routing unverified"
            detail.append((size,"Local-run assumption",None,len(ids)*breadth/2,
                           f"{len(ids)} distinct tag(s) × B/2; B={breadth:g} m; sensitivity B/4..B. Not a route measurement."))
        elif trunk:
            central=low=high=trunk
            status="AXIAL SCENARIO — incomplete"
        else:
            central=low=high=None
            status="REVIEW — length unavailable"
        materials=mats.get(size,set())
        material=next(iter(materials)) if len(materials)==1 else "REVIEW"
        if size not in mats or len(materials)!=1:
            status+="; material/size verify"
        if count == 0 and size in mats:
            status+="; no matched tag"
        if any(size in tags[t] for t in conflicts):
            status+="; conflicting tag"
        rows.append(dict(od=size[0],wall=size[1],material=material,tags=count,trunk=trunk or None,
                         low=low,estimate=central,high=high,status=status,
                         pages=", ".join(map(str,sorted(sources[size])))))
    return rows, detail, sorted(conflicts)


def analyze(ga_path,pid_path,progress=lambda msg:None):
    exe=find_ocr()
    warnings=[]
    dims={}
    axes=[]
    with fitz.open(ga_path) as ga:
        for i,page in enumerate(ga):
            progress(f"GA: {i+1}/{len(ga)}")
            text=page.get_text()
            words=[]
            image=None
            if len(text.strip())<120:
                if exe:
                    image=image_for(page,5600)
                    text,words=ocr_words(image,exe)
                    # The data block is usually much smaller than the full GA.
                    # If needed, read the common left-middle data region once.
                    if not ga_dimensions(text,words) and i==0:
                        w,h=image.size
                        crop=image.crop((int(w*.045),int(h*.30),int(w*.48),int(h*.53)))
                        extra,ew=ocr_words(crop,exe)
                        dims.update({k:v for k,v in ga_dimensions(extra,ew).items() if k not in dims})
                else:
                    warnings.append(f"GA page {i+1}: OCR required")
            for k,v in ga_dimensions(text,words).items():
                if k in dims and abs(dims[k]-v)>max(.05,dims[k]*.01):
                    warnings.append(f"GA {k}: conflicting values; verify")
                else:
                    dims[k]=v
            axes.append((text,words,image.width if image else 0))
    pitch=None
    pitch_note=""
    for text,words,width in axes:
        p,note=frame_pitch(text,words,width,dims.get("LOA") or dims.get("LBP"))
        if p and (pitch is None or note.startswith("GA explicit")):
            pitch,pitch_note=p,note
    if not pitch:
        warnings.append("GA frame pitch not determined; no axial frame-span estimate")
    if not dims.get("Breadth"):
        warnings.append("GA breadth not determined; local-run scenario unavailable")
    schedules=[]
    diagrams=[]
    with fitz.open(pid_path) as pid:
        for i,page in enumerate(pid):
            progress(f"P&ID: {i+1}/{len(pid)}")
            text=page.get_text()
            image=None
            if len(text.strip())<120:
                if not exe:
                    warnings.append(f"P&ID page {i+1}: OCR required")
                    continue
                image=image_for(page,4800)
                text,_=ocr_words(image,exe)
                # Rotated outlined equipment / piping tables often have no
                # horizontal English words. Try the upright orientation once.
                if not re.search(r'\b(?:system|deck|pump|valve|piping|description|side|starboard)\b',text,re.I) and not tagged_rows(text):
                    image=image.rotate(90,expand=True)
                    text,_=ocr_words(image,exe)
            if re.search(r'\bpiping\s+description\b|\bpipe\s+size\s+and\s+thickness\b',text,re.I):
                if image is not None:
                    enhanced=table_text(image,exe)
                    text=enhanced if schedule_rows(enhanced) else text
                schedules.extend((i+1,size,mat) for size,mat in schedule_rows(text))
            elif not re.search(r'FACE\s+to\s+FACE|EQUIPMENTS?\s+AND\s+FITTINGS\s+LIST|WORDS\s+ON\s+NAME\s+PLATE',text,re.I):
                diagrams.append((i+1,text))
    rows,detail,conflicts=estimate_pages(dims,pitch,pitch_note,schedules,diagrams)
    if not exe:
        warnings.append("Tesseract is unavailable. Install it for source-code runs or use the bundled MIRNEX EXE.")
    if not schedules:
        warnings.append("Pipe schedule not recognised; sizes/materials need verification")
    if conflicts:
        warnings.append("Conflicting OCR tags excluded: "+", ".join(conflicts))
    if not rows:
        warnings.append("No reliable pipe-size candidates found; review PDF orientation / quality")
    warnings.append("OCR is not verified. Quantities cover detected tags only; no claim of complete routing.")
    return dict(rows=rows,detail=detail,warnings=warnings,dimensions=dims,pitch=pitch,
                pitch_note=pitch_note,ga=os.path.basename(ga_path),pid=os.path.basename(pid_path))


def export_auto(path,result):
    wb=Workbook()
    ws=wb.active
    ws.title="Auto scenario"
    ws.append([WARNING])
    ws.append(["Only detected tags; B/2 local-run assumption; axial frame-span where available. Missing routes not zero."])
    ws.append(["Material (verify)","OD mm","Wall mm","Distinct tags","Axial scenario m","Low scenario m",
               "Mid scenario m","High scenario m","Status","P&ID pages"])
    for r in result["rows"]:
        ws.append([r["material"],r["od"],r["wall"],r["tags"],r["trunk"],r["low"],r["estimate"],r["high"],r["status"],r["pages"]])
    # Do not present the sum as an orderable system total.
    info=wb.create_sheet("Sources and assumptions")
    info.append(["GA file",result["ga"]])
    info.append(["P&ID file",result["pid"]])
    for key,value in result["dimensions"].items():
        info.append([key+" (m)",value])
    info.append(["Average frame pitch (m)",result["pitch"]])
    info.append(["Pitch method",result["pitch_note"]])
    for warning in result["warnings"]:
        info.append(["REVIEW",warning])
    detail=wb.create_sheet("Model detail")
    detail.append(["OD mm","Wall mm","Scenario component","P&ID page","Length m","Assumption"])
    for size,component,page,length,note in result["detail"]:
        detail.append([size[0],size[1],component,page,length,note])
    for sh,header,widths in ((ws,3,[24,13,13,15,20,20,20,20,56,18]),(detail,1,[14,14,32,14,18,95])):
        for c in sh[header]:
            c.font=Font(bold=True,color="FFFFFF")
            c.fill=PatternFill("solid",fgColor="1F4E78")
            c.alignment=Alignment(wrap_text=True)
        for i,w in enumerate(widths,1):
            sh.column_dimensions[get_column_letter(i)].width=w
        sh.freeze_panes=f"A{header+1}"
        sh.auto_filter.ref=f"A{header}:{get_column_letter(len(widths))}{max(header,sh.max_row)}"
    info.column_dimensions["A"].width=35
    info.column_dimensions["B"].width=110
    ws["A1"].font=Font(bold=True,color="9C0006")
    for row in ws.iter_rows(min_row=4):
        for cell in row[4:8]:
            cell.number_format="0.00"
        for cell in row:
            cell.fill=PatternFill("solid",fgColor="FFF2CC" if row[6].value is not None else "F8CBAD")
    for sh in wb:
        for row in sh:
            for cell in row:
                if cell.data_type=="f":
                    cell.data_type="s"
    try:
        save_workbook(wb,path)
    finally:
        wb.close()
