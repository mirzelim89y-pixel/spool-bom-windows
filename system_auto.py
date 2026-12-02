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


def ocr_words(image, exe, mode=11, whitelist=None, line_records=None):
    if not exe:
        return "", []
    with tempfile.TemporaryDirectory(prefix="mirnex-ocr-") as folder:
        path = Path(folder) / "page.png"
        image.save(path)
        command = [exe, str(path), "stdout", "-l", "eng", "--psm", str(mode)]
        if whitelist:
            command += ["-c", "tessedit_char_whitelist=" + whitelist]
        command.append("tsv")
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
        lines[tuple(r.get(k) for k in ("block_num", "par_num", "line_num"))].append((text, x, y, w, h))
    result = []
    for line in lines.values():
        text = " ".join(z[0] for z in line)
        result.append(text)
        if line_records is not None:
            line_records.append((text, (min(z[1] for z in line), min(z[2] for z in line),
                                       max(z[1]+z[3] for z in line), max(z[2]+z[4] for z in line))))
    return "\n".join(result), rows


def ga_dimensions(text, words=()):
    """Prefer a value in the actual labelled row. Do not use a prior row's value."""
    patterns = {
        "LOA": r'\b(?:Length\s+OA|Length\s+overall|Overall\s+length|LOA)\b',
        "LBP": r'\b(?:Length\s+between\s+PP|Length\s+between\s+perpendiculars|LBP|LPP)\b',
        "Breadth": r'\b(?:Breadth|Beam)\b',
        "Depth": r'\b(?:Moulded\s+depth|Depth)\b',
    }
    value_re = re.compile(r'(?<![\d.,])(\d{1,6}(?:[.,]\d{1,3})?)\s*(mm\b|[mu]\s*/\s*m\b|m\b)', re.I)
    found = {}
    lines = text.splitlines()
    for name,pattern in patterns.items():
        for i,line in enumerate(lines):
            m = re.search(pattern,line,re.I)
            if not m:
                continue
            options = []
            for part,reverse in ((line[m.end():],False),(line[:m.start()],True)):
                # Reject unrelated neighbouring dimension labels in the same part.
                if any(re.search(p,part,re.I) for p in patterns.values()):
                    continue
                matches = list(value_re.finditer(part))
                if matches:
                    options.append(matches[-1] if reverse else matches[0])
            if not options and i:
                previous = lines[i-1].strip()
                v = value_re.fullmatch(previous)
                if v:
                    options.append(v)
            vals = []
            for v in options:
                amount = num(v[1]) / (1000 if v[2].lower()=="mm" else 1)
                lo,hi = (10,600) if name in ("LOA","LBP") else (1,100)
                if lo <= amount <= hi:
                    vals.append(amount)
            if len(set(vals)) == 1:
                found[name] = vals[0]
                break
    # For OCR columns in independent blocks, use actual word-row alignment
    # instead of the preceding OCR line (which may belong to a different row).
    for name,pattern in patterns.items():
        if name in found:
            continue
        for t,x,y,w,h,c in words:
            same = sorted((z for z in words if abs((z[2]+z[4]/2)-(y+h/2)) < max(6,h*.55)
                           and x-3 <= z[1] <= x+max(450,w*8)),key=lambda z:z[1])
            if not re.match(pattern," ".join(z[0] for z in same),re.I):
                continue
            candidates=[]
            for z in words:
                if z[1]+z[3]>x or abs((z[2]+z[4]/2)-(y+h/2))>=max(6,h*.55):
                    continue
                v=re.fullmatch(r'(\d{1,6}(?:[.,]\d{1,3})?)(mm|m)?',z[0],re.I)
                if v:
                    amount=num(v[1])/(1000 if v[2] and v[2].lower()=="mm" else 1)
                    lo,hi=(10,600) if name in ("LOA","LBP") else (1,100)
                    if lo<=amount<=hi:
                        candidates.append((x-z[1],amount))
            if candidates:
                found[name]=min(candidates)[1]
                break
    if "LOA" in found and "LBP" in found and found["LBP"] > found["LOA"]:
        found.pop("LBP")
    return found

def frame_pitch(text, words, image_width, length_m):
    """Only use an explicit uniform pitch; variable/missing spacing needs review."""
    labels = list(re.finditer(r'\b(?:frame\s+spacing|frame\s+pitch)\b',text,re.I))
    values = []
    for label in labels:
        m = re.match(r'\s*[:=]?\s*(\d{3,4})\s*mm\b',text[label.end():],re.I)
        if m and 200 <= int(m[1]) <= 2000:
            values.append(int(m[1])/1000)
    if labels and len(values)==len(labels) and len(set(values))==1:
        return values[0],"GA explicit frame spacing (verify uniformity)"
    if len(set(values))>1:
        return None,"GA has variable frame spacing; use actual frame positions"
    return None,"GA frame spacing not reliably determined"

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


def normalize_label_text(text):
    text = re.sub(r'(?<=\d)([.,])\s+(?=\d)',r'\1',text)
    # Whitelisted OCR can join adjacent labels on one line.
    return re.sub(r'(?<=\d)(?=[A-Z]{1,5}[0-9O]{2,5}\s*[-–—~:=])'," ",text)


def tagged_rows(text):
    rows = []
    text = normalize_label_text(text)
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


def fraction_crop(image, box):
    w,h=image.size
    return image.crop(tuple(int(v*s) for v,s in zip(box,(w,h,w,h))))


def darken_thin(image, cutoff=254, remove_rules=False):
    # CAD outline text can have a stroke width of 0.06 PDF points. At
    # rasterisation it is very pale even though the original ink is black.
    out=image.convert("L").point(lambda x: 0 if x < cutoff else 255)
    if remove_rules:
        pixels=out.load()
        w,h=out.size
        for y in range(h):
            if sum(pixels[x,y]==0 for x in range(0,w,4)) > .60*((w+3)//4):
                out.paste(255,(0,y,w,y+1))
    return out


def table_text(image, exe):
    # Read the description column at full resolution, without table rules.
    crop=fraction_crop(image,(.17,.15,.68,.72))
    return ocr_words(darken_thin(crop,254,True),exe,6)[0]


def is_schedule(text):
    return bool(re.search(r'\bpiping\s+description\b|\bpipe\s+size\s+and\s+thickness\b',text,re.I)
                or (re.search(r'\b(?:size|dimension)\s+and\s+thickness\b',text,re.I)
                    and re.search(r'\b(?:copper\s+pipe|steel\s+seamless\s+pipe|carbon\s+steel|stainless|API\s*5L)\b',text,re.I)))


def schedule_candidates(text):
    if not is_schedule(text):
        return []
    rows = schedule_rows(text)
    return rows if len(set(size for size,mat in rows)) >= 2 else []


LABEL_WHITELIST = "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789.,xX-"


def merged_label_line(original, reread):
    """Replace a first-pass observation only with a complete label reread.

    Never invent a size by choosing a nearby schedule value. Keep the other
    source text, including deck/frame notes. The final schedule check still
    applies and both passes remain unverified OCR.
    """
    old = normalize_label_text(original)
    old_hits = list(TAG_RE.finditer(old))
    new = normalize_label_text(reread)
    new_hits = [m for m in TAG_RE.finditer(new) if pair(m[2],m[3])]
    if not old_hits or len(new_hits) != len(old_hits):
        return original
    def family(tag):
        # Compare only the letter prefix; allow OCR's O/zero confusion.
        return re.match(r'^[A-Z]+?(?=[0-9O]{2,5}$)', tag.upper())
    old_families = sorted(f.group(0) if f else "" for f in (family(m[1]) for m in old_hits))
    new_families = sorted(f.group(0) if f else "" for f in (family(m[1]) for m in new_hits))
    if old_families != new_families:
        return original
    return TAG_RE.sub("",old).strip()+" "+" ".join(m.group(0) for m in new_hits)


def refine_tag_lines(page, exe, image_size, crop_box, records):
    """Re-render detected label strips at high resolution and OCR as a batch.

    This avoids thickening faint CAD digits (notably 5/9) and does not rely
    on vessel names, hard-coded pipe dimensions, or fixed page numbers.
    Only the upright raster is refined here; other rotations retain the
    original schedule-validated OCR rather than guessing a crop transform.
    """
    if not records:
        return ""
    w,h=image_size
    offx,offy=int(w*crop_box[0]),int(h*crop_box[1])
    patches=[]
    output=[t for t,b in records]
    for index,(text,(x0,y0,x1,y1)) in enumerate(records):
        if not TAG_RE.search(normalize_label_text(text)):
            continue
        if len(patches)>=100:
            break
        rect=fitz.Rect(max(0,(x0+offx-4)*page.rect.width/w),
                       max(0,(y0+offy-4)*page.rect.height/h),
                       min(page.rect.width,(x1+offx+4)*page.rect.width/w),
                       min(page.rect.height,(y1+offy+4)*page.rect.height/h))
        if rect.is_empty or rect.width>page.rect.width*.45 or rect.height>page.rect.height*.08:
            continue
        scale=min(10,5000/max(rect.width,rect.height))
        pix=page.get_pixmap(matrix=fitz.Matrix(scale,scale),clip=rect,
                            colorspace=fitz.csGRAY,alpha=False)
        if pix.width<10 or pix.height<8:
            continue
        patches.append((index,Image.frombytes("L",(pix.width,pix.height),pix.samples)))
    for start in range(0,len(patches),25):
        batch=patches[start:start+25]
        strip=Image.new("L",(max(im.width for _,im in batch)+30,
                              sum(im.height+24 for _,im in batch)+20),255)
        regions=[]
        y=10
        for index,im in batch:
            strip.paste(im,(15,y))
            regions.append((index,y,y+im.height))
            y+=im.height+24
        reread=[]
        try:
            ocr_words(strip,exe,6,whitelist=LABEL_WHITELIST,line_records=reread)
        except (RuntimeError,subprocess.TimeoutExpired,ValueError):
            continue
        assigned=defaultdict(list)
        for text,(_,y0,_,y1) in reread:
            middle=(y0+y1)/2
            for index,top,bottom in regions:
                if top-3<=middle<=bottom+3:
                    assigned[index].append(text)
                    break
        for index,texts in assigned.items():
            output[index]=merged_label_line(output[index]," ".join(texts))
    return "\n".join(output)


def read_pid_page(page, exe):
    """Try both page orientations; use separate high-resolution schedule/diagram passes."""
    native=page.get_text()
    if re.search(r'FACE\s+to\s+FACE|EQUIPMENTS?\s+AND\s+FITTINGS\s+LIST|WORDS\s+ON\s+NAME\s+PLATE',native,re.I):
        return [],""
    direct=schedule_candidates(native)
    if direct:
        return direct,""
    if tagged_rows(native):
        return [],native
    if not exe:
        return [],native
    image=image_for(page,8400)
    candidates=[]
    diagram=""
    # A portrait table can be stored as a landscape PDF with rotated content.
    for angle in (0,90,270,180):
        oriented=image if angle==0 else image.rotate(angle,expand=True)
        if oriented.height>oriented.width:
            table=table_text(oriented,exe)
            rows=schedule_candidates(table)
            if rows:
                return rows,""
        # High-resolution sparse labels; skip typical drawing title block.
        crop_box=(.035,.035,.80,.76)
        crop=fraction_crop(oriented,crop_box)
        records=[]
        text,_=ocr_words(darken_thin(crop,250),exe,11,line_records=records)
        rows=schedule_candidates(text)
        if rows:
            # Prefer structured rows if the table crop also recognises them.
            detailed=schedule_candidates(table_text(oriented,exe))
            return detailed or rows,""
        if angle==0 and any(TAG_RE.search(normalize_label_text(t)) for t,_ in records):
            text=refine_tag_lines(page,exe,image.size,crop_box,records) or text
        tags=tagged_rows(text)
        if len(tags)>len(candidates):
            candidates=tags
            diagram=text
        if tags and angle==0:
            break
        if tags and len(tags)>=3:
            break
        # Landscape / portrait fallback also covers unusual title placement.
        if angle==0 and not tags:
            full_records=[]
            full,_=ocr_words(oriented,exe,11,line_records=full_records)
            rows=schedule_candidates(full)
            if rows:
                detailed=schedule_candidates(table_text(oriented,exe))
                return detailed or rows,""
            if any(TAG_RE.search(normalize_label_text(t)) for t,_ in full_records):
                full=refine_tag_lines(page,exe,image.size,(0,0,1,1),full_records) or full
            if len(tagged_rows(full))>len(candidates):
                diagram=full
                candidates=tagged_rows(full)
    return [],diagram or native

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
            page_dims=ga_dimensions(text)
            if len(page_dims)<4 and exe:
                try:
                    image=image_for(page,10000)
                    # The large drawing's general-data block needs a separate
                    # OCR pass even when some dimensions were found already.
                    region=fraction_crop(image,(.065,.32,.36,.47))
                    block,words=ocr_words(region,exe,6)
                    focused=ga_dimensions(block,words)
                    if re.search(r'GENERAL\s+DATA|Length\s+OA|Length\s+between\s+PP',block,re.I):
                        page_dims.update(focused)
                    if len(page_dims)<4:
                        full,words=ocr_words(image,exe,11)
                        for k,v in ga_dimensions(full,words).items():
                            page_dims.setdefault(k,v)
                        text+="\n"+full
                    if i==0:
                        pitch_region=fraction_crop(image,(.04,.275,.96,.31))
                        pitch_text,_=ocr_words(darken_thin(pitch_region,250),exe,11)
                        text+="\n"+pitch_text
                except (RuntimeError,subprocess.TimeoutExpired,ValueError) as exc:
                    warnings.append(f"GA page {i+1}: OCR failed ({exc})")
            elif len(page_dims)<4 and not exe:
                warnings.append(f"GA page {i+1}: OCR required")
            for k,v in page_dims.items():
                if k in dims and abs(dims[k]-v)>max(.05,dims[k]*.01):
                    warnings.append(f"GA {k}: conflicting values; verify (kept first labelled value)")
                else:
                    dims[k]=v
            axes.append(text)
    pitch,pitch_note=frame_pitch("\n".join(axes),[],0,None)
    if not pitch:
        warnings.append("GA frame pitch not determined; no axial frame-span estimate. "+pitch_note)
    if not dims.get("Breadth"):
        warnings.append("GA breadth not determined; local-run scenario unavailable")
    schedules=[]
    diagrams=[]
    with fitz.open(pid_path) as pid:
        for i,page in enumerate(pid):
            progress(f"P&ID: {i+1}/{len(pid)}")
            try:
                schedule,diagram=read_pid_page(page,exe)
                if schedule:
                    schedules.extend((i+1,size,mat) for size,mat in schedule)
                elif diagram:
                    diagrams.append((i+1,diagram))
            except (RuntimeError,subprocess.TimeoutExpired,ValueError) as exc:
                warnings.append(f"P&ID page {i+1}: OCR failed ({exc})")
    if schedules:
        # Verify OCR labels against the observed pipe schedule; never silently
        # substitute a guessed OD/wall for an inconsistent scanned label.
        allowed={size for _,size,_ in schedules}
        rejected=[]
        cleaned=[]
        for page,text in diagrams:
            accepted=[]
            for tag,size in tagged_rows(text):
                if size in allowed:
                    accepted.append(f"{tag}-{size[0]:g}x{size[1]:g}")
                else:
                    rejected.append(f"{tag} {size[0]:g}x{size[1]:g} (p.{page})")
            # Retain only location evidence, not the rejected size text.
            location=[]
            if re.search(r'\bPort\s+side\b',text,re.I):
                location.append("Port side")
            if re.search(r'\bStarboard\b',text,re.I):
                location.append("Starboard")
            location.extend(m.group(0) for m in re.finditer(r'(?<![\d-])\d{1,3}(?:\s*[-–]\s*\d{1,3})?\s*(?:wn\.\s*/\s*)?(?:fr\.?|frame)\b',text,re.I))
            cleaned.append((page,"\n".join(location+accepted)))
        diagrams=cleaned
        if rejected:
            warnings.append("OCR labels not matching the pipe schedule excluded ("+str(len(rejected))+"): "+", ".join(rejected[:20]))
        warnings.append(f"Pipe schedule recognised: {len(allowed)} distinct OD/wall pairs.")
    rows,detail,conflicts=estimate_pages(dims,pitch,pitch_note,schedules,diagrams)
    if not exe:
        warnings.append("Tesseract is unavailable. Use the bundled MIRNEX Windows EXE.")
    if not schedules:
        warnings.append("Pipe schedule not recognised; sizes/materials need verification")
    if conflicts:
        warnings.append("Conflicting OCR tags excluded: "+", ".join(conflicts))
    if not rows:
        warnings.append("No reliable pipe-size candidates found; review PDF orientation / quality")
    elif not any(r["estimate"] is not None for r in rows):
        warnings.append("Pipe sizes found, but lengths cannot be inferred. Blank lengths do not mean zero.")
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
