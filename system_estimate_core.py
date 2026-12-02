"""Preliminary pipe takeoff from user-confirmed GA routes and P&ID sizes.

Neither schematic line length nor an uncalibrated PDF distance is a physical
length. Do not use this module's estimated results as fabrication dimensions.
"""
from dataclasses import dataclass
from collections import defaultdict
import math
import re

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from safe_io import save_workbook

ESTIMATE_LABEL = "PRELIMINARY ESTIMATE - NOT FOR FABRICATION"
_SIZE_RE = re.compile(r"(?<![\d.,])(\d+(?:[.,]\d+)?)\s*[xX×]\s*(\d+(?:[.,]\d+)?)(?![\d.,])")


def number(value, label, *, allow_zero=False):
    try:
        result = float(str(value).strip().replace(",", "."))
    except (ValueError, TypeError) as exc:
        raise ValueError(f"{label}: numeric value required") from exc
    if not math.isfinite(result) or result < 0 or (not allow_zero and result == 0):
        raise ValueError(f"{label}: finite {'non-negative' if allow_zero else 'positive'} value required")
    return result


def pipe_size(text):
    """OD x wall thickness in mm, not a DN x length pair."""
    match = _SIZE_RE.fullmatch(str(text).strip())
    if not match:
        raise ValueError("Pipe size: enter OD x wall thickness in mm (e.g. 60.3 x 3.91)")
    od = number(match[1], "OD")
    wall = number(match[2], "Wall")
    if 2 * wall >= od:
        raise ValueError("Wall thickness must be less than half the OD")
    return od, wall


def pipe_size_candidates(text):
    """Only suggestions from selectable text. User must verify material and size."""
    out = set()
    for match in _SIZE_RE.finditer(text):
        try:
            out.add(pipe_size(match[0]))
        except ValueError:
            pass
    return sorted(out)


def _point(point):
    x, y = map(float, point)
    if not math.isfinite(x) or not math.isfinite(y):
        raise ValueError("Invalid point coordinates")
    return x, y


def calibration(points, known_mm):
    if len(points) != 2:
        raise ValueError("Choose exactly two calibration points on the same GA view")
    distance = math.dist(_point(points[0]), _point(points[1]))
    if distance <= 0:
        raise ValueError("Calibration points must be different")
    return number(known_mm, "Known dimension") / distance


def polyline_mm(points, mm_per_point):
    if len(points) < 2:
        raise ValueError("Choose at least two route points")
    scale = number(mm_per_point, "GA scale")
    xy = [_point(p) for p in points]
    result = math.fsum(math.dist(a, b) for a, b in zip(xy, xy[1:])) * scale
    if not math.isfinite(result) or result <= 0:
        raise ValueError("Route has no valid length")
    return result


@dataclass(frozen=True)
class Segment:
    route_id: str
    material: str
    od_mm: float
    wall_mm: float
    plan_mm: float
    vertical_mm: float
    ga_file: str
    ga_page: int
    ga_view: str
    pid_file: str
    pid_page: int
    scale_mm_per_point: float = 0
    points: str = ""
    note: str = ""

    def __post_init__(self):
        for field in ("route_id", "material", "ga_file", "ga_view", "pid_file"):
            if not str(getattr(self, field)).strip():
                raise ValueError(f"{field}: required")
        if self.ga_page < 1 or self.pid_page < 1:
            raise ValueError("PDF page numbers start at 1")
        od = number(self.od_mm, "OD")
        wall = number(self.wall_mm, "Wall")
        if 2 * wall >= od:
            raise ValueError("Invalid pipe dimensions")
        plan = number(self.plan_mm, "Plan length", allow_zero=True)
        vertical = number(self.vertical_mm, "Vertical length", allow_zero=True)
        if not math.isfinite(plan + vertical) or plan + vertical <= 0:
            raise ValueError("Route total must be positive and finite")
        number(self.scale_mm_per_point, "GA scale", allow_zero=True)
        if plan and self.scale_mm_per_point <= 0:
            raise ValueError("Plan route must be calibrated")

    @property
    def total_mm(self):
        # This is an orthogonal (horizontal plus separate vertical) estimate,
        # not the diagonal distance of a 3-D sloping pipe.
        return self.plan_mm + self.vertical_mm


def append_segment(segments, segment):
    if any(s.route_id.strip().casefold() == segment.route_id.strip().casefold() for s in segments):
        raise ValueError(f"Duplicate route ID: {segment.route_id}")
    segments.append(segment)


def summarize(segments):
    groups = defaultdict(list)
    ids = set()
    for s in segments:
        key = s.route_id.strip().casefold()
        if key in ids:
            raise ValueError(f"Duplicate route ID: {s.route_id}")
        ids.add(key)
        groups[(s.material.strip().upper(), s.od_mm, s.wall_mm)].append(s.total_mm)
    return [(material, od, wall, len(lengths), math.fsum(lengths))
            for (material, od, wall), lengths in sorted(groups.items())]


def export_excel(path, segments):
    if not segments:
        raise ValueError("Add measured routes before exporting")
    summary = summarize(segments)
    wb = Workbook()
    ws = wb.active
    ws.title = "Pipe estimate"
    ws.append([ESTIMATE_LABEL])
    ws.append(["Confirmed routes only; missing routes are NOT counted. GA routes are user estimates."])
    ws.append(["Material", "OD (mm)", "Wall (mm)", "Routes", "Length (mm)", "Length (m)"])
    for material, od, wall, count, total in summary:
        ws.append([material, od, wall, count, total, total / 1000])
    ws.append(["TOTAL (all measured routes)", None, None, len(segments),
               math.fsum(s.total_mm for s in segments),
               math.fsum(s.total_mm for s in segments) / 1000])
    detail = wb.create_sheet("Route detail")
    detail.append([ESTIMATE_LABEL])
    detail.append(["Route ID", "Material", "OD (mm)", "Wall (mm)", "Plan (mm)", "Vertical (mm)",
                   "Total (mm)", "GA file", "GA page", "GA view", "P&ID file", "P&ID page",
                   "Scale (mm/PDF point)", "GA points", "Note"])
    for s in segments:
        detail.append([s.route_id, s.material, s.od_mm, s.wall_mm, s.plan_mm, s.vertical_mm,
                       s.total_mm, s.ga_file, s.ga_page, s.ga_view, s.pid_file, s.pid_page,
                       s.scale_mm_per_point or None, s.points, s.note])
    for sheet, head, widths in (
        (ws, 3, [36, 15, 15, 14, 19, 19]),
        (detail, 2, [22, 25, 14, 14, 18, 18, 18, 42, 12, 25, 42, 12, 24, 46, 55]),
    ):
        for row in sheet.iter_rows():
            for cell in row:
                # Treat user-entered names/notes as literal strings, never formulas.
                if cell.data_type == "f":
                    cell.data_type = "s"
                if isinstance(cell.value, float):
                    cell.number_format = "#,##0.00"
        sheet.cell(1, 1).font = Font(bold=True, color="9C0006")
        for cell in sheet[head]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F3864")
            cell.alignment = Alignment(wrap_text=True)
        for i, width in enumerate(widths, 1):
            sheet.column_dimensions[get_column_letter(i)].width = width
        sheet.freeze_panes = f"A{head + 1}"
    ws.auto_filter.ref = f"A3:F{len(summary) + 3}"
    detail.auto_filter.ref = f"A2:O{len(segments) + 2}"
    try:
        save_workbook(wb, path)
    finally:
        wb.close()
