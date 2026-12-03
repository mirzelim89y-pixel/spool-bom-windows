"""Protect existing workbooks when a save is interrupted or fails."""
import hashlib
import os
import tempfile
import shutil


def is_network_path(path):
    if os.name != "nt":
        return False
    import ctypes
    drive, _ = os.path.splitdrive(os.path.abspath(path))
    return ctypes.windll.kernel32.GetDriveTypeW(drive + os.sep) == 4


def default_bom_path(pdf):
    stem, _ = os.path.splitext(os.path.abspath(pdf))
    if not is_network_path(pdf):
        return stem + "_BOM_mm.xlsx"
    # Separate identically named drawings from different project folders.
    project = os.path.normcase(os.path.dirname(stem))
    key = hashlib.sha256(os.fsencode(project)).hexdigest()[:12]
    base = os.environ.get("LOCALAPPDATA") or tempfile.gettempdir()
    return os.path.join(base, "MIRNEX", "Reports", key, os.path.basename(stem) + "_BOM_mm.xlsx")


def save_workbook(workbook, path, notify=None):
    destination = os.path.abspath(os.fspath(path))
    if not destination.lower().endswith(".xlsx"):
        raise ValueError("Excel output must have the .xlsx extension")
    folder = os.path.dirname(destination)

    def report(message):
        if notify:
            notify(message)

    def publish(local=None):
        fd, temporary = tempfile.mkstemp(prefix=".mirnex-", suffix=".xlsx", dir=folder)
        os.close(fd)
        try:
            if local is None:
                workbook.save(temporary)
            else:
                shutil.copyfile(local, temporary)
            report("Hazır Excel faylı seçilmiş qovluğa yerləşdirilir")
            os.replace(temporary, destination)
        finally:
            if os.path.exists(temporary):
                os.unlink(temporary)

    report("Excel iş kitabı XLSX formatında yazılır")
    if is_network_path(destination):
        with tempfile.TemporaryDirectory() as staging:
            local = os.path.join(staging, "workbook.xlsx")
            workbook.save(local)
            report("Hazır Excel faylı şəbəkə qovluğuna köçürülür")
            publish(local)
    else:
        publish()
