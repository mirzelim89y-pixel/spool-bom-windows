"""Protect existing workbooks when a save is interrupted or fails."""
import os
import tempfile
import shutil


def is_network_path(path):
    if os.name != "nt":
        return False
    import ctypes
    drive, _ = os.path.splitdrive(os.path.abspath(path))
    return ctypes.windll.kernel32.GetDriveTypeW(drive + os.sep) == 4


def save_workbook(workbook, path):
    destination = os.path.abspath(os.fspath(path))
    if not destination.lower().endswith(".xlsx"):
        raise ValueError("Excel output must have the .xlsx extension")
    fd, temporary = tempfile.mkstemp(prefix=".mirnex-", suffix=".xlsx", dir=os.path.dirname(destination))
    os.close(fd)
    try:
        if is_network_path(destination):
            # Build the ZIP locally, then transfer the completed file sequentially.
            with tempfile.TemporaryDirectory() as folder:
                local = os.path.join(folder, "workbook.xlsx")
                workbook.save(local)
                shutil.copyfile(local, temporary)
        else:
            workbook.save(temporary)
        os.replace(temporary, destination)
    finally:
        if os.path.exists(temporary):
            os.unlink(temporary)
