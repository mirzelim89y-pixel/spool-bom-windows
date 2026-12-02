"""Protect existing workbooks when a save is interrupted or fails."""
import os
import tempfile


def save_workbook(workbook, path):
    destination = os.path.abspath(os.fspath(path))
    if not destination.lower().endswith(".xlsx"):
        raise ValueError("Excel output must have the .xlsx extension")
    fd, temporary = tempfile.mkstemp(prefix=".mirnex-", suffix=".xlsx", dir=os.path.dirname(destination))
    os.close(fd)
    try:
        workbook.save(temporary)
        os.replace(temporary, destination)
    finally:
        if os.path.exists(temporary):
            os.unlink(temporary)
