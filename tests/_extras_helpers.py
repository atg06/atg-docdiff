"""Shared helpers for the OZ-048..051 tests (openpyxl builds the inputs)."""
import io

from docdiff.extras import diff_extras
from docdiff.loader import load_bytes


def save(wb) -> bytes:
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def extras(old_wb, new_wb, formatting=False):
    a = load_bytes(save(old_wb), "a.xlsx").workbook
    b = load_bytes(save(new_wb), "b.xlsx").workbook
    return diff_extras(a, b, formatting)
