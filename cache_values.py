"""Embed calculated results into an openpyxl-written xlsx so viewers that do not recalculate
still show numbers. Formulas stay intact; only the cached <v> values are filled in.
Values come from the pure-Python 'formulas' engine.
"""
import os
import re
import shutil
import tempfile
import zipfile
from xml.sax.saxutils import escape

import formulas
import openpyxl


def compute_values(path):
    model = formulas.ExcelModel().loads(path).finish()
    sol = model.calculate()
    base = os.path.basename(path).upper()
    out = {}
    for key, rng in sol.items():
        m = re.match(r"^'\[" + re.escape(base) + r"\](.+)'!([A-Z]+[0-9]+)$", str(key).upper())
        if not m:
            continue
        v = rng.value[0, 0] if hasattr(rng, "value") else rng
        out[(m.group(1), m.group(2))] = v
    return out


def embed_cached_values(path):
    wb = openpyxl.load_workbook(path)
    order = [ws.title for ws in wb.worksheets]
    vals = compute_values(path)

    tmp = tempfile.mkdtemp()
    out = os.path.join(tmp, "patched.xlsx")
    cell_re = re.compile(r'<c r="([A-Z]+[0-9]+)"([^>]*)><f>(.*?)</f><v\s*/?>(?:</v>)?</c>', re.S)
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            m = re.match(r"xl/worksheets/sheet([0-9]+)\.xml$", item.filename)
            if m:
                key_sheet = order[int(m.group(1)) - 1].upper()

                def repl(mm):
                    ref, attrs, f = mm.group(1), mm.group(2), mm.group(3)
                    v = vals.get((key_sheet, ref))
                    attrs = re.sub(r'\s+t="[^"]*"', "", attrs)
                    if v is None:
                        return mm.group(0)
                    if isinstance(v, str):
                        return f'<c r="{ref}"{attrs} t="str"><f>{f}</f><v>{escape(v)}</v></c>'
                    try:
                        return f'<c r="{ref}"{attrs}><f>{f}</f><v>{float(v)!r}</v></c>'
                    except (TypeError, ValueError):
                        return mm.group(0)

                data = cell_re.sub(repl, data.decode("utf-8")).encode("utf-8")
            zout.writestr(item, data)
    shutil.move(out, path)
    shutil.rmtree(tmp, ignore_errors=True)
