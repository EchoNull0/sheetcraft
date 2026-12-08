"""openpyxl as an independent reference.

  oracle.py dump FILE         print every cell as JSON
  oracle.py make SPEC OUT     build an xlsx from a JSON spec with openpyxl
"""
import datetime as dt
import json
import sys

import openpyxl
from openpyxl.cell.cell import ERROR_CODES


def enc(v):
    if isinstance(v, dt.datetime):
        return {"date": v.replace(tzinfo=None).isoformat(timespec="milliseconds")}
    if isinstance(v, dt.date):
        return {"date": dt.datetime(v.year, v.month, v.day).isoformat(timespec="milliseconds")}
    if isinstance(v, dt.time):
        return {"time": v.isoformat()}
    return v


def dump(path):
    wb = openpyxl.load_workbook(path)  # formulas as text
    out = {"date1904": wb.epoch == openpyxl.utils.datetime.CALENDAR_MAC_1904, "sheets": []}
    for ws in wb.worksheets:
        cells = []
        # ws._cells holds only cells that exist; iter_rows() would walk the whole used range
        for _, c in sorted(ws._cells.items()):
            if c.value is None and c.number_format == "General":
                continue
            v = c.value
            item = {"ref": c.coordinate, "fmt": c.number_format}
            if c.data_type == "f":
                item["formula"] = str(v)[1:]
            elif c.data_type == "e":
                item["error"] = v
            else:
                item["value"] = enc(v)
            cells.append(item)
        out["sheets"].append({"name": ws.title, "cells": cells})
    print(json.dumps(out, ensure_ascii=False))


def make(spec_path, out):
    spec = json.load(open(spec_path, encoding="utf-8"))
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    if spec.get("date1904"):
        wb.epoch = openpyxl.utils.datetime.CALENDAR_MAC_1904
    for sh in spec["sheets"]:
        ws = wb.create_sheet(sh["name"])
        for c in sh["cells"]:
            cell = ws[c["ref"]]
            if "date" in c:
                cell.value = dt.datetime.fromisoformat(c["date"])
            elif "formula" in c:
                cell.value = "=" + c["formula"]
            elif "error" in c:
                assert c["error"] in ERROR_CODES
                cell.value = c["error"]
                cell.data_type = "e"
            else:
                cell.value = c["value"]
            if "fmt" in c:
                cell.number_format = c["fmt"]
    wb.save(out)


if __name__ == "__main__":
    if sys.argv[1] == "dump":
        dump(sys.argv[2])
    else:
        make(sys.argv[2], sys.argv[3])
