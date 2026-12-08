"""openpyxl as an independent reference.

  oracle.py dump FILE         print every cell as JSON
  oracle.py make SPEC OUT     build an xlsx from a JSON spec with openpyxl
"""
import datetime as dt
import json
import sys

import openpyxl
from openpyxl.cell.cell import ERROR_CODES
from openpyxl.styles import Alignment, Border, Color, Font, GradientFill, PatternFill, Protection, Side


def enc(v):
    if isinstance(v, dt.datetime):
        return {"date": v.replace(tzinfo=None).isoformat(timespec="milliseconds")}
    if isinstance(v, dt.date):
        return {"date": dt.datetime(v.year, v.month, v.day).isoformat(timespec="milliseconds")}
    if isinstance(v, dt.time):
        return {"time": v.isoformat()}
    return v


def color_out(c):
    if c is None:
        return None
    if c.type == "rgb":
        return {"rgb": c.rgb}
    if c.type == "theme":
        return {"theme": c.theme, **({"tint": c.tint} if c.tint else {})}
    if c.type == "indexed":
        return {"indexed": c.indexed}
    return None


def drop_none(d):
    return {k: v for k, v in d.items() if v not in (None, False)}


def style_out(c):
    """The cell's style in sheetcraft's shape, only what differs from the default."""
    if not c.has_style:
        return None
    st = {}
    f = c.font
    if f != Font(name="Calibri", sz=11, family=2, scheme="minor") and f != Font(name="Calibri", sz=11, family=2):
        st["font"] = drop_none({
            "name": f.name, "size": f.sz, "bold": f.b, "italic": f.i, "strike": f.strike,
            "underline": f.u, "color": color_out(f.color), "vertAlign": f.vertAlign,
        })
    fl = c.fill  # a StyleProxy, so check tagname rather than isinstance
    if fl.tagname == "patternFill" and fl.patternType not in (None, "none"):
        st["fill"] = drop_none({"type": "pattern", "pattern": fl.patternType,
                                "fgColor": color_out(fl.fgColor) if fl.fgColor.rgb != "00000000" else None,
                                "bgColor": color_out(fl.bgColor) if fl.bgColor.rgb != "00000000" else None})
    elif fl.tagname == "gradientFill":
        st["fill"] = drop_none({"type": "gradient", "gradient": fl.type, "degree": fl.degree or None,
                                "stops": [{"position": s.position, "color": color_out(s.color)} for s in fl.stop]})
    b = c.border
    bd = {}
    for side in ("left", "right", "top", "bottom", "diagonal"):
        sd = getattr(b, side)
        if sd is not None and sd.style:
            bd[side] = drop_none({"style": sd.style, "color": color_out(sd.color)})
    if b.diagonalUp:
        bd["diagonalUp"] = True
    if b.diagonalDown:
        bd["diagonalDown"] = True
    if bd:
        st["border"] = bd
    a = c.alignment
    al = drop_none({"horizontal": a.horizontal, "vertical": a.vertical, "wrapText": a.wrap_text,
                    "shrinkToFit": a.shrink_to_fit, "indent": int(a.indent) or None,
                    "textRotation": int(a.text_rotation) or None})
    if al:
        st["alignment"] = al
    p = c.protection
    if not p.locked or p.hidden:
        st["protection"] = {"locked": bool(p.locked), "hidden": bool(p.hidden)}
    return st or None


def color_in(c):
    if c is None:
        return None
    if "rgb" in c:
        return Color(rgb=c["rgb"])
    if "theme" in c:
        return Color(theme=c["theme"], tint=c.get("tint", 0))
    return Color(indexed=c["indexed"])


def style_in(cell, st):
    if "font" in st:
        f = st["font"]
        cell.font = Font(name=f.get("name", "Calibri"), sz=f.get("size", 11), b=f.get("bold"), i=f.get("italic"),
                         strike=f.get("strike"), u=f.get("underline"), color=color_in(f.get("color")),
                         vertAlign=f.get("vertAlign"))
    if "fill" in st:
        f = st["fill"]
        if f["type"] == "pattern":
            colors = {k: color_in(f[k]) for k in ("fgColor", "bgColor") if k in f}
            cell.fill = PatternFill(patternType=f["pattern"], **colors)
        else:
            cell.fill = GradientFill(type=f["gradient"], degree=f.get("degree", 0),
                                     stop=[openpyxl.styles.fills.Stop(color_in(s["color"]), s["position"]) for s in f["stops"]])
    if "border" in st:
        b = st["border"]
        sides = {k: Side(style=v["style"], color=color_in(v.get("color"))) for k, v in b.items() if isinstance(v, dict)}
        cell.border = Border(diagonalUp=b.get("diagonalUp"), diagonalDown=b.get("diagonalDown"), **sides)
    if "alignment" in st:
        a = st["alignment"]
        cell.alignment = Alignment(horizontal=a.get("horizontal"), vertical=a.get("vertical"), wrap_text=a.get("wrapText"),
                                   shrink_to_fit=a.get("shrinkToFit"), indent=a.get("indent", 0),
                                   text_rotation=a.get("textRotation", 0))
    if "protection" in st:
        cell.protection = Protection(**st["protection"])


def dump(path):
    wb = openpyxl.load_workbook(path)  # formulas as text
    out = {"date1904": wb.epoch == openpyxl.utils.datetime.CALENDAR_MAC_1904, "sheets": []}
    for ws in wb.worksheets:
        cells = []
        # ws._cells holds only cells that exist; iter_rows() would walk the whole used range
        for _, c in sorted(ws._cells.items()):
            style = style_out(c)
            if c.value is None and c.number_format == "General" and style is None:
                continue
            v = c.value
            item = {"ref": c.coordinate, "fmt": c.number_format}
            if style:
                item["style"] = style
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
            elif "value" in c:
                cell.value = c["value"]
            if "style" in c:
                style_in(cell, c["style"])
            if "fmt" in c:
                cell.number_format = c["fmt"]
    wb.save(out)


if __name__ == "__main__":
    if sys.argv[1] == "dump":
        dump(sys.argv[2])
    else:
        make(sys.argv[2], sys.argv[3])
