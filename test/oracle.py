"""openpyxl as an independent reference.

  oracle.py dump FILE         print every cell as JSON
  oracle.py make SPEC OUT     build an xlsx from a JSON spec with openpyxl
"""
import datetime as dt
import json
import sys

import openpyxl
from openpyxl.cell.cell import ERROR_CODES
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter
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


def layout_out(ws):
    cols = {}
    for cd in ws.column_dimensions.values():
        if not (cd.customWidth or cd.hidden):
            continue
        for n in range(cd.min or 1, (cd.max or cd.min or 1) + 1):
            cols[get_column_letter(n)] = drop_none({"width": cd.width if cd.customWidth else None, "hidden": cd.hidden})
    rows = {}
    for n, rd in ws.row_dimensions.items():
        info = drop_none({"height": rd.height if rd.customHeight else None, "hidden": rd.hidden})
        if info:
            rows[str(n)] = info
    links = {}
    for row in ws._cells.values():
        h = row.hyperlink
        if h is None:
            continue
        link = h.target if h.target else "#" + h.location
        if h.target and h.location:
            link += "#" + h.location
        links[row.coordinate] = drop_none({"link": link, "tooltip": h.tooltip,
                                           "range": h.ref if ":" in (h.ref or "") else None})
    # openpyxl turns an empty <author/> into the string "None"
    notes = {c.coordinate: drop_none({"text": c.comment.text, "author": c.comment.author if c.comment.author not in ("", "None") else None})
             for c in ws._cells.values() if c.comment is not None}
    return {"merges": sorted(str(r) for r in ws.merged_cells.ranges), "columns": cols, "rows": rows,
            "freeze": ws.freeze_panes, "links": links, "notes": notes,
            "validations": [validation_out(v) for v in ws.data_validations.dataValidation]}


def validation_out(v):
    """A data validation in sheetcraft's shape."""
    return drop_none({
        "ref": str(v.sqref), "type": v.type or "any",
        "operator": v.operator if v.operator != "between" else None,
        "formula1": v.formula1, "formula2": v.formula2,
        "allowBlank": v.allow_blank, "hideDropDown": v.showDropDown,
        "showInputMessage": v.showInputMessage, "promptTitle": v.promptTitle, "prompt": v.prompt,
        "showErrorMessage": v.showErrorMessage, "errorStyle": v.errorStyle if v.errorStyle != "stop" else None,
        "errorTitle": v.errorTitle, "error": v.error,
    })


def names_out(wb):
    out = []
    for n in wb.defined_names.values():
        out.append(drop_none({"name": n.name, "ref": n.attr_text, "hidden": n.hidden, "comment": n.comment}))
    for ws in wb.worksheets:
        if ws.print_area:  # openpyxl moves _xlnm.Print_Area here and always quotes the sheet name
            ref = ws.print_area
            if ws.title.isidentifier():
                ref = ref.replace(f"'{ws.title}'!", f"{ws.title}!")
            out.append({"name": "_xlnm.Print_Area", "ref": ref, "sheet": ws.title})
        for n in ws.defined_names.values():
            out.append(drop_none({"name": n.name, "ref": n.attr_text, "sheet": ws.title, "hidden": n.hidden, "comment": n.comment}))
    return out


def layout_in(ws, sh):
    for r in sh.get("merges", []):
        ws.merge_cells(r)
    for letter, info in sh.get("columns", {}).items():
        cd = ws.column_dimensions[letter]
        if "width" in info:
            cd.width = info["width"]
        if info.get("hidden"):
            cd.hidden = True
    for n, info in sh.get("rows", {}).items():
        rd = ws.row_dimensions[int(n)]
        if "height" in info:
            rd.height = info["height"]
        if info.get("hidden"):
            rd.hidden = True
    if sh.get("freeze"):
        ws.freeze_panes = sh["freeze"]
    for ref, info in sh.get("links", {}).items():
        link = info["link"]
        if link.startswith("#"):
            h = Hyperlink(ref=info.get("range", ref), location=link[1:], tooltip=info.get("tooltip"))
        else:
            h = Hyperlink(ref=info.get("range", ref), target=link, tooltip=info.get("tooltip"))
        ws[ref].hyperlink = h
    for ref, n in sh.get("notes", {}).items():
        ws[ref].comment = Comment(n["text"], n.get("author", ""))
    for v in sh.get("validations", []):
        dv = DataValidation(type=None if v["type"] == "any" else v["type"], operator=v.get("operator"),
                            formula1=v.get("formula1"), formula2=v.get("formula2"),
                            allow_blank=v.get("allowBlank", False), showDropDown=v.get("hideDropDown", False),
                            showInputMessage=v.get("showInputMessage", False), promptTitle=v.get("promptTitle"),
                            prompt=v.get("prompt"), showErrorMessage=v.get("showErrorMessage", False),
                            errorStyle=v.get("errorStyle"), errorTitle=v.get("errorTitle"), error=v.get("error"),
                            sqref=v["ref"])
        ws.add_data_validation(dv)


def names_in(wb, names):
    for n in names:
        d = DefinedName(n["name"], attr_text=n["ref"], hidden=n.get("hidden"), comment=n.get("comment"))
        if "sheet" in n:
            wb[n["sheet"]].defined_names[n["name"]] = d
        else:
            wb.defined_names[n["name"]] = d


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
        sheet = {"name": ws.title, "cells": cells}
        sheet.update(layout_out(ws))
        out["sheets"].append(sheet)
    out["names"] = names_out(wb)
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
        layout_in(ws, sh)
    names_in(wb, spec.get("names", []))
    wb.save(out)


if __name__ == "__main__":
    if sys.argv[1] == "dump":
        dump(sys.argv[2])
    else:
        make(sys.argv[2], sys.argv[3])
