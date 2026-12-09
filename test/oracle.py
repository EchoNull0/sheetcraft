"""openpyxl as an independent reference.

  oracle.py dump FILE         print every cell as JSON
  oracle.py make SPEC OUT     build an xlsx from a JSON spec with openpyxl
  oracle.py rich OUT          build an xlsx with parts sheetcraft does not model (charts, pictures, …)
  oracle.py inspect FILE      print those parts as JSON
  oracle.py runs FILE         print rich-text cells as runs
  oracle.py makeruns SPEC OUT build an xlsx with rich-text cells
  oracle.py cf FILE           print conditional formats in sheetcraft's shape
  oracle.py makecf OUT        build an xlsx with one conditional format of each kind
  oracle.py tables FILE       print tables in sheetcraft's shape
  oracle.py maketables OUT    build an xlsx with tables of each kind
  oracle.py translate JSON    move formulas [[formula, rows, cols], …] with openpyxl's Translator
  oracle.py makearray OUT     build an xlsx with array formulas
"""
import datetime as dt
import json
import sys

import openpyxl
from openpyxl.formula.translate import Translator
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.cell.cell import ERROR_CODES
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter
from openpyxl.styles import NamedStyle, Alignment, Border, Color, Font, GradientFill, PatternFill, Protection, Side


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
        if not (cd.customWidth or cd.hidden or cd.outline_level or cd.collapsed):
            continue
        for n in range(cd.min or 1, (cd.max or cd.min or 1) + 1):
            cols[get_column_letter(n)] = drop_none({"width": cd.width if cd.customWidth else None, "hidden": cd.hidden,
                                                    "outlineLevel": cd.outline_level or None, "collapsed": cd.collapsed})
    rows = {}
    for n, rd in ws.row_dimensions.items():
        info = drop_none({"height": rd.height if rd.customHeight else None, "hidden": rd.hidden,
                          "outlineLevel": rd.outline_level or None, "collapsed": rd.collapsed})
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
        cd.outline_level = info.get("outlineLevel", 0)
        cd.collapsed = info.get("collapsed", False)
    for n, info in sh.get("rows", {}).items():
        rd = ws.row_dimensions[int(n)]
        if "height" in info:
            rd.height = info["height"]
        if info.get("hidden"):
            rd.hidden = True
        rd.outline_level = info.get("outlineLevel", 0)
        rd.collapsed = info.get("collapsed", False)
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
            if c.style != "Normal":
                item["styleName"] = c.style
            if isinstance(v, ArrayFormula):
                item["formula"] = v.text[1:]
                item["arrayRange"] = v.ref
            elif c.data_type == "f":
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
    out["namedStyles"] = [
        drop_none({"name": ns.name, "builtinId": ns.builtinId, "fmt": ns.number_format, "hidden": ns.hidden or None,
                   "bold": ns.font.b or None, "fill": ns.fill.fgColor.rgb if ns.fill.patternType == "solid" else None})
        for ns in wb._named_styles if ns.name != "Normal"
    ]
    print(json.dumps(out, ensure_ascii=False))


def make(spec_path, out):
    spec = json.load(open(spec_path, encoding="utf-8"))
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    if spec.get("date1904"):
        wb.epoch = openpyxl.utils.datetime.CALENDAR_MAC_1904
    for n in spec.get("namedStyles", []):
        ns = NamedStyle(name=n["name"])
        style_in(ns, n.get("style", {}))
        if "fmt" in n:
            ns.number_format = n["fmt"]
        wb.add_named_style(ns)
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
            if "styleName" in c:
                cell.style = c["styleName"]  # resets the cell's formatting to the named style's
            if "style" in c:
                style_in(cell, c["style"])
            if "fmt" in c:
                cell.number_format = c["fmt"]
        layout_in(ws, sh)
    names_in(wb, spec.get("names", []))
    wb.save(out)


def rich(out):
    """Charts, a picture, a table, conditional formatting, print settings, a hidden sheet, a chartsheet."""
    import io
    from openpyxl.chart import BarChart, LineChart, Reference
    from openpyxl.drawing.image import Image
    from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
    from openpyxl.worksheet.table import Table, TableStyleInfo
    from PIL import Image as PILImage

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Month", "Sales", "Cost"])
    for i, m in enumerate(["Jan", "Feb", "Mar", "Apr"]):
        ws.append([m, 100 + i * 10, 60 + i * 5])
    ws["E1"] = "note"
    ws.freeze_panes = "A2"
    ws.sheet_properties.tabColor = "FF336699"
    ws.sheet_view.zoomScale = 85
    ws.sheet_view.showGridLines = False
    t = Table(displayName="Sales", ref="A1:C5")
    t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True)
    ws.add_table(t)
    ws.conditional_formatting.add("B2:B5", CellIsRule(operator="greaterThan", formula=["115"], fill=PatternFill("solid", bgColor="FFFFC7CE")))
    ws.conditional_formatting.add("C2:C5", ColorScaleRule(start_type="min", start_color="FFF8696B", end_type="max", end_color="FF63BE7B"))
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.print_options.gridLines = True
    ws.oddHeader.center.text = "Sales report"
    ws.print_title_rows = "1:1"
    ch = BarChart()
    ch.title = "Sales"
    ch.add_data(Reference(ws, min_col=2, min_row=1, max_row=5), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=2, max_row=5))
    ws.add_chart(ch, "G2")
    buf = io.BytesIO()
    PILImage.new("RGB", (8, 8), (200, 30, 30)).save(buf, format="PNG")
    buf.seek(0)
    ws.add_image(Image(buf), "G20")

    other = wb.create_sheet("Other")
    other["A1"] = "second"
    other.auto_filter.ref = "A1:B3"
    lc = LineChart()
    lc.add_data(Reference(ws, min_col=3, min_row=1, max_row=5), titles_from_data=True)
    other.add_chart(lc, "D2")
    hid = wb.create_sheet("Hidden")
    hid["A1"] = 1
    hid.sheet_state = "hidden"
    cs = wb.create_chartsheet("ChartSheet")
    bc = BarChart()
    bc.add_data(Reference(ws, min_col=2, min_row=1, max_row=5), titles_from_data=True)
    cs.add_chart(bc)
    wb.save(out)


def inspect(path):
    wb = openpyxl.load_workbook(path)
    out = {"sheets": wb.sheetnames, "theme": wb.loaded_theme is not None, "chartsheets": [], "worksheets": {}}
    for cs in wb.chartsheets:
        out["chartsheets"].append({"name": cs.title, "charts": [type(c).__name__ for c in cs._charts]})
    for ws in wb.worksheets:
        cf = []
        for rng in ws.conditional_formatting:
            for r in rng.rules:
                fill = r.dxf.fill.bgColor.rgb if r.dxf is not None and r.dxf.fill is not None else None
                cf.append({"ref": str(rng.sqref), "type": r.type, "operator": r.operator, "formula": r.formula, "fill": fill})
        out["worksheets"][ws.title] = {
            "state": ws.sheet_state,
            "charts": [[type(c).__name__, c.anchor._from.col, c.anchor._from.row] for c in ws._charts],
            "images": [[i.width, i.height] for i in ws._images],
            "tables": [[t.displayName, t.ref, t.tableStyleInfo.name if t.tableStyleInfo else None] for t in ws.tables.values()],
            "cf": cf,
            "autoFilter": ws.auto_filter.ref,
            "orientation": ws.page_setup.orientation,
            "fitToWidth": ws.page_setup.fitToWidth,
            "gridLinesPrint": ws.print_options.gridLines,
            "header": ws.oddHeader.center.text,
            "tabColor": ws.sheet_properties.tabColor.rgb if ws.sheet_properties.tabColor is not None else None,
            "zoom": ws.sheet_view.zoomScale,
            "gridLines": ws.sheet_view.showGridLines,
            "freeze": ws.freeze_panes,
            "printTitles": ws.print_title_rows,
        }
    print(json.dumps(out, ensure_ascii=False, default=str))


def runs_out(path):
    from openpyxl.cell.rich_text import CellRichText

    wb = openpyxl.load_workbook(path, rich_text=True)
    out = {}
    for ws in wb.worksheets:
        for _, c in sorted(ws._cells.items()):
            v = c.value
            if isinstance(v, CellRichText):
                runs = []
                for part in v:
                    if isinstance(part, str):
                        runs.append({"text": part})
                    else:
                        f = part.font
                        font = drop_none({
                            "name": f.rFont, "size": f.sz, "bold": f.b, "italic": f.i, "strike": f.strike,
                            "underline": f.u, "color": color_out(f.color), "vertAlign": f.vertAlign,
                        })
                        runs.append({"text": part.text, "font": font})
                out[f"{ws.title}!{c.coordinate}"] = runs
            elif isinstance(v, str):
                out[f"{ws.title}!{c.coordinate}"] = v
    print(json.dumps(out, ensure_ascii=False))


def make_runs(spec_path, out):
    """Spec: {"Sheet!A1": [{"text": ..., "font": {...}} | {"text": ...}], ...}"""
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont

    spec = json.load(open(spec_path, encoding="utf-8"))
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for ref, runs in spec.items():
        sheet, addr = ref.split("!")
        ws = wb[sheet] if sheet in wb.sheetnames else wb.create_sheet(sheet)
        parts = []
        for r in runs:
            f = r.get("font")
            if f is None:
                parts.append(r["text"])
                continue
            color = f.get("color", {}).get("rgb")
            parts.append(TextBlock(InlineFont(
                rFont=f.get("name"), sz=f.get("size"), b=f.get("bold"), i=f.get("italic"), strike=f.get("strike"),
                u=f.get("underline"), color=color, vertAlign=f.get("vertAlign"),
            ), r["text"]))
        ws[addr] = CellRichText(parts)
    wb.save(out)


def cfvo_out(v):
    o = {"type": v.type}
    if v.val is not None:
        val = v.val
        o["value"] = str(int(val)) if isinstance(val, float) and val.is_integer() else str(val)
    if v.gte is False:
        o["gte"] = False
    return o


def dxf_out(d):
    if d is None:
        return None
    st = {}
    if d.font is not None:
        f = d.font
        st["font"] = {k: v for k, v in {
            "name": f.name, "size": f.sz, "bold": f.b, "italic": f.i, "strike": f.strike,
            "underline": f.u, "color": color_out(f.color),
        }.items() if v not in (None, False)}
    if d.numFmt is not None:
        st["numFmt"] = d.numFmt.formatCode
    if d.fill is not None:
        fl = d.fill
        fo = {"type": "pattern"}
        if fl.patternType is not None:
            fo["pattern"] = fl.patternType
        for k, c in (("fgColor", fl.fgColor), ("bgColor", fl.bgColor)):
            co = color_out(c)
            if co and co != {"rgb": "00000000"}:
                fo[k] = co
        st["fill"] = fo
    if d.border is not None:
        b = {}
        for side in ("left", "right", "top", "bottom"):
            sd = getattr(d.border, side)
            if sd is not None and sd.style is not None:
                b[side] = {"style": sd.style, **({"color": color_out(sd.color)} if color_out(sd.color) else {})}
        st["border"] = b
    return st


def cf_out(path):
    wb = openpyxl.load_workbook(path)
    out = {}
    for ws in wb.worksheets:
        fmts = []
        for rng in ws.conditional_formatting:
            rules = []
            for r in rng.rules:
                o = {"type": r.type, "priority": r.priority}
                for k in ("operator", "text", "timePeriod", "rank", "stdDev"):
                    if getattr(r, k) is not None:
                        o[k] = getattr(r, k)
                for k in ("stopIfTrue", "percent", "bottom", "equalAverage"):
                    if getattr(r, k):
                        o[k] = True
                if r.type == "aboveAverage" and r.aboveAverage is False:
                    o["aboveAverage"] = False
                if r.formula:
                    o["formulas"] = list(r.formula)
                st = dxf_out(r.dxf)
                if st:
                    o["style"] = st
                if r.colorScale is not None:
                    o["colorScale"] = {"values": [cfvo_out(v) for v in r.colorScale.cfvo], "colors": [color_out(c) for c in r.colorScale.color]}
                if r.dataBar is not None:
                    db = r.dataBar
                    bar = {"values": [cfvo_out(v) for v in db.cfvo], "color": color_out(db.color)}
                    if db.minLength is not None:
                        bar["minLength"] = db.minLength
                    if db.maxLength is not None:
                        bar["maxLength"] = db.maxLength
                    if db.showValue is False:
                        bar["showValue"] = False
                    o["dataBar"] = bar
                if r.iconSet is not None:
                    s = r.iconSet
                    iset = {"values": [cfvo_out(v) for v in s.cfvo]}
                    if s.iconSet is not None:
                        iset["iconSet"] = s.iconSet
                    if s.showValue is False:
                        iset["showValue"] = False
                    if s.percent is False:
                        iset["percent"] = False
                    if s.reverse:
                        iset["reverse"] = True
                    o["iconSet"] = iset
                rules.append(o)
            fmts.append({"ref": str(rng.sqref), "rules": rules})
        out[ws.title] = fmts
    print(json.dumps(out, ensure_ascii=False))


def make_cf(out):
    from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule, FormulaRule, IconSetRule, Rule
    from openpyxl.styles.differential import DifferentialStyle
    from openpyxl.styles.numbers import NumberFormat

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "CF"
    for r in range(1, 11):
        ws.append([r, r * 2, f"item {r}", r % 3])
    ws["E1"].number_format = "0.000"
    red = DifferentialStyle(font=Font(bold=True, color="FF9C0006"), fill=PatternFill(bgColor="FFFFC7CE"))
    cf = ws.conditional_formatting
    cf.add("A1:A10", CellIsRule(operator="between", formula=["2", "4"], font=Font(italic=True), fill=PatternFill("solid", fgColor="FFFFEB9C", bgColor="FFFFEB9C")))
    cf.add("B1:B10", FormulaRule(formula=["$B1>$A1*1.5"], stopIfTrue=True, border=Border(bottom=Side(style="thin", color="FF0000FF"))))
    cf.add("C1:C10", Rule(type="containsText", operator="containsText", text="item 1", formula=['NOT(ISERROR(SEARCH("item 1",C1)))'], dxf=red))
    cf.add("D1:D10", ColorScaleRule(start_type="min", start_color="FFF8696B", mid_type="percentile", mid_value=50, mid_color="FFFFEB84", end_type="max", end_color="FF63BE7B"))
    cf.add("A1:A10", DataBarRule(start_type="num", start_value=1, end_type="max", color="FF638EC6", showValue=False, minLength=0, maxLength=100))
    cf.add("B1:B10", IconSetRule("3Arrows", "percent", [0, 33, 67], showValue=None, reverse=True))
    cf.add("A1:B10 D1:D3", Rule(type="top10", rank=3, percent=True, bottom=True, dxf=DifferentialStyle(numFmt=NumberFormat(numFmtId=170, formatCode='0.0" up"'), font=Font(color="FF006100"))))
    cf.add("D1:D10", Rule(type="aboveAverage", aboveAverage=False, equalAverage=True, stdDev=1, dxf=red))
    cf.add("C1:C10", Rule(type="duplicateValues", dxf=red))
    wb.save(out)


def tables_out(path):
    wb = openpyxl.load_workbook(path)
    out = {}
    for ws in wb.worksheets:
        lst = []
        for t in ws.tables.values():
            o = {"name": t.displayName, "ref": t.ref, "columns": []}
            if t.headerRowCount == 0:
                o["headerRow"] = False
            if t.totalsRowCount:
                o["totalsRow"] = True
            if t.headerRowCount != 0 and t.autoFilter is None:
                o["autoFilter"] = False
            if t.comment is not None:
                o["comment"] = t.comment
            hidden = {f.colId for f in (t.autoFilter.filterColumn if t.autoFilter is not None else []) if f.hiddenButton}
            for i, c in enumerate(t.tableColumns):
                col = {"name": c.name}
                if i in hidden:
                    col["hiddenButton"] = True
                if c.calculatedColumnFormula is not None:
                    col["formula"] = c.calculatedColumnFormula.attr_text
                if c.totalsRowFunction is not None:
                    col["totalsRowFunction"] = c.totalsRowFunction
                if c.totalsRowFormula is not None:
                    col["totalsRowFormula"] = c.totalsRowFormula.attr_text
                if c.totalsRowLabel is not None:
                    col["totalsRowLabel"] = c.totalsRowLabel
                o["columns"].append(col)
            si = t.tableStyleInfo
            if si is not None:
                st = {}
                if si.name is not None:
                    st["name"] = si.name
                for k in ("showFirstColumn", "showLastColumn", "showRowStripes", "showColumnStripes"):
                    v = getattr(si, k)
                    if v is not None:
                        st[k] = bool(v)
                o["style"] = st
            if t.autoFilter is not None:
                o["filterRef"] = t.autoFilter.ref
            lst.append(o)
        out[ws.title] = lst
    print(json.dumps(out, ensure_ascii=False))


def make_tables(out):
    from openpyxl.worksheet.table import Table, TableColumn, TableFormula, TableStyleInfo
    from openpyxl.worksheet.filters import AutoFilter, FilterColumn

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales"
    ws.append(["Item", "Qty", "Price", "Amount"])
    for i, name in enumerate(["pen", "ink", "pad"]):
        r = i + 2
        ws.append([name, i + 1, 1.5 * (i + 1), f"=Orders[[#This Row],[Qty]]*Orders[[#This Row],[Price]]"])
    ws.append(["Total", "=SUBTOTAL(109,Orders[Qty])", None, "=SUM(Orders[Amount])"])
    t = Table(displayName="Orders", ref="A1:D5", totalsRowCount=1, comment="three orders")
    t.tableColumns = [
        TableColumn(id=1, name="Item", totalsRowLabel="Total"),
        TableColumn(id=2, name="Qty", totalsRowFunction="sum"),
        TableColumn(id=3, name="Price"),
        TableColumn(id=4, name="Amount", calculatedColumnFormula=TableFormula(attr_text="Orders[[#This Row],[Qty]]*Orders[[#This Row],[Price]]"),
                    totalsRowFunction="custom", totalsRowFormula=TableFormula(attr_text="SUM(Orders[Amount])")),
    ]
    t.autoFilter = AutoFilter(ref="A1:D4", filterColumn=[FilterColumn(colId=2, hiddenButton=True)])
    t.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showFirstColumn=True, showLastColumn=False, showRowStripes=False, showColumnStripes=True)
    ws.add_table(t)

    ws2 = wb.create_sheet("Plain")
    for r in range(1, 4):
        ws2.append([r, r * r])
    t2 = Table(displayName="NoHeader", ref="A1:B3", headerRowCount=0)
    t2.tableColumns = [TableColumn(id=1, name="Column1"), TableColumn(id=2, name="Column2")]
    ws2.add_table(t2)
    ws2["D1"] = "Unit Price"
    ws2["E1"] = "a#b"
    ws2["D2"] = 1
    ws2["E2"] = 2
    t3 = Table(displayName="Odd_names", ref="D1:E2")
    t3.tableColumns = [TableColumn(id=1, name="Unit Price"), TableColumn(id=2, name="a#b")]
    t3.autoFilter = None
    ws2.add_table(t3)
    wb.save(out)


def point_out(m):
    p = {"row": m.row + 1, "col": m.col + 1}
    if m.rowOff:
        p["rowOffset"] = m.rowOff
    if m.colOff:
        p["colOffset"] = m.colOff
    return p


def anchor_out(a):
    from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, TwoCellAnchor, AbsoluteAnchor
    if isinstance(a, TwoCellAnchor):
        o = {"type": "twoCell", "from": point_out(a._from), "to": point_out(a.to)}
        if a.editAs in ("oneCell", "absolute"):
            o["editAs"] = a.editAs
        return o
    if isinstance(a, OneCellAnchor):
        return {"type": "oneCell", "from": point_out(a._from), "width": a.ext.width, "height": a.ext.height}
    if isinstance(a, AbsoluteAnchor):
        return {"type": "absolute", "x": a.pos.x, "y": a.pos.y, "width": a.ext.width, "height": a.ext.height}
    return {"type": str(type(a))}


def pics_out(path):
    """Per sheet: pictures (anchor, sha256 of the bytes, format) and the number of charts."""
    import hashlib
    wb = openpyxl.load_workbook(path)
    out = {}
    for ws in wb.worksheets:
        pics = []
        for im in ws._images:
            pics.append({"anchor": anchor_out(im.anchor), "sha": hashlib.sha256(im._data()).hexdigest(), "format": im.format})
        out[ws.title] = {"pictures": pics, "charts": len(ws._charts)}
    print(json.dumps(out))


def make_pics(out):
    """Pictures with each kind of anchor, a chart between them, and the same image on two sheets."""
    import io
    from openpyxl.chart import BarChart, Reference
    from openpyxl.drawing.image import Image
    from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, TwoCellAnchor, AbsoluteAnchor, AnchorMarker
    from openpyxl.drawing.xdr import XDRPositiveSize2D, XDRPoint2D
    from PIL import Image as PILImage

    def img(fmt, size, color):
        buf = io.BytesIO()
        PILImage.new("RGB", size, color).save(buf, format=fmt)
        buf.seek(0)
        return Image(buf)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Pics"
    for i in range(1, 6):
        ws.append([i, i * i])
    a = img("PNG", (10, 6), (200, 30, 30))
    a.anchor = OneCellAnchor(_from=AnchorMarker(col=1, row=1, colOff=9525, rowOff=19050), ext=XDRPositiveSize2D(95250, 57150))
    ws.add_image(a)
    ch = BarChart()
    ch.add_data(Reference(ws, min_col=2, min_row=1, max_row=5))
    ws.add_chart(ch, "H2")
    b = img("JPEG", (16, 12), (30, 120, 200))
    b.anchor = TwoCellAnchor(editAs="oneCell", _from=AnchorMarker(col=2, row=9, colOff=0, rowOff=0), to=AnchorMarker(col=5, row=19, colOff=12700, rowOff=25400))
    ws.add_image(b)
    c = img("GIF", (5, 5), (0, 0, 0))
    c.anchor = AbsoluteAnchor(pos=XDRPoint2D(x=914400, y=457200), ext=XDRPositiveSize2D(476250, 476250))
    ws.add_image(c)
    other = wb.create_sheet("Again")
    d = img("PNG", (10, 6), (200, 30, 30))
    d.anchor = "C3"
    other.add_image(d)
    wb.save(out)


def translate(spec):
    out = []
    for f, rows, cols in json.loads(spec):
        origin = "M100"
        dest = get_column_letter(13 + cols) + str(100 + rows)
        out.append(Translator("=" + f, origin=origin).translate_formula(dest)[1:])
    print(json.dumps(out, ensure_ascii=False))


def make_array(out):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Arr"
    for i in range(1, 4):
        ws.cell(i, 1, i)
    ws["C1"] = ArrayFormula("C1:C3", "=A1:A3*2")
    ws["E1"] = ArrayFormula("E1", "=SUM(A1:A3*A1:A3)")
    wb.save(out)


def filter_out(af):
    o = {"ref": af.ref}
    cols = []
    for f in af.filterColumn:
        c = {"colId": f.colId}
        if f.hiddenButton:
            c["hiddenButton"] = True
        if f.showButton is not None and not f.showButton:
            c["showButton"] = False
        if f.filters is not None:
            k = {"type": "values", "values": [x for x in f.filters.filter]}
            if f.filters.blank:
                k["blank"] = True
            if f.filters.calendarType is not None:
                k["calendarType"] = f.filters.calendarType
            groups = []
            for g in f.filters.dateGroupItem:
                d = {"year": g.year}
                for p in ("month", "day", "hour", "minute", "second"):
                    if getattr(g, p) is not None:
                        d[p] = getattr(g, p)
                d["grouping"] = g.dateTimeGrouping
                groups.append(d)
            if groups:
                k["dateGroups"] = groups
            c["criteria"] = k
        elif f.top10 is not None:
            k = {"type": "top10"}
            if f.top10.top is not None and not f.top10.top:
                k["bottom"] = True
            if f.top10.percent:
                k["percent"] = True
            k["val"] = f.top10.val
            if f.top10.filterVal is not None:
                k["filterVal"] = f.top10.filterVal
            c["criteria"] = k
        elif f.customFilters is not None:
            k = {"type": "custom"}
            if f.customFilters._and:
                k["and"] = True
            k["filters"] = []
            for x in f.customFilters.customFilter:
                e = {}
                if x.operator not in (None, "equal"):
                    e["operator"] = x.operator
                e["val"] = x.val
                k["filters"].append(e)
            c["criteria"] = k
        elif f.dynamicFilter is not None:
            d = f.dynamicFilter
            k = {"type": "dynamic", "dynamicType": d.type}
            for p in ("val", "maxVal", "valIso", "maxValIso"):
                v = getattr(d, p)
                if v is not None:
                    k[p] = v.isoformat() if hasattr(v, "isoformat") else v
            c["criteria"] = k
        if f.colorFilter is not None:
            c["colorFilter"] = {"dxfId": f.colorFilter.dxfId, "cellColor": f.colorFilter.cellColor}
        cols.append(c)
    if cols:
        o["columns"] = cols
    if af.sortState is not None:
        o["sortRef"] = af.sortState.ref
    return o


def filters_out(path):
    # openpyxl drops _xlnm._FilterDatabase when reading; take it from workbook.xml.
    import zipfile
    import xml.etree.ElementTree as ET
    wb = openpyxl.load_workbook(path)
    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read("xl/workbook.xml"))
    fdb = {}
    for d in root.findall("m:definedNames/m:definedName", ns):
        if d.get("name") == "_xlnm._FilterDatabase" and d.get("localSheetId") is not None:
            assert d.get("hidden") in ("1", "true"), d.get("hidden")
            fdb[wb.worksheets[int(d.get("localSheetId"))].title] = d.text
    out = {}
    for ws in wb.worksheets:
        o = {}
        if ws.auto_filter is not None and ws.auto_filter.ref:
            o["autoFilter"] = filter_out(ws.auto_filter)
        if ws.title in fdb:
            o["names"] = {"_FilterDatabase": fdb[ws.title]}
        hidden = [r for r, d in ws.row_dimensions.items() if d.hidden]
        if hidden:
            o["hiddenRows"] = sorted(hidden)
        out[ws.title] = o
    print(json.dumps(out, ensure_ascii=False))


def make_filters(out):
    from openpyxl.worksheet.filters import (AutoFilter, FilterColumn, Filters, DateGroupItem, Top10, CustomFilters,
                                            CustomFilter, DynamicFilter, ColorFilter, SortState, SortCondition)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Name", "Qty", "When", "Price", "Note", "Grade"])
    for i in range(1, 9):
        ws.append([f"item{i}", i, None, i * 1.5, "x" if i % 2 else None, "ABC"[i % 3]])
    af = AutoFilter(ref="A1:F9")
    af.filterColumn = [
        FilterColumn(colId=0, filters=Filters(blank=True, filter=["item1", "item3", "a&b"])),
        FilterColumn(colId=1, top10=Top10(top=False, percent=True, val=25, filterVal=2)),
        FilterColumn(colId=2, filters=Filters(dateGroupItem=[DateGroupItem(year=2023, month=3, dateTimeGrouping="month"),
                                                            DateGroupItem(year=2024, month=1, day=5, hour=14, dateTimeGrouping="hour")])),
        FilterColumn(colId=3, customFilters=CustomFilters(_and=True, customFilter=[CustomFilter(operator="greaterThanOrEqual", val="2"),
                                                                                   CustomFilter(operator="lessThan", val="9")])),
        FilterColumn(colId=4, hiddenButton=True, dynamicFilter=DynamicFilter(type="aboveAverage", val=4.5)),
        FilterColumn(colId=5, colorFilter=ColorFilter(dxfId=0, cellColor=True)),
    ]
    af.sortState = SortState(ref="A2:F9", sortCondition=[SortCondition(ref="B2:B9", descending=True)])
    ws.auto_filter = af
    for r in (3, 5):
        ws.row_dimensions[r].hidden = True
    ws2 = wb.create_sheet("Other sheet")
    ws2.append(["a", "b"])
    ws2.append([1, 2])
    ws2.auto_filter.ref = "A1:B2"
    ws2.auto_filter.add_filter_column(1, ["2"])
    wb.create_sheet("None")
    wb.save(out)


PROP_KEYS = ["title", "subject", "creator", "keywords", "description", "lastModifiedBy", "revision", "created",
             "modified", "lastPrinted", "category", "contentStatus", "identifier", "language", "version"]


def props_out(path):
    p = openpyxl.load_workbook(path).properties
    out = {}
    for k in PROP_KEYS:
        v = getattr(p, k)
        if v is None:
            continue
        out[k] = v.strftime("%Y-%m-%dT%H:%M:%SZ") if hasattr(v, "strftime") else v
    print(json.dumps(out, sort_keys=True))


def make_props(out):
    import datetime
    wb = openpyxl.Workbook()
    p = wb.properties
    p.title = "Quarterly <report> & notes"
    p.subject = "Sales"
    p.creator = "Ana Lima"
    p.keywords = "sales; q3"
    p.description = "Line one\nline two"
    p.lastModifiedBy = "Bo"
    p.revision = "7"
    p.category = "Finance"
    p.contentStatus = "Draft"
    p.identifier = "doc-42"
    p.language = "pt-BR"
    p.version = "1.2"
    p.created = datetime.datetime(2024, 2, 29, 13, 14, 15)
    p.lastPrinted = datetime.datetime(2025, 1, 2, 3, 4, 5)
    wb.save(out)


def line_style_out(d):
    """A row's or column dimension's format in sheetcraft's shape (numFmt, style), or None."""
    if not d.has_style:
        return None
    out = {}
    if d.number_format != "General":
        out["numFmt"] = d.number_format
    st = style_out(d)
    if st:
        out["style"] = st
    return out or None


def line_styles_out(path):
    wb = openpyxl.load_workbook(path)
    out = {}
    for ws in wb.worksheets:
        cols = {}
        for cd in ws.column_dimensions.values():
            f = line_style_out(cd)
            if f:
                for n in range(cd.min or 1, (cd.max or cd.min or 1) + 1):
                    cols[get_column_letter(n)] = f
        rows = {}
        for n, rd in ws.row_dimensions.items():
            f = line_style_out(rd) if rd.customFormat else None
            if f:
                rows[str(n)] = f
        cells = {c.coordinate: drop_none({"value": enc(c.value), "numFmt": c.number_format if c.number_format != "General" else None,
                                          "style": style_out(c)}) for c in ws._cells.values()}
        out[ws.title] = {"columns": cols, "rows": rows, "cells": cells}
    print(json.dumps(out, sort_keys=True))


def make_line_styles(spec_path, out):
    spec = json.load(open(spec_path))
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, sh in spec.items():
        ws = wb.create_sheet(name)
        for letter, f in sh.get("columns", {}).items():
            cd = ws.column_dimensions[letter]
            style_in(cd, f.get("style", {}))
            if "numFmt" in f:
                cd.number_format = f["numFmt"]
        for n, f in sh.get("rows", {}).items():
            rd = ws.row_dimensions[int(n)]
            style_in(rd, f.get("style", {}))
            if "numFmt" in f:
                rd.number_format = f["numFmt"]
        for ref, v in sh.get("cells", {}).items():
            ws[ref] = v
    wb.save(out)


def page_out(path):
    wb = openpyxl.load_workbook(path)
    out = {}
    for ws in wb.worksheets:
        sp = ws.sheet_properties
        v = ws.sheet_view
        ps = ws.page_setup
        d = {
            "tab": sp.tabColor.rgb if sp.tabColor is not None else None,
            "summaryBelow": sp.outlinePr.summaryBelow if sp.outlinePr is not None else None,
            "summaryRight": sp.outlinePr.summaryRight if sp.outlinePr is not None else None,
            "fit": sp.pageSetUpPr.fitToPage if sp.pageSetUpPr is not None else None,
            "grid": v.showGridLines, "headers": v.showRowColHeaders, "zeros": v.showZeros, "rtl": v.rightToLeft,
            "zoom": v.zoomScale, "zoomNormal": v.zoomScaleNormal, "view": v.view, "selected": v.tabSelected,
            "margins": {k: getattr(ws.page_margins, k) for k in ("left", "right", "top", "bottom", "header", "footer")},
            "print": {k: getattr(ws.print_options, k) for k in ("horizontalCentered", "verticalCentered", "headings", "gridLines")},
            "setup": {k: getattr(ps, k) for k in ("paperSize", "orientation", "scale", "fitToWidth", "fitToHeight", "pageOrder", "firstPageNumber", "useFirstPageNumber", "blackAndWhite", "draft", "cellComments", "errors", "copies")},
            "hf": {
                "oddHeader": [ws.oddHeader.left.text, ws.oddHeader.center.text, ws.oddHeader.right.text],
                "oddFooter": [ws.oddFooter.left.text, ws.oddFooter.center.text, ws.oddFooter.right.text],
                "evenHeader": [ws.evenHeader.left.text, ws.evenHeader.center.text, ws.evenHeader.right.text],
                "firstFooter": [ws.firstFooter.left.text, ws.firstFooter.center.text, ws.firstFooter.right.text],
                "differentOddEven": ws.HeaderFooter.differentOddEven, "differentFirst": ws.HeaderFooter.differentFirst,
                "scaleWithDoc": ws.HeaderFooter.scaleWithDoc, "alignWithMargins": ws.HeaderFooter.alignWithMargins,
            },
            "rowBreaks": [b.id for b in ws.row_breaks.brk],
            "colBreaks": [b.id for b in ws.col_breaks.brk],
        }
        out[ws.title] = d
    print(json.dumps(out, sort_keys=True))


def make_page(out):
    from openpyxl.worksheet.pagebreak import Break
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Page"
    ws["A1"] = "x"
    ws.sheet_properties.tabColor = "FF3366"
    ws.sheet_properties.outlinePr.summaryBelow = False
    ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 150
    ws.sheet_view.rightToLeft = True
    ws.page_margins.left = 0.5
    ws.page_margins.top = 1.25
    ws.print_options.horizontalCentered = True
    ws.print_options.gridLines = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = 9
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.oddHeader.left.text = "Report & more"
    ws.oddHeader.center.text = "&P of &N"
    ws.oddFooter.right.text = "&D"
    ws.evenHeader.center.text = "even"
    ws.firstFooter.left.text = "first"
    ws.HeaderFooter.differentOddEven = True
    ws.HeaderFooter.differentFirst = True
    ws.row_breaks.append(Break(id=10))
    ws.row_breaks.append(Break(id=20))
    ws.col_breaks.append(Break(id=3))
    wb.save(out)


if __name__ == "__main__":
    if sys.argv[1] == "page":
        page_out(sys.argv[2])
        sys.exit(0)
    if sys.argv[1] == "makepage":
        make_page(sys.argv[2])
        sys.exit(0)
    if sys.argv[1] == "linestyles":
        line_styles_out(sys.argv[2])
        sys.exit(0)
    if sys.argv[1] == "makelinestyles":
        make_line_styles(sys.argv[2], sys.argv[3])
        sys.exit(0)
    if sys.argv[1] == "props":
        props_out(sys.argv[2])
        sys.exit()
    if sys.argv[1] == "makeprops":
        make_props(sys.argv[2])
        sys.exit()
    if sys.argv[1] == "translate":
        translate(sys.argv[2])
        sys.exit()
    if sys.argv[1] == "makearray":
        make_array(sys.argv[2])
        sys.exit()
    if sys.argv[1] == "pics":
        pics_out(sys.argv[2])
        sys.exit()
    if sys.argv[1] == "makepics":
        make_pics(sys.argv[2])
        sys.exit()
    if sys.argv[1] == "filters":
        filters_out(sys.argv[2])
        sys.exit()
    if sys.argv[1] == "makefilters":
        make_filters(sys.argv[2])
        sys.exit()
    if sys.argv[1] == "tables":
        tables_out(sys.argv[2])
        sys.exit()
    if sys.argv[1] == "maketables":
        make_tables(sys.argv[2])
        sys.exit()
    if sys.argv[1] == "cf":
        cf_out(sys.argv[2])
        sys.exit()
    if sys.argv[1] == "makecf":
        make_cf(sys.argv[2])
        sys.exit()
    if sys.argv[1] == "runs":
        runs_out(sys.argv[2])
        sys.exit()
    if sys.argv[1] == "makeruns":
        make_runs(sys.argv[2], sys.argv[3])
        sys.exit()
    if sys.argv[1] == "dump":
        dump(sys.argv[2])
    elif sys.argv[1] == "rich":
        rich(sys.argv[2])
    elif sys.argv[1] == "inspect":
        inspect(sys.argv[2])
    else:
        make(sys.argv[2], sys.argv[3])
