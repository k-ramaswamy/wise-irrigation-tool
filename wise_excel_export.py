"""Fill the WISE Excel workbook with a web user's inputs, for download ("export to Excel").

Approach: the workbook of record is used as a template and copied byte for byte. Only the input cells on
INPUTS_UI are written (they exist in the sheet XML as empty styled cells), and the workbook is flagged to
recalculate fully when opened. Formulas, names, validations, buttons, charts and VBA are untouched, so
Excel computes the results itself from the same model the web engine mirrors.

Stdlib only (zipfile + re), so it can run inside the Flask app.

    from wise_excel_export import fill_workbook, CELLS_V6_1_2
    data = fill_workbook(open("System_upgrade_v6_1_2.xlsm", "rb").read(), inputs, CELLS_V6_1_2)
    data_xlsx = fill_workbook(..., macro_free=True)   # .xlsx: no VBA, so no macro warning for farmers
"""
import io, re, zipfile
from xml.sax.saxutils import escape

# Web form field -> INPUTS_UI cell, v6.1.2 layout (v6 used D23/D24/D26/D29/D32/D34 for Section 3).
CELLS_V6_1_2 = {
    "state": "D7", "county": "D8", "acres": "D10",
    "current_system": "I7", "system_age": "I8", "pumping_capacity_gpm": "I9", "irrigation_source": "I10",
    "well_depth_ft": "I11", "operating_pressure_psi": "I12", "pump_efficiency": "I13", "energy_source": "I15",
    "crop": "D25", "rainfed_yield": "D26", "custom_yield": "D28", "custom_price": "D31", "custom_prod_cost": "D34",
    "gross_irrigation_in": "D36", "net_crop_water_in": "D39",
    "water_scenario": "I23", "custom_reduction": "I24", "upgrade_scenario": "I28", "incentive": "I30",
    "custom_upgrade_cost": "I31", "horizon_yr": "I32", "discount_rate": "I33", "energy_escalation": "I34",
}
SHEET = "INPUTS_UI"
MACRO_MAIN = "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
PLAIN_MAIN = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"


def _sheet_path(z):
    wb = z.read("xl/workbook.xml").decode("utf-8")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    m = re.search(r'<sheet\b[^>]*\bname="%s"[^>]*\br:id="([^"]+)"' % SHEET, wb)
    rid = m.group(1)
    for rel in re.findall(r"<Relationship\b[^>]*/>", rels):
        if f'Id="{rid}"' in rel:
            target = re.search(r'Target="([^"]+)"', rel).group(1)
            return target.lstrip("/") if target.startswith("/") else "xl/" + target
    raise KeyError(f"no relationship {rid} for sheet {SHEET}")


def _cell_xml(ref, style, value):
    s = f' s="{style}"' if style else ""
    if isinstance(value, bool):
        raise TypeError(f"{ref}: booleans are not WISE inputs")
    if isinstance(value, (int, float)):
        return f'<c r="{ref}"{s}><v>{repr(float(value)) if isinstance(value, float) else value}</v></c>'
    text = escape(str(value))
    return f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">{text}</t></is></c>'


LABELS = {
    "state": "State", "county": "County", "acres": "Field area (ac)", "current_system": "Current system",
    "system_age": "System age", "pumping_capacity_gpm": "Pumping capacity (gpm)", "irrigation_source": "Irrigation source",
    "well_depth_ft": "Well depth (ft)", "operating_pressure_psi": "Operating pressure (psi)",
    "pump_efficiency": "Pump efficiency", "energy_source": "Energy source", "crop": "Crop",
    "rainfed_yield": "Rainfed yield", "custom_yield": "Custom expected yield", "custom_price": "Custom market price",
    "custom_prod_cost": "Custom production cost ($/ac)", "gross_irrigation_in": "Gross / planned irrigation (in/ac/yr)",
    "net_crop_water_in": "Net crop water requirement (in/ac)", "water_scenario": "Water-supply scenario",
    "custom_reduction": "Custom reduction", "upgrade_scenario": "Upgrade scenario", "incentive": "Incentive / cost share",
    "custom_upgrade_cost": "Custom upgrade cost ($/ac)", "horizon_yr": "Analysis horizon (yr)",
    "discount_rate": "Discount rate", "energy_escalation": "Energy escalation",
}
SUMMARY_SHEET = "Web results"


def _summary_sheet_xml(inputs, result, cells, stamp):
    """A plain-values sheet: the inputs and the web tool's own results. It shows correctly even in Protected
    View, where Excel does not recalculate the model sheets until the user clicks Enable Editing."""
    rows = [["WISE irrigation upgrade analysis: saved from the web tool"],
            [f"Saved {stamp.get('saved', '')} · model {stamp.get('workbook', '')} (SHA-256 {stamp.get('sha256', '')[:12]})"],
            ["If Excel shows a yellow 'Enable Editing' bar, click it: the model sheets (INPUTS_UI, RESULTS) then "
             "recalculate from your inputs and should show the same results as below."],
            [], ["YOUR INPUTS"]]
    rows += [[LABELS.get(k, k), inputs[k]] for k in cells if inputs.get(k) not in (None, "")]
    rows += [[], ["RESULTS (as computed by the web tool)"],
             ["Recommended", result.get("recommended_system")], ["Status", result.get("status")],
             ["Priority", result.get("priority")], ["Why", result.get("rationale")], [],
             ["System", "NPV ($)", "Annual net savings ($/yr)", "Investment ($)", "Payback (yr)", "Decision"]]
    for s in result.get("systems", []):
        pb = s.get("payback")
        rows.append([s.get("system"), round(s["npv"]), round(s["annual_net_savings"]), round(s["investment"]),
                     round(pb, 1) if isinstance(pb, (int, float)) else pb, s.get("decision")])
    cols = "ABCDEF"
    body = []
    for r, row in enumerate(rows, 1):
        cells_xml = "".join(_cell_xml(f"{cols[c]}{r}", None, v) for c, v in enumerate(row) if v not in (None, ""))
        body.append(f'<row r="{r}">{cells_xml}</row>')
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews>'
            '<cols><col min="1" max="1" width="40" customWidth="1"/><col min="2" max="6" width="24" customWidth="1"/></cols>'
            f'<sheetData>{"".join(body)}</sheetData></worksheet>')


def fill_workbook(template, inputs, cells=CELLS_V6_1_2, macro_free=False, result=None, stamp=None):
    """template: bytes of the workbook of record. inputs: web form dict (blank/None values are skipped).
    result: the web engine's /calculate output; when given, a 'Web results' sheet (plain values) is added last
    and opened first. stamp: dict(workbook, sha256, saved) for that sheet.
    Returns the bytes of the filled workbook (.xlsm, or .xlsx when macro_free)."""
    src = zipfile.ZipFile(io.BytesIO(template))
    sheet = _sheet_path(src)
    xml = src.read(sheet).decode("utf-8")
    extra = {}
    if result is not None:
        wbx = src.read("xl/workbook.xml").decode("utf-8")
        n_sheets = len(re.findall(r"<sheet\b", wbx))
        ids = [int(i) for i in re.findall(r'<sheet\b[^>]*\bsheetId="(\d+)"', wbx)]
        rels = src.read("xl/_rels/workbook.xml.rels").decode("utf-8")
        rid = "rIdWeb1"
        part = "worksheets/sheet_web_results.xml"
        assert rid not in rels and "xl/" + part not in src.namelist()
        extra = dict(index=n_sheets, sheet_id=max(ids) + 1, rid=rid, part=part,
                     xml=_summary_sheet_xml(inputs, result, cells, stamp or {}))
    for field, ref in cells.items():
        v = inputs.get(field)
        if v is None or (isinstance(v, str) and not v.strip()):
            continue
        pat = re.compile(r'<c r="%s"(?: s="(\d+)")?\s*/>' % ref)   # only an EMPTY cell may be written
        m = pat.search(xml)
        if not m:
            raise ValueError(f"{SHEET}!{ref} ({field}) is not an empty input cell in this template")
        xml = xml[:m.start()] + _cell_xml(ref, m.group(1), v) + xml[m.end():]
    wbxml = src.read("xl/workbook.xml").decode("utf-8")
    wbxml = re.sub(r"<calcPr\b([^>]*?)\s*/>",
                   lambda m: "<calcPr" + re.sub(r'\s*fullCalcOnLoad="[^"]*"', "", m.group(1)) + ' fullCalcOnLoad="1"/>',
                   wbxml, count=1)
    if macro_free:
        # Hidden names flagged xlm="1" (value #NAME?) are leftovers of the LET formulas' parameter names
        # (_xlpm.*); the parameters are local to each formula and don't use them. Excel refuses an .xlsx that
        # still has names flagged as Excel 4 macros.
        wbxml = re.sub(r'<definedName\b[^>]*\bxlm="1"[^>]*>.*?</definedName>', "", wbxml)
    if extra:  # add the summary sheet last (keeps every localSheetId valid) and open the workbook on it
        wbxml = wbxml.replace("</sheets>", f'<sheet name="{SUMMARY_SHEET}" sheetId="{extra["sheet_id"]}" '
                                           f'r:id="{extra["rid"]}"/></sheets>', 1)
        wbxml = re.sub(r"<workbookView\b([^>]*?)\s*(/?)>",
                       lambda m: "<workbookView" + re.sub(r'\s*activeTab="\d+"', "", m.group(1))
                       + f' activeTab="{extra["index"]}"' + (" />" if m.group(2) else ">"), wbxml, count=1)
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            name, data = item.filename, src.read(item.filename)
            if name == sheet:
                data = xml.encode("utf-8")
                if extra:   # the input sheet may be the template's selected tab: only the new sheet is selected
                    data = data.replace(b'tabSelected="1"', b'tabSelected="0"')
            elif name == "xl/workbook.xml":
                data = wbxml.encode("utf-8")
            elif macro_free and name.startswith("xl/drawings/") and name.endswith(".xml"):
                # buttons keep their look, but no longer point at macros that an .xlsx can't hold
                data = re.sub(rb'macro="[^"]*"', b'macro=""', data)
            elif macro_free and name == "xl/vbaProject.bin":
                continue
            elif name == "xl/_rels/workbook.xml.rels":
                t = data.decode("utf-8")
                if macro_free:
                    t = re.sub(r'<Relationship\b[^>]*vbaProject[^>]*/>', "", t)
                if extra:
                    t = t.replace("</Relationships>", f'<Relationship Id="{extra["rid"]}" Type="http://schemas.'
                                  'openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                                  f'Target="{extra["part"]}"/></Relationships>')
                data = t.encode("utf-8")
            elif name == "[Content_Types].xml":
                t = data.decode("utf-8")
                if macro_free:
                    t = re.sub(r'<(Override|Default)\b[^>]*vbaProject[^>]*/>', "", t.replace(MACRO_MAIN, PLAIN_MAIN))
                if extra:
                    t = t.replace("</Types>", f'<Override PartName="/xl/{extra["part"]}" ContentType="application/'
                                  'vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
                data = t.encode("utf-8")
            elif extra and name.startswith("xl/worksheets/") and name.endswith(".xml"):
                data = data.replace(b'tabSelected="1"', b'tabSelected="0"')   # only the new sheet is selected
            dst.writestr(item, data)
        if extra:
            dst.writestr("xl/" + extra["part"], extra["xml"].encode("utf-8"))
    return out.getvalue()
