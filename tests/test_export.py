"""Download as Excel: the saved file must open on 'Web results' alone, never with sheets grouped."""
import io
import os
import re
import sys
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))

from app import DATA, TEMPLATE, calculate_wise, excel_inputs  # noqa: E402
from wise_excel_export import CELLS_V6_1_2, SUMMARY_SHEET, fill_workbook  # noqa: E402

FORM = {"state": "Michigan", "county": "St. Joseph", "acres": "125", "current_system": "No Irrigation System",
        "irrigation_source": "Groundwater", "well_depth_ft": "150", "operating_pressure_psi": "30",
        "pump_efficiency": "0.75", "energy_source": "Electricity", "crop": "Corn", "rainfed_yield": "140",
        "gross_irrigation_in": "6", "net_crop_water_in": "5.1", "water_scenario": "No reduction (0%)",
        "upgrade_scenario": "Center Pivot", "incentive": "0", "horizon_yr": "20", "discount_rate": "0.04",
        "energy_escalation": "0.02"}


def _selected_tabs(data):
    z = zipfile.ZipFile(io.BytesIO(data))
    wb = z.read("xl/workbook.xml").decode("utf-8")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    target = dict(re.findall(r'Id="([^"]+)"[^>]*Target="([^"]+)"', rels))
    target.update({k: v for v, k in re.findall(r'Target="([^"]+)"[^>]*Id="([^"]+)"', rels)})
    sheets = re.findall(r'<sheet\b[^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wb)
    selected = [name for name, rid in sheets
                if b'tabSelected="1"' in z.read("xl/" + target[rid].lstrip("/").replace("xl/", ""))]
    active = int(re.search(r'activeTab="(\d+)"', wb).group(1))
    return selected, sheets[active][0]


def test_export_opens_on_web_results_only():
    result = calculate_wise(FORM, DATA)
    data = fill_workbook(TEMPLATE, excel_inputs(FORM), CELLS_V6_1_2, macro_free=True, result=result)
    selected, active = _selected_tabs(data)
    assert active == SUMMARY_SHEET
    assert selected == [SUMMARY_SHEET]
