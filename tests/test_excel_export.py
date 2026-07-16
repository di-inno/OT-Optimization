from io import BytesIO

from openpyxl import load_workbook

from excel_export import _display_preset_code, export_roster_xlsx
from scheduler_engine import RuntimeRules, SiteScheduler
from workbook_parser import load_and_normalize


def test_display_code_omits_only_leading_a_prefix():
    assert _display_preset_code("A-ช1") == "ช1"
    assert _display_preset_code("A-บ3/ด5-1") == "บ3/ด5-1"
    assert _display_preset_code("Hช1") == "Hช1"


def test_company_summary_is_in_roster():
    data = load_and_normalize("templates/FM_Dummy_Siam_Preset.xlsx")
    result = SiteScheduler(data, 2026, 8, rules=RuntimeRules(engine_mode="milp")).generate("balanced")
    payload = export_roster_xlsx(
        result["schedule"], result["kpis"], "SiamOne", result["label"],
        tor=data["tor"], segments=data["segments"], holidays=data["holidays"],
    )
    workbook = load_workbook(BytesIO(payload), data_only=True)
    sheet = workbook["SiamOne"]
    values = [cell.value for row in sheet.iter_rows() for cell in row if cell.value is not None]
    assert "รวมเวรตามตารางเวร" in values
    assert "รวมจำนวนเวรตาม TOR" in values
    assert "ล่วงเวลาตามตารางเวร" in values
    # The company-facing roster must not show an A- prefix in daily shift cells.
    assert not any(isinstance(value, str) and value.startswith("A-") for value in values)
