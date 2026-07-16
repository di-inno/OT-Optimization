from pathlib import Path

from excel_export import export_comparison_xlsx, export_roster_xlsx
from scheduler_engine import RuntimeRules, SiteScheduler
from workbook_parser import load_and_normalize
from workbook_validator import validate_input

ROOT = Path(__file__).resolve().parent
TEMPLATES = ROOT / "templates"
EXPORTS = ROOT / "exports"
EXPORTS.mkdir(exist_ok=True)


def run_case(filename: str, expected_valid: bool = True):
    path = TEMPLATES / filename
    data = load_and_normalize(path)
    report = validate_input(data)
    print(filename, "errors=", report["errors"], "warnings=", report["warnings"])
    if expected_valid:
        assert not report["errors"], report["errors"]
    engine = SiteScheduler(
        data, 2026, 8,
        rules=RuntimeRules(
            max_consecutive_days=6,
            min_rest_hours=8,
            allow_unverified_presets=False,
            engine_mode="milp",
            solver_time_limit_seconds=90,
        ),
    )
    result = engine.generate("balanced")
    schedule = result["schedule"]
    if len(schedule):
        # Exactly one row per employee/day; composite preset replaces unsafe duplicate shifts.
        assert not schedule.duplicated(["employee_id", "date"]).any()
    print(result["label"], result["kpis"])
    return data, result


def main():
    dummy_data, dummy = run_case("FM_Dummy_Siam_Preset.xlsx")
    assert dummy["kpis"]["coverage_pct"] >= 99.0

    fixed_data, fixed = run_case("FM_Test_FixedOT_Preset.xlsx")
    assert fixed["kpis"]["ot_hours"] > 0
    fixed_rows = fixed["schedule"][fixed["schedule"]["preset_code"] == "A-บ3/ด5-1"]
    assert len(fixed_rows) > 0
    assert (fixed_rows["ot_hours"] == 8.0).all()

    _, shortage = run_case("FM_Test_Shortage_Preset.xlsx")
    assert shortage["kpis"]["shortage_units"] > 0

    _, skillgap = run_case("FM_Test_SkillGap_Preset.xlsx")
    assert skillgap["kpis"]["skill_coverage_pct"] < 100

    _, holiday = run_case("FM_Test_Holiday_Preset.xlsx")
    holiday_rows = holiday["schedule"][holiday["schedule"]["date"].astype(str) == "2026-08-12"]
    assert len(holiday_rows[holiday_rows["preset_code"].astype(str).str.startswith("H")]) > 0

    options = {"balanced": dummy}
    (EXPORTS / "ตารางเวร_test_v6_2.xlsx").write_bytes(
        export_roster_xlsx(
            dummy["schedule"], dummy["kpis"], "SiamOne", dummy["label"],
            tor=dummy_data.get("tor"), segments=dummy_data.get("segments"), holidays=dummy_data.get("holidays"),
        )
    )
    (EXPORTS / "เปรียบเทียบ_test_v6_2.xlsx").write_bytes(export_comparison_xlsx(options))
    print("Integration test complete")


if __name__ == "__main__":
    main()
