from __future__ import annotations

import re
from datetime import datetime
from io import BytesIO
from typing import Any

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

THAI_DAYS = ["จ", "อ", "พ", "พฤ", "ศ", "ส", "อา"]
MONTH_TH = ["", "มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน", "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม"]


def _style(cell, fill=None, bold=False, size=11, align="center", font_color="000000"):
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    cell.font = Font(bold=bold, size=size, color=font_color)
    if fill:
        cell.fill = PatternFill("solid", fgColor=fill)
    thin = Side(style="thin", color="BFBFBF")
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)


def _safe_sheet_name(value):
    text = str(value or "ตารางเวร")
    for char in ['\\', '/', ':', '*', '?', '[', ']']:
        text = text.replace(char, "")
    return text[:31] or "ตารางเวร"


def _display_preset_code(value: Any) -> str:
    """Company roster display: keep the internal preset unchanged, but omit a leading A-."""
    text = str(value or "").strip()
    return text[2:] if text.startswith("A-") else text


def _format_abs_minute(value):
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    value = int(value)
    offset, minute = divmod(value, 1440)
    hour, minute = divmod(minute, 60)
    suffix = "" if offset == 0 else f" ({offset:+d}d)"
    return f"{hour:02d}:{minute:02d}{suffix}"


def _company_time(minute: Any, day_offset: int = 0, is_end: bool = False, start_minute: Any = None) -> str:
    if minute is None or (isinstance(minute, float) and pd.isna(minute)):
        return ""
    minute = int(minute)
    hour, mins = divmod(minute % 1440, 60)
    # Corporate source commonly writes an evening segment ending at midnight as 24.00.
    if is_end and minute % 1440 == 0 and int(day_offset or 0) > 0 and start_minute is not None and int(start_minute) >= 12 * 60:
        hour = 24
    return f"{hour:02d}.{mins:02d}"


def _coverage_sort_key(code: str):
    prefix_order = {"ช": 0, "บ": 1, "ด": 2, "ท": 3, "H": 4}
    text = str(code)
    numbers = tuple(int(x) for x in re.findall(r"\d+", text))
    return prefix_order.get(text[:1], 9), numbers, text


def _split_coverage_codes(value: Any) -> list[str]:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return []
    if isinstance(value, (list, tuple, set)):
        raw = value
    else:
        raw = str(value).split(",")
    return [str(item).strip() for item in raw if str(item).strip()]


def _coverage_label_map(segments: pd.DataFrame | None) -> dict[str, str]:
    """Build labels such as ช4 (08.00-17.00 น.) from the structured segment library."""
    labels: dict[str, str] = {}
    if segments is None or len(segments) == 0:
        return labels
    seg = segments.copy()
    required = {
        "preset_code", "coverage_code", "segment_type", "start_minute", "end_minute",
        "start_day_offset", "end_day_offset", "counts_for_coverage",
    }
    if not required.issubset(seg.columns):
        return labels
    seg = seg[seg["counts_for_coverage"].astype(bool) & seg["coverage_code"].astype(str).str.strip().ne("")].copy()
    if len(seg) == 0:
        return labels
    seg["_exact"] = seg.apply(
        lambda r: 0 if str(r["preset_code"]) in {f"A-{str(r['coverage_code'])}", str(r["coverage_code"])} else 1,
        axis=1,
    )
    type_order = {"REGULAR": 0, "HOLIDAY_WORK": 1, "OT_FIXED": 2}
    seg["_type"] = seg["segment_type"].astype(str).map(type_order).fillna(9)
    seg = seg.sort_values(["coverage_code", "_exact", "_type", "preset_code"])
    for code, group in seg.groupby(seg["coverage_code"].astype(str), sort=False):
        row = group.iloc[0]
        start = _company_time(row.get("start_minute"), int(row.get("start_day_offset", 0) or 0))
        end = _company_time(
            row.get("end_minute"), int(row.get("end_day_offset", 0) or 0),
            is_end=True, start_minute=row.get("start_minute"),
        )
        labels[str(code)] = f"{code}  ({start}-{end} น.)" if start and end else str(code)
    return labels


def _tor_matches_day(configured: Any, is_holiday: bool) -> bool:
    value = str(configured or "ANY").strip().upper()
    if value in {"", "ANY", "ทั้งหมด"}:
        return True
    return value == ("HOLIDAY" if is_holiday else "WORKDAY")


def _build_company_summary(
    schedule: pd.DataFrame,
    days: list,
    tor: pd.DataFrame | None,
    segments: pd.DataFrame | None,
    holidays: pd.DataFrame | None,
):
    holiday_dates = set()
    if holidays is not None and len(holidays) and "date" in holidays.columns:
        holiday_dates = {
            x if hasattr(x, "day") else pd.to_datetime(x, errors="coerce").date()
            for x in holidays["date"]
            if not pd.isna(x)
        }

    actual: dict[str, dict[Any, int]] = {}
    working = schedule[schedule["preset_code"].astype(str).ne("OFF")]
    for _, row in working.iterrows():
        for code in _split_coverage_codes(row.get("coverage_codes", "")):
            actual.setdefault(code, {}).setdefault(row["date"], 0)
            actual[code][row["date"]] += 1

    required: dict[str, dict[Any, int]] = {}
    tor_order: list[str] = []
    if tor is not None and len(tor) and {"coverage_code", "required"}.issubset(tor.columns):
        for _, row in tor.iterrows():
            code = str(row.get("coverage_code", "")).strip()
            if not code:
                continue
            if code not in tor_order:
                tor_order.append(code)
            for d in days:
                if _tor_matches_day(row.get("day_type", "ANY"), d in holiday_dates):
                    required.setdefault(code, {}).setdefault(d, 0)
                    required[code][d] += int(float(row.get("required", 0) or 0))

    actual_codes = sorted([code for code in actual if code not in tor_order], key=_coverage_sort_key)
    coverage_codes = tor_order + actual_codes
    labels = _coverage_label_map(segments)
    return coverage_codes, labels, actual, required


def export_roster_xlsx(
    schedule,
    kpis,
    project_name="โครงการ",
    option_label="ตารางที่เลือก",
    tor=None,
    segments=None,
    holidays=None,
):
    bio = BytesIO()
    wb = Workbook()
    ws = wb.active
    ws.title = _safe_sheet_name(project_name)

    if schedule is None or len(schedule) == 0:
        ws["A1"] = "ไม่มีข้อมูลตารางเวร"
        wb.save(bio)
        return bio.getvalue()

    schedule = schedule.copy()
    schedule["date"] = schedule["date"].apply(
        lambda x: x if hasattr(x, "day") else datetime.strptime(str(x), "%Y-%m-%d").date()
    )
    days = sorted(schedule["date"].unique(), key=lambda d: d.day)
    year, month = days[0].year, days[0].month
    day_start_col = 4
    total_shift_col = day_start_col + len(days)
    total_ot_col = total_shift_col + 1
    total_cost_col = total_ot_col + 1
    note_col = total_cost_col + 1
    last_col = note_col

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    ws.cell(1, 1).value = f"ตารางปฏิบัติงาน ประจำเดือน {MONTH_TH[month]} พ.ศ. {year + 543}"
    _style(ws.cell(1, 1), bold=True, size=14)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
    ws.cell(2, 1).value = f"แผนก/โครงการ: {project_name}        ตัวเลือก: {option_label}"
    _style(ws.cell(2, 1), bold=True, size=12)
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=last_col)
    ws.cell(3, 1).value = (
        f"Coverage {kpis.get('coverage_pct', 0)}% | Skill {kpis.get('skill_coverage_pct', 0)}% | "
        f"Level {kpis.get('level_coverage_pct', 0)}% | ขาด {kpis.get('shortage_units', 0)} | "
        f"เกิน TOR {kpis.get('overstaff_units', 0)} | OT {kpis.get('ot_hours', 0)} ชม. | "
        f"Holiday {kpis.get('holiday_hours', 0)} ชม. | ค่า OT/วันหยุด {kpis.get('ot_cost', 0):,.2f} บาท"
    )
    _style(ws.cell(3, 1), fill="FFF2CC")

    header_row, day_row = 5, 6
    for col, text in enumerate(["ลำดับ", "รหัสพนักงาน", "ชื่อ-สกุล / ตำแหน่ง"], start=1):
        ws.cell(header_row, col).value = text
        _style(ws.cell(header_row, col), fill="D9EAF7", bold=True)
        _style(ws.cell(day_row, col), fill="EAF2F8", bold=True)
    for idx, d in enumerate(days):
        col = day_start_col + idx
        ws.cell(header_row, col).value = THAI_DAYS[d.weekday()]
        ws.cell(day_row, col).value = d.day
        _style(ws.cell(header_row, col), fill="D9EAF7", bold=True)
        _style(ws.cell(day_row, col), fill="EAF2F8", bold=True)
    for col, text in [
        (total_shift_col, "รวมเวร"),
        (total_ot_col, "รวม OT ชม."),
        (total_cost_col, "ค่า OT/วันหยุด"),
        (note_col, "หมายเหตุ"),
    ]:
        ws.cell(header_row, col).value = text
        _style(ws.cell(header_row, col), fill="D9EAF7", bold=True)
        _style(ws.cell(day_row, col), fill="EAF2F8", bold=True)

    row = 7
    employees = schedule[["employee_id", "name", "position", "level"]].drop_duplicates().sort_values("employee_id")
    for sequence, (_, employee) in enumerate(employees.iterrows(), start=1):
        eid = str(employee["employee_id"])
        emp_schedule = schedule[schedule["employee_id"].astype(str) == eid]
        ws.cell(row, 1).value = sequence
        ws.cell(row, 2).value = eid
        ws.cell(row, 3).value = employee["name"]
        for col in range(1, 4):
            _style(ws.cell(row, col), align="left" if col == 3 else "center")
        work_count = 0
        note_items = []
        for idx, d in enumerate(days):
            col = day_start_col + idx
            match = emp_schedule[emp_schedule["date"] == d]
            code = str(match.iloc[0]["preset_code"]) if len(match) else "OFF"
            display_code = "H" if code == "OFF" else _display_preset_code(code)
            ws.cell(row, col).value = display_code
            fill = "F2F2F2" if code == "OFF" else "FFFFFF"
            if code.startswith("H") and code != "H":
                fill = "FCE4D6"
            elif len(match) and float(match.iloc[0].get("ot_hours", 0)) > 0:
                fill = "EADCF8"
            _style(ws.cell(row, col), fill=fill, size=9)
            if code != "OFF":
                work_count += 1
                if bool(match.iloc[0].get("manual_review", False)):
                    note_items.append(f"{d.day}:{display_code} ตรวจสอบ")
        ws.cell(row, total_shift_col).value = work_count
        ws.cell(row, total_ot_col).value = round(float(emp_schedule["ot_hours"].sum()), 2)
        ws.cell(row, total_cost_col).value = round(float(emp_schedule["extra_pay_cost"].sum()), 2)
        ws.cell(row, note_col).value = ", ".join(note_items)
        for col in range(total_shift_col, last_col + 1):
            _style(ws.cell(row, col), align="left" if col == note_col else "center")

        row2 = row + 1
        ws.cell(row2, 3).value = f"{employee.get('position', '')} / {employee.get('level', '')}".strip(" /")
        for col in range(1, 4):
            _style(ws.cell(row2, col), align="left" if col == 3 else "center")
        for idx, d in enumerate(days):
            col = day_start_col + idx
            match = emp_schedule[emp_schedule["date"] == d]
            if len(match) and str(match.iloc[0]["preset_code"]) != "OFF":
                r = match.iloc[0]
                detail_text = (
                    f"R {float(r.get('regular_hours', 0)):g} | OT {float(r.get('ot_hours', 0)):g} | "
                    f"{_format_abs_minute(r.get('actual_start_abs'))}-{_format_abs_minute(r.get('actual_end_abs'))}"
                )
                ws.cell(row2, col).value = detail_text
            _style(ws.cell(row2, col), size=8)
        for col in range(total_shift_col, last_col + 1):
            _style(ws.cell(row2, col))
        row += 2

    # Company-style shift totals at the end of the roster.
    coverage_codes, coverage_labels, actual_counts, tor_counts = _build_company_summary(
        schedule, days, tor, segments, holidays
    )
    row += 1
    summary_start = row
    for index, code in enumerate(coverage_codes):
        if index == 0:
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
            ws.cell(row, 1).value = "รวมกะตามตารางเวร"
        else:
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
            ws.cell(row, 1).value = ""
        ws.cell(row, 3).value = coverage_labels.get(code, code)
        _style(ws.cell(row, 1), fill="E2F0D9", bold=True, align="left")
        _style(ws.cell(row, 3), fill="E2F0D9", bold=True, align="left")
        total = 0
        for idx, d in enumerate(days):
            count = int(actual_counts.get(code, {}).get(d, 0))
            total += count
            ws.cell(row, day_start_col + idx).value = count
            _style(ws.cell(row, day_start_col + idx), fill="E2F0D9", bold=True)
        ws.cell(row, total_shift_col).value = total
        _style(ws.cell(row, total_shift_col), fill="E2F0D9", bold=True)
        for col in [total_ot_col, total_cost_col]:
            _style(ws.cell(row, col), fill="E2F0D9")
        ws.cell(row, note_col).value = "ตามตารางเวร" if index == 0 else ""
        _style(ws.cell(row, note_col), fill="E2F0D9", align="left")
        row += 1

    actual_daily_totals = []
    tor_daily_totals = []
    for d in days:
        actual_daily_totals.append(sum(int(actual_counts.get(code, {}).get(d, 0)) for code in coverage_codes))
        tor_daily_totals.append(sum(int(tor_counts.get(code, {}).get(d, 0)) for code in coverage_codes))

    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
    ws.cell(row, 1).value = "รวมเวรตามตารางเวร"
    _style(ws.cell(row, 1), fill="FFF200", bold=True, size=12)
    for idx, value in enumerate(actual_daily_totals):
        ws.cell(row, day_start_col + idx).value = value
        _style(ws.cell(row, day_start_col + idx), fill="FFF200", bold=True, size=12)
    actual_total = sum(actual_daily_totals)
    ws.cell(row, total_shift_col).value = actual_total
    _style(ws.cell(row, total_shift_col), fill="FFF200", bold=True, size=12)
    for col in range(total_ot_col, last_col + 1):
        _style(ws.cell(row, col), fill="FFF200", bold=True)
    row += 1

    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
    ws.cell(row, 1).value = "รวมจำนวนเวรตาม TOR"
    _style(ws.cell(row, 1), fill="B4C6E7", bold=True, size=12)
    for idx, value in enumerate(tor_daily_totals):
        ws.cell(row, day_start_col + idx).value = value
        _style(ws.cell(row, day_start_col + idx), fill="B4C6E7", bold=True, size=12)
    tor_total = sum(tor_daily_totals)
    ws.cell(row, total_shift_col).value = tor_total
    _style(ws.cell(row, total_shift_col), fill="B4C6E7", bold=True, size=12)
    for col in range(total_ot_col, last_col + 1):
        _style(ws.cell(row, col), fill="B4C6E7", bold=True)
    row += 3

    # Compact company summary block.
    summary_items = [
        ("สรุปจำนวนเวรตาม TOR", tor_total, "เวร", "000000"),
        ("สรุปจำนวนเวรตามตารางเวร", actual_total, "เวร", "000000"),
        ("ล่วงเวลาตามตารางเวร", round(float(schedule["ot_hours"].sum()), 2), "ชั่วโมง", "FF0000"),
    ]
    for label, value, unit, color in summary_items:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
        ws.cell(row, 1).value = label
        _style(ws.cell(row, 1), bold=True, size=12, align="right")
        ws.cell(row, 4).value = value
        _style(ws.cell(row, 4), bold=True, size=12, font_color=color)
        ws.cell(row, 5).value = unit
        _style(ws.cell(row, 5), bold=True, size=12, align="left")
        row += 1

    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 30
    for col in range(day_start_col, day_start_col + len(days)):
        ws.column_dimensions[get_column_letter(col)].width = 11
    ws.column_dimensions[get_column_letter(total_shift_col)].width = 10
    ws.column_dimensions[get_column_letter(total_ot_col)].width = 12
    ws.column_dimensions[get_column_letter(total_cost_col)].width = 16
    ws.column_dimensions[get_column_letter(note_col)].width = 22
    ws.freeze_panes = ws.cell(7, day_start_col).coordinate
    ws.auto_filter.ref = f"A{header_row}:{get_column_letter(last_col)}{max(day_row, summary_start - 2)}"

    summary = wb.create_sheet("สรุป")
    summary.append(["รายการ", "ค่า"])
    for key, value in kpis.items():
        summary.append([key, value])
    summary.append(["company_total_tor_shifts", tor_total])
    summary.append(["company_total_scheduled_shifts", actual_total])
    summary.append(["company_total_ot_hours", round(float(schedule["ot_hours"].sum()), 2)])
    for cell in summary[1]:
        _style(cell, fill="D9EAF7", bold=True)
    summary.column_dimensions["A"].width = 32
    summary.column_dimensions["B"].width = 45

    detail = wb.create_sheet("รายละเอียด preset")
    detail_headers = [
        "วันที่", "รหัสพนักงาน", "ชื่อ", "ไซต์", "Preset ต้นฉบับ", "รหัสแสดงผล", "ชื่อกะ", "Coverage",
        "Regular hours", "OT hours", "Holiday hours", "ค่า OT/วันหยุด", "เริ่มจริง", "สิ้นสุดจริง", "หมายเหตุ",
    ]
    detail.append(detail_headers)
    for _, r in schedule[schedule["preset_code"] != "OFF"].sort_values(["date", "employee_id"]).iterrows():
        detail.append([
            r["date"], r["employee_id"], r["name"], r["site"], r["preset_code"], _display_preset_code(r["preset_code"]),
            r["thai_name"], r["coverage_codes"], r["regular_hours"], r["ot_hours"], r["holiday_hours"],
            r["extra_pay_cost"], _format_abs_minute(r["actual_start_abs"]), _format_abs_minute(r["actual_end_abs"]), r.get("notes", ""),
        ])
    for cell in detail[1]:
        _style(cell, fill="D9EAF7", bold=True)
    detail.freeze_panes = "A2"
    for i, width in enumerate([12, 14, 24, 16, 20, 18, 60, 20, 14, 12, 14, 18, 14, 14, 35], start=1):
        detail.column_dimensions[get_column_letter(i)].width = width

    wb.save(bio)
    return bio.getvalue()


def export_comparison_xlsx(options):
    bio = BytesIO()
    wb = Workbook()
    ws = wb.active
    ws.title = "เปรียบเทียบตัวเลือก"
    headers = [
        "ตัวเลือก", "Coverage (%)", "Skill (%)", "Level (%)", "ต้องการ", "จัดได้", "ขาด", "เกิน TOR",
        "Regular (ชม.)", "OT (ชม.)", "Holiday (ชม.)", "ค่า OT/วันหยุด", "Preset assignments", "Engine", "Solver",
    ]
    ws.append(headers)
    for result in options.values():
        k = result["kpis"]
        ws.append([
            result["label"], k.get("coverage_pct"), k.get("skill_coverage_pct"), k.get("level_coverage_pct"),
            k.get("required_units"), k.get("assigned_units"), k.get("shortage_units"), k.get("overstaff_units"),
            k.get("regular_hours"), k.get("ot_hours"), k.get("holiday_hours"), k.get("ot_cost"),
            k.get("preset_assignments"), k.get("engine"), k.get("solver_status"),
        ])
    for cell in ws[1]:
        _style(cell, fill="D9EAF7", bold=True)
    for col in range(1, ws.max_column + 1):
        ws.column_dimensions[get_column_letter(col)].width = 20 if col != 1 else 32
    wb.save(bio)
    return bio.getvalue()
