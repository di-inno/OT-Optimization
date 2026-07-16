from __future__ import annotations

from datetime import datetime, time
from typing import Any

import pandas as pd

from preset_parser import parse_clock

SHEET_NAMES = [
    "01_ข้อมูลพนักงาน",
    "02_รายการทักษะ",
    "03_ทักษะพนักงาน",
    "04_คำขอพนักงาน",
    "05_ระยะทางบ้านถึงไซต์",
    "06_คำขอพิเศษไซต์",
    "07_กะสำเร็จรูป",
    "07A_ช่วงเวลากะ",
    "08_กำลังคนตามTOR",
    "09_ความต้องการทักษะตามTOR",
    "10_วันหยุด",
    "11_สิทธิ์OT",
    "12_ระดับช่างต่อกะ",
    "13_สิทธิ์ใช้กะ",
    "14_ตั้งค่าระบบ",
]

ALIASES = {
    "07_กติกากะ": "07_กติกากะ",
}


def yes(value: Any) -> bool:
    if isinstance(value, bool):
        return value
    return str(value).strip().lower() in {"ใช่", "yes", "true", "1", "y", "จริง", "อนุญาต"}


def _string_series(df: pd.DataFrame, col: str, default: str = "") -> pd.Series:
    if col not in df:
        return pd.Series([default] * len(df), index=df.index, dtype="object")
    return df[col].fillna(default).astype(str).str.strip()


def _to_minutes(value: Any) -> int | None:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if isinstance(value, time):
        return value.hour * 60 + value.minute
    if isinstance(value, datetime):
        return value.hour * 60 + value.minute
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        # Excel time fraction or an already-normalized minute value.
        if 0 <= float(value) < 2:
            return int(round(float(value) * 24 * 60))
        return int(round(float(value)))
    token = str(value).strip()
    if not token:
        return None
    return parse_clock(token)


def read_workbook(file_or_path: Any) -> dict[str, pd.DataFrame]:
    xls = pd.ExcelFile(file_or_path)
    data: dict[str, pd.DataFrame] = {}
    for sheet in SHEET_NAMES:
        data[sheet] = pd.read_excel(file_or_path, sheet_name=sheet) if sheet in xls.sheet_names else pd.DataFrame()
    if "07_กติกากะ" in xls.sheet_names and len(data["07_กะสำเร็จรูป"]) == 0:
        data["07_กติกากะ"] = pd.read_excel(file_or_path, sheet_name="07_กติกากะ")
    return data


def _normalize_employees(raw: pd.DataFrame) -> pd.DataFrame:
    mapping = {
        "รหัสพนักงาน": "employee_id",
        "ชื่อ-สกุล": "name",
        "ตำแหน่ง": "position",
        "ระดับช่าง": "level",
        "ไซต์หลัก": "site",
        "ค่าแรงต่อชั่วโมง": "hourly_wage",
        "มีสิทธิ์ OT": "ot_eligible",
        "ประเภทพนักงาน": "employment_type",
    }
    df = raw.copy().rename(columns=mapping)
    for col in ["employee_id", "name", "position", "level", "site", "employment_type"]:
        if col not in df:
            df[col] = ""
        df[col] = _string_series(df, col)
    if "hourly_wage" not in df:
        df["hourly_wage"] = 100.0
    df["hourly_wage"] = pd.to_numeric(df["hourly_wage"], errors="coerce").fillna(100.0)
    if "ot_eligible" not in df:
        df["ot_eligible"] = True
    else:
        df["ot_eligible"] = df["ot_eligible"].apply(yes)
    df.loc[df["employment_type"].eq(""), "employment_type"] = "ANY"
    return df[df["employee_id"].ne("")].reset_index(drop=True)


def _normalize_presets(raw: pd.DataFrame) -> pd.DataFrame:
    mapping = {
        "รหัสกะสำเร็จรูป": "preset_code",
        "ชื่อกะ(ไทย)": "thai_name",
        "ชื่อกะ(อังกฤษ)": "english_name",
        "ประเภทกะ": "category",
        "ประเภทวัน": "day_type",
        "ประเภทพนักงาน": "employee_type",
        "โครงการเฉพาะ": "project_restriction",
        "เปิดใช้งาน": "active",
        "ใช้ในไซต์": "use_in_site",
        "ตำแหน่ง OT": "ot_timing",
        "ต้องตรวจสอบ": "manual_review",
        "เหตุผลตรวจสอบ": "review_reason",
        "source_row": "source_row",
    }
    df = raw.copy().rename(columns=mapping)
    for col in [
        "preset_code", "thai_name", "english_name", "category", "day_type",
        "employee_type", "project_restriction", "ot_timing", "review_reason",
    ]:
        if col not in df:
            df[col] = ""
        df[col] = _string_series(df, col)
    for col, default in [("active", True), ("use_in_site", False), ("manual_review", False)]:
        if col not in df:
            df[col] = default
        else:
            df[col] = df[col].apply(yes)
    if "source_row" not in df:
        df["source_row"] = 0
    df["source_row"] = pd.to_numeric(df["source_row"], errors="coerce").fillna(0).astype(int)
    df.loc[df["day_type"].eq(""), "day_type"] = "ANY"
    df.loc[df["employee_type"].eq(""), "employee_type"] = "ANY"
    df.loc[df["ot_timing"].eq(""), "ot_timing"] = "NONE"
    return df[df["preset_code"].ne("")].reset_index(drop=True)


def _normalize_segments(raw: pd.DataFrame) -> pd.DataFrame:
    mapping = {
        "รหัสกะสำเร็จรูป": "preset_code",
        "ลำดับช่วง": "segment_no",
        "ประเภทช่วง": "segment_type",
        "รหัส coverage": "coverage_code",
        "เวลาเริ่ม": "start_minute",
        "เวลาสิ้นสุด": "end_minute",
        "วันเริ่ม offset": "start_day_offset",
        "วันสิ้นสุด offset": "end_day_offset",
        "ชั่วโมงจ่าย": "paid_hours",
        "ตัวคูณ OT": "pay_multiplier",
        "นับ coverage": "counts_for_coverage",
        "นับเป็นงาน": "counts_as_work",
        "หมายเหตุ": "notes",
    }
    df = raw.copy().rename(columns=mapping)
    for col in ["preset_code", "segment_type", "coverage_code", "notes"]:
        if col not in df:
            df[col] = ""
        df[col] = _string_series(df, col)
    if "segment_no" not in df:
        df["segment_no"] = 1
    df["segment_no"] = pd.to_numeric(df["segment_no"], errors="coerce").fillna(1).astype(int)
    for col in ["start_day_offset", "end_day_offset"]:
        if col not in df:
            df[col] = 0
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0).astype(int)
    for col in ["paid_hours", "pay_multiplier"]:
        if col not in df:
            df[col] = 0.0
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)
    for col, default in [("counts_for_coverage", True), ("counts_as_work", True)]:
        if col not in df:
            df[col] = default
        else:
            df[col] = df[col].apply(yes)
    for col in ["start_minute", "end_minute"]:
        if col not in df:
            df[col] = None
        df[col] = df[col].apply(_to_minutes)
    return df[df["preset_code"].ne("")].reset_index(drop=True)


def _legacy_shift_conversion(raw: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Backward-compatible conversion of the v5 simple shift sheet."""
    if raw is None or len(raw) == 0:
        return pd.DataFrame(), pd.DataFrame()
    mapping = {
        "รหัสกะ": "shift_id", "ชื่อกะ": "shift_name", "รหัสแสดงผล": "shift_code",
        "ชั่วโมง": "hours", "ใช้ใน TOR": "use_in_tor", "นับเป็นวันทำงาน": "counts_as_work",
        "ห้ามต่อด้วย": "forbidden_next",
    }
    old = raw.copy().rename(columns=mapping)
    presets, segments = [], []
    for _, row in old.iterrows():
        code = str(row.get("shift_id", "")).strip()
        if not code:
            continue
        hours = float(pd.to_numeric(row.get("hours", 0), errors="coerce") or 0)
        presets.append({
            "preset_code": code,
            "thai_name": str(row.get("shift_name", code)),
            "english_name": "",
            "category": "OFF" if hours <= 0 else "REGULAR",
            "day_type": "ANY",
            "employee_type": "ANY",
            "project_restriction": "",
            "active": True,
            "use_in_site": yes(row.get("use_in_tor", True)),
            "ot_timing": "NONE",
            "manual_review": False,
            "review_reason": "",
            "source_row": 0,
        })
        segments.append({
            "preset_code": code, "segment_no": 1,
            "segment_type": "OFF" if hours <= 0 else "REGULAR",
            "coverage_code": code, "start_minute": None, "end_minute": None,
            "start_day_offset": 0, "end_day_offset": 0,
            "paid_hours": hours, "pay_multiplier": 0.0,
            "counts_for_coverage": yes(row.get("use_in_tor", True)),
            "counts_as_work": yes(row.get("counts_as_work", hours > 0)),
            "notes": f"Legacy v5 conversion; forbidden_next={row.get('forbidden_next', '')}",
        })
    return pd.DataFrame(presets), pd.DataFrame(segments)


def normalize_input(data: dict[str, pd.DataFrame]) -> dict[str, Any]:
    out: dict[str, Any] = {}
    out["employees"] = _normalize_employees(data.get("01_ข้อมูลพนักงาน", pd.DataFrame()))

    presets = _normalize_presets(data.get("07_กะสำเร็จรูป", pd.DataFrame()))
    segments = _normalize_segments(data.get("07A_ช่วงเวลากะ", pd.DataFrame()))
    if len(presets) == 0 and "07_กติกากะ" in data:
        presets, segments = _legacy_shift_conversion(data["07_กติกากะ"])
    out["presets"] = presets
    out["segments"] = segments

    skill_master = data.get("02_รายการทักษะ", pd.DataFrame()).copy().rename(
        columns={"รหัสทักษะ": "skill_id", "ชื่อทักษะ": "skill_name"}
    )
    out["skills_master"] = skill_master

    employee_skills = data.get("03_ทักษะพนักงาน", pd.DataFrame()).copy().rename(
        columns={"รหัสพนักงาน": "employee_id", "รหัสทักษะ": "skill_id", "ระดับทักษะ": "skill_level"}
    )
    if len(employee_skills):
        employee_skills["employee_id"] = _string_series(employee_skills, "employee_id")
        employee_skills["skill_id"] = _string_series(employee_skills, "skill_id")
        employee_skills["skill_level"] = pd.to_numeric(employee_skills.get("skill_level", 1), errors="coerce").fillna(1)
    out["employee_skills"] = employee_skills

    requests = data.get("04_คำขอพนักงาน", pd.DataFrame()).copy().rename(
        columns={"วันที่": "date", "รหัสพนักงาน": "employee_id", "ประเภทคำขอ": "request_type", "ค่าเป้าหมาย": "target"}
    )
    if len(requests):
        requests["date"] = pd.to_datetime(requests["date"], errors="coerce").dt.date
        requests["employee_id"] = _string_series(requests, "employee_id")
        requests["request_type"] = _string_series(requests, "request_type")
        requests["target"] = _string_series(requests, "target") if "target" in requests else ""
    out["staff_requests"] = requests

    distances = data.get("05_ระยะทางบ้านถึงไซต์", pd.DataFrame()).copy().rename(
        columns={"รหัสพนักงาน": "employee_id", "ไซต์": "site", "ระยะทาง(กม.)": "distance_km"}
    )
    if len(distances):
        distances["employee_id"] = _string_series(distances, "employee_id")
        distances["site"] = _string_series(distances, "site")
        distances["distance_km"] = pd.to_numeric(distances["distance_km"], errors="coerce").fillna(0.0)
    out["distances"] = distances

    site_requests = data.get("06_คำขอพิเศษไซต์", pd.DataFrame()).copy().rename(
        columns={"วันที่": "date", "กะ/coverage": "target", "กะ": "target", "ประเภท": "request_type", "รหัสพนักงาน": "employee_id"}
    )
    if len(site_requests):
        site_requests["date"] = pd.to_datetime(site_requests["date"], errors="coerce").dt.date
        for col in ["target", "request_type", "employee_id"]:
            site_requests[col] = _string_series(site_requests, col)
    out["site_requests"] = site_requests

    tor = data.get("08_กำลังคนตามTOR", pd.DataFrame()).copy().rename(
        columns={"ไซต์": "site", "รหัส coverage": "coverage_code", "กะ": "coverage_code", "จำนวน": "required", "ประเภทวัน": "day_type"}
    )
    if len(tor):
        tor["site"] = _string_series(tor, "site")
        tor["coverage_code"] = _string_series(tor, "coverage_code")
        tor["required"] = pd.to_numeric(tor["required"], errors="coerce").fillna(0).astype(int)
        tor["day_type"] = _string_series(tor, "day_type", "ANY") if "day_type" in tor else "ANY"
        tor.loc[tor["day_type"].eq(""), "day_type"] = "ANY"
    out["tor"] = tor

    skill_req = data.get("09_ความต้องการทักษะตามTOR", pd.DataFrame()).copy().rename(
        columns={"ไซต์": "site", "รหัส coverage": "coverage_code", "กะ": "coverage_code", "รหัสทักษะ": "skill_id", "จำนวน": "required", "ประเภทวัน": "day_type"}
    )
    if len(skill_req):
        for col in ["site", "coverage_code", "skill_id"]:
            skill_req[col] = _string_series(skill_req, col)
        skill_req["required"] = pd.to_numeric(skill_req["required"], errors="coerce").fillna(0).astype(int)
        skill_req["day_type"] = _string_series(skill_req, "day_type", "ANY") if "day_type" in skill_req else "ANY"
    out["skill_requirements"] = skill_req

    holidays = data.get("10_วันหยุด", pd.DataFrame()).copy().rename(columns={"วันที่": "date", "ชื่อวันหยุด": "holiday_name"})
    if len(holidays):
        holidays["date"] = pd.to_datetime(holidays["date"], errors="coerce").dt.date
    out["holidays"] = holidays

    ot_rights = data.get("11_สิทธิ์OT", pd.DataFrame()).copy().rename(columns={"ตำแหน่ง": "position", "มีสิทธิ์ OT": "ot_eligible"})
    if len(ot_rights):
        ot_rights["position"] = _string_series(ot_rights, "position")
        ot_rights["ot_eligible"] = ot_rights["ot_eligible"].apply(yes)
    out["ot_rights"] = ot_rights

    levels = data.get("12_ระดับช่างต่อกะ", pd.DataFrame()).copy().rename(
        columns={"รหัส coverage": "coverage_code", "กะ": "coverage_code", "ระดับขั้นต่ำ": "minimum_level", "จำนวนขั้นต่ำ": "minimum_count"}
    )
    if len(levels):
        levels["coverage_code"] = _string_series(levels, "coverage_code")
        levels["minimum_level"] = _string_series(levels, "minimum_level")
        levels["minimum_count"] = pd.to_numeric(levels.get("minimum_count", 1), errors="coerce").fillna(1).astype(int)
    out["level_requirements"] = levels

    eligibility = data.get("13_สิทธิ์ใช้กะ", pd.DataFrame()).copy().rename(
        columns={"ประเภทเงื่อนไข": "rule_type", "ค่าเงื่อนไข": "rule_value", "รหัสกะสำเร็จรูป": "preset_code", "อนุญาต": "allowed"}
    )
    if len(eligibility):
        for col in ["rule_type", "rule_value", "preset_code"]:
            eligibility[col] = _string_series(eligibility, col)
        eligibility["allowed"] = eligibility.get("allowed", True).apply(yes)
    out["preset_eligibility"] = eligibility

    settings = data.get("14_ตั้งค่าระบบ", pd.DataFrame()).copy().rename(columns={"ตัวแปร": "key", "ค่า": "value", "คำอธิบาย": "description"})
    settings_dict: dict[str, Any] = {}
    if len(settings):
        for _, row in settings.iterrows():
            key = str(row.get("key", "")).strip()
            if key:
                settings_dict[key] = row.get("value")
    out["settings"] = settings_dict
    return out


def load_and_normalize(file_or_path: Any) -> dict[str, Any]:
    return normalize_input(read_workbook(file_or_path))
