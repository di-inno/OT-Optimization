from __future__ import annotations

import re
from dataclasses import dataclass, asdict
from typing import Any, Iterable

TIME_RANGE_RE = re.compile(
    r"(?<!\d)(\d{1,2}(?:[\.:]\d{1,2})?)\s*-\s*(\d{1,2}(?:[\.:]\d{1,2})?)(?!\d)",
    re.IGNORECASE,
)
OT_FIX_RE = re.compile(r"OT\s*fix|โอที\s*fix", re.IGNORECASE)
BEFORE_OT_RE = re.compile(
    r"โอที[^\n]{0,25}ก่อน|ก่อน[^\n]{0,25}(?:เริ่มงาน|เข้างาน|งานจริง)|ก่อนเร่ม",
    re.IGNORECASE,
)


@dataclass
class PresetRecord:
    preset_code: str
    thai_name: str
    english_name: str
    category: str
    day_type: str
    employee_type: str
    project_restriction: str
    active: bool
    use_in_site: bool
    ot_timing: str
    manual_review: bool
    review_reason: str
    source_row: int


@dataclass
class SegmentRecord:
    preset_code: str
    segment_no: int
    segment_type: str
    coverage_code: str
    start_minute: int | None
    end_minute: int | None
    start_day_offset: int
    end_day_offset: int
    paid_hours: float
    pay_multiplier: float
    counts_for_coverage: bool
    counts_as_work: bool
    notes: str


def _text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def parse_clock(value: str) -> int:
    """Convert corporate clock notation such as 7, 07.00, 24.30 to minutes."""
    token = _text(value).replace(":", ".")
    if "." in token:
        hour_text, minute_text = token.split(".", 1)
        minute_text = (minute_text + "00")[:2]
    else:
        hour_text, minute_text = token, "00"
    hour = int(hour_text)
    minute = int(minute_text)
    if hour < 0 or hour > 48 or minute < 0 or minute >= 60:
        raise ValueError(f"Invalid clock value: {value}")
    return hour * 60 + minute


def find_time_ranges(text: str) -> list[tuple[int, int, int, str]]:
    ranges: list[tuple[int, int, int, str]] = []
    for match in TIME_RANGE_RE.finditer(_text(text)):
        try:
            ranges.append(
                (
                    match.start(),
                    parse_clock(match.group(1)),
                    parse_clock(match.group(2)),
                    match.group(0),
                )
            )
        except ValueError:
            continue
    return ranges


def normalize_interval(start: int, end: int) -> tuple[int, int]:
    while end <= start:
        end += 24 * 60
    return start, end


def interval_fields(start_abs: int, end_abs: int) -> tuple[int, int, int, int]:
    return (
        start_abs % (24 * 60),
        end_abs % (24 * 60),
        start_abs // (24 * 60),
        end_abs // (24 * 60),
    )


def _clean_token(token: str) -> str:
    value = _text(token)
    value = re.sub(r"\([^)]*\)", "", value)
    value = re.sub(r"-(?:TDEM|ด|1)$", "", value, flags=re.IGNORECASE)
    return value.strip(" -/")


def coverage_tokens(code: str) -> list[str]:
    value = _text(code)
    if value.startswith("A-"):
        core = value[2:]
    elif value.startswith("H") and len(value) > 1 and not value[1].isdigit() and value[1] != "(":
        core = value[1:]
    else:
        core = value
    tokens = [_clean_token(part) for part in core.split("/")]
    return [token for token in tokens if token]


def _category(code: str, thai: str) -> tuple[str, str]:
    if code.startswith("A-"):
        return "REGULAR", "WORKDAY"
    if code.startswith("H"):
        return "HOLIDAY", "HOLIDAY"
    if code.startswith("SSS"):
        return "IRREGULAR", "ANY"
    if code.startswith("EC"):
        return "ELIGIBILITY", "ANY"
    if code.startswith("TEST"):
        return "TEST", "ANY"
    if "วันหยุด" in thai:
        return "HOLIDAY", "HOLIDAY"
    return "SPECIAL", "ANY"


def _employee_type(thai: str, english: str) -> str:
    combined = f"{thai} {english}".lower()
    if "รายวัน" in thai or "daily" in combined:
        return "DAILY"
    if "permanent" in combined:
        return "PERMANENT"
    return "ANY"


def _project(thai: str, code: str) -> str:
    combined = f"{thai} {code}".upper()
    return "TDEM" if "TDEM" in combined else ""


def _regular_paid_hours(duration_hours: float, thai: str) -> float:
    if "4 ชั่วโมง" in thai:
        return 4.0
    # Corporate shifts commonly include an unpaid break inside a 9-hour span.
    # The value remains editable in the template.
    return round(min(max(duration_hours, 0.0), 8.0), 2)


def _holiday_multiplier(code: str, thai: str) -> float:
    normalized = thai.replace(" ", "")
    if re.search(r"OTx?2เท่า|OT2แรง|OT2เท่า", normalized, re.IGNORECASE):
        return 2.0
    if re.search(r"OTx?1เท่า|OT1แรง|OT1เท่า", normalized, re.IGNORECASE):
        return 1.0
    if code.endswith("(2)"):
        return 2.0
    return 1.0


def _ot_multiplier(category: str, thai: str) -> float:
    normalized = thai.replace(" ", "")
    if re.search(r"\+3เท่า|OTx?3เท่า|OT3เท่า", normalized, re.IGNORECASE):
        return 3.0
    return 3.0 if category == "HOLIDAY" else 1.5


def _manual_reasons(code: str, thai: str, ranges: list[tuple[int, int, int, str]], has_ot_marker: bool) -> list[str]:
    reasons: list[str] = []
    if not ranges:
        reasons.append("ไม่พบช่วงเวลา")
    if has_ot_marker and len(ranges) < 2:
        reasons.append("ระบุ OT แต่ไม่พบช่วงเวลา OT ครบ")
    special_terms = {
        "ไม่มีโอที": "ช่วงเวลายาวแต่ระบุว่าไม่มี OT",
        "มีโอทีเที่ยง": "OT ช่วงพักเที่ยงต้องยืนยัน",
        "นอกสถานที่": "งานนอกสถานที่ต้องยืนยันเวลา",
        "WFH": "WFH ต้องยืนยันเวลา/coverage",
        "ลาป่วย": "รหัสผสมการลา",
        "ไม่แน่นอน": "เวลาไม่แน่นอน",
        "ออกก่อนได้": "มีเงื่อนไขออกก่อน",
    }
    for term, reason in special_terms.items():
        if term.lower() in thai.lower():
            reasons.append(reason)
    if code.startswith("EC"):
        reasons.append("เป็นรหัสสิทธิ์ ไม่ใช่กะทำงาน")
    if code.startswith("TEST"):
        reasons.append("รหัสทดสอบ")
    if code in {"SSS", "SSS(PJ)", "H(SSS)"}:
        reasons.append("กะไม่แน่นอน")
    return list(dict.fromkeys(reasons))


def parse_shift_rows(rows: Iterable[dict[str, Any]]) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    presets: list[dict[str, Any]] = []
    segments: list[dict[str, Any]] = []

    for index, row in enumerate(rows, start=3):
        code = _text(row.get("รหัส"))
        if not code:
            continue
        thai = _text(row.get("ชื่อประเภท ลา/ล่วงเวลา/กะ(ไทย)"))
        english = _text(row.get("ชื่อประเภท ลา/ล่วงเวลา/กะ(อังกฤษ)"))
        category, day_type = _category(code, thai)
        ranges = find_time_ranges(thai)
        ot_match = OT_FIX_RE.search(thai)
        has_ot_marker = bool(ot_match)
        before_ot = bool(BEFORE_OT_RE.search(thai))
        tokens = coverage_tokens(code)
        reasons = _manual_reasons(code, thai, ranges, has_ot_marker)
        manual_review = bool(reasons)

        preset = PresetRecord(
            preset_code=code,
            thai_name=thai,
            english_name=english,
            category=category,
            day_type=day_type,
            employee_type=_employee_type(thai, english),
            project_restriction=_project(thai, code),
            active=True,
            use_in_site=False,
            ot_timing="BEFORE_REGULAR" if before_ot else ("AFTER_REGULAR" if has_ot_marker else "NONE"),
            manual_review=manual_review,
            review_reason="; ".join(reasons),
            source_row=index,
        )
        presets.append(asdict(preset))

        if not ranges:
            segments.append(
                asdict(
                    SegmentRecord(
                        preset_code=code,
                        segment_no=1,
                        segment_type="MANUAL",
                        coverage_code=tokens[0] if tokens else "",
                        start_minute=None,
                        end_minute=None,
                        start_day_offset=0,
                        end_day_offset=0,
                        paid_hours=4.0 if "4 ชั่วโมง" in thai else 0.0,
                        pay_multiplier=0.0,
                        counts_for_coverage=False,
                        counts_as_work=category not in {"ELIGIBILITY"},
                        notes="กรุณากำหนดเวลาและ coverage",
                    )
                )
            )
            continue

        regular_pos, regular_start, regular_end, regular_text = ranges[0]
        regular_start_abs, regular_end_abs = normalize_interval(regular_start, regular_end)
        rs, re_, rso, reo = interval_fields(regular_start_abs, regular_end_abs)
        regular_duration = (regular_end_abs - regular_start_abs) / 60.0

        if category == "HOLIDAY":
            regular_type = "HOLIDAY_WORK"
            regular_multiplier = _holiday_multiplier(code, thai)
        else:
            regular_type = "REGULAR"
            regular_multiplier = 0.0

        segments.append(
            asdict(
                SegmentRecord(
                    preset_code=code,
                    segment_no=1,
                    segment_type=regular_type,
                    coverage_code=tokens[0] if tokens else "",
                    start_minute=rs,
                    end_minute=re_,
                    start_day_offset=rso,
                    end_day_offset=reo,
                    paid_hours=_regular_paid_hours(regular_duration, thai),
                    pay_multiplier=regular_multiplier,
                    counts_for_coverage=category not in {"ELIGIBILITY", "TEST"},
                    counts_as_work=category not in {"ELIGIBILITY"},
                    notes=regular_text,
                )
            )
        )

        if has_ot_marker and len(ranges) >= 2:
            # The first range after the OT marker is treated as fixed OT.
            ot_candidates = [item for item in ranges[1:] if item[0] >= ot_match.start()]
            ot_range = ot_candidates[0] if ot_candidates else ranges[1]
            _, ot_start, ot_end, ot_text = ot_range
            ot_start_abs, ot_end_abs = normalize_interval(ot_start, ot_end)
            if before_ot:
                while ot_end_abs > regular_start_abs:
                    ot_start_abs -= 24 * 60
                    ot_end_abs -= 24 * 60
            else:
                while ot_start_abs < regular_end_abs:
                    ot_start_abs += 24 * 60
                    ot_end_abs += 24 * 60
            os_, oe, oso, oeo = interval_fields(ot_start_abs, ot_end_abs)
            ot_duration = round((ot_end_abs - ot_start_abs) / 60.0, 2)
            segments.append(
                asdict(
                    SegmentRecord(
                        preset_code=code,
                        segment_no=2,
                        segment_type="OT_FIXED",
                        coverage_code=tokens[1] if len(tokens) > 1 else (tokens[0] if tokens else ""),
                        start_minute=os_,
                        end_minute=oe,
                        start_day_offset=oso,
                        end_day_offset=oeo,
                        paid_hours=ot_duration,
                        pay_multiplier=_ot_multiplier(category, thai),
                        counts_for_coverage=bool(tokens),
                        counts_as_work=True,
                        notes=ot_text + (" | OT ก่อนงานจริง" if before_ot else ""),
                    )
                )
            )

    return presets, segments


def format_minute(value: int | None) -> str:
    if value is None:
        return ""
    value = int(value)
    hour, minute = divmod(value, 60)
    return f"{hour:02d}:{minute:02d}"
