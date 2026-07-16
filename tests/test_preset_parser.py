from preset_parser import parse_shift_rows


def _row(code, thai):
    return {
        "รหัส": code,
        "ชื่อประเภท ลา/ล่วงเวลา/กะ(ไทย)": thai,
        "ชื่อประเภท ลา/ล่วงเวลา/กะ(อังกฤษ)": "",
    }


def test_regular_after_ot():
    presets, segments = parse_shift_rows([_row("A-ช1/ช2", "06.00 - 15.00(OT fix 15.00 - 16.00) | ช1/ช2")])
    assert presets[0]["ot_timing"] == "AFTER_REGULAR"
    assert segments[0]["coverage_code"] == "ช1"
    assert segments[1]["coverage_code"] == "ช2"
    assert segments[1]["paid_hours"] == 1.0
    assert segments[1]["pay_multiplier"] == 1.5


def test_before_work_ot_uses_negative_day_offset():
    presets, segments = parse_shift_rows([_row(
        "A-บ3/ด5-1",
        "15.00 - 24.00(OT fix 24.00 - 08.00)(โอทีก่อนเริ่มงานจริง) | บ3/ด5-1",
    )])
    assert presets[0]["ot_timing"] == "BEFORE_REGULAR"
    ot = segments[1]
    assert ot["coverage_code"] == "ด5"
    assert ot["start_day_offset"] == 0
    assert ot["end_day_offset"] == 0
    assert ot["paid_hours"] == 8.0


def test_holiday_multiplier():
    _, segments = parse_shift_rows([_row("Hช1(2)", "Hช1 | วันหยุด(รายวัน) 06.00 - 15.00(OTx2 เท่า)")])
    assert segments[0]["segment_type"] == "HOLIDAY_WORK"
    assert segments[0]["pay_multiplier"] == 2.0
