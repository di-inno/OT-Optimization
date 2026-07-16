from __future__ import annotations

import json
import re
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parent
TEMPLATE_DIR = ROOT / "templates"
LIBRARY_PATH = ROOT / "data" / "preset_library.json"
TEMPLATE_DIR.mkdir(exist_ok=True)

SHEETS = {
    "01_ข้อมูลพนักงาน": ["รหัสพนักงาน", "ชื่อ-สกุล", "ตำแหน่ง", "ระดับช่าง", "ไซต์หลัก", "ค่าแรงต่อชั่วโมง", "มีสิทธิ์ OT", "ประเภทพนักงาน"],
    "02_รายการทักษะ": ["รหัสทักษะ", "ชื่อทักษะ"],
    "03_ทักษะพนักงาน": ["รหัสพนักงาน", "รหัสทักษะ", "ระดับทักษะ"],
    "04_คำขอพนักงาน": ["วันที่", "รหัสพนักงาน", "ประเภทคำขอ", "ค่าเป้าหมาย"],
    "05_ระยะทางบ้านถึงไซต์": ["รหัสพนักงาน", "ไซต์", "ระยะทาง(กม.)"],
    "06_คำขอพิเศษไซต์": ["วันที่", "กะ/coverage", "ประเภท", "รหัสพนักงาน"],
    "07_กะสำเร็จรูป": ["รหัสกะสำเร็จรูป", "ชื่อกะ(ไทย)", "ชื่อกะ(อังกฤษ)", "ประเภทกะ", "ประเภทวัน", "ประเภทพนักงาน", "โครงการเฉพาะ", "เปิดใช้งาน", "ใช้ในไซต์", "ตำแหน่ง OT", "ต้องตรวจสอบ", "เหตุผลตรวจสอบ", "source_row"],
    "07A_ช่วงเวลากะ": ["รหัสกะสำเร็จรูป", "ลำดับช่วง", "ประเภทช่วง", "รหัส coverage", "เวลาเริ่ม", "เวลาสิ้นสุด", "วันเริ่ม offset", "วันสิ้นสุด offset", "ชั่วโมงจ่าย", "ตัวคูณ OT", "นับ coverage", "นับเป็นงาน", "หมายเหตุ"],
    "08_กำลังคนตามTOR": ["ไซต์", "รหัส coverage", "จำนวน", "ประเภทวัน"],
    "09_ความต้องการทักษะตามTOR": ["ไซต์", "รหัส coverage", "รหัสทักษะ", "จำนวน", "ประเภทวัน"],
    "10_วันหยุด": ["วันที่", "ชื่อวันหยุด"],
    "11_สิทธิ์OT": ["ตำแหน่ง", "มีสิทธิ์ OT"],
    "12_ระดับช่างต่อกะ": ["รหัส coverage", "ระดับขั้นต่ำ", "จำนวนขั้นต่ำ"],
    "13_สิทธิ์ใช้กะ": ["ประเภทเงื่อนไข", "ค่าเงื่อนไข", "รหัสกะสำเร็จรูป", "อนุญาต"],
    "14_ตั้งค่าระบบ": ["ตัวแปร", "ค่า", "คำอธิบาย"],
}


def _style(ws):
    fill = PatternFill("solid", fgColor="D9EAF7")
    thin = Side(style="thin", color="BFBFBF")
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws.freeze_panes = "A2"
    for idx in range(1, ws.max_column + 1):
        ws.column_dimensions[chr(64 + idx) if idx <= 26 else "A"].width = 20


def _coverage_dropdown_codes(library):
    """Return clean, naturally ordered coverage codes for Excel dropdowns."""
    codes = {
        str(segment.get("coverage_code", "")).strip()
        for segment in library.get("segments", [])
        if segment.get("counts_for_coverage")
        and str(segment.get("coverage_code", "")).strip()
    }
    # Exclude incomplete parser fragments such as "1", "ช", or "ช6(1".
    codes = [code for code in codes if re.fullmatch(r"(?:[ชบดท]\d+(?:-\d+)?|H\d{2})", code)]

    def sort_key(code):
        prefix_order = {"ช": 0, "บ": 1, "ด": 2, "ท": 3, "H": 4}
        prefix = code[0]
        numbers = tuple(int(x) for x in re.findall(r"\d+", code))
        return prefix_order.get(prefix, 9), numbers, code

    return sorted(codes, key=sort_key)


def _add_validations(wb, coverage_codes):
    yesno = DataValidation(type="list", formula1='"ใช่,ไม่ใช่"', allow_blank=True)
    request = DataValidation(type="list", formula1='"ขอหยุด,ห้ามทำงาน,ขอกะ,ห้ามกะ,ขอกะกลุ่ม,ห้ามกะกลุ่ม,ขอ OT,ไม่รับ OT,ขอเวรเช้า,ขอเวรดึก"', allow_blank=True)
    site_request = DataValidation(type="list", formula1='"ต้องเป็นคนนี้,ห้ามเป็นคนนี้"', allow_blank=True)
    wb["01_ข้อมูลพนักงาน"].add_data_validation(yesno); yesno.add("G2:G500")
    wb["04_คำขอพนักงาน"].add_data_validation(request); request.add("C2:C1000")
    wb["06_คำขอพิเศษไซต์"].add_data_validation(site_request); site_request.add("C2:C1000")

    # The cleaned list remains below Excel's 255-character inline-list limit.
    # Keeping the values inline avoids exposing a helper sheet to site managers.
    coverage_formula = '"' + ",".join(coverage_codes) + '"'
    for sheet_name in ["08_กำลังคนตามTOR", "09_ความต้องการทักษะตามTOR"]:
        coverage_validation = DataValidation(
            type="list",
            formula1=coverage_formula,
            allow_blank=True,
            error="กรุณาเลือกรหัส coverage จากรายการ",
            errorTitle="รหัส coverage ไม่ถูกต้อง",
            prompt="เลือกรหัส coverage จาก preset library",
            promptTitle="รหัส coverage",
        )
        coverage_validation.errorStyle = "stop"
        coverage_validation.showErrorMessage = True
        coverage_validation.showInputMessage = True
        wb[sheet_name].add_data_validation(coverage_validation)
        coverage_validation.add("B2:B1000")


def _base_rows(scenario):
    employees = [
        ["E001", "สมชาย ใจดี", "ช่าง", "หัวหน้าช่าง", "SiamOne", 120, "ใช่", "PERMANENT"],
        ["E002", "สมศักดิ์ ขยัน", "ช่าง", "ช่าง", "SiamOne", 100, "ใช่", "PERMANENT"],
        ["E003", "วีระ รอบคอบ", "ช่าง", "ช่าง", "SiamOne", 100, "ใช่", "PERMANENT"],
        ["E004", "นที เรียนรู้", "ช่าง", "ช่างฝึกหัด", "SiamOne", 90, "ใช่", "PERMANENT"],
        ["E005", "กิตติ วิศวกร", "Engineer", "หัวหน้าช่าง", "SiamOne", 180, "ไม่ใช่", "PERMANENT"],
        ["E006", "ประสิทธิ์ แอร์", "ช่าง", "ช่าง", "SiamOne", 105, "ใช่", "PERMANENT"],
    ]
    if scenario == "shortage":
        employees = employees[:3]
    skills = [["SK01", "ไฟฟ้า"], ["SK02", "แอร์"], ["SK03", "ประปา"], ["SK04", "BMS"]]
    employee_skills = [
        ["E001", "SK01", 5], ["E001", "SK02", 3], ["E002", "SK02", 4],
        ["E003", "SK01", 3], ["E003", "SK03", 3], ["E004", "SK03", 2],
        ["E005", "SK01", 5], ["E005", "SK04", 4], ["E006", "SK02", 5],
    ]
    present_ids = {row[0] for row in employees}
    employee_skills = [row for row in employee_skills if row[0] in present_ids]
    if scenario == "skillgap":
        employee_skills = [row for row in employee_skills if row[1] != "SK02"]
    distances = [[row[0], "SiamOne", distance] for row, distance in zip(employees, [5, 10, 8, 12, 4, 7])]
    return employees, skills, employee_skills, distances


def create_workbook(path: Path, scenario: str = "blank"):
    library = json.loads(LIBRARY_PATH.read_text(encoding="utf-8"))
    coverage_codes = _coverage_dropdown_codes(library)
    wb = Workbook()
    guide = wb.active
    guide.title = "00_วิธีใช้งาน"
    guide["A1"] = "FM Scheduler Site v6.2 — Corporate Preset Shift + OT"
    guide["A1"].font = Font(bold=True, size=16)
    guide.column_dimensions["A"].width = 115
    instructions = [
        "1) กรอกข้อมูลพนักงานและ TOR โดยใช้รหัส coverage เช่น ช1, บ1, ด1",
        "2) ชีต 07 มี Corporate preset ทั้งหมด เลือก ใช้ในไซต์=ใช่ เฉพาะกะที่ใช้จริง",
        "3) ชีต 07A แยกช่วง Regular / Fixed OT / Holiday พร้อมเวลาและตัวคูณ OT",
        "4) กะที่ ต้องตรวจสอบ=ใช่ จะไม่ถูกใช้โดยค่าเริ่มต้นจนกว่าจะยืนยันข้อมูล",
        "5) Site Manager สามารถแก้ preset และช่วงเวลาใน Streamlit ก่อน run optimization",
        "6) ช่อง รหัส coverage ในชีต 08 และ 09 เป็น dropdown จากรายการ preset",
        "7) ตรวจผล Coverage, Skill, Rest และค่า OT ก่อนใช้งานจริง",
        "8) ในไฟล์ผลลัพธ์ รหัสกะจะแสดงโดยตัด A- ด้านหน้าออก และมีสรุปกะ/TOR/OT ท้ายตาราง",
    ]
    for i, text in enumerate(instructions, start=3):
        guide.cell(i, 1, text)
    for name, headers in SHEETS.items():
        ws = wb.create_sheet(name)
        ws.append(headers)
        _style(ws)

    active_codes = {"A-ช1", "A-บ1", "A-ด1"}
    if scenario == "fixed_ot":
        active_codes = {"A-ช1", "A-ช1/ช2", "A-บ3", "A-บ3/ด5-1"}
    elif scenario == "holiday":
        active_codes = {"A-ช1", "A-บ1", "A-ด1", "Hช1", "Hบ1", "Hด1"}
    elif scenario == "rest":
        active_codes = {"A-ช1", "A-บ3/ด5-1", "A-ด1"}

    for p in library["presets"]:
        wb["07_กะสำเร็จรูป"].append([
            p["preset_code"], p["thai_name"], p["english_name"], p["category"], p["day_type"],
            p["employee_type"], p["project_restriction"], "ใช่" if p["active"] else "ไม่ใช่",
            "ใช่" if p["preset_code"] in active_codes else "ไม่ใช่", p["ot_timing"],
            "ใช่" if p["manual_review"] else "ไม่ใช่", p["review_reason"], p["source_row"],
        ])
    for s in library["segments"]:
        wb["07A_ช่วงเวลากะ"].append([
            s["preset_code"], s["segment_no"], s["segment_type"], s["coverage_code"],
            "" if s["start_minute"] is None else f"{s['start_minute']//60:02d}:{s['start_minute']%60:02d}",
            "" if s["end_minute"] is None else f"{s['end_minute']//60:02d}:{s['end_minute']%60:02d}",
            s["start_day_offset"], s["end_day_offset"], s["paid_hours"], s["pay_multiplier"],
            "ใช่" if s["counts_for_coverage"] else "ไม่ใช่", "ใช่" if s["counts_as_work"] else "ไม่ใช่", s["notes"],
        ])

    if scenario != "blank":
        employees, skills, employee_skills, distances = _base_rows(scenario)
        for row in employees: wb["01_ข้อมูลพนักงาน"].append(row)
        for row in skills: wb["02_รายการทักษะ"].append(row)
        for row in employee_skills: wb["03_ทักษะพนักงาน"].append(row)
        for row in distances: wb["05_ระยะทางบ้านถึงไซต์"].append(row)
        wb["11_สิทธิ์OT"].append(["ช่าง", "ใช่"])
        wb["11_สิทธิ์OT"].append(["Engineer", "ไม่ใช่"])
        wb["04_คำขอพนักงาน"].append(["2026-08-10", "E002", "ขอหยุด", ""])
        wb["04_คำขอพนักงาน"].append(["2026-08-15", "E001", "ขอเวรดึก", ""])

        if scenario == "fixed_ot":
            tor = [["SiamOne", "ช1", 2, "WORKDAY"], ["SiamOne", "ช2", 1, "WORKDAY"], ["SiamOne", "บ3", 1, "WORKDAY"], ["SiamOne", "ด5", 1, "WORKDAY"]]
            skill_req = [["SiamOne", "ช1", "SK01", 1, "WORKDAY"], ["SiamOne", "บ3", "SK02", 1, "WORKDAY"]]
        else:
            tor = [["SiamOne", "ช1", 2, "WORKDAY"], ["SiamOne", "บ1", 2, "WORKDAY"], ["SiamOne", "ด1", 1, "WORKDAY"]]
            skill_req = [["SiamOne", "ช1", "SK01", 1, "WORKDAY"], ["SiamOne", "บ1", "SK02", 1, "WORKDAY"], ["SiamOne", "ด1", "SK01", 1, "WORKDAY"]]
        for row in tor: wb["08_กำลังคนตามTOR"].append(row)
        for row in skill_req: wb["09_ความต้องการทักษะตามTOR"].append(row)
        wb["12_ระดับช่างต่อกะ"].append(["ด1", "หัวหน้าช่าง", 1]) if scenario != "fixed_ot" else None
        if scenario == "holiday":
            wb["10_วันหยุด"].append(["2026-08-12", "วันหยุดตัวอย่าง"])
            for row in [["SiamOne", "ช1", 2, "HOLIDAY"], ["SiamOne", "บ1", 1, "HOLIDAY"], ["SiamOne", "ด1", 1, "HOLIDAY"]]:
                wb["08_กำลังคนตามTOR"].append(row)
        if scenario == "rest":
            wb["04_คำขอพนักงาน"].append(["2026-08-05", "E001", "ขอกะ", "A-บ3/ด5-1"])

    settings = [
        ["max_consecutive_days", 6, "ทำงานติดกันสูงสุด"],
        ["min_rest_hours", 8, "พักขั้นต่ำระหว่าง preset"],
        ["monthly_regular_hour_limit", 176, "ชั่วโมงปกติต่อเดือน"],
    ]
    for row in settings: wb["14_ตั้งค่าระบบ"].append(row)
    _add_validations(wb, coverage_codes)
    for ws in wb.worksheets:
        ws.auto_filter.ref = ws.dimensions if ws.max_row > 1 else None
    wb.save(path)


def generate_all():
    create_workbook(TEMPLATE_DIR / "FM_Input_Template_Preset.xlsx", "blank")
    create_workbook(TEMPLATE_DIR / "FM_Dummy_Siam_Preset.xlsx", "dummy")
    create_workbook(TEMPLATE_DIR / "FM_Test_Shortage_Preset.xlsx", "shortage")
    create_workbook(TEMPLATE_DIR / "FM_Test_SkillGap_Preset.xlsx", "skillgap")
    create_workbook(TEMPLATE_DIR / "FM_Test_FixedOT_Preset.xlsx", "fixed_ot")
    create_workbook(TEMPLATE_DIR / "FM_Test_Holiday_Preset.xlsx", "holiday")
    create_workbook(TEMPLATE_DIR / "FM_Test_RestRule_Preset.xlsx", "rest")
    print("สร้าง Template v6.2 สำเร็จใน templates/")


if __name__ == "__main__":
    generate_all()
