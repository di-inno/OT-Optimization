from __future__ import annotations

import pandas as pd


def validate_input(data):
    errors, warnings = [], []
    emp = data.get("employees", pd.DataFrame())
    presets = data.get("presets", pd.DataFrame())
    segments = data.get("segments", pd.DataFrame())
    tor = data.get("tor", pd.DataFrame())
    skills = data.get("employee_skills", pd.DataFrame())
    skill_req = data.get("skill_requirements", pd.DataFrame())

    if emp is None or len(emp) == 0:
        errors.append("ไม่พบข้อมูลพนักงาน")
    else:
        if emp["employee_id"].duplicated().any():
            errors.append("พบรหัสพนักงานซ้ำ")
        if emp["employee_id"].eq("").any():
            errors.append("พบพนักงานที่ไม่มีรหัส")
        if (emp["hourly_wage"] < 0).any():
            errors.append("ค่าแรงต่อชั่วโมงต้องไม่ติดลบ")
        if len(emp) > 25:
            warnings.append("ระบบออกแบบสำหรับไซต์ขนาดเล็ก แนะนำไม่เกินประมาณ 20–25 คน")

    if presets is None or len(presets) == 0:
        errors.append("ไม่พบกะสำเร็จรูป")
    else:
        if presets["preset_code"].duplicated().any():
            errors.append("พบรหัสกะสำเร็จรูปซ้ำ")
        active = presets[presets["active"] & presets["use_in_site"]]
        if len(active) == 0:
            errors.append("ยังไม่ได้เลือกกะสำเร็จรูปให้ใช้ในไซต์")
        unresolved = active[active["manual_review"]]
        if len(unresolved):
            warnings.append(f"มีกะที่เปิดใช้แต่ยังต้องตรวจสอบ {len(unresolved)} รายการ")

    if segments is None or len(segments) == 0:
        errors.append("ไม่พบช่วงเวลาของกะสำเร็จรูป")
    elif presets is not None and len(presets):
        unknown = sorted(set(segments["preset_code"]) - set(presets["preset_code"]))
        if unknown:
            errors.append(f"ช่วงเวลากะอ้างถึงรหัสที่ไม่มีใน master: {', '.join(unknown[:10])}")
        bad_hours = segments[segments["paid_hours"] < 0]
        if len(bad_hours):
            errors.append("ชั่วโมงจ่ายในช่วงเวลากะต้องไม่ติดลบ")
        bad_multiplier = segments[segments["pay_multiplier"] < 0]
        if len(bad_multiplier):
            errors.append("ตัวคูณ OT ต้องไม่ติดลบ")
        active_codes_for_time = set()
        if presets is not None and len(presets):
            active_codes_for_time = set(
                presets[presets["active"] & presets["use_in_site"]]["preset_code"].astype(str)
            )
        segment_scope = segments[segments["preset_code"].astype(str).isin(active_codes_for_time)] if active_codes_for_time else segments.iloc[0:0]
        work_no_time = segment_scope[
            segment_scope["counts_as_work"]
            & segment_scope["start_minute"].isna()
            & segment_scope["end_minute"].isna()
            & segment_scope["paid_hours"].gt(0)
        ]
        if len(work_no_time):
            warnings.append("บางช่วงมีชั่วโมงจ่ายแต่ไม่มีเวลาเริ่ม/สิ้นสุด จึงตรวจ rest time ไม่ได้")

    if tor is None or len(tor) == 0:
        errors.append("ไม่พบข้อมูลกำลังคนตาม TOR")
    else:
        if (tor["required"] < 0).any():
            errors.append("จำนวน TOR ต้องไม่ติดลบ")
        if tor["coverage_code"].eq("").any():
            errors.append("TOR มีแถวที่ไม่มีรหัส coverage")
        active_codes = set()
        if presets is not None and segments is not None and len(presets) and len(segments):
            active_presets = set(presets[presets["active"] & presets["use_in_site"]]["preset_code"])
            active_codes = set(
                segments[
                    segments["preset_code"].isin(active_presets)
                    & segments["counts_for_coverage"]
                ]["coverage_code"].astype(str)
            )
        missing_coverage = sorted(set(tor["coverage_code"].astype(str)) - active_codes)
        if missing_coverage:
            errors.append("ไม่มี preset ที่ครอบคลุม TOR: " + ", ".join(missing_coverage[:15]))

    if len(skill_req):
        if (skill_req["required"] < 0).any():
            errors.append("จำนวนทักษะตาม TOR ต้องไม่ติดลบ")
        emp_ids = set(emp["employee_id"]) if len(emp) else set()
        unknown_emp = sorted(set(skills.get("employee_id", pd.Series(dtype=str))) - emp_ids) if len(skills) else []
        if unknown_emp:
            warnings.append("ทักษะพนักงานอ้างถึงรหัสที่ไม่มีในชีตพนักงาน")
        tor_keys = {
            (str(r["site"]), str(r["coverage_code"]), str(r.get("day_type", "ANY")))
            for _, r in tor.iterrows()
        } if len(tor) else set()
        for _, row in skill_req.iterrows():
            day_type = str(row.get("day_type", "ANY") or "ANY")
            candidates = [
                r for r in tor_keys
                if r[0] == str(row["site"])
                and r[1] == str(row["coverage_code"])
                and (r[2] == day_type or r[2] == "ANY" or day_type == "ANY")
            ]
            if not candidates:
                warnings.append(
                    f"Skill TOR {row['site']}/{row['coverage_code']} ไม่มี TOR headcount ที่ตรงกัน"
                )
                continue
            headcount = tor[
                (tor["site"].astype(str) == str(row["site"]))
                & (tor["coverage_code"].astype(str) == str(row["coverage_code"]))
            ]["required"].max()
            if int(row["required"]) > int(headcount):
                errors.append(
                    f"จำนวนทักษะ {row['skill_id']} สำหรับ {row['coverage_code']} มากกว่า TOR headcount"
                )

    return {"errors": list(dict.fromkeys(errors)), "warnings": list(dict.fromkeys(warnings))}
