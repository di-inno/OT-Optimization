from __future__ import annotations

import calendar
from dataclasses import dataclass
from datetime import date
from typing import Any

import numpy as np
import pandas as pd
from scipy.optimize import Bounds, LinearConstraint, milp
from scipy.sparse import csr_matrix

from config import CONFIG

LEVEL_VALUE = {
    "": 0,
    "ช่างฝึกหัด": 1,
    "Junior": 1,
    "ช่าง": 2,
    "Technician": 2,
    "หัวหน้าช่าง": 3,
    "Senior": 3,
    "Supervisor": 3,
    "Engineer": 3,
}

OPTION_LABELS = {
    "ot": "ประหยัด OT มากที่สุด",
    "skill": "ทักษะครบที่สุด",
    "distance": "เดินทางน้อยที่สุด",
    "balanced": "สมดุลที่สุด",
    "custom": "แผนที่ปรับเอง",
}

DEFAULT_WEIGHTS = {
    "ot": {"ot": 16.0, "skill": 5.0, "distance": 1.0, "preference": 2.0, "overstaff": 4.0, "workload": 2.0},
    "skill": {"ot": 4.0, "skill": 18.0, "distance": 1.0, "preference": 3.0, "overstaff": 4.0, "workload": 2.0},
    "distance": {"ot": 5.0, "skill": 6.0, "distance": 18.0, "preference": 2.0, "overstaff": 4.0, "workload": 2.0},
    "balanced": {"ot": 8.0, "skill": 9.0, "distance": 6.0, "preference": 4.0, "overstaff": 5.0, "workload": 3.0},
    "custom": {"ot": 8.0, "skill": 9.0, "distance": 6.0, "preference": 4.0, "overstaff": 5.0, "workload": 3.0},
}


def level_value(value: Any) -> int:
    return LEVEL_VALUE.get(str(value), 0)


def _yes(value: Any) -> bool:
    if isinstance(value, bool):
        return value
    return str(value).strip().lower() in {"ใช่", "yes", "true", "1", "y", "จริง", "อนุญาต"}


@dataclass
class RuntimeRules:
    max_consecutive_days: int = CONFIG.max_consecutive_days
    min_rest_hours: float = CONFIG.min_rest_hours
    monthly_regular_hour_limit: float = CONFIG.monthly_regular_hour_limit
    relax_skill_allowed: bool = True
    relax_level_allowed: bool = True
    relax_leave_request_allowed: bool = False
    allow_unverified_presets: bool = False
    allow_noneligible_ot: bool = False
    allow_project_mismatch: bool = False
    engine_mode: str = "milp"
    solver_time_limit_seconds: int = CONFIG.solver_time_limit_seconds
    solver_mip_gap: float = CONFIG.solver_mip_gap


class SiteScheduler:
    def __init__(self, data: dict[str, Any], year: int, month: int, weights=None, rules: RuntimeRules | None = None):
        self.data = data
        self.year = int(year)
        self.month = int(month)
        self.weights = weights or DEFAULT_WEIGHTS
        self.rules = rules or RuntimeRules()
        self.employees = data.get("employees", pd.DataFrame()).copy()
        self.presets = data.get("presets", pd.DataFrame()).copy()
        self.segments = data.get("segments", pd.DataFrame()).copy()
        self.tor = data.get("tor", pd.DataFrame()).copy()
        self.skill_requirements = data.get("skill_requirements", pd.DataFrame()).copy()
        self.level_requirements = data.get("level_requirements", pd.DataFrame()).copy()
        self.staff_requests = data.get("staff_requests", pd.DataFrame()).copy()
        self.site_requests = data.get("site_requests", pd.DataFrame()).copy()
        self.preset_eligibility = data.get("preset_eligibility", pd.DataFrame()).copy()
        self.holidays = set(data.get("holidays", pd.DataFrame()).get("date", []))
        self.skill_map = self._build_skill_map()
        self.distance_map = self._build_distance_map()
        self._apply_position_ot_rights()
        self.active_presets = self.presets[
            self.presets["active"].astype(bool) & self.presets["use_in_site"].astype(bool)
        ].copy()
        if not self.rules.allow_unverified_presets:
            self.active_presets = self.active_presets[~self.active_presets["manual_review"].astype(bool)]
        self.active_codes = self.active_presets["preset_code"].astype(str).tolist()
        self.preset_row = {str(r["preset_code"]): r.to_dict() for _, r in self.active_presets.iterrows()}
        self.segment_map = {
            code: self.segments[self.segments["preset_code"].astype(str) == code].sort_values("segment_no")
            for code in self.active_codes
        }
        self.coverage_map = {
            code: set(
                self.segment_map[code][self.segment_map[code]["counts_for_coverage"].astype(bool)]["coverage_code"]
                .astype(str).replace("", np.nan).dropna().tolist()
            )
            for code in self.active_codes
        }
        self.metrics_map = {code: self._preset_metrics(code) for code in self.active_codes}

    def dates(self) -> list[date]:
        count = calendar.monthrange(self.year, self.month)[1]
        return [date(self.year, self.month, day) for day in range(1, count + 1)]

    def _build_skill_map(self) -> dict[str, set[str]]:
        out: dict[str, set[str]] = {}
        df = self.data.get("employee_skills", pd.DataFrame())
        if len(df):
            for _, row in df.iterrows():
                out.setdefault(str(row["employee_id"]), set()).add(str(row["skill_id"]))
        return out

    def _build_distance_map(self) -> dict[tuple[str, str], float]:
        out: dict[tuple[str, str], float] = {}
        df = self.data.get("distances", pd.DataFrame())
        if len(df):
            for _, row in df.iterrows():
                out[(str(row["employee_id"]), str(row["site"]))] = float(row.get("distance_km", 0) or 0)
        return out

    def _apply_position_ot_rights(self) -> None:
        rights = self.data.get("ot_rights", pd.DataFrame())
        if rights is None or len(rights) == 0 or len(self.employees) == 0:
            return
        mapping = {str(r["position"]): bool(r["ot_eligible"]) for _, r in rights.iterrows()}
        for idx, row in self.employees.iterrows():
            if str(row.get("position", "")) in mapping:
                # Employee-level explicit values remain authoritative when false;
                # position mapping supplies a safe default otherwise.
                current = bool(row.get("ot_eligible", True))
                self.employees.loc[idx, "ot_eligible"] = current and mapping[str(row.get("position", ""))]

    def _preset_metrics(self, code: str) -> dict[str, Any]:
        seg = self.segment_map.get(code, pd.DataFrame())
        regular_hours = float(seg[seg["segment_type"].astype(str).eq("REGULAR")]["paid_hours"].sum()) if len(seg) else 0.0
        ot = seg[seg["segment_type"].astype(str).eq("OT_FIXED")] if len(seg) else pd.DataFrame()
        holiday = seg[seg["segment_type"].astype(str).eq("HOLIDAY_WORK")] if len(seg) else pd.DataFrame()
        ot_hours = float(ot["paid_hours"].sum()) if len(ot) else 0.0
        holiday_hours = float(holiday["paid_hours"].sum()) if len(holiday) else 0.0
        extra_wage_units = 0.0
        if len(seg):
            extra_wage_units = float((seg["paid_hours"] * seg["pay_multiplier"]).sum())
        timed = seg[
            seg["counts_as_work"].astype(bool)
            & seg["start_minute"].notna()
            & seg["end_minute"].notna()
        ] if len(seg) else pd.DataFrame()
        if len(timed):
            starts = timed["start_day_offset"].astype(int) * 1440 + timed["start_minute"].astype(int)
            ends = timed["end_day_offset"].astype(int) * 1440 + timed["end_minute"].astype(int)
            start_abs = int(starts.min())
            end_abs = int(ends.max())
        else:
            start_abs = None
            end_abs = None
        return {
            "regular_hours": regular_hours,
            "ot_hours": ot_hours,
            "holiday_hours": holiday_hours,
            "extra_wage_units": extra_wage_units,
            "has_extra_pay": extra_wage_units > 0,
            "start_abs": start_abs,
            "end_abs": end_abs,
            "coverage_codes": sorted(self.coverage_map.get(code, set())),
        }

    def _day_type(self, d: date) -> str:
        return "HOLIDAY" if d in self.holidays else "WORKDAY"

    def _day_type_matches(self, configured: Any, d: date) -> bool:
        value = str(configured or "ANY").upper()
        return value in {"", "ANY", "ทั้งหมด"} or value == self._day_type(d)

    def _preset_allowed_for_day_site(self, code: str, d: date, site: str) -> bool:
        row = self.preset_row[code]
        if not self._day_type_matches(row.get("day_type", "ANY"), d):
            return False
        project = str(row.get("project_restriction", "") or "").strip()
        if project and project.upper() not in str(site).upper() and not self.rules.allow_project_mismatch:
            return False
        return True

    def _eligibility_allowed(self, employee: dict[str, Any], code: str) -> bool:
        row = self.preset_row[code]
        required_type = str(row.get("employee_type", "ANY") or "ANY").upper()
        employee_type = str(employee.get("employment_type", "ANY") or "ANY").upper()
        if required_type not in {"", "ANY"} and employee_type not in {required_type, "ANY"}:
            return False
        if self.metrics_map[code]["has_extra_pay"] and not bool(employee.get("ot_eligible", True)) and not self.rules.allow_noneligible_ot:
            return False
        rules = self.preset_eligibility
        if rules is None or len(rules) == 0:
            return True
        matches = rules[rules["preset_code"].astype(str).isin([code, "*", "ALL"])]
        eid = str(employee.get("employee_id", ""))
        position = str(employee.get("position", ""))
        applicable = matches[
            ((matches["rule_type"].astype(str) == "พนักงาน") & (matches["rule_value"].astype(str) == eid))
            | ((matches["rule_type"].astype(str) == "ตำแหน่ง") & (matches["rule_value"].astype(str) == position))
        ]
        if len(applicable):
            return bool(applicable.iloc[-1]["allowed"])
        return True

    def _request_rows(self, d: date, eid: str) -> pd.DataFrame:
        if self.staff_requests is None or len(self.staff_requests) == 0:
            return pd.DataFrame()
        return self.staff_requests[
            (self.staff_requests["date"] == d)
            & (self.staff_requests["employee_id"].astype(str) == str(eid))
        ]

    def _matches_target(self, code: str, target: str) -> bool:
        target = str(target or "").strip()
        if not target:
            return False
        return code == target or target in self.coverage_map.get(code, set())

    def _hard_assignment_allowed(self, employee: dict[str, Any], code: str, d: date, site: str) -> bool:
        if not self._preset_allowed_for_day_site(code, d, site):
            return False
        if not self._eligibility_allowed(employee, code):
            return False
        eid = str(employee["employee_id"])
        requests = self._request_rows(d, eid)
        for _, request in requests.iterrows():
            request_type = str(request.get("request_type", ""))
            target = str(request.get("target", ""))
            if request_type == "ห้ามทำงาน":
                return False
            if request_type == "ขอหยุด" and not self.rules.relax_leave_request_allowed:
                return False
            if request_type in {"ห้ามกะ", "ห้ามกะกลุ่ม"} and self._matches_target(code, target):
                return False
            if request_type == "ไม่รับ OT" and self.metrics_map[code]["has_extra_pay"]:
                return False
        if self.site_requests is not None and len(self.site_requests):
            requests_site = self.site_requests[self.site_requests["date"] == d]
            for _, request in requests_site.iterrows():
                if str(request.get("request_type", "")) != "ห้ามเป็นคนนี้":
                    continue
                if str(request.get("employee_id", "")) != eid:
                    continue
                if self._matches_target(code, str(request.get("target", ""))):
                    return False
        return True

    def _preference_adjustment(self, employee: dict[str, Any], code: str, d: date, preference_weight: float) -> float:
        adjustment = 0.0
        requests = self._request_rows(d, str(employee["employee_id"]))
        coverages = self.coverage_map.get(code, set())
        for _, request in requests.iterrows():
            request_type = str(request.get("request_type", ""))
            target = str(request.get("target", ""))
            if request_type in {"ขอกะ", "ขอกะกลุ่ม"} and self._matches_target(code, target):
                adjustment -= 15.0 * preference_weight
            elif request_type == "ขอ OT" and self.metrics_map[code]["has_extra_pay"]:
                adjustment -= 8.0 * preference_weight
            elif request_type == "ขอเวรเช้า" and any(x.startswith("ช") for x in coverages):
                adjustment -= 8.0 * preference_weight
            elif request_type == "ขอเวรดึก" and any(x.startswith("ด") for x in coverages):
                adjustment -= 8.0 * preference_weight
            elif request_type == "ขอหยุด":
                adjustment += 80.0 * preference_weight
        return adjustment

    def _incompatible_rest(self, previous_code: str, next_code: str) -> bool:
        first = self.metrics_map[previous_code]
        second = self.metrics_map[next_code]
        if first["end_abs"] is None or second["start_abs"] is None:
            return False
        next_start = 1440 + int(second["start_abs"])
        rest_minutes = next_start - int(first["end_abs"])
        return rest_minutes < int(round(self.rules.min_rest_hours * 60))

    def _demand_rows(self) -> list[dict[str, Any]]:
        rows: list[dict[str, Any]] = []
        for d in self.dates():
            for source_idx, demand in self.tor.iterrows():
                if not self._day_type_matches(demand.get("day_type", "ANY"), d):
                    continue
                rows.append({
                    "date": d,
                    "site": str(demand["site"]),
                    "coverage_code": str(demand["coverage_code"]),
                    "required": int(demand["required"]),
                    "source_idx": int(source_idx),
                })
        return rows

    def _skill_rows(self) -> list[dict[str, Any]]:
        rows: list[dict[str, Any]] = []
        if self.skill_requirements is None or len(self.skill_requirements) == 0:
            return rows
        for d in self.dates():
            for source_idx, req in self.skill_requirements.iterrows():
                if not self._day_type_matches(req.get("day_type", "ANY"), d):
                    continue
                rows.append({
                    "date": d,
                    "site": str(req["site"]),
                    "coverage_code": str(req["coverage_code"]),
                    "skill_id": str(req["skill_id"]),
                    "required": int(req["required"]),
                    "source_idx": int(source_idx),
                })
        return rows

    def _level_rows(self) -> list[dict[str, Any]]:
        rows: list[dict[str, Any]] = []
        if self.level_requirements is None or len(self.level_requirements) == 0:
            return rows
        sites = sorted(set(self.tor["site"].astype(str))) if len(self.tor) else [""]
        for d in self.dates():
            for _, req in self.level_requirements.iterrows():
                coverage = str(req["coverage_code"])
                for site in sites:
                    matching_tor = self.tor[
                        (self.tor["site"].astype(str) == site)
                        & (self.tor["coverage_code"].astype(str) == coverage)
                    ]
                    if len(matching_tor) == 0:
                        continue
                    rows.append({
                        "date": d,
                        "site": site,
                        "coverage_code": coverage,
                        "minimum_level": str(req["minimum_level"]),
                        "required": int(req.get("minimum_count", 1)),
                    })
        return rows

    def _milp_generate(self, option_key: str) -> dict[str, Any]:
        employees = self.employees.to_dict("records")
        dates = self.dates()
        sites = sorted(set(self.tor["site"].astype(str)))
        presets = list(self.active_codes)
        demands = self._demand_rows()
        skill_rows = self._skill_rows()
        level_rows = self._level_rows()
        if not employees or not presets or not demands:
            return self._empty_result(option_key, "ไม่มีพนักงาน / preset / TOR")

        weight = self.weights.get(option_key, DEFAULT_WEIGHTS["balanced"])
        n_e, n_d, n_site, n_p = len(employees), len(dates), len(sites), len(presets)
        n_x = n_e * n_d * n_site * n_p
        n_y = n_e * n_d
        n_short = len(demands)
        n_over = len(demands)
        n_skill_short = len(skill_rows)
        n_level_short = len(level_rows)
        n_month_over = n_e

        base_y = n_x
        base_short = base_y + n_y
        base_over = base_short + n_short
        base_skill = base_over + n_over
        base_level = base_skill + n_skill_short
        base_month = base_level + n_level_short
        n_vars = base_month + n_month_over

        def x_idx(e: int, dd: int, ss: int, pp: int) -> int:
            return (((e * n_d + dd) * n_site + ss) * n_p + pp)

        def y_idx(e: int, dd: int) -> int:
            return base_y + e * n_d + dd

        c = np.zeros(n_vars, dtype=float)
        lb = np.zeros(n_vars, dtype=float)
        ub = np.full(n_vars, np.inf, dtype=float)
        ub[:n_x] = 1.0
        ub[base_y:base_y + n_y] = 1.0
        integrality = np.zeros(n_vars, dtype=int)
        integrality[:n_x] = 1
        integrality[base_y:base_y + n_y] = 1

        date_index = {d: idx for idx, d in enumerate(dates)}
        site_index = {s: idx for idx, s in enumerate(sites)}
        preset_index = {p: idx for idx, p in enumerate(presets)}
        employee_index = {str(e["employee_id"]): idx for idx, e in enumerate(employees)}

        for e, employee in enumerate(employees):
            hourly = float(employee.get("hourly_wage", CONFIG.default_hourly_wage) or CONFIG.default_hourly_wage)
            for dd, d in enumerate(dates):
                c[y_idx(e, dd)] = 0.01 * float(weight.get("workload", 1))
                for ss, site in enumerate(sites):
                    for pp, code in enumerate(presets):
                        idx = x_idx(e, dd, ss, pp)
                        if not self._hard_assignment_allowed(employee, code, d, site):
                            ub[idx] = 0.0
                            continue
                        metrics = self.metrics_map[code]
                        extra_cost = hourly * float(metrics["extra_wage_units"])
                        distance = self.distance_map.get((str(employee["employee_id"]), site), 0.0)
                        coefficient = 1.0
                        coefficient += float(weight.get("ot", 1)) * extra_cost
                        coefficient += float(weight.get("distance", 1)) * distance
                        coefficient += self._preference_adjustment(employee, code, d, float(weight.get("preference", 1)))
                        c[idx] = max(0.001, coefficient)
            c[base_month + e] = hourly * float(weight.get("workload", 1)) * 0.25

        shortage_penalty = 1_000_000.0
        for i in range(n_short):
            c[base_short + i] = shortage_penalty
            c[base_over + i] = 1000.0 * float(weight.get("overstaff", 1))
        for i in range(n_skill_short):
            c[base_skill + i] = 200_000.0 * float(weight.get("skill", 1))
            if not self.rules.relax_skill_allowed:
                ub[base_skill + i] = 0.0
        for i in range(n_level_short):
            c[base_level + i] = 200_000.0 * float(weight.get("skill", 1))
            if not self.rules.relax_level_allowed:
                ub[base_level + i] = 0.0

        rows: list[dict[int, float]] = []
        lower: list[float] = []
        upper: list[float] = []

        def add(coefficients: dict[int, float], lo: float, hi: float) -> None:
            rows.append(coefficients)
            lower.append(lo)
            upper.append(hi)

        # At most one preset/site assignment per employee per roster date; y is exact work indicator.
        for e in range(n_e):
            for dd in range(n_d):
                coeff: dict[int, float] = {y_idx(e, dd): -1.0}
                for ss in range(n_site):
                    for pp in range(n_p):
                        coeff[x_idx(e, dd, ss, pp)] = 1.0
                add(coeff, 0.0, 0.0)

        # Coverage equality with explicit shortage and overstaff variables.
        for i, demand in enumerate(demands):
            dd = date_index[demand["date"]]
            ss = site_index[demand["site"]]
            coverage = demand["coverage_code"]
            coeff = {base_short + i: 1.0, base_over + i: -1.0}
            for e in range(n_e):
                for pp, code in enumerate(presets):
                    if coverage in self.coverage_map.get(code, set()):
                        coeff[x_idx(e, dd, ss, pp)] = 1.0
            add(coeff, float(demand["required"]), float(demand["required"]))

        # Skill coverage is counted from distinct employee preset assignments.
        for i, req in enumerate(skill_rows):
            dd = date_index[req["date"]]
            ss = site_index[req["site"]]
            coverage = req["coverage_code"]
            skill = req["skill_id"]
            coeff = {base_skill + i: 1.0}
            for e, employee in enumerate(employees):
                if skill not in self.skill_map.get(str(employee["employee_id"]), set()):
                    continue
                for pp, code in enumerate(presets):
                    if coverage in self.coverage_map.get(code, set()):
                        coeff[x_idx(e, dd, ss, pp)] = 1.0
            add(coeff, float(req["required"]), np.inf)

        # Minimum level means at least N qualified people in the coverage block, not every assignee.
        for i, req in enumerate(level_rows):
            dd = date_index[req["date"]]
            ss = site_index[req["site"]]
            coverage = req["coverage_code"]
            minimum = level_value(req["minimum_level"])
            coeff = {base_level + i: 1.0}
            for e, employee in enumerate(employees):
                if level_value(employee.get("level", "")) < minimum:
                    continue
                for pp, code in enumerate(presets):
                    if coverage in self.coverage_map.get(code, set()):
                        coeff[x_idx(e, dd, ss, pp)] = 1.0
            add(coeff, float(req["required"]), np.inf)

        # Hard site requests: the named employee must cover the target (preset or coverage).
        if self.site_requests is not None and len(self.site_requests):
            for _, request in self.site_requests.iterrows():
                if str(request.get("request_type", "")) != "ต้องเป็นคนนี้":
                    continue
                d = request.get("date")
                eid = str(request.get("employee_id", ""))
                target = str(request.get("target", ""))
                if d not in date_index or eid not in employee_index:
                    continue
                e = employee_index[eid]
                dd = date_index[d]
                coeff: dict[int, float] = {}
                for ss in range(n_site):
                    for pp, code in enumerate(presets):
                        if self._matches_target(code, target):
                            coeff[x_idx(e, dd, ss, pp)] = 1.0
                if coeff:
                    add(coeff, 1.0, np.inf)

        # Consecutive days.
        max_consecutive = int(self.rules.max_consecutive_days)
        if 0 < max_consecutive < n_d:
            window = max_consecutive + 1
            for e in range(n_e):
                for start in range(n_d - window + 1):
                    add({y_idx(e, dd): 1.0 for dd in range(start, start + window)}, 0.0, float(max_consecutive))

        # Minimum rest between consecutive roster dates, including before-work OT offsets.
        incompatible_pairs = [
            (p1, p2) for p1 in presets for p2 in presets if self._incompatible_rest(p1, p2)
        ]
        for e in range(n_e):
            for dd in range(n_d - 1):
                for p1, p2 in incompatible_pairs:
                    pp1, pp2 = preset_index[p1], preset_index[p2]
                    coeff: dict[int, float] = {}
                    for ss in range(n_site):
                        coeff[x_idx(e, dd, ss, pp1)] = 1.0
                        coeff[x_idx(e, dd + 1, ss, pp2)] = coeff.get(x_idx(e, dd + 1, ss, pp2), 0.0) + 1.0
                    add(coeff, 0.0, 1.0)

        # Monthly regular-hour overage.
        for e in range(n_e):
            coeff = {base_month + e: -1.0}
            for dd in range(n_d):
                for ss in range(n_site):
                    for pp, code in enumerate(presets):
                        hours = float(self.metrics_map[code]["regular_hours"])
                        if hours:
                            coeff[x_idx(e, dd, ss, pp)] = hours
            add(coeff, -np.inf, float(self.rules.monthly_regular_hour_limit))

        # Convert sparse row dictionaries to CSR.
        row_idx, col_idx, values = [], [], []
        for r, coeff in enumerate(rows):
            for col, value in coeff.items():
                if value:
                    row_idx.append(r)
                    col_idx.append(col)
                    values.append(value)
        matrix = csr_matrix((values, (row_idx, col_idx)), shape=(len(rows), n_vars))
        constraints = LinearConstraint(matrix, np.asarray(lower), np.asarray(upper))

        result = milp(
            c=c,
            integrality=integrality,
            bounds=Bounds(lb, ub),
            constraints=constraints,
            options={
                "disp": False,
                "time_limit": float(self.rules.solver_time_limit_seconds),
                "mip_rel_gap": float(self.rules.solver_mip_gap),
            },
        )
        if result.x is None:
            fallback = self._greedy_generate(option_key)
            fallback["kpis"]["engine"] = "greedy_fallback"
            fallback["kpis"]["solver_status"] = str(result.message)
            return fallback

        solution = result.x
        assignments: list[dict[str, Any]] = []
        for e, employee in enumerate(employees):
            for dd, d in enumerate(dates):
                selected = None
                for ss, site in enumerate(sites):
                    for pp, code in enumerate(presets):
                        if solution[x_idx(e, dd, ss, pp)] > 0.5:
                            selected = (site, code)
                            break
                    if selected:
                        break
                assignments.append(self._schedule_row(employee, d, selected[0], selected[1]) if selected else self._off_row(employee, d))

        schedule = pd.DataFrame(assignments)
        shortages: list[dict[str, Any]] = []
        for i, demand in enumerate(demands):
            short = float(solution[base_short + i])
            over = float(solution[base_over + i])
            if short > 1e-5:
                shortages.append({**demand, "type": "coverage", "shortage": round(short, 3), "detail": "กำลังคนไม่พอ"})
            if over > 1e-5:
                shortages.append({**demand, "type": "overstaff", "shortage": -round(over, 3), "detail": "เกิน TOR จาก preset แบบผสม"})
        for i, req in enumerate(skill_rows):
            short = float(solution[base_skill + i])
            if short > 1e-5:
                shortages.append({**req, "type": "skill", "shortage": round(short, 3), "detail": "ทักษะไม่ครบ"})
        for i, req in enumerate(level_rows):
            short = float(solution[base_level + i])
            if short > 1e-5:
                shortages.append({**req, "type": "level", "shortage": round(short, 3), "detail": "ระดับช่างไม่ครบ"})
        shortages_df = pd.DataFrame(shortages)
        kpis = self.calculate_kpis(schedule, shortages_df, demands, skill_rows, level_rows)
        kpis.update({
            "engine": "milp",
            "solver_status": str(result.message),
            "objective": round(float(result.fun), 2),
            "escalation": "MILP optimizer" if len(shortages_df) == 0 else "MILP optimizer + รายการผ่อนปรน/ขาด",
        })
        return {"label": OPTION_LABELS.get(option_key, option_key), "schedule": schedule, "shortages": shortages_df, "kpis": kpis}

    def _schedule_row(self, employee: dict[str, Any], d: date, site: str, code: str) -> dict[str, Any]:
        row = self.preset_row[code]
        metrics = self.metrics_map[code]
        hourly = float(employee.get("hourly_wage", CONFIG.default_hourly_wage) or CONFIG.default_hourly_wage)
        extra_cost = hourly * float(metrics["extra_wage_units"])
        return {
            "date": d,
            "site": site,
            "employee_id": str(employee["employee_id"]),
            "name": employee.get("name", ""),
            "position": employee.get("position", ""),
            "level": employee.get("level", ""),
            "preset_code": code,
            "thai_name": row.get("thai_name", ""),
            "coverage_codes": ",".join(metrics["coverage_codes"]),
            "regular_hours": float(metrics["regular_hours"]),
            "ot_hours": float(metrics["ot_hours"]),
            "holiday_hours": float(metrics["holiday_hours"]),
            "extra_pay_cost": round(extra_cost, 2),
            "hourly_wage": hourly,
            "actual_start_abs": metrics["start_abs"],
            "actual_end_abs": metrics["end_abs"],
            "is_holiday": d in self.holidays,
            "manual_review": bool(row.get("manual_review", False)),
            "notes": row.get("review_reason", ""),
        }

    def _off_row(self, employee: dict[str, Any], d: date) -> dict[str, Any]:
        return {
            "date": d, "site": employee.get("site", ""), "employee_id": str(employee["employee_id"]),
            "name": employee.get("name", ""), "position": employee.get("position", ""),
            "level": employee.get("level", ""), "preset_code": "OFF", "thai_name": "หยุด",
            "coverage_codes": "", "regular_hours": 0.0, "ot_hours": 0.0, "holiday_hours": 0.0,
            "extra_pay_cost": 0.0, "hourly_wage": float(employee.get("hourly_wage", CONFIG.default_hourly_wage) or CONFIG.default_hourly_wage),
            "actual_start_abs": None, "actual_end_abs": None, "is_holiday": d in self.holidays,
            "manual_review": False, "notes": "",
        }

    def _greedy_generate(self, option_key: str) -> dict[str, Any]:
        employees = self.employees.to_dict("records")
        dates = self.dates()
        sites = sorted(set(self.tor["site"].astype(str)))
        assigned: dict[tuple[str, date], tuple[str, str] | None] = {(str(e["employee_id"]), d): None for e in employees for d in dates}
        previous_code: dict[str, str | None] = {str(e["employee_id"]): None for e in employees}
        weight = self.weights.get(option_key, DEFAULT_WEIGHTS["balanced"])

        for d in dates:
            deficits: dict[tuple[str, str], int] = {}
            for demand in self._demand_rows():
                if demand["date"] == d:
                    deficits[(demand["site"], demand["coverage_code"])] = int(demand["required"])
            while any(value > 0 for value in deficits.values()):
                best = None
                for employee in employees:
                    eid = str(employee["employee_id"])
                    if assigned[(eid, d)] is not None:
                        continue
                    for site in sites:
                        for code in self.active_codes:
                            if not self._hard_assignment_allowed(employee, code, d, site):
                                continue
                            prev = previous_code.get(eid)
                            if prev and self._incompatible_rest(prev, code):
                                continue
                            gain = sum(1 for (s, c), value in deficits.items() if value > 0 and s == site and c in self.coverage_map.get(code, set()))
                            if gain <= 0:
                                continue
                            hourly = float(employee.get("hourly_wage", CONFIG.default_hourly_wage) or CONFIG.default_hourly_wage)
                            score = hourly * self.metrics_map[code]["extra_wage_units"] * float(weight.get("ot", 1))
                            score += self.distance_map.get((eid, site), 0.0) * float(weight.get("distance", 1))
                            score += self._preference_adjustment(employee, code, d, float(weight.get("preference", 1)))
                            candidate = (score / gain, eid, site, code, employee)
                            if best is None or candidate[:4] < best[:4]:
                                best = candidate
                if best is None:
                    break
                _, eid, site, code, employee = best
                assigned[(eid, d)] = (site, code)
                for coverage in self.coverage_map.get(code, set()):
                    key = (site, coverage)
                    if key in deficits and deficits[key] > 0:
                        deficits[key] -= 1
            for employee in employees:
                eid = str(employee["employee_id"])
                selected = assigned[(eid, d)]
                previous_code[eid] = selected[1] if selected else None

        rows = []
        for employee in employees:
            eid = str(employee["employee_id"])
            for d in dates:
                selected = assigned[(eid, d)]
                rows.append(self._schedule_row(employee, d, selected[0], selected[1]) if selected else self._off_row(employee, d))
        schedule = pd.DataFrame(rows)
        demands = self._demand_rows()
        skill_rows = self._skill_rows()
        level_rows = self._level_rows()
        shortages_df = self._evaluate_shortages(schedule, demands, skill_rows, level_rows)
        kpis = self.calculate_kpis(schedule, shortages_df, demands, skill_rows, level_rows)
        kpis.update({"engine": "greedy", "solver_status": "heuristic", "escalation": "Greedy fallback"})
        return {"label": OPTION_LABELS.get(option_key, option_key), "schedule": schedule, "shortages": shortages_df, "kpis": kpis}

    def _evaluate_shortages(self, schedule, demands, skill_rows, level_rows) -> pd.DataFrame:
        out: list[dict[str, Any]] = []
        working = schedule[schedule["preset_code"] != "OFF"]
        for demand in demands:
            rows = working[(working["date"] == demand["date"]) & (working["site"].astype(str) == demand["site"])]
            count = sum(demand["coverage_code"] in str(v).split(",") for v in rows["coverage_codes"])
            diff = demand["required"] - count
            if diff > 0:
                out.append({**demand, "type": "coverage", "shortage": diff, "detail": "กำลังคนไม่พอ"})
            elif diff < 0:
                out.append({**demand, "type": "overstaff", "shortage": diff, "detail": "เกิน TOR จาก preset แบบผสม"})
        for req in skill_rows:
            rows = working[(working["date"] == req["date"]) & (working["site"].astype(str) == req["site"])]
            qualified = 0
            for _, row in rows.iterrows():
                if req["coverage_code"] in str(row["coverage_codes"]).split(",") and req["skill_id"] in self.skill_map.get(str(row["employee_id"]), set()):
                    qualified += 1
            if qualified < req["required"]:
                out.append({**req, "type": "skill", "shortage": req["required"] - qualified, "detail": "ทักษะไม่ครบ"})
        for req in level_rows:
            rows = working[(working["date"] == req["date"]) & (working["site"].astype(str) == req["site"])]
            qualified = 0
            for _, row in rows.iterrows():
                if req["coverage_code"] in str(row["coverage_codes"]).split(",") and level_value(row["level"]) >= level_value(req["minimum_level"]):
                    qualified += 1
            if qualified < req["required"]:
                out.append({**req, "type": "level", "shortage": req["required"] - qualified, "detail": "ระดับช่างไม่ครบ"})
        return pd.DataFrame(out)

    def calculate_kpis(self, schedule, shortages_df, demands, skill_rows, level_rows) -> dict[str, Any]:
        total_required = int(sum(row["required"] for row in demands))
        coverage_shortage = 0.0
        skill_shortage = 0.0
        level_shortage = 0.0
        overstaff = 0.0
        if shortages_df is not None and len(shortages_df):
            coverage_shortage = float(shortages_df[shortages_df["type"] == "coverage"]["shortage"].sum())
            skill_shortage = float(shortages_df[shortages_df["type"] == "skill"]["shortage"].sum())
            level_shortage = float(shortages_df[shortages_df["type"] == "level"]["shortage"].sum())
            overstaff = float(-shortages_df[shortages_df["type"] == "overstaff"]["shortage"].sum())
        assigned = max(0.0, total_required - coverage_shortage)
        coverage_pct = 100.0 if total_required == 0 else 100.0 * assigned / total_required
        total_skill = int(sum(row["required"] for row in skill_rows))
        total_level = int(sum(row["required"] for row in level_rows))
        skill_pct = 100.0 if total_skill == 0 else 100.0 * max(0.0, total_skill - skill_shortage) / total_skill
        level_pct = 100.0 if total_level == 0 else 100.0 * max(0.0, total_level - level_shortage) / total_level
        working = schedule[schedule["preset_code"] != "OFF"] if len(schedule) else schedule
        return {
            "coverage_pct": round(coverage_pct, 2),
            "skill_coverage_pct": round(skill_pct, 2),
            "level_coverage_pct": round(level_pct, 2),
            "required_units": total_required,
            "assigned_units": round(assigned, 2),
            "shortage_units": round(coverage_shortage, 2),
            "overstaff_units": round(overstaff, 2),
            "regular_hours": round(float(working["regular_hours"].sum()) if len(working) else 0.0, 2),
            "ot_hours": round(float(working["ot_hours"].sum()) if len(working) else 0.0, 2),
            "holiday_hours": round(float(working["holiday_hours"].sum()) if len(working) else 0.0, 2),
            "ot_cost": round(float(working["extra_pay_cost"].sum()) if len(working) else 0.0, 2),
            "preset_assignments": int(len(working)),
            "manual_review_assignments": int(working["manual_review"].sum()) if len(working) else 0,
        }

    def _empty_result(self, option_key: str, reason: str) -> dict[str, Any]:
        columns = [
            "date", "site", "employee_id", "name", "position", "level", "preset_code", "thai_name",
            "coverage_codes", "regular_hours", "ot_hours", "holiday_hours", "extra_pay_cost", "hourly_wage",
            "actual_start_abs", "actual_end_abs", "is_holiday", "manual_review", "notes",
        ]
        schedule = pd.DataFrame(columns=columns)
        shortages = pd.DataFrame(columns=["date", "site", "coverage_code", "type", "shortage", "detail"])
        kpis = self.calculate_kpis(schedule, shortages, [], [], [])
        kpis.update({"engine": "none", "solver_status": reason, "escalation": reason})
        return {"label": OPTION_LABELS.get(option_key, option_key), "schedule": schedule, "shortages": shortages, "kpis": kpis}

    def generate(self, option_key: str = "balanced") -> dict[str, Any]:
        if self.rules.engine_mode == "greedy":
            return self._greedy_generate(option_key)
        return self._milp_generate(option_key)

    def generate_all_options(self, include_custom: bool = False) -> dict[str, dict[str, Any]]:
        keys = ["ot", "skill", "distance", "balanced"]
        if include_custom:
            keys.append("custom")
        return {key: self.generate(key) for key in keys}
