from __future__ import annotations

from pathlib import Path
import re

import pandas as pd
import streamlit as st

from excel_export import export_comparison_xlsx, export_roster_xlsx
from scheduler_engine import DEFAULT_WEIGHTS, RuntimeRules, SiteScheduler
from workbook_parser import load_and_normalize
from workbook_validator import validate_input

APP_DIR = Path(__file__).resolve().parent
TEMPLATE_DIR = APP_DIR / "templates"

st.set_page_config(page_title="FM OT Scheduler — Preset Shift", layout="wide")
st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Noto+Sans+Thai:wght@400;500;600;700;800;900&display=swap');
    :root {
        --it-bg: #0b0f14;
        --it-surface: #111720;
        --it-surface-2: #171d26;
        --it-panel: #202632;
        --it-border: #313a48;
        --it-muted: #9aa4b2;
        --it-text: #f4f7fb;
        --it-accent: #2f80ed;
        --it-accent-2: #56a6ff;
        --it-accent-3: #0f62c9;
        --it-success: #56a6ff;
        --it-warning: #8bbcff;
        --it-danger: #6f9fe8;
    }
    #MainMenu,
    [data-testid="stDeployButton"],
    [data-testid="stStatusWidget"],
    [data-testid="stDecoration"] {
        display: none !important;
    }
    header {
        background: transparent !important;
    }
    html,
    body,
    [data-testid="stAppViewContainer"],
    [class*="css"] {
        background: var(--it-bg);
        color: var(--it-text);
        font-family: "Noto Sans Thai", "Sarabun", "Segoe UI", sans-serif;
        font-feature-settings: "liga" 0;
    }
    button,
    input,
    textarea,
    select,
    [data-testid="stMarkdownContainer"],
    [data-testid="stWidgetLabel"],
    [data-testid="stMetric"],
    [data-testid="stDataFrame"],
    [data-testid="stDataEditor"] {
        font-family: "Noto Sans Thai", "Sarabun", "Segoe UI", sans-serif !important;
    }
    .block-container {
        max-width: 1240px;
        padding-top: 3.5rem;
        padding-bottom: 4rem;
    }
    [data-testid="stSidebar"] {
        background: #20232d;
        border-right: 1px solid var(--it-border);
    }
    [data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p,
    [data-testid="stSidebar"] label {
        color: var(--it-text);
    }
    .it-brand {
        border-bottom: 1px solid rgba(255, 255, 255, 0.12);
        margin: 0 0 1.5rem;
        padding: 0.4rem 0 1.25rem;
    }
    .it-brand__eyebrow {
        color: var(--it-accent-2);
        font-size: 0.78rem;
        font-weight: 700;
        letter-spacing: 0.08em;
        text-transform: uppercase;
    }
    .it-brand__name {
        color: var(--it-text);
        font-size: 1.25rem;
        font-weight: 800;
        margin-top: 0.25rem;
    }
    .it-brand__sub {
        color: var(--it-muted);
        font-size: 0.82rem;
        margin-top: 0.2rem;
    }
    .it-hero {
        border-bottom: 1px solid var(--it-border);
        margin-bottom: 1.35rem;
        padding-bottom: 1.2rem;
    }
    .it-hero__brand {
        color: var(--it-accent-2);
        font-size: 0.8rem;
        font-weight: 800;
        letter-spacing: 0.09em;
        text-transform: uppercase;
    }
    .it-hero__title {
        color: var(--it-text);
        font-size: clamp(2rem, 3.2vw, 3.2rem);
        font-weight: 800;
        letter-spacing: 0;
        line-height: 1.24;
        margin-top: 0.55rem;
    }
    .it-hero__desc {
        color: var(--it-muted);
        font-size: 0.98rem;
        margin-top: 0.65rem;
        max-width: 900px;
    }
    .it-section-title {
        color: var(--it-text);
        font-size: 1.15rem;
        font-weight: 750;
        margin: 1.1rem 0 0.7rem;
    }
    .it-muted {
        color: var(--it-muted);
        font-size: 0.92rem;
    }
    .it-steps {
        display: grid;
        grid-template-columns: repeat(5, minmax(0, 1fr));
        gap: 0.7rem;
        margin: 1rem 0 1.4rem;
    }
    .it-step {
        background: var(--it-surface);
        border: 1px solid var(--it-border);
        border-radius: 8px;
        min-height: 6.4rem;
        padding: 0.9rem;
    }
    .it-step--active {
        border-color: var(--it-accent);
        box-shadow: 0 0 0 1px rgba(47, 128, 237, 0.22);
    }
    .it-step--done {
        border-color: rgba(86, 166, 255, 0.62);
        background: rgba(47, 128, 237, 0.12);
    }
    .it-step__number {
        color: var(--it-accent-2);
        font-size: 0.72rem;
        font-weight: 850;
        letter-spacing: 0.08em;
        text-transform: uppercase;
    }
    .it-step__title {
        color: var(--it-text);
        font-size: 0.95rem;
        font-weight: 800;
        line-height: 1.35;
        margin-top: 0.35rem;
    }
    .it-step__desc {
        color: var(--it-muted);
        font-size: 0.78rem;
        line-height: 1.45;
        margin-top: 0.35rem;
    }
    .it-action-panel {
        background: linear-gradient(180deg, rgba(47, 128, 237, 0.16), rgba(15, 98, 201, 0.08));
        border: 1px solid rgba(47, 128, 237, 0.32);
        border-radius: 8px;
        margin: 0.8rem 0 1rem;
        padding: 1rem;
    }
    .it-action-panel__title {
        color: var(--it-text);
        font-size: 1rem;
        font-weight: 800;
    }
    .it-action-panel__body {
        color: var(--it-muted);
        font-size: 0.86rem;
        margin-top: 0.25rem;
    }
    @media (max-width: 980px) {
        .it-steps {
            grid-template-columns: repeat(2, minmax(0, 1fr));
        }
    }
    @media (max-width: 620px) {
        .it-steps {
            grid-template-columns: 1fr;
        }
    }
    div[data-testid="stExpander"] {
        background: var(--it-surface);
        border: 1px solid var(--it-border);
        border-radius: 8px;
        overflow: hidden;
    }
    div[data-testid="stExpander"] summary {
        font-weight: 700;
    }
    [data-testid="stFileUploader"] section {
        background: var(--it-panel);
        border: 1px dashed #475466;
        border-radius: 8px;
    }
    .stButton > button,
    .stDownloadButton > button {
        border-radius: 8px;
        border: 1px solid #475466;
        font-weight: 750;
        min-height: 2.6rem;
    }
    .stButton > button[kind="primary"] {
        background: linear-gradient(90deg, var(--it-accent), var(--it-accent-2));
        border: 0;
        color: white;
    }
    [data-testid="stMetric"] {
        background: var(--it-surface);
        border: 1px solid var(--it-border);
        border-radius: 8px;
        padding: 1rem;
    }
    [data-testid="stMetricLabel"] {
        color: var(--it-muted);
        font-weight: 700;
    }
    [data-testid="stTabs"] button {
        border-radius: 0;
        font-weight: 700;
    }
    [data-testid="stAlert"] {
        background: rgba(47, 128, 237, 0.12) !important;
        border-radius: 8px;
        border: 1px solid rgba(86, 166, 255, 0.32);
        color: var(--it-text) !important;
    }
    [data-testid="stAlert"] svg {
        fill: var(--it-accent-2) !important;
        color: var(--it-accent-2) !important;
    }
    [data-testid="stAlert"] [data-testid="stMarkdownContainer"] {
        color: var(--it-text) !important;
    }
    div[data-baseweb="input"],
    div[data-baseweb="select"] > div,
    textarea,
    input {
        border-radius: 8px !important;
    }
    div[data-testid="stDataFrame"],
    div[data-testid="stDataEditor"] {
        border: 1px solid var(--it-border);
        border-radius: 8px;
        overflow: hidden;
    }
    </style>
    """,
    unsafe_allow_html=True,
)
st.markdown(
    """
    <div class="it-hero">
        <div class="it-hero__brand">Innovation Technology</div>
        <div class="it-hero__title">ระบบช่วยจัดตารางเวรและวางแผน OT</div>
        <div class="it-hero__desc">
            ระบบจัดตารางเวรระดับองค์กร รองรับ preset shift, สรุปกำลังคนตาม TOR,
            การวางแผน OT และรายงาน Excel สำหรับตรวจสอบก่อนใช้งานจริง
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)


def init_state_data(data):
    for key, value in data.items():
        st.session_state[f"data_{key}"] = value.copy() if hasattr(value, "copy") else value


def clear_state_data():
    for key in list(st.session_state.keys()):
        if key.startswith("data_"):
            st.session_state.pop(key, None)
    st.session_state.pop("options", None)
    st.session_state.pop("selected_label", None)


def current_data_from_state():
    keys = [
        "employees", "presets", "segments", "tor", "employee_skills", "skill_requirements",
        "staff_requests", "site_requests", "distances", "holidays", "level_requirements",
        "skills_master", "ot_rights", "preset_eligibility", "settings",
    ]
    return {key: st.session_state.get(f"data_{key}", pd.DataFrame() if key != "settings" else {}) for key in keys}




def current_coverage_options():
    segments = st.session_state.get("data_segments", pd.DataFrame())
    if segments is None or len(segments) == 0 or "coverage_code" not in segments:
        return []
    mask = segments.get("counts_for_coverage", pd.Series(True, index=segments.index)).astype(bool)
    values = segments.loc[mask, "coverage_code"].dropna().astype(str).str.strip()
    values = [
        value for value in values[values.ne("")].drop_duplicates().tolist()
        if re.fullmatch(r"(?:[ชบดท]\d+(?:-\d+)?|H\d{2})", value)
    ]

    def sort_key(value):
        order = {"ช": 0, "บ": 1, "ด": 2, "ท": 3, "H": 4}
        return order.get(value[0], 9), tuple(int(x) for x in re.findall(r"\d+", value)), value

    return sorted(values, key=sort_key)


def render_workflow_steps(active: int, completed: set[int] | None = None) -> None:
    completed = completed or set()
    steps = [
        ("อัปโหลดไฟล์", "เลือกไฟล์ Excel จาก Template v6.2"),
        ("ตรวจสอบข้อมูล", "ตรวจความครบถ้วนก่อนประมวลผล"),
        ("ตั้งค่าการจัดตาราง", "กำหนดเงื่อนไขและน้ำหนักแผน"),
        ("สร้างตัวเลือก", "ประมวลผลและเปรียบเทียบตาราง"),
        ("ดาวน์โหลดรายงาน", "ส่งออกตารางเวรและรายงานเปรียบเทียบ"),
    ]
    cards = []
    for index, (title, desc) in enumerate(steps, start=1):
        state_class = " it-step--done" if index in completed else " it-step--active" if index == active else ""
        cards.append(
            f'<div class="it-step{state_class}">'
            f'<div class="it-step__number">Step {index}</div>'
            f'<div class="it-step__title">{title}</div>'
            f'<div class="it-step__desc">{desc}</div>'
            f'</div>'
        )
    st.markdown(f'<div class="it-steps">{"".join(cards)}</div>', unsafe_allow_html=True)


def template_downloads():
    files = [
        "FM_Input_Template_Preset.xlsx",
        "FM_Dummy_Siam_Preset.xlsx",
        "FM_Test_Shortage_Preset.xlsx",
        "FM_Test_SkillGap_Preset.xlsx",
        "FM_Test_FixedOT_Preset.xlsx",
        "FM_Test_Holiday_Preset.xlsx",
        "FM_Test_RestRule_Preset.xlsx",
    ]
    columns = st.columns(3)
    for idx, filename in enumerate(files):
        path = TEMPLATE_DIR / filename
        if path.exists():
            columns[idx % 3].download_button(
                filename, path.read_bytes(), file_name=filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"download_template_{filename}",
            )


with st.sidebar:
    st.markdown(
        """
        <div class="it-brand">
            <div class="it-brand__eyebrow">Innovation Technology</div>
            <div class="it-brand__name">FM OT Scheduler</div>
            <div class="it-brand__sub">Workforce planning console</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.header("รอบการจัดตาราง")
    project_name = st.text_input("ชื่อโครงการ / ไซต์", "SiamOne")
    year_be = st.number_input("ปี พ.ศ.", 2567, 2590, 2569)
    month = st.selectbox("เดือน", list(range(1, 13)), index=7)
    year_ad = int(year_be) - 543 if int(year_be) > 2400 else int(year_be)

with st.expander("Template และไฟล์ทดสอบ", expanded=False):
    template_downloads()

has_data = "data_employees" in st.session_state
has_options = "options" in st.session_state
completed_steps = set()
if has_data:
    completed_steps.update({1, 2, 3})
if has_options:
    completed_steps.update({4})
active_step = 5 if has_options else 4 if has_data else 1
render_workflow_steps(active_step, completed_steps)

st.markdown('<div class="it-section-title">1. อัปโหลดไฟล์ Excel จาก Template v6.2</div>', unsafe_allow_html=True)
st.markdown(
    """
    <div class="it-action-panel">
        <div class="it-action-panel__title">ระบบจะนำเข้าไฟล์อัตโนมัติหลังเลือกไฟล์</div>
        <div class="it-action-panel__body">
            เลือกไฟล์ .xlsx จาก Template v6.2 แล้วระบบจะตรวจและเตรียมข้อมูลให้ทันที
            โดยไม่ต้องกดปุ่มโหลดข้อมูลเพิ่มเติม
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)
uploaded = st.file_uploader("เลือกไฟล์ Excel", type=["xlsx"], label_visibility="collapsed")
if uploaded:
    uploaded_key = f"{uploaded.name}:{getattr(uploaded, 'size', 0)}"
    should_load = st.session_state.get("loaded_workbook_key") != uploaded_key
else:
    should_load = False

if uploaded and should_load:
    try:
        with st.spinner("กำลังนำเข้าและตรวจข้อมูลจากไฟล์..."):
            uploaded.seek(0)
            data = load_and_normalize(uploaded)
        init_state_data(data)
        st.session_state["loaded_workbook_key"] = uploaded_key
        st.session_state.pop("options", None)
        st.info("นำเข้าไฟล์และจัดรูปแบบข้อมูลสำเร็จ")
    except Exception as exc:
        clear_state_data()
        st.session_state.pop("loaded_workbook_key", None)
        st.error("ไม่สามารถโหลดไฟล์ได้")
        st.exception(exc)
elif uploaded and has_data:
    st.info("ไฟล์นี้ถูกนำเข้าและพร้อมใช้งานแล้ว")

if "data_employees" not in st.session_state:
    st.info("กรุณาอัปโหลด Template v6.2 หรือเลือกไฟล์ตัวอย่างจากส่วน Template ด้านบน")
    st.stop()

tabs = st.tabs([
    "ตรวจสอบข้อมูล", "เลือกและแก้ Preset", "แก้ข้อมูลไซต์", "ตั้งค่า", "สร้างและเปรียบเทียบ", "ดาวน์โหลด",
])

with tabs[0]:
    data = current_data_from_state()
    report = validate_input(data)
    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("พนักงาน", len(data["employees"]))
    c2.metric("Preset ทั้งหมด", len(data["presets"]))
    c3.metric("Preset ใช้ในไซต์", int(data["presets"].get("use_in_site", pd.Series(dtype=bool)).sum()))
    c4.metric("ช่วงเวลา", len(data["segments"]))
    c5.metric("TOR", len(data["tor"]))
    if report["errors"]:
        st.error("พบปัญหาที่ต้องแก้")
        for message in report["errors"]:
            st.write(f"- {message}")
    else:
        st.info("ข้อมูลหลักพร้อมสร้างตาราง")
    if report["warnings"]:
        st.info("ข้อควรตรวจสอบ")
        for message in report["warnings"]:
            st.write(f"- {message}")

with tabs[1]:
    presets = st.session_state["data_presets"].copy()
    st.markdown('<div class="it-section-title">เลือก Corporate Preset ที่ใช้ในไซต์</div>', unsafe_allow_html=True)
    search = st.text_input("ค้นหารหัสหรือชื่อกะ", "")
    available = presets
    if search:
        mask = (
            available["preset_code"].astype(str).str.contains(search, case=False, na=False)
            | available["thai_name"].astype(str).str.contains(search, case=False, na=False)
        )
        available = available[mask]
    current_selected = presets[presets["use_in_site"]]["preset_code"].astype(str).tolist()
    selected = st.multiselect(
        "Preset ที่เปิดใช้ในไซต์",
        options=available["preset_code"].astype(str).tolist(),
        default=[code for code in current_selected if code in set(available["preset_code"].astype(str))],
        help="เลือกเฉพาะกะที่ไซต์ใช้จริงเพื่อให้ optimization เร็วและตรวจสอบง่าย",
    )
    if st.button("บันทึกรายการ preset ที่ใช้"):
        presets["use_in_site"] = presets["preset_code"].astype(str).isin(selected)
        st.session_state["data_presets"] = presets
        st.info("บันทึกรายการ preset แล้ว")

    selected_codes = st.session_state["data_presets"][st.session_state["data_presets"]["use_in_site"]]["preset_code"].astype(str).tolist()
    st.markdown('<div class="it-section-title">แก้ไขข้อมูล Preset ที่เลือก</div>', unsafe_allow_html=True)
    selected_master = st.session_state["data_presets"][st.session_state["data_presets"]["preset_code"].astype(str).isin(selected_codes)].copy()
    edited_master = st.data_editor(selected_master, num_rows="fixed", use_container_width=True, key="edit_preset_master")
    if st.button("บันทึกข้อมูล preset"):
        base = st.session_state["data_presets"].copy().set_index("preset_code")
        changed = edited_master.copy().set_index("preset_code")
        base.update(changed)
        st.session_state["data_presets"] = base.reset_index()
        st.info("บันทึก preset master แล้ว")

    st.markdown('<div class="it-section-title">ช่วงเวลาปกติ / OT / วันหยุด</div>', unsafe_allow_html=True)
    segment_subset = st.session_state["data_segments"][st.session_state["data_segments"]["preset_code"].astype(str).isin(selected_codes)].copy()
    edited_segments = st.data_editor(segment_subset, num_rows="dynamic", use_container_width=True, key="edit_segments")
    if st.button("บันทึกช่วงเวลาของ preset"):
        untouched = st.session_state["data_segments"][~st.session_state["data_segments"]["preset_code"].astype(str).isin(selected_codes)]
        st.session_state["data_segments"] = pd.concat([untouched, edited_segments], ignore_index=True)
        st.info("บันทึกช่วงเวลาแล้ว")

with tabs[2]:
    st.markdown('<div class="it-section-title">แก้ไขข้อมูลไซต์</div>', unsafe_allow_html=True)
    subtabs = st.tabs([
        "พนักงาน", "TOR", "ทักษะพนักงาน", "ทักษะตาม TOR", "คำขอพนักงาน", "คำขอไซต์",
        "ระยะทาง", "วันหยุด", "ระดับช่าง", "สิทธิ์ OT", "สิทธิ์ใช้กะ",
    ])
    keys = [
        "employees", "tor", "employee_skills", "skill_requirements", "staff_requests", "site_requests",
        "distances", "holidays", "level_requirements", "ot_rights", "preset_eligibility",
    ]
    coverage_options = current_coverage_options()
    for tab, key in zip(subtabs, keys):
        with tab:
            column_config = None
            if key in {"tor", "skill_requirements"} and coverage_options:
                column_config = {
                    "coverage_code": st.column_config.SelectboxColumn(
                        "รหัส coverage",
                        options=coverage_options,
                        help="เลือกจากรหัส coverage ที่มีอยู่ในช่วงเวลาของ preset",
                    )
                }
            st.session_state[f"data_{key}"] = st.data_editor(
                st.session_state.get(f"data_{key}", pd.DataFrame()),
                num_rows="dynamic", use_container_width=True, key=f"edit_{key}",
                column_config=column_config,
            )

with tabs[3]:
    st.markdown('<div class="it-section-title">กติกาการจัดตาราง</div>', unsafe_allow_html=True)
    c1, c2, c3 = st.columns(3)
    max_consecutive = c1.number_input("ทำงานติดกันสูงสุด", 1, 14, 6)
    min_rest = c2.number_input("พักขั้นต่ำระหว่างกะ (ชม.)", 0.0, 24.0, 8.0, 0.5)
    monthly_regular = c3.number_input("ชั่วโมงปกติสูงสุดต่อเดือน", 0.0, 300.0, 176.0, 1.0)
    c4, c5, c6 = st.columns(3)
    relax_skill = c4.checkbox("อนุญาตขาดทักษะโดยมีค่าปรับ", True)
    relax_level = c5.checkbox("อนุญาตขาดระดับช่างโดยมีค่าปรับ", True)
    relax_leave = c6.checkbox("อนุญาตฝ่าฝืนคำขอหยุด", False)
    c7, c8, c9 = st.columns(3)
    allow_unverified = c7.checkbox("อนุญาต preset ที่ยังไม่ยืนยัน", False)
    allow_noneligible = c8.checkbox("อนุญาตผู้ไม่มีสิทธิ์ OT ใช้กะที่มี OT", False)
    allow_project_mismatch = c9.checkbox("อนุญาตใช้กะเฉพาะโครงการข้ามไซต์", False)
    engine_mode = st.radio(
        "Engine", ["milp", "greedy"], horizontal=True,
        format_func=lambda value: "MILP optimizer (แนะนำ)" if value == "milp" else "Greedy fallback",
    )

    st.markdown('<div class="it-section-title">น้ำหนักแผน Custom</div>', unsafe_allow_html=True)
    w1, w2, w3, w4, w5 = st.columns(5)
    custom_ot = w1.slider("ลดค่า OT", 0, 20, 8)
    custom_skill = w2.slider("ทักษะ", 0, 20, 9)
    custom_distance = w3.slider("ระยะทาง", 0, 20, 6)
    custom_pref = w4.slider("คำขอ", 0, 20, 4)
    custom_overstaff = w5.slider("ลดคนเกิน TOR", 0, 20, 5)
    include_custom = st.checkbox("สร้างแผน Custom เพิ่ม", True)

    st.session_state["runtime_rules"] = RuntimeRules(
        max_consecutive_days=int(max_consecutive), min_rest_hours=float(min_rest),
        monthly_regular_hour_limit=float(monthly_regular), relax_skill_allowed=bool(relax_skill),
        relax_level_allowed=bool(relax_level), relax_leave_request_allowed=bool(relax_leave),
        allow_unverified_presets=bool(allow_unverified), allow_noneligible_ot=bool(allow_noneligible),
        allow_project_mismatch=bool(allow_project_mismatch), engine_mode=engine_mode,
    )
    custom_weights = {key: value.copy() for key, value in DEFAULT_WEIGHTS.items()}
    custom_weights["custom"] = {
        "ot": custom_ot, "skill": custom_skill, "distance": custom_distance,
        "preference": custom_pref, "overstaff": custom_overstaff, "workload": 3,
    }
    st.session_state["weights"] = custom_weights
    st.session_state["include_custom"] = include_custom

with tabs[4]:
    st.markdown('<div class="it-section-title">สร้างและเปรียบเทียบตัวเลือก</div>', unsafe_allow_html=True)
    report = validate_input(current_data_from_state())
    ready_to_build = not report["errors"]
    render_workflow_steps(4 if "options" not in st.session_state else 5, {1, 2, 3} | ({4} if "options" in st.session_state else set()))
    st.markdown(
        f"""
        <div class="it-action-panel">
            <div class="it-action-panel__title">ขั้นตอนการสร้างตาราง</div>
            <div class="it-action-panel__body">
                {"ข้อมูลพร้อมประมวลผล สามารถกดสร้างตารางเพื่อเปรียบเทียบตัวเลือกได้"
                if ready_to_build else "ยังมีข้อมูลที่ต้องแก้ไข กรุณากลับไปที่แท็บตรวจสอบข้อมูลก่อนสร้างตาราง"}
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    if st.button("สร้างและเปรียบเทียบตาราง", type="primary", disabled=not ready_to_build):
        data = current_data_from_state()
        report = validate_input(data)
        if report["errors"]:
            st.error("กรุณาแก้ปัญหาข้อมูลก่อน")
            for message in report["errors"]:
                st.write(f"- {message}")
        else:
            with st.spinner("กำลังประมวลผลและสร้างตัวเลือกตาราง..."):
                engine = SiteScheduler(
                    data, int(year_ad), int(month),
                    weights=st.session_state.get("weights", DEFAULT_WEIGHTS),
                    rules=st.session_state.get("runtime_rules", RuntimeRules()),
                )
                st.session_state["options"] = engine.generate_all_options(
                    include_custom=st.session_state.get("include_custom", False)
                )
            st.info("สร้างตารางสำเร็จ")

    if "options" in st.session_state:
        options = st.session_state["options"]
        st.markdown('<div class="it-section-title">2. ผลการเปรียบเทียบตัวเลือก</div>', unsafe_allow_html=True)
        rows = []
        for result in options.values():
            k = result["kpis"]
            rows.append({
                "ตัวเลือก": result["label"], "Coverage (%)": k["coverage_pct"],
                "Skill (%)": k["skill_coverage_pct"], "Level (%)": k["level_coverage_pct"],
                "ขาด": k["shortage_units"], "เกิน TOR": k["overstaff_units"],
                "OT (ชม.)": k["ot_hours"], "Holiday (ชม.)": k["holiday_hours"],
                "ค่า OT/วันหยุด": k["ot_cost"], "Engine": k.get("engine"), "Solver": k.get("solver_status"),
            })
        st.dataframe(pd.DataFrame(rows), use_container_width=True)
        st.markdown('<div class="it-section-title">3. เลือกตารางสำหรับตรวจสอบ</div>', unsafe_allow_html=True)
        label_to_key = {result["label"]: key for key, result in options.items()}
        selected_label = st.selectbox("เลือกตาราง", list(label_to_key))
        selected_result = options[label_to_key[selected_label]]
        st.session_state["selected_label"] = selected_label
        k = selected_result["kpis"]
        st.markdown('<div class="it-section-title">4. สรุปผลตารางที่เลือก</div>', unsafe_allow_html=True)
        c1, c2, c3, c4, c5 = st.columns(5)
        c1.metric("Coverage", f"{k['coverage_pct']}%")
        c2.metric("Skill", f"{k['skill_coverage_pct']}%")
        c3.metric("OT", f"{k['ot_hours']} ชม.")
        c4.metric("Holiday", f"{k['holiday_hours']} ชม.")
        c5.metric("ค่า OT/วันหยุด", f"{k['ot_cost']:,.2f} บาท")
        if len(selected_result["shortages"]):
            st.info("รายการขาด / ผ่อนปรน / เกิน TOR")
            st.dataframe(selected_result["shortages"], use_container_width=True)
        with st.expander("ดูข้อมูลตารางแบบละเอียด"):
            st.dataframe(selected_result["schedule"], use_container_width=True)

with tabs[5]:
    if "options" not in st.session_state:
        st.info("กรุณาสร้างตารางก่อน")
    else:
        options = st.session_state["options"]
        label_to_key = {result["label"]: key for key, result in options.items()}
        selected_label = st.session_state.get("selected_label", next(iter(label_to_key)))
        selected_result = options[label_to_key[selected_label]]
        data_for_export = current_data_from_state()
        roster_bytes = export_roster_xlsx(
            selected_result["schedule"], selected_result["kpis"], project_name, selected_result["label"],
            tor=data_for_export.get("tor"), segments=data_for_export.get("segments"), holidays=data_for_export.get("holidays"),
        )
        st.download_button(
            "ดาวน์โหลดตารางเวร", roster_bytes, file_name=f"ตารางเวร_{project_name}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        comparison_bytes = export_comparison_xlsx(options)
        st.download_button(
            "ดาวน์โหลดรายงานเปรียบเทียบ", comparison_bytes,
            file_name=f"เปรียบเทียบตัวเลือก_{project_name}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
