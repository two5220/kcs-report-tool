# -*- coding: utf-8 -*-
"""
프로젝트명: 딸깍 기록지
제작자: D
슬로건: 당신의 손목은 소중하니깐..
버전: v6.5.0 (상단 업체명/참고 성적서번호 양식 대응, 사이트명 변경, M 소수점·T 채널·호퍼 기기번호 수정 및 성능 최적화)
"""

from copy import copy
import io
import os
import re
import openpyxl
from openpyxl.styles import Alignment, Border, Side
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="딸깍 기록지",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ==============================================================================
# [UI/UX 디자인 시스템] 엔터프라이즈 SaaS 인터페이스 & 모바일 반응형 CSS
# ==============================================================================
st.markdown(
    """
    <style>
    @import url('https://cdn.jsdelivr.net/gh/orioncactus/pretendard/dist/web/static/pretendard.css');

    :root {
        --bg-main: #F8FAFC;
        --card-bg: #FFFFFF;
        --text-primary: #0F172A;
        --text-secondary: #475569;
        --text-muted: #94A3B8;
        --border-color: #E2E8F0;
        --accent-primary: #2563EB;
        --accent-secondary: #4F46E5;
        --shadow-sm: 0 1px 3px rgba(15, 23, 42, 0.04), 0 1px 2px rgba(15, 23, 42, 0.02);
        --shadow-md: 0 10px 25px -5px rgba(15, 23, 42, 0.05), 0 8px 10px -6px rgba(15, 23, 42, 0.02);
    }

    html, body, [class*="css"], div:not([data-testid="stIconMaterial"]) {
        font-family: 'Pretendard', -apple-system, BlinkMacSystemFont, system-ui, Roboto, sans-serif;
        box-sizing: border-box;
    }

    .stApp {
        background-color: var(--bg-main);
        background-image:
            radial-gradient(at 0% 0%, rgba(37, 99, 235, 0.06) 0px, transparent 45%),
            radial-gradient(at 100% 0%, rgba(79, 70, 229, 0.06) 0px, transparent 45%),
            radial-gradient(at 50% 100%, rgba(16, 185, 129, 0.04) 0px, transparent 50%);
        background-attachment: fixed;
    }

    .block-container {
        max-width: 1180px !important;
        padding-top: 2.2rem !important;
        padding-bottom: 4rem !important;
        padding-left: 1.5rem !important;
        padding-right: 1.5rem !important;
    }

    /* 상단 히어로 배너 */
    .hero-card {
        background: linear-gradient(135deg, #0F172A 0%, #1E293B 100%);
        border-radius: 22px;
        padding: 2rem 2.2rem;
        color: #FFFFFF;
        box-shadow: 0 12px 30px -8px rgba(15, 23, 42, 0.22);
        margin-bottom: 1.6rem;
        position: relative;
        overflow: hidden;
        border: 1px solid rgba(255, 255, 255, 0.08);
    }
    .hero-card::after {
        content: "";
        position: absolute;
        top: -50%;
        right: -10%;
        width: 360px;
        height: 360px;
        background: radial-gradient(circle, rgba(59, 130, 246, 0.22) 0%, transparent 70%);
        pointer-events: none;
    }
    .hero-title {
        font-size: clamp(2.1rem, 4.5vw, 3.1rem);
        font-weight: 900;
        line-height: 1.15;
        color: #FFFFFF;
        letter-spacing: -0.03em;
        margin-bottom: 0.55rem;
    }
    .hero-title-accent {
        background: linear-gradient(90deg, #60A5FA 0%, #A7F3D0 100%);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
    }
    .hero-desc {
        font-size: clamp(0.88rem, 1.5vw, 0.98rem);
        color: #CBD5E1;
        line-height: 1.6;
        font-weight: 400;
        margin-bottom: 1.25rem;
    }
    .hero-desc b {
        color: #F8FAFC;
        font-weight: 700;
    }

    /* 기기 분류 배지 */
    .badge-wrap {
        display: flex;
        flex-wrap: wrap;
        gap: 8px;
    }
    .chip {
        display: inline-flex;
        align-items: center;
        padding: 0.38rem 0.85rem;
        border-radius: 10px;
        font-size: 0.82rem;
        font-weight: 600;
        backdrop-filter: blur(6px);
        transition: transform 0.15s ease;
    }
    .chip:hover {
        transform: translateY(-1px);
    }
    .chip-code {
        font-weight: 800;
        margin-right: 6px;
        padding: 1px 6px;
        border-radius: 6px;
        font-size: 0.75rem;
    }
    .chip-f { color: #FFEDD5; background: rgba(234, 88, 12, 0.2); border: 1px solid rgba(251, 146, 60, 0.35); }
    .chip-f .chip-code { background: rgba(234, 88, 12, 0.45); color: #FFF7ED; }
    .chip-m { color: #E0E7FF; background: rgba(79, 70, 229, 0.22); border: 1px solid rgba(129, 140, 248, 0.35); }
    .chip-m .chip-code { background: rgba(79, 70, 229, 0.45); color: #EEF2FF; }
    .chip-t { color: #FCE7F3; background: rgba(219, 39, 119, 0.2); border: 1px solid rgba(244, 114, 182, 0.35); }
    .chip-t .chip-code { background: rgba(219, 39, 119, 0.45); color: #FDF2F8; }
    .chip-p { color: #D1FAE5; background: rgba(5, 150, 105, 0.2); border: 1px solid rgba(52, 211, 153, 0.35); }
    .chip-p .chip-code { background: rgba(5, 150, 105, 0.45); color: #ECFDF5; }

    /* 섹션 타이틀 헤더 */
    .section-header {
        display: flex;
        align-items: center;
        justify-content: space-between;
        margin-bottom: 0.75rem;
    }
    .section-title {
        font-size: 1.05rem;
        font-weight: 800;
        color: var(--text-primary);
        display: flex;
        align-items: center;
        gap: 8px;
        letter-spacing: -0.02em;
    }
    .section-pill {
        font-size: 0.76rem;
        font-weight: 700;
        color: var(--accent-primary);
        background: #EFF6FF;
        border: 1px solid #BFDBFE;
        padding: 0.2rem 0.65rem;
        border-radius: 9999px;
    }

    /* Streamlit 기본 Border 컨테이너 모던 카드화 */
    div[data-testid="stVerticalBlockBorderWrapper"] {
        background: var(--card-bg) !important;
        border: 1px solid var(--border-color) !important;
        border-radius: 18px !important;
        padding: 1.35rem 1.4rem !important;
        box-shadow: var(--shadow-md) !important;
    }

    /* ----------------------------------------------------
       파일 업로더 드롭존 & 3열 리스트 커스텀 
       ---------------------------------------------------- */
    div[data-testid="stFileUploader"] {
        width: 100% !important;
        margin-top: 0 !important;
        margin-bottom: 0.85rem !important;
    }
    div[data-testid="stFileUploader"] > label {
        display: none !important;
    }
    
    div[data-testid="stFileUploader"]:has(ul[data-testid="stUploadedFileList"]) section {
        display: none !important;
    }

    div[data-testid="stFileUploader"] section {
        position: relative !important;
        padding: 2.8rem 1.4rem 1.6rem 1.4rem !important;
        border: 2px dashed #94A3B8 !important;
        border-radius: 16px !important;
        background: #F8FAFC !important;
        transition: all 0.2s ease !important;
    }
    div[data-testid="stFileUploader"] section::before {
        content: "📂 교정 성적서(.xlsx, .xlsm)를 이곳에 끌어다 놓거나 선택하세요";
        position: absolute;
        top: 16px;
        left: 12px;
        right: 12px;
        text-align: center;
        font-size: 0.96rem;
        font-weight: 800;
        color: #1E293B;
        letter-spacing: -0.02em;
        pointer-events: none;
    }
    div[data-testid="stFileUploader"] section:hover {
        border-color: var(--accent-primary) !important;
        background: #EFF6FF !important;
    }
    div[data-testid="stFileUploader"] button {
        border-radius: 10px !important;
        font-size: 0.88rem !important;
        font-weight: 700 !important;
    }

    /* 3열 그리드 레이아웃 설정 */
    ul[data-testid="stUploadedFileList"] {
        display: grid !important;
        grid-template-columns: repeat(3, 1fr) !important;
        gap: 0.6rem !important;
        padding: 0.5rem 0 !important;
        counter-reset: file-counter;
    }
    
    li[data-testid="stUploadedFile"] {
        width: 100% !important;
        background: #FFFFFF !important;
        border: 1px solid #E2E8F0 !important;
        border-radius: 10px !important;
        padding: 0.4rem 0.5rem !important;
        box-shadow: 0 1px 2px rgba(0,0,0,0.03) !important;
        position: relative;
        counter-increment: file-counter;
    }
    
    li[data-testid="stUploadedFile"]::before {
        content: counter(file-counter);
        position: absolute;
        left: -6px;
        top: -6px;
        background: #10B981;
        color: #FFFFFF;
        font-size: 0.65rem;
        font-weight: 900;
        width: 1.3rem;
        height: 1.3rem;
        border-radius: 50%;
        display: flex;
        align-items: center;
        justify-content: center;
        z-index: 10;
        box-shadow: 0 2px 4px rgba(16, 185, 129, 0.3);
    }
    
    div[data-testid="stUploadedFile"] svg {
        color: #10B981 !important;
        width: 1.5rem !important;
        height: 1.5rem !important;
        margin-right: 0.3rem !important;
    }
    
    div[data-testid="stUploadedFile"] small {
        display: none !important;
    }
    
    div[data-testid="stUploadedFile"] .stMarkdown {
        overflow: hidden !important;
        text-overflow: ellipsis !important;
        white-space: nowrap !important;
        max-width: 85% !important;
        font-size: 0.85rem !important;
        font-weight: 600 !important;
    }
    
    button[data-testid="stUploadedFileDelete"] {
        transform: scale(1.5) !important;
        margin-right: 0.2rem !important;
        color: #EF4444 !important;
        background: transparent !important;
    }
    button[data-testid="stUploadedFileDelete"]:hover {
        color: #DC2626 !important;
    }

    .opt-row {
        display: flex;
        align-items: center;
        gap: 12px;
        padding: 0.35rem 0;
    }
    .opt-icon-box {
        width: 40px;
        height: 40px;
        background: #F8FAFC;
        border: 1px solid #E2E8F0;
        border-radius: 11px;
        display: flex;
        align-items: center;
        justify-content: center;
        font-size: 1.15rem;
        flex-shrink: 0;
    }
    .opt-main-lbl {
        font-size: 0.94rem;
        font-weight: 700;
        color: var(--text-primary);
        line-height: 1.25;
    }
    .opt-sub-lbl {
        font-size: 0.77rem;
        color: #64748B;
        margin-top: 2px;
    }
    .opt-divider {
        height: 1px;
        background: #F1F5F9;
        margin: 0.5rem 0;
    }

    div[data-testid="stRadio"] {
        margin-bottom: -0.6rem !important;
    }
    div[data-testid="stRadio"] > div {
        gap: 0.4rem !important;
        margin-top: 0 !important;
    }
    div[data-testid="stRadio"] label {
        background: #F8FAFC;
        border: 1px solid #E2E8F0;
        padding: 0.4rem 0.8rem !important;
        border-radius: 10px;
        font-weight: 700 !important;
        font-size: 0.86rem !important;
        transition: all 0.15s ease;
    }
    div[data-testid="stRadio"] label:hover {
        border-color: var(--accent-primary);
        background: #EFF6FF;
    }

    .info-callout {
        background: #F0F9FF;
        border: 1px solid #BAE6FD;
        border-radius: 12px;
        padding: 0.8rem 1rem;
        margin-top: 0.9rem;
        font-size: 0.8rem;
        color: #0369A1;
        line-height: 1.5;
        display: flex;
        gap: 8px;
        align-items: flex-start;
    }

    div.action-btn-del button {
        height: 50px !important;
        border: 1px solid #CBD5E1 !important;
        background: #FFFFFF !important;
        color: #475569 !important;
        font-size: 0.9rem !important;
        font-weight: 700 !important;
        border-radius: 12px !important;
        transition: all 0.2s ease !important;
    }
    div.action-btn-del button:hover {
        color: #DC2626 !important;
        background: #FEF2F2 !important;
        border-color: #FCA5A5 !important;
    }

    div.action-btn-run button {
        height: 50px !important;
        font-size: 0.95rem !important;
        font-weight: 700 !important;
        border-radius: 12px !important;
        transition: all 0.2s ease !important;
    }
    div.action-btn-run button:disabled {
        background-color: #F8FAFC !important;
        color: #94A3B8 !important;
        border: 1px solid #E2E8F0 !important;
        cursor: not-allowed !important;
        opacity: 0.85 !important;
        box-shadow: none !important;
    }

    div[data-testid="stDownloadButton"] button {
        height: 54px !important;
        border-radius: 14px !important;
        font-size: 1.05rem !important;
        font-weight: 800 !important;
        background: linear-gradient(135deg, #2563EB 0%, #4F46E5 100%) !important;
        color: #FFFFFF !important;
        border: none !important;
        box-shadow: 0 8px 20px -4px rgba(37, 99, 235, 0.38) !important;
        transition: all 0.2s ease !important;
    }
    div[data-testid="stDownloadButton"] button:hover {
        transform: translateY(-1px) !important;
        box-shadow: 0 12px 24px -4px rgba(37, 99, 235, 0.48) !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# ==============================================================================
# [백엔드 유틸리티, 정규식 사전 컴파일 및 스타일 상수]
# ==============================================================================

if "uploader_key" not in st.session_state:
    st.session_state["uploader_key"] = 0

if "sort_enabled" not in st.session_state:
    st.session_state["sort_enabled"] = False

PT_ROW_OFFSETS = [0, 1, 2, 4, 5, 6, 7, 8, 10, 11]

# OpenPyXL 스타일 상수화 (반복 생성 방지)
ALIGN_LEFT_CENTER = Alignment(horizontal="left", vertical="center")
ALIGN_LEFT_SHRINK = Alignment(horizontal="left", vertical="center", shrink_to_fit=True)
ALIGN_RIGHT_SHRINK = Alignment(horizontal="right", vertical="center", shrink_to_fit=True)
ALIGN_CENTER = Alignment(horizontal="center", vertical="center")
ALIGN_CENTER_WRAP = Alignment(horizontal="center", vertical="center", wrap_text=True)

THIN_SIDE = Side(style="thin")
BORDER_CLIENT_LEFT = Border(left=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_CLIENT_MID = Border(top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_CLIENT_RIGHT = Border(right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

# 정규식 사전 컴파일 (대량 파일 처리 최적화)
RE_INVISIBLE_CHARS = re.compile(r"[\u3164\u200b\u200c\u200d\ufeff\xa0]")
RE_SET_COUNT = re.compile(r"(\d+)\s*조")
RE_SET_PARENS = re.compile(r"\(\d+\s*조\)")
RE_TYPE_SUFFIX = re.compile(r"\s+[tT]ype")
RE_OPEN_PAREN_SPACE = re.compile(r"\(\s+")
RE_CLOSE_PAREN_SPACE = re.compile(r"\s+\)")
RE_DIGIT_SPACE = re.compile(r"(?<=\d)\s+(?=\d)")
RE_THOUSAND_COMMA = re.compile(r"(\d+),(\d{3})(?!\d)")
RE_NUMBERS = re.compile(r"([\d\.]+)")
RE_WEIGHT_UNITS = re.compile(r"(kg|g|mg|t)")
RE_SORT_KEY = re.compile(r"-(\d{5})-(\d{3})")
RE_CERT_NO = re.compile(r"([A-Za-z]\d{2}-\d+-\d+)")
RE_CERT_REF = re.compile(r"[A-Za-z](\d{2}-\d+)")
RE_SHEET_IDX = re.compile(r"\((\d+)\)")
RE_UNIT_PARENS = re.compile(r"\(([A-Za-z]+)\)")
RE_NUMBERED_DOT = re.compile(r"^\d+\.$")
RE_RESOLUTION = re.compile(r"분해능\s*:\s*([\d\.]+\s*[A-Za-z]*)")
RE_TEMP_CAL = re.compile(r"온도\s*교정\s*[\(（](.*)")
RE_CH_LABEL = re.compile(r"[\(（](.*?CH\s*\d+.*?)[\)）]", re.IGNORECASE)
RE_INDIV_SERIAL = re.compile(r"기기번호\s*:\s*([^|\(,\n]+)")
RE_UNIT_NOTE = re.compile(r"\(단위.*?\)")
RE_SAFE_FILENAME = re.compile(r'[\/:*?"<>|() ]')

# XML 파싱용 정규식
RE_XML_CLIENT = re.compile(r'<ClientInfo Name=[\'"]([^\'"]+)')
RE_XML_DESC = re.compile(r'<InstrumentInfo[^>]*Description=[\'"]([^\'"]+)')
RE_XML_MAKER = re.compile(r'<InstrumentInfo[^>]*Maker=[\'"]([^\'"]+)')
RE_XML_MODEL = re.compile(r'ManufacturerModel=[\'"]([^\'"]+)')
RE_XML_SERIAL = re.compile(r'SerialNumber=[\'"]([^\'"]+)')
RE_XML_CAP = re.compile(r'Capacity=[\'"]([^\'"]+)')
RE_XML_SCALE = re.compile(r'Scale=[\'"]([^\'"]+)')


def clean_text(v):
    if v is None:
        return ""
    s = RE_INVISIBLE_CHARS.sub(" ", str(v)).strip()
    if s.startswith("="):
        return ""
    return s


def get_decimal_places(val):
    if val is None or str(val).strip() in ("", "-"):
        return 0
    try:
        s = str(val).strip()
        if "." in s:
            dec = s.split(".")[1]
            if len(dec) > 5 and ("9999" in dec or "0000" in dec):
                s = f"{round(float(s), 4)}"
                if "." in s:
                    return len(s.split(".")[1].rstrip("0"))
                return 0
            return len(dec)
    except Exception:
        pass
    return 0


def format_number(val, decimals):
    if val is None or val == "" or val == "-":
        return "-"
    try:
        f = float(val)
        if decimals == 0:
            return f"{int(round(f))}"
        return f"{f:.{decimals}f}"
    except Exception:
        return str(val).replace(",", "").strip()


def format_meaningful_decimals(val):
    if val is None or str(val).strip() in ("", "-"):
        return "-"
    try:
        f_val = float(str(val).replace(",", "").strip())
        if f_val.is_integer():
            return str(int(f_val))
        return f"{f_val:.8f}".rstrip("0").rstrip(".")
    except Exception:
        return clean_text(val)


def get_formatted_value(cell):
    if cell is None or cell.value is None or str(cell.value).strip() in ("", "-"):
        return None
    val = cell.value
    val_str = clean_text(val)
    if isinstance(val, (int, float)):
        fmt = str(cell.number_format or "General")
        if "." in fmt:
            dec_part = fmt.split(".")[1].split(";")[0]
            decimals = sum(1 for ch in dec_part if ch in "0#?")
            val_str = f"{val:.{decimals}f}"
        elif fmt != "General" and float(val).is_integer():
            val_str = f"{int(val)}"
        else:
            val_str = format_meaningful_decimals(val)
    return val_str


def format_sub_weight(val):
    if val is None or val == "" or val == "-":
        return "-"
    try:
        return f"{int(round(float(val)))}"
    except Exception:
        return str(val).split(".")[0].replace(",", "").strip()


def extract_set_count(text):
    if not text:
        return None
    m = RE_SET_COUNT.search(str(text))
    return int(m.group(1)) if m else None


def clean_sensor_type(val):
    if not val:
        return ""
    if "(단위" in val:
        val = val.split("(단위")[0]
    val = val.replace("None", "").strip()
    while val.count(")") > val.count("("):
        val = val.rsplit(")", 1)[0].strip()
    val = RE_TYPE_SUFFIX.sub("", val).strip()
    val = RE_OPEN_PAREN_SPACE.sub("(", val)
    val = RE_CLOSE_PAREN_SPACE.sub(")", val)
    return val


def format_capacity_and_resolution_robust(cap_raw, res_raw):
    c_str = clean_text(cap_raw)
    r_str = clean_text(res_raw)
    # 숫자 사이 공백 제거 (예: '0.000 1 g' -> '0.0001 g', '1 000 kg' -> '1000 kg')
    c_norm = RE_DIGIT_SPACE.sub("", c_str)
    r_norm = RE_DIGIT_SPACE.sub("", r_str)
    c_norm_check = RE_THOUSAND_COMMA.sub(r"\1\2", c_norm)

    is_dual = False
    if ("," in r_norm or "/" in r_norm) and len(RE_NUMBERS.findall(r_norm)) >= 2:
        is_dual = True
    elif "," in c_norm and len(RE_NUMBERS.findall(c_norm_check)) >= 2:
        is_dual = True

    if is_dual:
        cap_nums = RE_NUMBERS.findall(c_norm)
        cap_units = RE_WEIGHT_UNITS.findall(c_norm)
        unit_c = cap_units[-1] if cap_units else "g"
        if len(cap_nums) >= 2:
            c1 = format_meaningful_decimals(cap_nums[0])
            c2 = format_meaningful_decimals(cap_nums[1])
            max_str = f"{c1} / {c2} {unit_c}"
        else:
            max_str = c_norm

        res_nums = RE_NUMBERS.findall(r_norm)
        res_units = RE_WEIGHT_UNITS.findall(r_norm)
        unit_r = res_units[-1] if res_units else "mg"
        if len(res_nums) >= 2:
            r1 = format_meaningful_decimals(res_nums[0])
            r2 = format_meaningful_decimals(res_nums[1])
            div_str = f"{r1} / {r2} {unit_r}"
        else:
            div_str = r_norm
    else:
        cap_nums = RE_NUMBERS.findall(c_norm_check)
        cap_units = RE_WEIGHT_UNITS.findall(c_norm_check)
        unit_c = cap_units[-1] if cap_units else "kg"
        if cap_nums:
            max_str = f"{format_meaningful_decimals(cap_nums[0])} {unit_c}"
        else:
            max_str = c_norm_check

        res_nums = RE_NUMBERS.findall(r_norm)
        res_units = RE_WEIGHT_UNITS.findall(r_norm)
        unit_r = res_units[-1] if res_units else "kg"
        if res_nums:
            div_str = f"{format_meaningful_decimals(res_nums[0])} {unit_r}"
        else:
            div_str = r_norm

    return max_str, div_str, is_dual


def safe_load_workbook(uploaded_file, data_only=True):
    uploaded_file.seek(0)
    try:
        return openpyxl.load_workbook(uploaded_file, data_only=data_only)
    except Exception:
        uploaded_file.seek(0)
        return openpyxl.load_workbook(uploaded_file, data_only=data_only, read_only=True)


def _sort_sheet_by_parens_zero(name):
    m = RE_SHEET_IDX.search(name)
    return int(m.group(1)) if m else 0


def _sort_sheet_by_parens_one(name):
    m = RE_SHEET_IDX.search(name)
    return int(m.group(1)) if m else 1


# ==============================================================================
# [상단 히어로 헤더 & 메인 레이아웃]
# ==============================================================================
st.markdown(
    """
    <div class="hero-card">
        <div class="hero-title">
            <span class="hero-title-accent">딸깍 기록지</span>
        </div>
        <div class="hero-desc">
            교정 성적서 엑셀 파일을 업로드하면 즉시 자동 변환합니다.<br>
            ⚠️ 오류가 있을 수 있으니 최종 확인을 권장드리며, 기능 업데이트 및 오류 수정은 <b>D</b>에게 요청해 주세요.
        </div>
        <div class="badge-wrap">
            <div class="chip chip-f"><span class="chip-code">FXX</span>힘 시험기</div>
            <div class="chip chip-m"><span class="chip-code">MXX</span>전기식·호퍼 저울</div>
            <div class="chip chip-t"><span class="chip-code">TXX</span>온도 지시·기록계</div>
            <div class="chip chip-p"><span class="chip-code">PXX</span>압력계·차압계</div>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

col_left, col_right = st.columns([1.45, 1.0], gap="large")

with col_right:
    with st.container(border=True):
        st.markdown(
            """
            <div class="section-header">
                <div class="section-title">⚙️ 변환 및 출력 옵션</div>
                <span class="section-pill">맞춤 설정</span>
            </div>
            """,
            unsafe_allow_html=True,
        )

        c_ico_t, c_lbl_t, c_opt_t = st.columns([0.7, 2.0, 2.4])
        with c_ico_t:
            st.markdown('<div class="opt-icon-box" style="color: #2563EB;">📋</div>', unsafe_allow_html=True)
        with c_lbl_t:
            st.markdown(
                '<div class="opt-main-lbl" style="margin-top: 0.4rem;">기록지 양식 선택</div>',
                unsafe_allow_html=True,
            )
        with c_opt_t:
            slot_type = st.radio(
                "기록지 양식 선택",
                options=["10칸", "12칸"],
                index=0,
                horizontal=True,
                label_visibility="collapsed",
            )

        MAX_SLOTS_PER_PAGE = 12 if "12" in slot_type else 10
        TEMPLATE_FILE = "12칸 기록지.xlsx" if MAX_SLOTS_PER_PAGE == 12 else "10칸 기록지.xlsx"

        st.markdown('<div class="opt-divider"></div>', unsafe_allow_html=True)

        c_ico1, c_lbl1, c_sw1 = st.columns([0.7, 3.3, 1.1])
        with c_ico1:
            st.markdown('<div class="opt-icon-box" style="color: #2563EB;">#</div>', unsafe_allow_html=True)
        with c_lbl1:
            st.markdown(
                '<div class="opt-main-lbl">넘버(No) 비우기</div><div class="opt-sub-lbl">기록지 A열 일련번호 공란 출력</div>',
                unsafe_allow_html=True,
            )
        with c_sw1:
            del_number = st.toggle("del_num", value=False, label_visibility="collapsed")

        st.markdown('<div class="opt-divider"></div>', unsafe_allow_html=True)

        c_ico2, c_lbl2, c_sw2 = st.columns([0.7, 3.3, 1.1])
        with c_ico2:
            st.markdown('<div class="opt-icon-box" style="color: #0D9488;">📐</div>', unsafe_allow_html=True)
        with c_lbl2:
            st.markdown(
                '<div class="opt-main-lbl">명목값(범위) 비우기</div><div class="opt-sub-lbl">기록지 G열 측정범위 공란 출력</div>',
                unsafe_allow_html=True,
            )
        with c_sw2:
            del_nominal = st.toggle("del_nom", value=False, label_visibility="collapsed")

        st.markdown('<div class="opt-divider"></div>', unsafe_allow_html=True)

        c_ico3, c_lbl3, c_sw3 = st.columns([0.7, 3.3, 1.1])
        with c_ico3:
            st.markdown('<div class="opt-icon-box" style="color: #10B981;">📊</div>', unsafe_allow_html=True)
        with c_lbl3:
            st.markdown(
                '<div class="opt-main-lbl">측정데이터 비우기</div><div class="opt-sub-lbl">기록지 H열 측정결과 공란 출력</div>',
                unsafe_allow_html=True,
            )
        with c_sw3:
            del_data = st.toggle("del_dat", value=False, label_visibility="collapsed")

        st.markdown('<div class="opt-divider"></div>', unsafe_allow_html=True)

        c_ico0, c_lbl0, c_sw0 = st.columns([0.7, 3.3, 1.1])
        with c_ico0:
            st.markdown('<div class="opt-icon-box" style="color: #4F46E5;">⚡</div>', unsafe_allow_html=True)
        with c_lbl0:
            st.markdown(
                '<div class="opt-main-lbl">자동 작업 모드</div><div class="opt-sub-lbl">파일 업로드 시 즉시 자동 변환</div>',
                unsafe_allow_html=True,
            )
        with c_sw0:
            auto_mode = st.toggle("auto_mode", value=False, label_visibility="collapsed")

        st.markdown(
            """
            <div class="info-callout">
                <span>💡</span>
                <span>현장에서 직접 기입해야 할 때 해당 비우기 옵션을 사용하세요.</span>
            </div>
            """,
            unsafe_allow_html=True,
        )

with col_left:
    with st.container(border=True):
        uploaded_files = st.file_uploader(
            "교정 성적서를 끌어다 놓으세요",
            type=["xlsx", "xlsm"],
            accept_multiple_files=True,
            key=f"file_uploader_{st.session_state['uploader_key']}",
            help=".xlsx, .xlsm 형식의 교정 성적서 다중 업로드를 지원합니다.",
        )

        file_cnt = len(uploaded_files) if uploaded_files else 0
        st.markdown(
            f"""
            <div class="section-header" style="margin-top: 0.2rem; margin-bottom: 0.9rem;">
                <div class="section-title">📥 업로드 대기열</div>
                <span class="section-pill">총 {file_cnt}개 파일 첨부됨</span>
            </div>
            """,
            unsafe_allow_html=True,
        )

        c_del, c_sort, c_run = st.columns([0.9, 0.9, 1.2], gap="small")
        with c_del:
            st.markdown('<div class="action-btn-del">', unsafe_allow_html=True)
            if st.button("🗑️ 초기화", use_container_width=True, help="업로드된 파일을 모두 비웁니다."):
                st.session_state["uploader_key"] += 1
                st.session_state["sort_enabled"] = False
                st.rerun()
            st.markdown("</div>", unsafe_allow_html=True)

        with c_sort:
            st.markdown('<div class="action-btn-del">', unsafe_allow_html=True)
            if st.button("⬇️ 오름차순 정렬", use_container_width=True, help="성적서 번호 규칙에 따라 오름차순으로 정렬합니다."):
                st.session_state["sort_enabled"] = True
                st.rerun()
            st.markdown("</div>", unsafe_allow_html=True)

        with c_run:
            st.markdown('<div class="action-btn-run">', unsafe_allow_html=True)
            if auto_mode:
                manual_run = st.button("⚡ 자동 변환 활성화됨", use_container_width=True, disabled=True)
            else:
                manual_run = st.button("⚡ 기록지 변환 시작", use_container_width=True, type="primary")
            st.markdown("</div>", unsafe_allow_html=True)

        download_placeholder = st.empty()

bottom_result_container = st.container()

# ==============================================================================
# [실행부: 엑셀 파싱 및 기록지 생성 로직]
# ==============================================================================

if uploaded_files and st.session_state.get("sort_enabled", False):
    def sort_key(file_obj):
        m = RE_SORT_KEY.search(file_obj.name)
        if m:
            return (m.group(1), int(m.group(2)))
        return (file_obj.name, 0)

    uploaded_files = sorted(uploaded_files, key=sort_key)

should_run = (auto_mode and uploaded_files) or (not auto_mode and uploaded_files and manual_run)

if not os.path.exists(TEMPLATE_FILE):
    st.error(f"⚠️ 작업 폴더에 '{TEMPLATE_FILE}' 양식 파일이 존재하지 않습니다. 파일을 확인해 주세요.")
elif should_run:
    with st.spinner(f"⚡ 성적서 데이터를 정밀 분석하여 {MAX_SLOTS_PER_PAGE}칸 기록지를 생성하고 있습니다..."):
        try:
            all_instruments = []
            global_client_name = ""
            ref_cert_tags = []
            error_files = []

            for file_idx, file in enumerate(uploaded_files, start=1):
                fname = os.path.basename(file.name).upper()
                wb_src = None
                try:
                    wb_src = safe_load_workbook(file, data_only=True)

                    raw_device_name = ""
                    client_name = ""
                    cert_no = ""
                    maker_name = ""
                    model_name = ""
                    serial_no = ""
                    total_sets = None
                    capacity_raw = ""
                    scale_raw = ""

                    # 1. 기본정보 시트 탐색 (단일 순회로 최적화)
                    info_sheet_names = [s for s in wb_src.sheetnames if "기본정보" in s and "영문" not in s]
                    if info_sheet_names:
                        ws_info = wb_src[info_sheet_names[0]]
                        info_rows = list(ws_info.iter_rows(values_only=True))

                        for row in info_rows[:16]:
                            for val in row[:6]:
                                if not val:
                                    continue
                                cell_v = str(val)
                                if "<Calibration_Certificate>" in cell_v:
                                    m_c = RE_XML_CLIENT.search(cell_v)
                                    if m_c:
                                        client_name = clean_text(m_c.group(1))
                                    m_dev = RE_XML_DESC.search(cell_v)
                                    if m_dev:
                                        raw_device_name = clean_text(m_dev.group(1))
                                    m_m = RE_XML_MAKER.search(cell_v)
                                    if m_m:
                                        maker_name = clean_text(m_m.group(1))
                                    m_mod = RE_XML_MODEL.search(cell_v)
                                    if m_mod and "/" in m_mod.group(1):
                                        model_name = clean_text(m_mod.group(1).split("/")[1])
                                    m_s = RE_XML_SERIAL.search(cell_v)
                                    if m_s:
                                        serial_no = clean_text(m_s.group(1))
                                    m_cap = RE_XML_CAP.search(cell_v)
                                    if m_cap:
                                        capacity_raw = clean_text(m_cap.group(1))
                                        total_sets = extract_set_count(capacity_raw)
                                    m_scale = RE_XML_SCALE.search(cell_v)
                                    if m_scale:
                                        scale_raw = clean_text(m_scale.group(1))

                        for row in info_rows:
                            row_str = " ".join([str(c or "") for c in row[:35]])
                            if not client_name and "기 관 명" in row_str:
                                client_name = clean_text(row[6] if len(row) > 6 else "")
                            if not cert_no and "성적서번호" in row_str:
                                cert_no = clean_text(row[6] if len(row) > 6 else "")
                            if not maker_name and "제작회사" in row_str:
                                maker_name = clean_text(row[6] if len(row) > 6 else "")
                            if not raw_device_name and "기 기 명" in row_str:
                                raw_device_name = clean_text(row[6] if len(row) > 6 else "")
                            if not model_name and "형식·모델" in row_str:
                                val_m = clean_text(
                                    row[26] if len(row) > 26 and row[26] else (row[6] if len(row) > 6 else "")
                                )
                                if val_m and val_m != "#VALUE!":
                                    model_name = val_m
                            if not capacity_raw and "측정범위" in row_str:
                                capacity_raw = clean_text(row[6] if len(row) > 6 else "")
                            if total_sets is None and ("측정범위" in row_str or "형식·모델" in row_str):
                                total_sets = extract_set_count(row[6] if len(row) > 6 else "")

                    if not cert_no:
                        for sname in wb_src.sheetnames:
                            ws_temp = wb_src[sname]
                            for row in ws_temp.iter_rows(min_row=1, max_row=14, max_col=25, values_only=True):
                                for v_c in row:
                                    if v_c:
                                        m_cert = RE_CERT_NO.search(str(v_c))
                                        if m_cert:
                                            cert_no = m_cert.group(1)
                                            break
                                if cert_no:
                                    break
                            if cert_no:
                                break

                    if client_name and not global_client_name:
                        global_client_name = client_name

                    # 참고된 성적서 번호 추출 (예: M25-12655-002 -> [*25-12655])
                    m_ref = RE_CERT_REF.search(cert_no) if cert_no else RE_CERT_REF.search(fname)
                    if m_ref:
                        ref_tag = f"[*{m_ref.group(1)}]"
                        if ref_tag not in ref_cert_tags:
                            ref_cert_tags.append(ref_tag)

                    file_instruments = []

                    # ========================================================
                    # [기기 판별 A] 자동 호퍼 저울
                    # ========================================================
                    if "호퍼" in raw_device_name:
                        ws_rec = wb_src["기록지"]
                        all_rec_rows = list(ws_rec.iter_rows(values_only=True))

                        if not total_sets:
                            max_num = 0
                            for r_idx, r_vals in enumerate(all_rec_rows):
                                v60 = str(r_vals[59] if len(r_vals) > 59 else "").strip()
                                if v60.startswith("(") and v60.endswith(")") and v60[1:-1].isdigit():
                                    if (
                                        r_idx + 1 < len(all_rec_rows)
                                        and len(all_rec_rows[r_idx + 1]) > 6
                                        and all_rec_rows[r_idx + 1][6] is not None
                                    ):
                                        max_num = max(max_num, int(v60[1:-1]))
                            total_sets = max_num if max_num > 0 else 3

                        clean_dev = raw_device_name.replace("자동호퍼저울", "자동 호퍼 저울").strip()
                        clean_dev = RE_SET_PARENS.sub("", clean_dev).strip()
                        dev_disp = f"{clean_dev}\n<{total_sets}조>"

                        for r_idx, r_vals in enumerate(all_rec_rows):
                            val_60 = str(r_vals[59] if len(r_vals) > 59 else "").strip()
                            if val_60.startswith("(") and val_60.endswith(")") and val_60[1:-1].isdigit():
                                num = int(val_60[1:-1])
                                if num > total_sets:
                                    continue
                                r_info_idx = r_idx + 1
                                if r_info_idx >= len(all_rec_rows):
                                    continue

                                r_info = all_rec_rows[r_info_idx]
                                r_info_next = (
                                    all_rec_rows[r_info_idx + 1] if r_info_idx + 1 < len(all_rec_rows) else []
                                )

                                cap = r_info[6] if len(r_info) > 6 else 0
                                gubun = clean_text(r_info[16] if len(r_info) > 16 else "")
                                res = r_info_next[6] if len(r_info_next) > 6 else 0
                                serial = clean_text(r_info_next[16] if len(r_info_next) > 16 else serial_no)

                                pts = []
                                for offset in range(2, 16):
                                    curr_idx = r_info_idx + offset
                                    if curr_idx < len(all_rec_rows):
                                        curr_row = all_rec_rows[curr_idx]
                                        nom = curr_row[32] if len(curr_row) > 32 else None
                                        sub = curr_row[36] if len(curr_row) > 36 else None
                                        use_cnt = str(curr_row[37] if len(curr_row) > 37 else "")
                                        ind = curr_row[49] if len(curr_row) > 49 else None

                                        v60_check = str(curr_row[59] if len(curr_row) > 59 else "").strip()
                                        if (
                                            v60_check.startswith("(")
                                            and v60_check.endswith(")")
                                            and v60_check[1:-1].isdigit()
                                        ):
                                            break

                                        if nom is not None and isinstance(nom, (int, float)):
                                            if float(nom) == 0:
                                                continue
                                            has_sub = (
                                                (sub is not None)
                                                and (str(sub).strip() != "")
                                                and ("회 사용" not in use_cnt)
                                            )
                                            pts.append(
                                                {
                                                    "nom": nom,
                                                    "ind": ind if ind is not None else "-",
                                                    "sub": sub if has_sub else "-",
                                                }
                                            )
                                            if len(pts) >= 10:
                                                break

                                file_instruments.append(
                                    {
                                        "type_kind": "호퍼 저울",
                                        "cert_no": cert_no,
                                        "device_name": dev_disp,
                                        "maker": maker_name if maker_name else "대성계기",
                                        "model": "",
                                        "serial": serial,
                                        "max_str": f"{int(float(cap))} kg"
                                        if float(cap).is_integer()
                                        else f"{float(cap):.1f} kg",
                                        "div_str": format_number(res, get_decimal_places(res)) + " kg",
                                        "res_dec": get_decimal_places(res),
                                        "gubun": gubun,
                                        "pts": pts,
                                        "is_sub_channel": num > 1,
                                    }
                                )

                    # ========================================================
                    # [기기 판별 B] 힘 시험기
                    # ========================================================
                    elif fname.startswith("F") or any(
                        k in raw_device_name for k in ["시험기", "인장", "압축", "만능"]
                    ):
                        result_sheets = [
                            s for s in wb_src.sheetnames if s.startswith("교정결과") and "영문" not in s
                        ]

                        if result_sheets:
                            ws_res0 = wb_src[result_sheets[0]]
                            for r_idx, row in enumerate(ws_res0.iter_rows(values_only=True)):
                                if r_idx > 15:
                                    break
                                row_str = " ".join([str(c or "") for c in row if c is not None])
                                for c in row:
                                    if c and RE_CERT_NO.search(str(c)):
                                        cert_no = clean_text(c)
                                if ("기기명" in row_str or "기      기" in row_str) and not raw_device_name:
                                    for c in row:
                                        if c and any(k in str(c) for k in ["시험기", "인장", "압축"]):
                                            raw_device_name = clean_text(c)
                                if "제작회사 및 형식" in row_str or "제작회사" in row_str:
                                    for c in row:
                                        if c and "/" in str(c):
                                            parts = str(c).split("/")
                                            maker_name = clean_text(parts[0])
                                            model_name = ""
                                if ("기기번호" in row_str or "기   기   번" in row_str) and not serial_no:
                                    for c in row:
                                        if (
                                            c
                                            and any(ch.isdigit() for ch in str(c))
                                            and "기기" not in str(c)
                                            and "*" not in str(c)
                                        ):
                                            serial_no = clean_text(c)

                        if not raw_device_name:
                            raw_device_name = "인장 및 압축 시험기"

                        rec_sheet_names = [s for s in wb_src.sheetnames if "기록지" in s and "영문" not in s]
                        rec_sheet_names.sort(key=_sort_sheet_by_parens_zero)

                        rec_stage_params = []
                        for rs_name in rec_sheet_names:
                            ws_rec_stage = wb_src[rs_name]
                            cap_val = None
                            cap_unit = "kN"
                            div_val = None
                            div_unit = "kN"

                            for r_i, r_vals in enumerate(ws_rec_stage.iter_rows(values_only=True), 1):
                                if r_i > 30:
                                    break
                                row_t = " ".join([str(c or "") for c in r_vals if c is not None])
                                if "최대용량" in row_t:
                                    for c_i, v in enumerate(r_vals):
                                        if v is not None and isinstance(v, (int, float)) and v > 0:
                                            cap_val = v
                                            for u_c in r_vals[c_i + 1 : c_i + 8]:
                                                if u_c and any(
                                                    u in str(u_c) for u in ["kN", "N", "tf", "kgf", "mm"]
                                                ):
                                                    cap_unit = (
                                                        str(u_c).replace("(", "").replace(")", "").strip()
                                                    )
                                                    break
                                            break
                                if "분해능" in row_t or "분 해 능" in row_t:
                                    for c_i, v in enumerate(r_vals):
                                        if v is not None and isinstance(v, (int, float)) and v > 0:
                                            div_val = v
                                            for u_c in r_vals[c_i + 1 : c_i + 8]:
                                                if u_c and any(
                                                    u in str(u_c) for u in ["kN", "N", "tf", "kgf", "mm"]
                                                ):
                                                    div_unit = (
                                                        str(u_c).replace("(", "").replace(")", "").strip()
                                                    )
                                                    break
                                            break

                            cap_str_rec = (
                                f"{int(cap_val) if float(cap_val).is_integer() else cap_val} {cap_unit}"
                                if cap_val is not None
                                else ""
                            )
                            div_str_rec = f"{div_val} {div_unit}" if div_val is not None else ""
                            rec_stage_params.append({"max_cap": cap_str_rec, "div_str": div_str_rec})

                        stages = []
                        for sname in result_sheets:
                            ws = wb_src[sname]
                            rows = list(ws.iter_rows(values_only=True))
                            r = 0
                            while r < len(rows):
                                row_str = " ".join([str(c or "") for c in rows[r]])
                                if any(
                                    m in row_str
                                    for m in ["압 축 교 정", "압축교정", "인 장 교 정", "인장교정"]
                                ):
                                    method = "인장" if ("인장" in row_str or "인 장" in row_str) else "압축"
                                    start_data_r = -1
                                    unit_str = "kN"

                                    nom_col = 3
                                    ind_col = 28
                                    is_dial_type = False

                                    for dr in range(r + 1, min(r + 8, len(rows))):
                                        dr_str = " ".join([str(c or "") for c in rows[dr]])
                                        if "지시하중" in dr_str or "기준하중" in dr_str or "다이얼" in dr_str:
                                            is_dial_type = "다이얼" in dr_str

                                            temp_nom = None
                                            temp_ind = None

                                            for search_r in range(dr, min(dr + 3, len(rows))):
                                                for c_idx, c_val in enumerate(rows[search_r]):
                                                    if c_val is None:
                                                        continue
                                                    c_str = str(c_val).replace(" ", "").replace("\n", "")

                                                    if temp_nom is None:
                                                        if is_dial_type and "기준하중" in c_str:
                                                            temp_nom = c_idx
                                                        elif not is_dial_type and "지시하중" in c_str:
                                                            temp_nom = c_idx

                                                    if temp_ind is None:
                                                        if is_dial_type:
                                                            if "다이얼평균" in c_str:
                                                                temp_ind = c_idx
                                                            elif "지시값" in c_str and temp_ind is None:
                                                                temp_ind = c_idx
                                                        elif not is_dial_type and "상대지시오차" in c_str:
                                                            temp_ind = c_idx

                                            if temp_nom is None:
                                                for search_r in range(dr, min(dr + 3, len(rows))):
                                                    for c_idx, c_val in enumerate(rows[search_r]):
                                                        if c_val is None:
                                                            continue
                                                        c_str = str(c_val).replace(" ", "").replace("\n", "")
                                                        if "기준하중" in c_str:
                                                            temp_nom = c_idx
                                                            break
                                                    if temp_nom is not None:
                                                        break

                                            if temp_nom is not None:
                                                nom_col = temp_nom
                                            if temp_ind is not None:
                                                ind_col = temp_ind

                                            if dr + 1 < len(rows):
                                                u_str = " ".join([str(c or "") for c in rows[dr + 1]])
                                                m_u = RE_UNIT_PARENS.search(u_str)
                                                if m_u:
                                                    unit_str = m_u.group(1)

                                            start_data_r = dr + 2
                                            break

                                    if start_data_r != -1:
                                        pts = []
                                        curr_r = start_data_r
                                        res_val_str = ""
                                        while curr_r < len(rows):
                                            crow = rows[curr_r]
                                            crow_str = " ".join([str(c or "") for c in crow])

                                            if any(
                                                k in crow_str
                                                for k in [
                                                    "상대영점",
                                                    "분해능",
                                                    "상대측정불확도",
                                                    "압 축 교 정",
                                                    "인 장 교 정",
                                                    "KCS-QP",
                                                    "신뢰수준",
                                                    "눈금수",
                                                    "다이얼 게이지",
                                                    "추정하였음",
                                                    "끝.",
                                                ]
                                            ):
                                                break

                                            nom = crow[nom_col] if len(crow) > nom_col else None
                                            err = crow[ind_col] if len(crow) > ind_col else None

                                            if isinstance(nom, str) and RE_NUMBERED_DOT.match(str(nom).strip()):
                                                break

                                            if nom is not None and str(nom).strip() != "":
                                                try:
                                                    f_nom = float(str(nom).replace(",", "").strip())
                                                    if f_nom > 0:
                                                        err_str = "-"

                                                        nom_cell = ws.cell(row=curr_r + 1, column=nom_col + 1)
                                                        nom_str_formatted = get_formatted_value(nom_cell)
                                                        if nom_str_formatted is None:
                                                            nom_str_formatted = str(f_nom)

                                                        if err is not None and str(err).strip() != "-":
                                                            if is_dial_type:
                                                                ind_cell = ws.cell(
                                                                    row=curr_r + 1, column=ind_col + 1
                                                                )
                                                                err_str = get_formatted_value(ind_cell)
                                                                if err_str is None:
                                                                    f_err = float(
                                                                        str(err).replace(",", "").strip()
                                                                    )
                                                                    err_str = format_meaningful_decimals(f_err)
                                                            else:
                                                                f_err = float(
                                                                    str(err).replace(",", "").strip()
                                                                )
                                                                err_str = f"{f_err:+.2f} %"

                                                        pts.append(
                                                            {"nom": nom_str_formatted, "ind": err_str, "sub": "-"}
                                                        )
                                                except Exception:
                                                    pass
                                            curr_r += 1

                                        for sr in range(curr_r, min(curr_r + 6, len(rows))):
                                            sr_str = " ".join([str(c or "") for c in rows[sr]])
                                            m_res = RE_RESOLUTION.search(sr_str)
                                            if m_res:
                                                res_val_str = m_res.group(1).strip()
                                                if not any(ch.isalpha() for ch in res_val_str):
                                                    res_val_str = f"{res_val_str} {unit_str}"
                                                break

                                        max_nom = 0
                                        if pts:
                                            valid_noms = []
                                            for p in pts:
                                                try:
                                                    valid_noms.append(float(str(p["nom"]).replace(",", "")))
                                                except (ValueError, TypeError):
                                                    pass
                                            if valid_noms:
                                                max_nom = max(valid_noms)

                                        stages.append(
                                            {
                                                "method": method,
                                                "unit": unit_str,
                                                "fallback_max": f"{int(max_nom) if float(max_nom).is_integer() else max_nom} {unit_str}",
                                                "fallback_div": res_val_str
                                                if res_val_str
                                                else f"0.01 {unit_str}",
                                                "pts": pts,
                                            }
                                        )
                                        r = curr_r
                                        continue
                                r += 1

                        total_stages = len(stages)
                        for s_idx, stg in enumerate(stages):
                            if total_stages > 1:
                                dev_disp = (
                                    f"{raw_device_name}\n<{total_stages}단>"
                                    if s_idx == 0
                                    else ""
                                )
                            else:
                                dev_disp = raw_device_name

                            final_max_str = (
                                rec_stage_params[s_idx]["max_cap"]
                                if s_idx < len(rec_stage_params) and rec_stage_params[s_idx]["max_cap"]
                                else stg["fallback_max"]
                            )
                            final_div_str = (
                                rec_stage_params[s_idx]["div_str"]
                                if s_idx < len(rec_stage_params) and rec_stage_params[s_idx]["div_str"]
                                else stg["fallback_div"]
                            )

                            file_instruments.append(
                                {
                                    "type_kind": "힘 시험기",
                                    "cert_no": cert_no,
                                    "device_name": dev_disp,
                                    "maker": maker_name,
                                    "model": "",
                                    "serial": serial_no,
                                    "max_str": final_max_str,
                                    "div_str": final_div_str,
                                    "res_dec": 0,
                                    "gubun": stg["method"],
                                    "pts": stg["pts"],
                                    "is_sub_channel": s_idx > 0,
                                }
                            )

                    # ========================================================
                    # [기기 판별 C] 온도 기록계 / 온도 지시계
                    # ========================================================
                    elif fname.startswith("T") or any(
                        k in raw_device_name for k in ["온도", "기록계", "조절계"]
                    ):
                        res_sheets = [
                            s for s in wb_src.sheetnames if s.startswith("교정결과") and "영문" not in s
                        ]
                        res_sheets.sort(key=_sort_sheet_by_parens_one)

                        if res_sheets:
                            ws_r0 = wb_src[res_sheets[0]]
                            for r_idx, row in enumerate(ws_r0.iter_rows(values_only=True)):
                                if r_idx > 18:
                                    break
                                c3 = str(row[2] if len(row) > 2 else "").replace(" ", "")
                                c11 = clean_text(row[10] if len(row) > 10 else "")
                                if "기기명" in c3 and not raw_device_name:
                                    raw_device_name = c11
                                if "제작회사" in c3 and not maker_name:
                                    parts = c11.split("/")
                                    maker_name = clean_text(parts[0])
                                    if len(parts) > 1 and not model_name:
                                        model_name = clean_text(parts[1])
                                if "기기번호" in c3 and not serial_no:
                                    serial_no = c11

                        if not raw_device_name:
                            raw_device_name = "온도 기록계(센서제외)"

                        temp_channels = []

                        for sname in res_sheets:
                            ws_temp = wb_src[sname]
                            rows_temp = list(ws_temp.iter_rows(values_only=True))

                            sheet_sensor_type = "K"
                            for r_idx in range(min(22, len(rows_temp))):
                                r_str = " ".join([str(v or "") for v in rows_temp[r_idx]])
                                if "온도교정" in r_str or "온도 교정" in r_str:
                                    m_t = RE_TEMP_CAL.search(r_str)
                                    if m_t:
                                        sheet_sensor_type = clean_sensor_type(m_t.group(1))
                                        break

                            r_i = 0
                            while r_i < len(rows_temp):
                                r_vals = rows_temp[r_i]
                                r_str = " ".join([str(v or "") for v in r_vals if v is not None])

                                m_ch = RE_CH_LABEL.search(r_str)
                                if m_ch:
                                    ch_label = m_ch.group(1).strip()

                                    indiv_serial = ""
                                    m_sn = RE_INDIV_SERIAL.search(r_str)
                                    if m_sn:
                                        indiv_serial = m_sn.group(1).strip()
                                        indiv_serial = clean_text(RE_UNIT_NOTE.sub("", indiv_serial))

                                    ch_type = sheet_sensor_type
                                    m_local_t = RE_TEMP_CAL.search(r_str)
                                    if m_local_t:
                                        ch_type = clean_sensor_type(m_local_t.group(1))

                                    nom_col = None
                                    ind_col = None
                                    data_start = None

                                    for dr in range(r_i + 1, min(r_i + 5, len(rows_temp))):
                                        d_row = rows_temp[dr]
                                        d_str = " ".join([str(v or "") for v in d_row if v is not None])
                                        if "기준온도" in d_str and "지시온도" in d_str:
                                            for c_idx, v in enumerate(d_row):
                                                if v and "기준온도" in str(v):
                                                    nom_col = c_idx
                                                if v and "지시온도" in str(v):
                                                    ind_col = c_idx
                                            data_start = dr + 1
                                            if data_start < len(rows_temp):
                                                sub_str = " ".join(
                                                    [
                                                        str(v or "")
                                                        for v in rows_temp[data_start]
                                                        if v is not None
                                                    ]
                                                )
                                                if (
                                                    "기준온도-지시온도" in sub_str
                                                    or "신뢰수준" in sub_str
                                                    or "℃" in sub_str
                                                ):
                                                    data_start += 1
                                            break

                                    pts = []
                                    if data_start and nom_col is not None and ind_col is not None:
                                        curr = data_start
                                        while curr < len(rows_temp):
                                            crow = rows_temp[curr]
                                            c_str = " ".join(
                                                [str(v or "") for v in crow if v is not None]
                                            )
                                            if any(
                                                k in c_str
                                                for k in ["끝.", "※", "권장차기교정일", "KCS-QP"]
                                            ):
                                                break
                                            if RE_CH_LABEL.search(c_str):
                                                break
                                            if "온도교정" in c_str or "기기명" in c_str:
                                                break

                                            v_nom = crow[nom_col] if len(crow) > nom_col else None
                                            v_ind = crow[ind_col] if len(crow) > ind_col else None

                                            if v_nom is not None:
                                                try:
                                                    clean_nom = str(v_nom).replace(",", "").strip()
                                                    clean_ind = (
                                                        str(v_ind).replace(",", "").strip()
                                                        if v_ind is not None
                                                        else None
                                                    )
                                                    f_nom = float(clean_nom)
                                                    f_ind = (
                                                        float(clean_ind)
                                                        if clean_ind is not None
                                                        else None
                                                    )
                                                    pts.append(
                                                        {
                                                            "nom": f_nom,
                                                            "ind": f_ind if f_ind is not None else "-",
                                                            "ind_raw": v_ind,
                                                            "sub": "-",
                                                        }
                                                    )
                                                    if len(pts) >= 10:
                                                        break
                                                except Exception:
                                                    pass
                                            curr += 1

                                    temp_channels.append(
                                        {
                                            "ch_label": ch_label,
                                            "indiv_serial": indiv_serial,
                                            "sensor_type": ch_type,
                                            "pts": pts,
                                        }
                                    )
                                r_i += 1

                        if not temp_channels and res_sheets:
                            ws_res_single = wb_src[res_sheets[0]]
                            res_rows = list(ws_res_single.iter_rows(values_only=True))
                            fallback_type = "K"
                            for r in range(10, min(17, len(res_rows))):
                                val_t = (
                                    str(res_rows[r][1] if len(res_rows[r]) > 1 else "")
                                    + " "
                                    + str(res_rows[r][2] if len(res_rows[r]) > 2 else "")
                                )
                                if "온도교정" in val_t or "온도 교정" in val_t:
                                    m_s = RE_TEMP_CAL.search(val_t)
                                    if m_s:
                                        fallback_type = clean_sensor_type(m_s.group(1))
                                    break

                            pts = []
                            for r in range(17, min(35, len(res_rows))):
                                c3_v = res_rows[r][2] if len(res_rows[r]) > 2 else None
                                c11_v = res_rows[r][10] if len(res_rows[r]) > 10 else None
                                if c3_v is not None and isinstance(c3_v, (int, float)):
                                    pts.append(
                                        {
                                            "nom": c3_v,
                                            "ind": c11_v if c11_v is not None else "-",
                                            "ind_raw": c11_v,
                                            "sub": "-",
                                        }
                                    )
                                    if len(pts) >= 10:
                                        break
                                elif str(c3_v).strip() == "끝.":
                                    break

                            temp_channels.append(
                                {
                                    "ch_label": "",
                                    "indiv_serial": "",
                                    "sensor_type": fallback_type,
                                    "pts": pts,
                                }
                            )

                        total_ch = len(temp_channels)
                        clean_base_dev = (
                            raw_device_name.replace("온도기록계", "온도 기록계")
                            .replace("온도지시계", "온도 지시계")
                            .replace("온도지시조절계", "온도 지시 조절계")
                        )

                        # 다중 채널(2채널 이상)일 경우 기기명 끝에 [ch채널수] 표시, 단일 채널(1CH)은 미표시
                        if total_ch >= 2:
                            dev_disp = f"{clean_base_dev}\n[ch{total_ch}]"
                        else:
                            dev_disp = clean_base_dev

                        for ch_idx, ch in enumerate(temp_channels):
                            res_dec = 0
                            for p in ch["pts"]:
                                raw_ind = p.get("ind_raw", None)
                                if raw_ind is not None:
                                    d = get_decimal_places(raw_ind)
                                    if d > res_dec:
                                        res_dec = d
                            div_str = f"0.{'0' * (res_dec - 1)}1 ℃" if res_dec > 0 else "1 ℃"

                            # 단일 채널(1CH)은 CH 표시하지 않음
                            if total_ch >= 2 and ch["ch_label"]:
                                max_channel_str = f"({ch['ch_label']})"
                            else:
                                max_channel_str = ""

                            final_serial = ch["indiv_serial"] if ch["indiv_serial"] else serial_no
                            if not final_serial or final_serial == "교정결과 참조":
                                final_serial = serial_no if serial_no != "교정결과 참조" else ""

                            file_instruments.append(
                                {
                                    "type_kind": "온도기록계",
                                    "cert_no": cert_no,
                                    "device_name": dev_disp if ch_idx == 0 else "",
                                    "maker": maker_name,
                                    "model": model_name,
                                    "serial": final_serial,
                                    "max_str": max_channel_str,
                                    "div_str": div_str,
                                    "res_dec": res_dec,
                                    "gubun": ch["sensor_type"],
                                    "pts": ch["pts"],
                                    "is_sub_channel": ch_idx > 0,
                                }
                            )

                    # ========================================================
                    # [기기 판별 D] 압력계 / 차압계
                    # ========================================================
                    elif (
                        fname.startswith("P")
                        or any(k in raw_device_name for k in ["압력", "진공", "차압"])
                        or any(u in capacity_raw for u in ["bar", "MPa", "kPa", "mmH2O"])
                    ):
                        result_sheet_names = [
                            s for s in wb_src.sheetnames if s.startswith("교정결과") and "영문" not in s
                        ]
                        ws_res = wb_src[result_sheet_names[0]] if result_sheet_names else wb_src.active

                        p_dev_name = raw_device_name
                        p_maker = maker_name
                        p_capacity = capacity_raw
                        p_serial = serial_no

                        for row in ws_res.iter_rows(values_only=True):
                            for c in row:
                                if not c:
                                    continue
                                cs = str(c).strip()
                                if ("기기명" in cs or "기   기   명" in cs) and ":" in cs and not p_dev_name:
                                    p_dev_name = clean_text(cs.split(":", 1)[1])
                                elif (
                                    ("제작회사" in cs or "제 작 회 사" in cs)
                                    and ":" in cs
                                    and not p_maker
                                ):
                                    p_maker = clean_text(cs.split(":", 1)[1])
                                elif ("형식" in cs or "형   식" in cs) and ":" in cs:
                                    val_f = clean_text(cs.split(":", 1)[1])
                                    if val_f:
                                        p_capacity = val_f
                                elif (
                                    ("기기번호" in cs or "기   기   번   호" in cs)
                                    and ":" in cs
                                    and not p_serial
                                ):
                                    p_serial = clean_text(cs.split(":", 1)[1])

                        if not p_dev_name:
                            p_dev_name = "차압계" if "차압" in capacity_raw else "게이지압용 압력계(다이얼형)"

                        p_div_str = ""
                        if "기록지" in wb_src.sheetnames:
                            ws_rec_p = wb_src["기록지"]
                            rows_rec_p = list(ws_rec_p.iter_rows(values_only=True))
                            min_scale = None
                            resolution = None
                            p_unit = ""

                            for r_i, r_vals in enumerate(rows_rec_p):
                                row_text = " ".join([str(v or "") for v in r_vals])
                                if "최소 눈금" in row_text or "최소눈금" in row_text:
                                    if r_i + 1 < len(rows_rec_p):
                                        next_r = rows_rec_p[r_i + 1]
                                        for c_i, v in enumerate(r_vals):
                                            if v and ("최소 눈금" in str(v) or "최소눈금" in str(v)):
                                                val_m = next_r[c_i]
                                                if val_m is not None and isinstance(val_m, (int, float)):
                                                    min_scale = val_m
                                                    for u_val in next_r[c_i + 1 : c_i + 12]:
                                                        if u_val and any(
                                                            u in str(u_val)
                                                            for u in [
                                                                "bar",
                                                                "MPa",
                                                                "kPa",
                                                                "Pa",
                                                                "psi",
                                                                "cmHg",
                                                                "mmHg",
                                                                "kgf",
                                                                "mmH2O",
                                                            ]
                                                        ):
                                                            p_unit = (
                                                                str(u_val)
                                                                .replace("(", "")
                                                                .replace(")", "")
                                                                .strip()
                                                            )
                                                            break
                                            if v and "분해능" in str(v):
                                                val_d = next_r[c_i]
                                                if val_d is not None and isinstance(val_d, (int, float)):
                                                    resolution = val_d
                                                    if not p_unit:
                                                        for u_val in next_r[c_i + 1 : c_i + 12]:
                                                            if u_val and any(
                                                                u in str(u_val)
                                                                for u in [
                                                                    "bar",
                                                                    "MPa",
                                                                    "kPa",
                                                                    "Pa",
                                                                    "psi",
                                                                    "cmHg",
                                                                    "mmHg",
                                                                    "kgf",
                                                                    "mmH2O",
                                                                ]
                                                            ):
                                                                p_unit = (
                                                                    str(u_val)
                                                                    .replace("(", "")
                                                                    .replace(")", "")
                                                                    .strip()
                                                                )
                                                                break
                                        if min_scale is not None and resolution is not None:
                                            break

                            if min_scale is not None and resolution is not None and resolution > 0:
                                ratio = min_scale / resolution
                                r_str = f"{int(ratio) if float(ratio).is_integer() else ratio}"
                                m_str = f"{int(min_scale) if float(min_scale).is_integer() else min_scale}"
                                p_div_str = f"{m_str}({r_str}) {p_unit}".strip()

                        pts = []
                        is_diff_pressure = ("차압" in p_dev_name) or ("차압" in raw_device_name)

                        if is_diff_pressure and "기록지" in wb_src.sheetnames:
                            ws_rec_diff = wb_src["기록지"]
                            rows_rec_all = list(ws_rec_diff.iter_rows(values_only=True))

                            col_1st = None
                            row_1st_header = None
                            press_unit = ""

                            for r_idx, r_vals in enumerate(rows_rec_all):
                                for c_idx, val in enumerate(r_vals):
                                    if val and str(val).strip() == "1회":
                                        col_1st = c_idx
                                        row_1st_header = r_idx
                                        break
                                if col_1st is not None:
                                    break

                            if col_1st is not None and row_1st_header is not None:
                                unit_row = (
                                    rows_rec_all[row_1st_header + 1]
                                    if row_1st_header + 1 < len(rows_rec_all)
                                    else []
                                )
                                col_nom = None

                                for c_back in range(col_1st - 1, -1, -1):
                                    if (
                                        c_back < len(unit_row)
                                        and unit_row[c_back] is not None
                                        and str(unit_row[c_back]).strip() != ""
                                    ):
                                        col_nom = c_back
                                        press_unit = (
                                            str(unit_row[c_back]).replace("(", "").replace(")", "").strip()
                                        )
                                        break

                                if col_nom is None:
                                    col_nom = col_1st - 1

                                if not press_unit and col_1st < len(unit_row) and unit_row[col_1st]:
                                    press_unit = (
                                        str(unit_row[col_1st]).replace("(", "").replace(")", "").strip()
                                    )

                                col_pt = 1
                                for c_check in range(0, col_nom):
                                    c_header = str(
                                        rows_rec_all[row_1st_header - 1][c_check]
                                        if row_1st_header - 1 >= 0
                                        else ""
                                    )
                                    if "측정점" in c_header:
                                        col_pt = c_check
                                        break

                                start_data_r = -1
                                for r_scan in range(
                                    row_1st_header + 1, min(row_1st_header + 6, len(rows_rec_all))
                                ):
                                    if ws_rec_diff.row_dimensions[r_scan + 1].hidden:
                                        continue
                                    v_test = (
                                        rows_rec_all[r_scan][col_1st]
                                        if len(rows_rec_all[r_scan]) > col_1st
                                        else None
                                    )
                                    try:
                                        if v_test is not None:
                                            float(str(v_test).replace(" ", "").replace(",", ""))
                                            start_data_r = r_scan
                                            break
                                    except ValueError:
                                        pass

                                raw_points = []
                                if start_
