# -*- coding: utf-8 -*-
"""
프로젝트명: 딸깍 기록지
제작자: D
슬로건: 당신의 손목은 소중하니깐..
버전: v6.5.0 (온도 지시 조절계 기준온도 1의 자리 고정, 최소눈금·지시온도·기록지 측정값 3중 교차검증 및 Decimal 정밀 반올림 적용)
"""

import datetime
from collections import Counter
from copy import copy
from decimal import Decimal, ROUND_HALF_UP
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
# [사전 컴파일 정규식 및 공통 상수]
# ==============================================================================
PT_ROW_OFFSETS = (0, 1, 2, 4, 5, 6, 7, 8, 10, 11)

RE_INVISIBLE = re.compile(r"[\u3164\u200b\u200c\u200d\ufeff\xa0]")
RE_SET_COUNT = re.compile(r"(\d+)\s*조")
RE_CERT_NO = re.compile(r"([A-Za-z]\d{2}-\d+-\d+)")
RE_REF_CERT = re.compile(r"[A-Za-z](\d{2}-\d+)(?:-\d+)?")
RE_SORT_KEY = re.compile(r"-(\d+)-(\d+)")
RE_SHEET_IDX = re.compile(r"\((\d+)\)")
RE_CH_LABEL = re.compile(r"[\(（](.*?CH\s*\d+.*?)[\)）]", re.IGNORECASE)
RE_TEMP_TYPE = re.compile(r"온도\s*교정\s*[\(（](.*)")
RE_SENSOR_TYPE_WORD = re.compile(r"[\s\-]*type\b", re.IGNORECASE)
RE_INDIV_SERIAL = re.compile(r"기기번호\s*:\s*([^|\(,\n]+)")
RE_UNIT_PAREN = re.compile(r"\(([A-Za-z]+)\)")
RE_FORCE_RES = re.compile(r"분해능\s*:\s*([\d\.]+\s*[A-Za-z]*)")
RE_INDEX_DOT = re.compile(r"^\d+\.$")
RE_DECIMAL_SPACE = re.compile(r"(\.\d+)\s+(\d+)")
RE_THOUSAND_SPACE = re.compile(r"(\d+)\s+(\d{3})(?!\d)")
RE_THOUSAND_COMMA = re.compile(r"(\d+),(\d{3})(?!\d)")
RE_NUM_TOKEN = re.compile(r"([\d\.]+)")
RE_MASS_UNIT = re.compile(r"(kg|g|mg|t)")
RE_FMT_QUOTED = re.compile(r'"[^"]*"')
RE_FMT_ESCAPED = re.compile(r"\\.")
RE_FMT_PAD = re.compile(r"[_*].")
RE_FMT_BRACKET = re.compile(r"\[[^\]]*\]")
RE_XML_CLIENT = re.compile(r'<ClientInfo Name=[\'"]([^\'"]+)')
RE_XML_DESC = re.compile(r'<InstrumentInfo[^>]*Description=[\'"]([^\'"]+)')
RE_XML_MAKER = re.compile(r'<InstrumentInfo[^>]*Maker=[\'"]([^\'"]+)')
RE_XML_MODEL_ATTR = re.compile(r'<InstrumentInfo[^>]*\bModel=[\'"]([^\'"]*)')
RE_XML_MFR_MODEL = re.compile(r'ManufacturerModel=[\'"]([^\'"]+)')
RE_XML_SERIAL = re.compile(r'SerialNumber=[\'"]([^\'"]+)')
RE_XML_CAP = re.compile(r'Capacity=[\'"]([^\'"]+)')
RE_XML_SCALE = re.compile(r'Scale=[\'"]([^\'"]+)')
RE_SAFE_FILENAME = re.compile(r'[\/:*?"<>|() ]')

FORCE_UNITS = ("kN", "N", "tf", "kgf", "mm")
PRESSURE_UNITS_REC = ("bar", "MPa", "kPa", "Pa", "psi", "cmHg", "mmHg", "kgf", "mmH2O")
PRESSURE_UNITS_RES = ("MPa", "kPa", "bar", "psi", "cmHg", "mmHg", "Pa", "kgf")
FORCE_STOP_KEYWORDS = (
    "상대영점", "분해능", "상대측정불확도", "압 축 교 정",
    "인 장 교 정", "KCS-QP", "신뢰수준", "눈금수",
    "다이얼 게이지", "추정하였음", "끝.",
)
TEMP_STOP_KEYWORDS = ("끝.", "※", "권장차기교정일", "KCS-QP")
BAL_STOP_KEYWORDS = ("3.불확도", "3. 불확도", "불확도 계산", "*UA", "끝.")

# ==============================================================================
# [세션 상태 초기화]
# ==============================================================================
if "uploader_key" not in st.session_state:
    st.session_state["uploader_key"] = 0

if "sort_enabled" not in st.session_state:
    st.session_state["sort_enabled"] = False


# ==============================================================================
# [백엔드 유틸리티 및 정밀 포맷팅 함수]
# ==============================================================================
def clean_text(v):
    if v is None:
        return ""
    s = RE_INVISIBLE.sub(" ", str(v)).strip()
    return "" if s.startswith("=") else s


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
            return len(dec.rstrip("0")) if float(s).is_integer() else len(dec)
    except Exception:
        pass
    return 0


def get_scale_decimals(scale_val):
    """최소눈금 수치(1, 0.1, 0.01, 0.5 등)에서 소수점 자리수 추출."""
    if scale_val is None:
        return None
    try:
        f = float(str(scale_val).replace(",", "").strip())
        if f <= 0:
            return None
        if f >= 1 and f.is_integer():
            return 0
        s = f"{f:.10f}".rstrip("0").rstrip(".")
        return len(s.split(".")[1]) if "." in s else 0
    except Exception:
        return None


def get_format_decimals(number_format):
    """Excel 셀 서식 문자열('0', '0.0', '0.0_ ', '\\ 0.0\\ "℃"' 등)에서 표시 소수점 자리수 추출."""
    if not number_format:
        return None
    section = str(number_format).split(";")[0]
    section = RE_FMT_QUOTED.sub("", section)
    section = RE_FMT_ESCAPED.sub("", section)
    section = RE_FMT_PAD.sub("", section)
    section = RE_FMT_BRACKET.sub("", section).strip()
    if section in ("General", "@", ""):
        return None
    if "." in section:
        dec_part = section.split(".", 1)[1]
        return sum(1 for ch in dec_part if ch in "0#?")
    if any(ch in section for ch in "0#?"):
        return 0
    return None


def format_number(val, decimals):
    """Excel과 동일한 사사오입(ROUND_HALF_UP) 적용 및 -0 / -0.0 출력 방지."""
    if val is None or val == "" or val == "-":
        return "-"
    try:
        d = Decimal(str(float(str(val).replace(",", "").strip())))
        quant = Decimal("1") if decimals <= 0 else Decimal(f"1e-{decimals}")
        rounded = d.quantize(quant, rounding=ROUND_HALF_UP)
        if rounded == 0:
            rounded = Decimal("0").quantize(quant)
        return f"{rounded:.{max(0, decimals)}f}"
    except Exception:
        return str(val).replace(",", "").strip()


def format_meaningful_decimals(val):
    if val is None or str(val).strip() in ("", "-"):
        return "-"
    try:
        f_val = float(str(val).replace(",", "").strip())
        if f_val.is_integer():
            return str(int(f_val))
        return f"{f_val:.6f}".rstrip("0").rstrip(".")
    except Exception:
        return clean_text(val)


def get_formatted_value(cell):
    if cell is None or cell.value is None or str(cell.value).strip() in ("", "-"):
        return None
    val = cell.value
    if isinstance(val, (int, float)):
        fmt_dec = get_format_decimals(cell.number_format)
        if fmt_dec is not None:
            return format_number(val, fmt_dec)
        return format_meaningful_decimals(val)
    return clean_text(val)


def format_sub_weight(val):
    if val is None or val == "" or val == "-":
        return "-"
    try:
        return format_number(val, 0)
    except Exception:
        return str(val).split(".")[0].replace(",", "").strip()


def extract_set_count(text):
    if not text:
        return None
    m = RE_SET_COUNT.search(str(text))
    return int(m.group(1)) if m else None


def extract_ref_cert_tag(cert_no, filename=""):
    for src in (cert_no, filename):
        if not src:
            continue
        m = RE_REF_CERT.search(str(src))
        if m:
            return f"[*{m.group(1)}]"
    return ""


def clean_sensor_type(val):
    if not val:
        return ""
    if "(단위" in val:
        val = val.split("(단위")[0]
    val = val.replace("None", "").strip()
    while val.count(")") > val.count("("):
        val = val.rsplit(")", 1)[0].strip()
    val = RE_SENSOR_TYPE_WORD.sub("", val).strip()
    val = re.sub(r"\(\s+", "(", val)
    val = re.sub(r"\s+\)", ")", val)
    return val


def _normalize_spaced_numbers(s):
    """SI 표기 공백 제거: 소수점 이하(0.000 1 -> 0.0001) 및 천단위(1 000 -> 1000)."""
    prev = None
    while prev != s:
        prev = s
        s = RE_DECIMAL_SPACE.sub(r"\1\2", s)
    return RE_THOUSAND_SPACE.sub(r"\1\2", s)


def _fmt_clean_float_token(num_str):
    f = float(num_str)
    if f.is_integer():
        return str(int(f))
    return f"{f:.10f}".rstrip("0").rstrip(".")


def format_capacity_and_resolution_robust(cap_raw, res_raw):
    c_norm = _normalize_spaced_numbers(clean_text(cap_raw))
    r_norm = _normalize_spaced_numbers(clean_text(res_raw))
    c_norm_check = RE_THOUSAND_COMMA.sub(r"\1\2", c_norm)

    is_dual = False
    if ("," in r_norm or "/" in r_norm) and len(RE_NUM_TOKEN.findall(r_norm)) >= 2:
        is_dual = True
    elif "," in c_norm and len(RE_NUM_TOKEN.findall(c_norm_check)) >= 2:
        is_dual = True

    if is_dual:
        cap_nums = RE_NUM_TOKEN.findall(c_norm)
        cap_units = RE_MASS_UNIT.findall(c_norm)
        unit_c = cap_units[-1] if cap_units else "g"
        if len(cap_nums) >= 2:
            max_str = f"{_fmt_clean_float_token(cap_nums[0])} / {_fmt_clean_float_token(cap_nums[1])} {unit_c}"
        else:
            max_str = c_norm

        res_nums = RE_NUM_TOKEN.findall(r_norm)
        res_units = RE_MASS_UNIT.findall(r_norm)
        unit_r = res_units[-1] if res_units else "mg"
        if len(res_nums) >= 2:
            div_str = f"{_fmt_clean_float_token(res_nums[0])} / {_fmt_clean_float_token(res_nums[1])} {unit_r}"
        else:
            div_str = r_norm
    else:
        cap_nums = RE_NUM_TOKEN.findall(c_norm_check)
        cap_units = RE_MASS_UNIT.findall(c_norm_check)
        unit_c = cap_units[-1] if cap_units else "kg"
        max_str = f"{_fmt_clean_float_token(cap_nums[0])} {unit_c}" if cap_nums else c_norm_check

        res_nums = RE_NUM_TOKEN.findall(r_norm)
        res_units = RE_MASS_UNIT.findall(r_norm)
        unit_r = res_units[-1] if res_units else "kg"
        div_str = f"{_fmt_clean_float_token(res_nums[0])} {unit_r}" if res_nums else r_norm

    return max_str, div_str, is_dual


def get_hidden_rows(ws):
    """워크시트의 숨김 행 집합을 1회만 추출하여 반복 조회 비용 제거."""
    return {r for r, dim in ws.row_dimensions.items() if dim.hidden}


def safe_load_workbook(uploaded_file, data_only=True):
    uploaded_file.seek(0)
    try:
        return openpyxl.load_workbook(uploaded_file, data_only=data_only)
    except Exception:
        uploaded_file.seek(0)
        return openpyxl.load_workbook(uploaded_file, data_only=data_only, read_only=True)


# ==============================================================================
# [기기별 파서 함수 모듈]
# ==============================================================================
def parse_basic_info(wb_src):
    info = {
        "raw_device_name": "",
        "client_name": "",
        "cert_no": "",
        "maker_name": "",
        "model_name": "",
        "serial_no": "",
        "total_sets": None,
        "capacity_raw": "",
        "scale_raw": "",
    }

    info_sheet_names = [s for s in wb_src.sheetnames if "기본정보" in s and "영문" not in s]
    if info_sheet_names:
        ws_info = wb_src[info_sheet_names[0]]
        info_rows = list(ws_info.iter_rows(values_only=True))

        for r_idx, row in enumerate(info_rows):
            if r_idx > 15:
                break
            for val in row[:6]:
                if not val:
                    continue
                cell_v = str(val)
                if "<Calibration_Certificate>" in cell_v:
                    m_c = RE_XML_CLIENT.search(cell_v)
                    if m_c:
                        info["client_name"] = clean_text(m_c.group(1))
                    m_dev = RE_XML_DESC.search(cell_v)
                    if m_dev:
                        info["raw_device_name"] = clean_text(m_dev.group(1))
                    m_m = RE_XML_MAKER.search(cell_v)
                    if m_m:
                        info["maker_name"] = clean_text(m_m.group(1))
                    # XML의 Model 속성을 우선 사용하고, 비어 있으면 ManufacturerModel에서 '/' 뒤 전체 추출
                    m_mod_direct = RE_XML_MODEL_ATTR.search(cell_v)
                    if m_mod_direct and clean_text(m_mod_direct.group(1)):
                        info["model_name"] = clean_text(m_mod_direct.group(1))
                    else:
                        m_mod = RE_XML_MFR_MODEL.search(cell_v)
                        if m_mod and "/" in m_mod.group(1):
                            info["model_name"] = clean_text(m_mod.group(1).split("/", 1)[1])
                    m_s = RE_XML_SERIAL.search(cell_v)
                    if m_s:
                        info["serial_no"] = clean_text(m_s.group(1))
                    m_cap = RE_XML_CAP.search(cell_v)
                    if m_cap:
                        info["capacity_raw"] = clean_text(m_cap.group(1))
                        info["total_sets"] = extract_set_count(info["capacity_raw"])
                    m_scale = RE_XML_SCALE.search(cell_v)
                    if m_scale:
                        info["scale_raw"] = clean_text(m_scale.group(1))

        mfr_model_fallback = ""
        for row in info_rows:
            row_str = " ".join(str(c or "") for c in row[:35])
            col6 = row[6] if len(row) > 6 else ""
            col26 = row[26] if len(row) > 26 else None
            if not info["client_name"] and "기 관 명" in row_str:
                info["client_name"] = clean_text(col6)
            if not info["cert_no"] and "성적서번호" in row_str:
                info["cert_no"] = clean_text(col6)
            if not info["maker_name"] and "제작회사" in row_str:
                info["maker_name"] = clean_text(col6)
            if not info["raw_device_name"] and "기 기 명" in row_str:
                info["raw_device_name"] = clean_text(col6)
            if "제작회사 및 형식" in row_str and col26 and not isinstance(col26, (datetime.datetime, datetime.date)):
                mfr_model_fallback = clean_text(col26)
            if not info["model_name"] and "형식·모델" in row_str:
                # 숫자 모델명이 Excel 날짜 시리얼로 변질된 경우(datetime) 무시
                raw_m = col26 if (col26 is not None and not isinstance(col26, (datetime.datetime, datetime.date))) else col6
                if not isinstance(raw_m, (datetime.datetime, datetime.date)):
                    val_m = clean_text(raw_m)
                    if val_m and val_m != "#VALUE!":
                        info["model_name"] = val_m
            if not info["capacity_raw"] and "측정범위" in row_str:
                info["capacity_raw"] = clean_text(col6)
            if info["total_sets"] is None and ("측정범위" in row_str or "형식·모델" in row_str):
                info["total_sets"] = extract_set_count(col6)

        if not info["model_name"] and "/" in mfr_model_fallback:
            info["model_name"] = clean_text(mfr_model_fallback.split("/", 1)[1])

    if not info["cert_no"]:
        for sname in wb_src.sheetnames:
            ws_temp = wb_src[sname]
            for row in ws_temp.iter_rows(min_row=1, max_row=14, max_col=24, values_only=True):
                for v in row:
                    if not v:
                        continue
                    m_cert = RE_CERT_NO.search(str(v))
                    if m_cert:
                        info["cert_no"] = m_cert.group(1)
                        break
                if info["cert_no"]:
                    break
            if info["cert_no"]:
                break

    return info


def parse_hopper(wb_src, info):
    ws_rec = wb_src["기록지"]
    all_rec_rows = list(ws_rec.iter_rows(values_only=True))
    total_sets = info["total_sets"]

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

    clean_dev = info["raw_device_name"].replace("자동호퍼저울", "자동 호퍼 저울").strip()
    clean_dev = re.sub(r"\(\d+\s*조\)", "", clean_dev).strip()
    dev_disp = f"{clean_dev}\n<{total_sets}조>"

    instruments = []
    for r_idx, r_vals in enumerate(all_rec_rows):
        val_60 = str(r_vals[59] if len(r_vals) > 59 else "").strip()
        if not (val_60.startswith("(") and val_60.endswith(")") and val_60[1:-1].isdigit()):
            continue

        num = int(val_60[1:-1])
        if num > total_sets:
            continue
        r_info_idx = r_idx + 1
        if r_info_idx >= len(all_rec_rows):
            continue

        r_info = all_rec_rows[r_info_idx]
        r_info_next = all_rec_rows[r_info_idx + 1] if r_info_idx + 1 < len(all_rec_rows) else ()

        cap = r_info[6] if len(r_info) > 6 else 0
        gubun = clean_text(r_info[16] if len(r_info) > 16 else "")
        res = r_info_next[6] if len(r_info_next) > 6 else 0
        serial = clean_text(r_info_next[16] if len(r_info_next) > 16 else info["serial_no"])

        pts = []
        for offset in range(2, 16):
            curr_idx = r_info_idx + offset
            if curr_idx >= len(all_rec_rows):
                break
            curr_row = all_rec_rows[curr_idx]
            nom = curr_row[32] if len(curr_row) > 32 else None
            sub = curr_row[36] if len(curr_row) > 36 else None
            use_cnt = str(curr_row[37] if len(curr_row) > 37 else "")
            ind = curr_row[49] if len(curr_row) > 49 else None

            v60_check = str(curr_row[59] if len(curr_row) > 59 else "").strip()
            if v60_check.startswith("(") and v60_check.endswith(")") and v60_check[1:-1].isdigit():
                break

            if nom is not None and isinstance(nom, (int, float)):
                if float(nom) == 0:
                    continue
                has_sub = (sub is not None) and (str(sub).strip() != "") and ("회 사용" not in use_cnt)
                pts.append(
                    {
                        "nom": nom,
                        "ind": ind if ind is not None else "-",
                        "sub": sub if has_sub else "-",
                    }
                )
                if len(pts) >= 10:
                    break

        cap_f = float(cap)
        res_dec = get_decimal_places(res)
        instruments.append(
            {
                "type_kind": "호퍼 저울",
                "cert_no": info["cert_no"],
                "device_name": dev_disp,
                "maker": info["maker_name"] if info["maker_name"] else "대성계기",
                "model": "",
                "serial": serial,
                "max_str": f"{int(cap_f)} kg" if cap_f.is_integer() else f"{cap_f:.1f} kg",
                "div_str": format_number(res, res_dec) + " kg",
                "res_dec": res_dec,
                "gubun": gubun,
                "pts": pts,
                "is_sub_channel": num > 1,
            }
        )
    return instruments


def parse_force(wb_src, info):
    raw_device_name = info["raw_device_name"]
    cert_no = info["cert_no"]
    maker_name = info["maker_name"]
    serial_no = info["serial_no"]

    result_sheets = [s for s in wb_src.sheetnames if s.startswith("교정결과") and "영문" not in s]

    if result_sheets:
        ws_res0 = wb_src[result_sheets[0]]
        for r_idx, row in enumerate(ws_res0.iter_rows(values_only=True)):
            if r_idx > 15:
                break
            row_str = " ".join(str(c or "") for c in row if c is not None)
            for c in row:
                if c and RE_CERT_NO.search(str(c)):
                    cert_no = clean_text(c)
            if ("기기명" in row_str or "기      기" in row_str) and not raw_device_name:
                for c in row:
                    if c and any(k in str(c) for k in ("시험기", "인장", "압축")):
                        raw_device_name = clean_text(c)
            if "제작회사 및 형식" in row_str or "제작회사" in row_str:
                for c in row:
                    if c and "/" in str(c):
                        maker_name = clean_text(str(c).split("/", 1)[0])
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
    rec_sheet_names.sort(key=lambda name: int(m.group(1)) if (m := RE_SHEET_IDX.search(name)) else 0)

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
            row_t = " ".join(str(c or "") for c in r_vals if c is not None)
            if "최대용량" in row_t:
                for c_i, v in enumerate(r_vals):
                    if v is not None and isinstance(v, (int, float)) and v > 0:
                        cap_val = v
                        for u_c in r_vals[c_i + 1 : c_i + 8]:
                            if u_c and any(u in str(u_c) for u in FORCE_UNITS):
                                cap_unit = str(u_c).replace("(", "").replace(")", "").strip()
                                break
                        break
            if "분해능" in row_t or "분 해 능" in row_t:
                for c_i, v in enumerate(r_vals):
                    if v is not None and isinstance(v, (int, float)) and v > 0:
                        div_val = v
                        for u_c in r_vals[c_i + 1 : c_i + 8]:
                            if u_c and any(u in str(u_c) for u in FORCE_UNITS):
                                div_unit = str(u_c).replace("(", "").replace(")", "").strip()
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
            row_str = " ".join(str(c or "") for c in rows[r])
            if any(m in row_str for m in ("압 축 교 정", "압축교정", "인 장 교 정", "인장교정")):
                method = "인장" if ("인장" in row_str or "인 장" in row_str) else "압축"
                start_data_r = -1
                unit_str = "kN"
                nom_col = 3
                ind_col = 28
                is_dial_type = False

                for dr in range(r + 1, min(r + 8, len(rows))):
                    dr_str = " ".join(str(c or "") for c in rows[dr])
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
                                        if "다이얼평균" in c_str or "지시값" in c_str:
                                            temp_ind = c_idx
                                    elif "상대지시오차" in c_str:
                                        temp_ind = c_idx

                        if temp_nom is None:
                            for search_r in range(dr, min(dr + 3, len(rows))):
                                for c_idx, c_val in enumerate(rows[search_r]):
                                    if c_val is None:
                                        continue
                                    if "기준하중" in str(c_val).replace(" ", "").replace("\n", ""):
                                        temp_nom = c_idx
                                        break
                                if temp_nom is not None:
                                    break

                        if temp_nom is not None:
                            nom_col = temp_nom
                        if temp_ind is not None:
                            ind_col = temp_ind

                        if dr + 1 < len(rows):
                            u_str = " ".join(str(c or "") for c in rows[dr + 1])
                            m_u = RE_UNIT_PAREN.search(u_str)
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
                        crow_str = " ".join(str(c or "") for c in crow)
                        if any(k in crow_str for k in FORCE_STOP_KEYWORDS):
                            break

                        nom = crow[nom_col] if len(crow) > nom_col else None
                        err = crow[ind_col] if len(crow) > ind_col else None

                        if isinstance(nom, str) and RE_INDEX_DOT.match(nom.strip()):
                            break

                        if nom is not None and str(nom).strip() != "":
                            try:
                                f_nom = float(str(nom).replace(",", "").strip())
                                if f_nom > 0:
                                    err_str = "-"
                                    nom_cell = ws.cell(row=curr_r + 1, column=nom_col + 1)
                                    nom_str_formatted = get_formatted_value(nom_cell) or str(f_nom)

                                    if err is not None and str(err).strip() != "-":
                                        if is_dial_type:
                                            ind_cell = ws.cell(row=curr_r + 1, column=ind_col + 1)
                                            err_str = get_formatted_value(ind_cell)
                                            if err_str is None:
                                                err_str = format_meaningful_decimals(
                                                    float(str(err).replace(",", "").strip())
                                                )
                                        else:
                                            f_err = float(str(err).replace(",", "").strip())
                                            err_str = f"{f_err:+.2f} %"

                                    pts.append({"nom": nom_str_formatted, "ind": err_str, "sub": "-"})
                            except Exception:
                                pass
                        curr_r += 1

                    for sr in range(curr_r, min(curr_r + 6, len(rows))):
                        sr_str = " ".join(str(c or "") for c in rows[sr])
                        m_res = RE_FORCE_RES.search(sr_str)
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
                            "fallback_div": res_val_str if res_val_str else f"0.01 {unit_str}",
                            "pts": pts,
                        }
                    )
                    r = curr_r
                    continue
            r += 1

    total_stages = len(stages)
    instruments = []
    for s_idx, stg in enumerate(stages):
        if total_stages > 1:
            dev_disp = f"{raw_device_name}\n<{total_stages}단>" if s_idx == 0 else ""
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

        instruments.append(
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
    return instruments


def _extract_temp_record_sheet_data(wb_src):
    """
    온도 성적서 '기록지' 시트에서:
      1) 최소눈금(값 및 소수점 자리수)
      2) 채널별 교정대상기기의 측정값(설정온도, 측정값 평균, 셀서식 자리수, 실제 소수점 자리수)
    을 추출하여 교정결과 시트와 교차검증에 활용한다.
    """
    result = {
        "min_scale_val": None,
        "min_scale_dec": None,
        "blocks": [],
    }
    if "기록지" not in wb_src.sheetnames:
        return result

    ws_rec = wb_src["기록지"]
    rec_rows = list(ws_rec.iter_rows(max_col=32, values_only=True))

    # 1) 최소눈금 탐색 (상단 1~25행)
    for r_idx, r_vals in enumerate(rec_rows[:25]):
        for c_idx, v in enumerate(r_vals):
            if v is not None and "최소눈금" in str(v).replace(" ", ""):
                for cc in range(c_idx + 1, min(c_idx + 15, len(r_vals))):
                    cv = r_vals[cc]
                    if isinstance(cv, (int, float)) and cv > 0:
                        result["min_scale_val"] = float(cv)
                        scale_dec = get_scale_decimals(cv)
                        fmt_dec = get_format_decimals(ws_rec.cell(r_idx + 1, cc + 1).number_format)
                        result["min_scale_dec"] = scale_dec if scale_dec is not None else fmt_dec
                        break
                if result["min_scale_val"] is not None:
                    break
        if result["min_scale_val"] is not None:
            break

    # 2) 교정대상기기의 측정값 블록 탐색
    r_idx = 0
    total_rows = len(rec_rows)
    while r_idx < total_rows:
        r_vals = rec_rows[r_idx]
        row_str = " ".join(str(v) for v in r_vals if v is not None)
        if "입력값" in row_str and "측정값" in row_str:
            set_col = 1  # 0-based -> B열
            meas_col = None
            avg_col = None
            for c_idx, v in enumerate(r_vals):
                if v is None:
                    continue
                vs = str(v).replace(" ", "").replace("\n", "")
                if "측정값" in vs and meas_col is None:
                    meas_col = c_idx
                elif meas_col is not None and "평균" in vs and avg_col is None:
                    avg_col = c_idx

            if meas_col is None:
                r_idx += 1
                continue

            block_pts = []
            block_fmt_decs = []
            block_actual_decs = []

            cr = r_idx + 1
            empty_streak = 0
            while cr < total_rows:
                crow = rec_rows[cr]
                b_val = crow[set_col] if len(crow) > set_col else None
                m_val = crow[meas_col] if len(crow) > meas_col else None
                a_val = crow[avg_col] if (avg_col is not None and len(crow) > avg_col) else None

                if isinstance(b_val, str) and ("설정" in b_val or "교정" in b_val):
                    break
                if any(
                    v is not None and ("입력값" in str(v) or "기준기의 입력값" in str(v))
                    for v in crow[:10]
                ):
                    break

                if isinstance(b_val, (int, float)):
                    # 3회 측정 행(cr-1, cr, cr+1)의 개별 측정값 수집
                    raw_readings = []
                    for dr in (-1, 0, 1):
                        rr = cr + dr
                        if r_idx < rr < total_rows:
                            rv = rec_rows[rr][meas_col] if len(rec_rows[rr]) > meas_col else None
                            if isinstance(rv, (int, float)):
                                raw_readings.append(float(rv))

                    if isinstance(a_val, (int, float)):
                        meas_val = float(a_val)
                    elif raw_readings:
                        meas_val = sum(raw_readings) / len(raw_readings)
                    elif isinstance(m_val, (int, float)):
                        meas_val = float(m_val)
                    else:
                        meas_val = None

                    fmt_d = get_format_decimals(ws_rec.cell(cr + 1, meas_col + 1).number_format)
                    if fmt_d is not None:
                        block_fmt_decs.append(fmt_d)
                    for rv in raw_readings:
                        block_actual_decs.append(get_decimal_places(rv))

                    block_pts.append({"nom": float(b_val), "meas": meas_val})
                    empty_streak = 0
                else:
                    if m_val is None and a_val is None:
                        empty_streak += 1
                        if empty_streak >= 4:
                            break
                    else:
                        empty_streak = 0
                cr += 1

            if block_pts:
                result["blocks"].append(
                    {
                        "pts": block_pts,
                        "fmt_dec": Counter(block_fmt_decs).most_common(1)[0][0] if block_fmt_decs else None,
                        "actual_dec": max(block_actual_decs) if block_actual_decs else 0,
                    }
                )
            r_idx = cr
            continue
        r_idx += 1

    return result


def _resolve_temp_decimals(rec_scale_dec, res_fmt_dec, rec_meas_fmt_dec, rec_actual_dec, fallback_raw_dec):
    """
    기록지 최소눈금(rec_scale_dec), 교정결과 지시온도 셀서식(res_fmt_dec),
    기록지 측정값 셀서식(rec_meas_fmt_dec)을 3중 교차검증하여 최종 눈금 자리수 결정.
    반환: (확정 res_dec, 경고 메시지 또는 None)
    """
    warning_msg = None

    if rec_scale_dec is not None and res_fmt_dec is not None:
        if rec_scale_dec == res_fmt_dec:
            return rec_scale_dec, None
        # 불일치 발생 -> 기록지 측정값 셀서식까지 포함한 3중 다수결 검증
        votes = [d for d in (rec_scale_dec, res_fmt_dec, rec_meas_fmt_dec) if d is not None]
        top_val, top_cnt = Counter(votes).most_common(1)[0]
        if top_cnt >= 2:
            chosen = top_val
        elif rec_actual_dec is not None and rec_scale_dec >= rec_actual_dec:
            chosen = rec_scale_dec
        else:
            chosen = res_fmt_dec
        warning_msg = (
            f"최소눈금 자리수 불일치 (기록지 최소눈금:{rec_scale_dec}자리 vs "
            f"교정결과 지시온도 서식:{res_fmt_dec}자리) → {chosen}자리로 보정"
        )
        return chosen, warning_msg

    for cand in (rec_scale_dec, res_fmt_dec, rec_meas_fmt_dec):
        if cand is not None:
            return cand, None

    return max(0, fallback_raw_dec or 0), None


def parse_temperature(wb_src, info, validation_warnings=None, fname_label=""):
    raw_device_name = info["raw_device_name"]
    maker_name = info["maker_name"]
    model_name = info["model_name"]
    serial_no = info["serial_no"]

    res_sheets = [s for s in wb_src.sheetnames if s.startswith("교정결과") and "영문" not in s]
    res_sheets.sort(key=lambda s: int(m.group(1)) if (m := RE_SHEET_IDX.search(s)) else 1)

    # 1) 교정결과 첫 시트 메타데이터 보완 (한글/영문 양식 모두 대응)
    if res_sheets:
        ws_r0 = wb_src[res_sheets[0]]
        for r_idx, row in enumerate(ws_r0.iter_rows(max_col=20, values_only=True)):
            if r_idx > 18:
                break
            c3 = str(row[2] if len(row) > 2 else "").replace(" ", "")
            # 한글 양식은 K열(idx 10), 영문 병기 양식은 P열(idx 15)에 값이 위치
            val_cell = clean_text(row[10] if len(row) > 10 and row[10] is not None else "")
            if not val_cell and len(row) > 15 and row[15] is not None:
                val_cell = clean_text(row[15])
            if not val_cell:
                continue

            if ("기기명" in c3 or c3.lower() == "object") and not raw_device_name:
                raw_device_name = val_cell
            if ("제작회사" in c3 or "manufacturer" in c3.lower()):
                parts = val_cell.split("/", 1)
                if not maker_name:
                    maker_name = clean_text(parts[0])
                if len(parts) > 1 and not model_name:
                    model_name = clean_text(parts[1])
            if ("기기번호" in c3 or "serialnumber" in c3.lower()) and not serial_no:
                serial_no = val_cell

    if not raw_device_name:
        raw_device_name = "온도 기록계(센서제외)"

    # 2) 기록지 시트에서 최소눈금 및 교정대상기기의 측정값 추출 (교차검증용)
    rec_data = _extract_temp_record_sheet_data(wb_src)

    # 3) 교정결과 시트들에서 채널별 기준온도/지시온도 및 셀서식 추출
    temp_channels = []
    for sname in res_sheets:
        ws_temp = wb_src[sname]
        rows_temp = list(ws_temp.iter_rows(max_col=26, values_only=True))

        sheet_sensor_type = "K"
        for r_idx in range(min(22, len(rows_temp))):
            r_str = " ".join(str(v or "") for v in rows_temp[r_idx])
            if "온도교정" in r_str or "온도 교정" in r_str:
                m_t = RE_TEMP_TYPE.search(r_str)
                if m_t:
                    sheet_sensor_type = clean_sensor_type(m_t.group(1))
                    break

        r_i = 0
        while r_i < len(rows_temp):
            r_vals = rows_temp[r_i]
            r_str = " ".join(str(v or "") for v in r_vals if v is not None)
            m_ch = RE_CH_LABEL.search(r_str)
            if m_ch:
                ch_label = m_ch.group(1).strip()

                indiv_serial = ""
                m_sn = RE_INDIV_SERIAL.search(r_str)
                if m_sn:
                    indiv_serial = clean_text(re.sub(r"\(단위.*?\)", "", m_sn.group(1).strip()))

                ch_type = sheet_sensor_type
                m_local_t = RE_TEMP_TYPE.search(r_str)
                if m_local_t:
                    ch_type = clean_sensor_type(m_local_t.group(1))

                nom_col = None
                ind_col = None
                data_start = None
                for dr in range(r_i + 1, min(r_i + 5, len(rows_temp))):
                    d_row = rows_temp[dr]
                    d_str = " ".join(str(v or "") for v in d_row if v is not None)
                    if "기준온도" in d_str and "지시온도" in d_str:
                        for c_idx, v in enumerate(d_row):
                            if v and "기준온도" in str(v):
                                nom_col = c_idx
                            if v and "지시온도" in str(v):
                                ind_col = c_idx
                        data_start = dr + 1
                        if data_start < len(rows_temp):
                            sub_str = " ".join(str(v or "") for v in rows_temp[data_start] if v is not None)
                            if "기준온도-지시온도" in sub_str or "신뢰수준" in sub_str or "℃" in sub_str:
                                data_start += 1
                        break

                pts = []
                ind_fmt_decs = []
                if data_start and nom_col is not None and ind_col is not None:
                    curr = data_start
                    while curr < len(rows_temp):
                        crow = rows_temp[curr]
                        c_str = " ".join(str(v or "") for v in crow if v is not None)
                        if any(k in c_str for k in TEMP_STOP_KEYWORDS):
                            break
                        if RE_CH_LABEL.search(c_str):
                            break
                        if "온도교정" in c_str or "기기명" in c_str:
                            break

                        v_nom = crow[nom_col] if len(crow) > nom_col else None
                        v_ind = crow[ind_col] if len(crow) > ind_col else None
                        if v_nom is not None:
                            try:
                                f_nom = float(str(v_nom).replace(",", "").strip())
                                f_ind = float(str(v_ind).replace(",", "").strip()) if v_ind is not None else None
                                fmt_d = get_format_decimals(ws_temp.cell(curr + 1, ind_col + 1).number_format)
                                if fmt_d is not None:
                                    ind_fmt_decs.append(fmt_d)
                                pts.append(
                                    {
                                        "nom": f_nom,
                                        "ind": f_ind,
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
                        "res_fmt_dec": Counter(ind_fmt_decs).most_common(1)[0][0] if ind_fmt_decs else None,
                        "pts": pts,
                    }
                )
            r_i += 1

    # 단일 채널 파싱 (동적 헤더 탐색 + 폴백)
    if not temp_channels and res_sheets:
        ws_res_single = wb_src[res_sheets[0]]
        res_rows = list(ws_res_single.iter_rows(max_col=26, values_only=True))
        fallback_type = "K"
        for r in range(10, min(19, len(res_rows))):
            val_t = " ".join(str(v or "") for v in res_rows[r][:8])
            if "온도교정" in val_t or "온도 교정" in val_t:
                m_s = RE_TEMP_TYPE.search(val_t)
                if m_s:
                    fallback_type = clean_sensor_type(m_s.group(1))
                break

        nom_col = 2
        ind_col = 10
        data_start = 17
        for hr in range(12, min(22, len(res_rows))):
            h_str = " ".join(str(v or "") for v in res_rows[hr] if v is not None)
            if "기준온도" in h_str and "지시온도" in h_str:
                for c_idx, v in enumerate(res_rows[hr]):
                    if v and "기준온도" in str(v):
                        nom_col = c_idx
                    if v and "지시온도" in str(v):
                        ind_col = c_idx
                data_start = hr + 1
                if data_start < len(res_rows):
                    sub_str = " ".join(str(v or "") for v in res_rows[data_start] if v is not None)
                    if "기준온도-지시온도" in sub_str or "신뢰수준" in sub_str or "℃" in sub_str:
                        data_start += 1
                break

        pts = []
        ind_fmt_decs = []
        for r in range(data_start, min(data_start + 20, len(res_rows))):
            crow = res_rows[r]
            c_str = " ".join(str(v or "") for v in crow if v is not None)
            if any(k in c_str for k in TEMP_STOP_KEYWORDS):
                break
            v_nom = crow[nom_col] if len(crow) > nom_col else None
            v_ind = crow[ind_col] if len(crow) > ind_col else None
            if v_nom is not None and isinstance(v_nom, (int, float)):
                f_ind = float(v_ind) if isinstance(v_ind, (int, float)) else None
                fmt_d = get_format_decimals(ws_res_single.cell(r + 1, ind_col + 1).number_format)
                if fmt_d is not None:
                    ind_fmt_decs.append(fmt_d)
                pts.append(
                    {
                        "nom": float(v_nom),
                        "ind": f_ind,
                        "ind_raw": v_ind,
                        "sub": "-",
                    }
                )
                if len(pts) >= 10:
                    break

        temp_channels.append(
            {
                "ch_label": "",
                "indiv_serial": "",
                "sensor_type": fallback_type,
                "res_fmt_dec": Counter(ind_fmt_decs).most_common(1)[0][0] if ind_fmt_decs else None,
                "pts": pts,
            }
        )

    total_ch = len(temp_channels)
    clean_base_dev = (
        raw_device_name.replace("온도지시조절계", "온도 지시 조절계")
        .replace("온도기록계", "온도 기록계")
        .replace("온도지시계", "온도 지시계")
    )
    # 2채널 이상일 경우 기기명 끝에 [chN] 표기, 1CH 단일 채널은 CH 미표기
    dev_name_disp = f"{clean_base_dev} [ch{total_ch}]" if total_ch >= 2 else clean_base_dev
    # '온도 지시 조절계' 기준온도는 무조건 1의 자리(정수)로 표시
    force_int_nom = "조절계" in clean_base_dev

    instruments = []
    rec_blocks = rec_data["blocks"]
    rec_scale_val = rec_data["min_scale_val"]
    rec_scale_dec = rec_data["min_scale_dec"]
    tag_prefix = f"[{fname_label or info['cert_no']}]"

    for ch_idx, ch in enumerate(temp_channels):
        rec_block = rec_blocks[ch_idx] if ch_idx < len(rec_blocks) else None
        rec_meas_fmt_dec = rec_block["fmt_dec"] if rec_block else None
        rec_actual_dec = rec_block["actual_dec"] if rec_block else None

        fallback_raw_dec = 0
        for p in ch["pts"]:
            if p.get("ind_raw") is not None:
                fallback_raw_dec = max(fallback_raw_dec, get_decimal_places(p["ind_raw"]))

        # 최소눈금 / 교정결과 지시온도 서식 / 기록지 측정값 서식 3중 교차검증
        res_dec, dec_warn = _resolve_temp_decimals(
            rec_scale_dec=rec_scale_dec,
            res_fmt_dec=ch.get("res_fmt_dec"),
            rec_meas_fmt_dec=rec_meas_fmt_dec,
            rec_actual_dec=rec_actual_dec,
            fallback_raw_dec=fallback_raw_dec,
        )
        if dec_warn and validation_warnings is not None:
            ch_tag = f" ({ch['ch_label']})" if ch["ch_label"] else ""
            validation_warnings.append(f"{tag_prefix}{ch_tag} {dec_warn}")

        if rec_scale_val is not None and rec_scale_dec == res_dec:
            div_str = f"{format_meaningful_decimals(rec_scale_val)} ℃"
        else:
            div_str = f"0.{'0' * (res_dec - 1)}1 ℃" if res_dec > 0 else "1 ℃"

        # 기록지 시트 측정값과 교차검증하며 최종 측정점 리스트 생성
        rec_pts = rec_block["pts"] if rec_block else []
        step_tol = (10.0 ** (-res_dec)) + 1e-6

        final_pts = []
        for p_idx, p in enumerate(ch["pts"]):
            nom_f = float(p["nom"])
            res_ind = p["ind"]

            # 기록지 시트에서 동일 기준온도 측정점 매칭
            rec_meas = None
            if p_idx < len(rec_pts) and abs(rec_pts[p_idx]["nom"] - nom_f) < 1e-6:
                rec_meas = rec_pts[p_idx]["meas"]
            else:
                for rp in rec_pts:
                    if abs(rp["nom"] - nom_f) < 1e-6:
                        rec_meas = rp["meas"]
                        break

            # 교정결과 지시온도 우선 사용 (누락 시 기록지 측정값으로 폴백)
            if res_ind is not None:
                ind_str = format_number(res_ind, res_dec)
                # 기록지 측정값과 교차검증 (1눈금 초과 불일치 시 경고)
                if rec_meas is not None:
                    rec_str = format_number(rec_meas, res_dec)
                    if abs(float(ind_str) - float(rec_str)) > step_tol:
                        if validation_warnings is not None:
                            ch_tag = f" ({ch['ch_label']})" if ch["ch_label"] else ""
                            validation_warnings.append(
                                f"{tag_prefix}{ch_tag} 기준온도 {format_number(nom_f, 0)}℃ 측정값 불일치 "
                                f"(교정결과:{ind_str} vs 기록지:{rec_str})"
                            )
            elif rec_meas is not None:
                ind_str = format_number(rec_meas, res_dec)
            else:
                ind_str = "-"

            nom_str = format_number(nom_f, 0) if force_int_nom else format_number(nom_f, res_dec)
            final_pts.append({"nom": nom_str, "ind": ind_str, "sub": "-"})

        max_channel_str = f"({ch['ch_label']})" if (total_ch >= 2 and ch["ch_label"]) else ""

        final_serial = ch["indiv_serial"] if ch["indiv_serial"] else serial_no
        if not final_serial or final_serial == "교정결과 참조":
            final_serial = serial_no if serial_no != "교정결과 참조" else ""

        instruments.append(
            {
                "type_kind": "온도기록계",
                "cert_no": info["cert_no"],
                "device_name": dev_name_disp,
                "maker": maker_name,
                "model": model_name,
                "serial": final_serial,
                "max_str": max_channel_str,
                "div_str": div_str,
                "res_dec": res_dec,
                "gubun": ch["sensor_type"],
                "pts": final_pts,
                "is_sub_channel": ch_idx > 0,
            }
        )
    return instruments


def parse_pressure(wb_src, info):
    result_sheet_names = [s for s in wb_src.sheetnames if s.startswith("교정결과") and "영문" not in s]
    ws_res = wb_src[result_sheet_names[0]] if result_sheet_names else wb_src.active
    rows_res_p = list(ws_res.iter_rows(values_only=True))

    p_dev_name = info["raw_device_name"]
    p_maker = info["maker_name"]
    p_capacity = info["capacity_raw"]
    p_serial = info["serial_no"]

    for row in rows_res_p:
        for c in row:
            if not c:
                continue
            cs = str(c).strip()
            if ("기기명" in cs or "기   기   명" in cs) and ":" in cs and not p_dev_name:
                p_dev_name = clean_text(cs.split(":", 1)[1])
            elif ("제작회사" in cs or "제 작 회 사" in cs) and ":" in cs and not p_maker:
                p_maker = clean_text(cs.split(":", 1)[1])
            elif ("형식" in cs or "형   식" in cs) and ":" in cs:
                val_f = clean_text(cs.split(":", 1)[1])
                if val_f:
                    p_capacity = val_f
            elif ("기기번호" in cs or "기   기   번   호" in cs) and ":" in cs and not p_serial:
                p_serial = clean_text(cs.split(":", 1)[1])

    if not p_dev_name:
        p_dev_name = "차압계" if "차압" in info["capacity_raw"] else "게이지압용 압력계(다이얼형)"

    p_div_str = ""
    rows_rec_all = None
    ws_rec_p = None
    if "기록지" in wb_src.sheetnames:
        ws_rec_p = wb_src["기록지"]
        rows_rec_all = list(ws_rec_p.iter_rows(values_only=True))
        min_scale = None
        resolution = None
        p_unit = ""

        for r_i, r_vals in enumerate(rows_rec_all):
            row_text = " ".join(str(v or "") for v in r_vals)
            if "최소 눈금" in row_text or "최소눈금" in row_text:
                if r_i + 1 < len(rows_rec_all):
                    next_r = rows_rec_all[r_i + 1]
                    for c_i, v in enumerate(r_vals):
                        if v and ("최소 눈금" in str(v) or "최소눈금" in str(v)):
                            val_m = next_r[c_i]
                            if val_m is not None and isinstance(val_m, (int, float)):
                                min_scale = val_m
                                for u_val in next_r[c_i + 1 : c_i + 12]:
                                    if u_val and any(u in str(u_val) for u in PRESSURE_UNITS_REC):
                                        p_unit = str(u_val).replace("(", "").replace(")", "").strip()
                                        break
                        if v and "분해능" in str(v):
                            val_d = next_r[c_i]
                            if val_d is not None and isinstance(val_d, (int, float)):
                                resolution = val_d
                                if not p_unit:
                                    for u_val in next_r[c_i + 1 : c_i + 12]:
                                        if u_val and any(u in str(u_val) for u in PRESSURE_UNITS_REC):
                                            p_unit = str(u_val).replace("(", "").replace(")", "").strip()
                                            break
                    if min_scale is not None and resolution is not None:
                        break

        if min_scale is not None and resolution is not None and resolution > 0:
            ratio = min_scale / resolution
            r_str = f"{int(ratio) if float(ratio).is_integer() else ratio}"
            m_str = f"{int(min_scale) if float(min_scale).is_integer() else min_scale}"
            p_div_str = f"{m_str}({r_str}) {p_unit}".strip()

    pts = []
    is_diff_pressure = ("차압" in p_dev_name) or ("차압" in info["raw_device_name"])

    if is_diff_pressure and ws_rec_p is not None and rows_rec_all is not None:
        hidden_rec = get_hidden_rows(ws_rec_p)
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
            unit_row = rows_rec_all[row_1st_header + 1] if row_1st_header + 1 < len(rows_rec_all) else ()
            col_nom = None
            for c_back in range(col_1st - 1, -1, -1):
                if c_back < len(unit_row) and unit_row[c_back] is not None and str(unit_row[c_back]).strip() != "":
                    col_nom = c_back
                    press_unit = str(unit_row[c_back]).replace("(", "").replace(")", "").strip()
                    break

            if col_nom is None:
                col_nom = col_1st - 1
            if not press_unit and col_1st < len(unit_row) and unit_row[col_1st]:
                press_unit = str(unit_row[col_1st]).replace("(", "").replace(")", "").strip()

            col_pt = 1
            for c_check in range(0, col_nom):
                c_header = str(rows_rec_all[row_1st_header - 1][c_check] if row_1st_header - 1 >= 0 else "")
                if "측정점" in c_header:
                    col_pt = c_check
                    break

            start_data_r = -1
            for r_scan in range(row_1st_header + 1, min(row_1st_header + 6, len(rows_rec_all))):
                if (r_scan + 1) in hidden_rec:
                    continue
                v_test = rows_rec_all[r_scan][col_1st] if len(rows_rec_all[r_scan]) > col_1st else None
                try:
                    if v_test is not None:
                        float(str(v_test).replace(" ", "").replace(",", ""))
                        start_data_r = r_scan
                        break
                except ValueError:
                    pass

            raw_points = []
            if start_data_r != -1:
                for r_data in range(start_data_r, len(rows_rec_all)):
                    if (r_data + 1) in hidden_rec:
                        continue
                    v_nom_cell = ws_rec_p.cell(row=r_data + 1, column=col_nom + 1)
                    v_ind_cell = ws_rec_p.cell(row=r_data + 1, column=col_1st + 1)

                    raw_nom = format_meaningful_decimals(v_nom_cell.value)
                    raw_ind = get_formatted_value(v_ind_cell)
                    v_pt = rows_rec_all[r_data][col_pt] if len(rows_rec_all[r_data]) > col_pt else None

                    if raw_nom == "-" and raw_ind is None:
                        break
                    try:
                        f_nom = float(str(v_nom_cell.value).replace(" ", "").replace(",", ""))
                        f_ind = (
                            float(str(v_ind_cell.value).replace(" ", "").replace(",", ""))
                            if raw_ind is not None
                            else None
                        )
                        try:
                            pt_num = int(float(str(v_pt).strip())) if v_pt is not None else len(raw_points) + 1
                        except Exception:
                            pt_num = len(raw_points) + 1
                        raw_points.append(
                            {
                                "pt": pt_num,
                                "nom_f": f_nom,
                                "ind_f": f_ind,
                                "raw_nom": raw_nom,
                                "raw_ind": raw_ind if raw_ind is not None else "-",
                            }
                        )
                    except Exception:
                        break

            if raw_points:
                peak_idx = 0
                max_val = -float("inf")
                for idx, item in enumerate(raw_points):
                    if item["nom_f"] >= max_val:
                        max_val = item["nom_f"]
                        peak_idx = idx
                    else:
                        break
                sliced_points = raw_points[: peak_idx + 1]
                if sliced_points[0]["pt"] == 1 and abs(sliced_points[0]["nom_f"]) < 1e-7:
                    sliced_points = sliced_points[1:]

                for p_i, item in enumerate(sliced_points[:10]):
                    nom_final = f"{item['raw_nom']} {press_unit}" if p_i == 0 and press_unit else item["raw_nom"]
                    ind_final = (
                        f"{item['raw_ind']} {press_unit}"
                        if p_i == 0 and press_unit and item["raw_ind"] != "-"
                        else item["raw_ind"]
                    )
                    pts.append({"nom": nom_final, "ind": ind_final, "sub": "-"})
    else:
        hidden_res = get_hidden_rows(ws_res)
        data_start_r = -1
        press_unit = "MPa"
        std_col = 15
        ind_col = 35

        for r_i, r_vals in enumerate(rows_res_p):
            row_str = " ".join(str(v or "") for v in r_vals)
            if ("표준" in row_str and "압력" in row_str and "지시" in row_str) or (
                "표준기" in row_str and "지시" in row_str
            ):
                for c_i, v in enumerate(r_vals):
                    if v and "표준" in str(v) and "압력" in str(v):
                        std_col = c_i
                    elif v and "지시" in str(v):
                        ind_col = c_i

                for offset in (1, 2, 3):
                    if r_i + offset < len(rows_res_p):
                        unit_row_str = " ".join(str(v or "") for v in rows_res_p[r_i + offset])
                        for u in PRESSURE_UNITS_RES:
                            if u in unit_row_str:
                                press_unit = u
                                break
                        if press_unit != "MPa":
                            break

                for check_r in range(r_i + 1, min(r_i + 6, len(rows_res_p))):
                    if (check_r + 1) in hidden_res:
                        continue
                    v_check = rows_res_p[check_r][std_col] if len(rows_res_p[check_r]) > std_col else None
                    try:
                        if v_check is not None:
                            float(str(v_check).replace(",", ""))
                            data_start_r = check_r
                            break
                    except ValueError:
                        pass
                break

        if data_start_r != -1:
            for r_i in range(data_start_r, min(data_start_r + 25, len(rows_res_p))):
                if (r_i + 1) in hidden_res:
                    continue
                crow_str = " ".join(str(v or "") for v in rows_res_p[r_i])
                if any(k in crow_str for k in ("*", "※", "끝.")):
                    break

                std_cell = ws_res.cell(row=r_i + 1, column=std_col + 1)
                ind_cell = ws_res.cell(row=r_i + 1, column=ind_col + 1)
                if std_cell.value is not None:
                    try:
                        f_std = float(str(std_cell.value).replace(",", ""))
                        if abs(f_std) < 1e-7 and not pts:
                            continue
                        std_s = format_meaningful_decimals(std_cell.value)
                        if std_s != "-":
                            std_s = f"{std_s} {press_unit}".strip()
                        ind_s = get_formatted_value(ind_cell)
                        ind_s = f"{ind_s} {press_unit}".strip() if ind_s is not None else "-"
                        pts.append({"nom": std_s, "ind": ind_s, "sub": "-"})
                        if len(pts) >= 10:
                            break
                    except Exception:
                        pass

    return [
        {
            "type_kind": "압력계",
            "cert_no": info["cert_no"],
            "device_name": p_dev_name.replace("게이지압용 ", "게이지압용\n"),
            "maker": p_maker,
            "model": "",
            "serial": p_serial,
            "max_str": p_capacity,
            "div_str": p_div_str,
            "res_dec": 0,
            "gubun": "",
            "pts": pts,
        }
    ]


def parse_balance(wb_src, info):
    raw_device_name = info["raw_device_name"]
    maker_name = info["maker_name"]
    serial_no = info["serial_no"]
    capacity_raw = info["capacity_raw"]
    scale_raw = info["scale_raw"]

    if "교정결과" in wb_src.sheetnames:
        ws_res = wb_src["교정결과"]
        for row in ws_res.iter_rows(min_row=1, max_row=20, max_col=12, values_only=True):
            c4 = str(row[3] if len(row) > 3 else "").replace(" ", "")
            c10 = clean_text(row[9] if len(row) > 9 else "")
            if "제작회사" in c4 and not maker_name:
                maker_name = clean_text(c10.split("/", 1)[0])
            if "기기번호" in c4 and not serial_no:
                serial_no = c10
            if "최대용량" in c4 and not capacity_raw:
                capacity_raw = c10
            if "분해능" in c4 and not scale_raw:
                scale_raw = c10

    gubun_val = "크레인" if "크레인" in raw_device_name else ""
    max_str, div_str, _ = format_capacity_and_resolution_robust(capacity_raw, scale_raw)

    pts = []
    if "기록지" in wb_src.sheetnames:
        ws_rec = wb_src["기록지"]
        hidden_rec = get_hidden_rows(ws_rec)
        rec_rows = list(ws_rec.iter_rows(max_col=14, values_only=True))

        nom_col = 2
        avg_col = 7
        data_start_row = None

        for r_idx, row_vals in enumerate(rec_rows):
            row_str = " ".join(str(v) for v in row_vals if v is not None)
            if "직선성" in row_str:
                for hr_idx in range(r_idx + 1, min(r_idx + 6, len(rec_rows))):
                    for hc_idx, hv_raw in enumerate(rec_rows[hr_idx]):
                        hv = str(hv_raw or "").strip()
                        if "명목값" in hv:
                            nom_col = hc_idx + 1
                        elif "평균값" in hv or hv == "평균":
                            avg_col = hc_idx + 1
                            data_start_row = hr_idx + 2
                if data_start_row is None:
                    data_start_row = r_idx + 4
                break

        if data_start_row is not None:
            first_valid_row_checked = False
            for r in range(data_start_row, len(rec_rows) + 1):
                if r in hidden_rec:
                    continue
                row_vals = rec_rows[r - 1][:11]
                row_str = " ".join(str(v) for v in row_vals if v is not None)
                if any(k in row_str for k in BAL_STOP_KEYWORDS):
                    break

                raw_nom = rec_rows[r - 1][nom_col - 1] if len(rec_rows[r - 1]) >= nom_col else None
                if raw_nom is None or str(raw_nom).strip() == "":
                    continue
                try:
                    f_nom = float(str(raw_nom).replace(",", "").strip())
                except ValueError:
                    continue

                if not first_valid_row_checked:
                    first_valid_row_checked = True
                    if abs(f_nom) < 1e-9:
                        continue

                nom_str = get_formatted_value(ws_rec.cell(r, nom_col))
                avg_str = get_formatted_value(ws_rec.cell(r, avg_col))
                pts.append(
                    {
                        "nom": nom_str if nom_str is not None else "-",
                        "ind": avg_str if avg_str is not None else "-",
                        "sub": "-",
                    }
                )
                if len(pts) >= 10:
                    break

    if not pts and "교정결과" in wb_src.sheetnames:
        ws_res = wb_src["교정결과"]
        start_r = 0
        for r in range(1, min(26, ws_res.max_row + 1)):
            if "저울지시값" in str(ws_res.cell(r, 3).value or ""):
                start_r = r + 1
                break

        if start_r > 0:
            first_checked = False
            for r in range(start_r, min(start_r + 20, ws_res.max_row + 1)):
                ind_cell = ws_res.cell(r, 3)
                std_cell = ws_res.cell(r, 9)
                val_str = str(ind_cell.value or "")
                if "※" in val_str or "끝" in val_str:
                    break
                if ind_cell.value is None and std_cell.value is None:
                    continue
                try:
                    f_ind = float(str(ind_cell.value).replace(",", "").strip())
                except ValueError:
                    continue
                if not first_checked:
                    first_checked = True
                    if abs(f_ind) < 1e-9:
                        continue
                pts.append(
                    {
                        "nom": format_meaningful_decimals(std_cell.value)
                        if std_cell.value is not None
                        else format_meaningful_decimals(ind_cell.value),
                        "ind": get_formatted_value(ind_cell) or "-",
                        "sub": "-",
                    }
                )
                if len(pts) >= 10:
                    break

    dev_disp = (
        "전기식 지시 저울\n(크레인)"
        if "크레인" in raw_device_name
        else raw_device_name.replace("전기식지시저울", "전기식 지시 저울")
    )
    if not dev_disp:
        dev_disp = "전기식 지시 저울"

    return [
        {
            "type_kind": "전기식 저울",
            "cert_no": info["cert_no"],
            "device_name": dev_disp,
            "maker": maker_name,
            "model": "",
            "serial": serial_no,
            "max_str": max_str,
            "div_str": div_str,
            "res_dec": 0,
            "gubun": gubun_val,
            "pts": pts,
        }
    ]


def apply_header_client_and_certs(ws_target, client_name, ref_cert_str):
    """
    기록지 상단 1행(업체명 기재란)에 업체명(좌측)과 참고 성적서번호(우측)를 배치한다.
    A1:F1 병합 신규 양식 및 기존 양식 모두 호환.
    """
    merged_a1_f1 = any(str(rng) == "A1:F1" for rng in ws_target.merged_cells.ranges)
    base_font = copy(ws_target["A1"].font)
    thin = Side(style="thin")

    client_text = f"업체명: {client_name}" if client_name else "업체명:"

    if merged_a1_f1:
        if ref_cert_str:
            ws_target.unmerge_cells("A1:F1")
            # 참고 번호 길이에 따라 좌/우 병합 폭 자동 배분
            split_col = 4 if len(ref_cert_str) <= 13 else 3
            left_end = openpyxl.utils.get_column_letter(split_col)
            right_start = openpyxl.utils.get_column_letter(split_col + 1)

            ws_target.merge_cells(f"A1:{left_end}1")
            ws_target.merge_cells(f"{right_start}1:F1")

            cell_left = ws_target["A1"]
            cell_left.value = client_text
            cell_left.font = copy(base_font)
            cell_left.alignment = Alignment(
                horizontal="left", vertical="center", wrap_text=False, shrink_to_fit=True
            )

            cell_right = ws_target[f"{right_start}1"]
            cell_right.value = ref_cert_str
            cell_right.font = copy(base_font)
            cell_right.alignment = Alignment(
                horizontal="right", vertical="center", wrap_text=False, shrink_to_fit=True
            )

            # A1~F1 외곽 테두리 유지, 내부 구분선 제거하여 하나의 칸처럼 표현
            for col_idx in range(1, 7):
                c = ws_target.cell(row=1, column=col_idx)
                c.border = Border(
                    left=thin if col_idx == 1 else None,
                    right=thin if col_idx == 6 else None,
                    top=thin,
                    bottom=thin,
                )
        else:
            ws_target["A1"].value = client_text
            ws_target["A1"].alignment = Alignment(
                horizontal="left", vertical="center", wrap_text=False, shrink_to_fit=True
            )
    else:
        if client_name:
            ws_target["C1"] = str(client_name)
            ws_target["C1"].alignment = Alignment(horizontal="left", vertical="center")
        if ref_cert_str:
            ws_target["F1"] = ref_cert_str
            ws_target["F1"].font = copy(base_font)
            ws_target["F1"].alignment = Alignment(
                horizontal="right", vertical="center", shrink_to_fit=True
            )


def process_uploaded_files(uploaded_files):
    all_instruments = []
    global_client_name = ""
    ref_cert_tags = []
    ref_cert_seen = set()
    error_files = []
    validation_warnings = []

    for file_idx, file in enumerate(uploaded_files, start=1):
        fname = os.path.basename(file.name).upper()
        wb_src = None
        try:
            wb_src = safe_load_workbook(file, data_only=True)
            info = parse_basic_info(wb_src)

            if info["client_name"] and not global_client_name:
                global_client_name = info["client_name"]

            raw_dev = info["raw_device_name"]
            if "호퍼" in raw_dev:
                file_instruments = parse_hopper(wb_src, info)
            elif fname.startswith("F") or any(k in raw_dev for k in ("시험기", "인장", "압축", "만능")):
                file_instruments = parse_force(wb_src, info)
            elif fname.startswith("T") or any(k in raw_dev for k in ("온도", "기록계", "조절계")):
                file_instruments = parse_temperature(
                    wb_src,
                    info,
                    validation_warnings=validation_warnings,
                    fname_label=os.path.basename(file.name),
                )
            elif (
                fname.startswith("P")
                or any(k in raw_dev for k in ("압력", "진공", "차압"))
                or any(u in info["capacity_raw"] for u in ("bar", "MPa", "kPa", "mmH2O"))
            ):
                file_instruments = parse_pressure(wb_src, info)
            else:
                file_instruments = parse_balance(wb_src, info)

            # 참고된 성적서 번호 수집 (중복 제거, 순서 유지)
            cert_candidate = (
                file_instruments[0]["cert_no"]
                if file_instruments and file_instruments[0].get("cert_no")
                else info["cert_no"]
            )
            ref_tag = extract_ref_cert_tag(cert_candidate, fname)
            if ref_tag and ref_tag not in ref_cert_seen:
                ref_cert_seen.add(ref_tag)
                ref_cert_tags.append(ref_tag)

            for sub_i, inst in enumerate(file_instruments):
                inst["cert_file_no"] = file_idx if sub_i == 0 else ""
                all_instruments.append(inst)

        except Exception as file_err:
            error_files.append(f"{file.name} ({type(file_err).__name__}: {file_err})")
        finally:
            if wb_src is not None:
                try:
                    wb_src.close()
                except Exception:
                    pass

    return all_instruments, global_client_name, ref_cert_tags, error_files, validation_warnings


def build_output_workbook(
    template_file,
    max_slots_per_page,
    all_instruments,
    global_client_name,
    ref_cert_tags,
    del_number,
    del_nominal,
    del_data,
):
    placements = []
    curr_slot = 0
    total_slots_used = 0

    for inst in all_instruments:
        slots_for_inst = 2 if len(inst["pts"]) > 5 else 1
        total_slots_used += slots_for_inst

        if (curr_slot % max_slots_per_page) + slots_for_inst > max_slots_per_page:
            curr_slot = ((curr_slot // max_slots_per_page) + 1) * max_slots_per_page

        page_idx = curr_slot // max_slots_per_page
        slot_in_page = curr_slot % max_slots_per_page
        placements.append((inst, page_idx, slot_in_page))
        curr_slot += slots_for_inst

    total_pages_needed = max(1, (curr_slot + max_slots_per_page - 1) // max_slots_per_page)
    max_row_limit = 3 + max_slots_per_page * 6
    ref_cert_str = " ".join(ref_cert_tags)

    wb_out = openpyxl.load_workbook(template_file)
    ws_template = wb_out["교정점검표"]

    sheet_list = [ws_template]
    for p in range(2, total_pages_needed + 1):
        ws_new = wb_out.copy_worksheet(ws_template)
        ws_new.title = f"교정점검표 ({p})"
        sheet_list.append(ws_new)

    center_align = Alignment(horizontal="center", vertical="center")
    wrap_center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for ws_target in sheet_list:
        apply_header_client_and_certs(ws_target, global_client_name, ref_cert_str)

        ws_target["H1"] = "-"
        ws_target["H1"].alignment = center_align
        ws_target["H2"] = "-"
        ws_target["H2"].alignment = center_align
        ws_target["I2"] = "   月    日"
        ws_target["I2"].alignment = center_align

        for slot_i in range(max_slots_per_page):
            ws_target.cell(row=4 + slot_i * 6, column=1, value="")

    preview_rows = []
    for inst, page_idx, slot_in_page in placements:
        pts = inst["pts"]
        res_dec = inst["res_dec"]
        ws_curr = sheet_list[page_idx]
        start_row = 4 + slot_in_page * 6

        if not del_number and inst["cert_file_no"]:
            ws_curr.cell(row=start_row, column=1, value=inst["cert_file_no"])

        is_sub = bool(inst.get("is_sub_channel"))
        dev_name_to_write = "" if is_sub else str(inst["device_name"])
        cell_dev = ws_curr.cell(row=start_row, column=2, value=dev_name_to_write)
        cell_dev.alignment = wrap_center_align

        # 서브채널(2번째 채널/조)부터 제조사 공란 처리. 단, 자동 호퍼 저울 기기번호는 전부 기재
        if is_sub:
            maker_to_write = ""
            model_to_write = ""
            serial_to_write = str(inst["serial"]) if inst["type_kind"] == "호퍼 저울" else ""
        else:
            maker_to_write = str(inst["maker"])
            model_to_write = "" if inst["type_kind"] in ("압력계", "힘 시험기") else str(inst["model"])
            serial_to_write = str(inst["serial"])

        ws_curr.cell(row=start_row, column=3, value=maker_to_write)
        ws_curr.cell(row=start_row + 3, column=3, value=model_to_write)
        ws_curr.cell(row=start_row, column=4, value=serial_to_write)
        ws_curr.cell(row=start_row, column=5, value=str(inst["max_str"]))
        ws_curr.cell(row=start_row + 3, column=5, value=str(inst["div_str"]))
        ws_curr.cell(row=start_row, column=6, value=str(inst["gubun"]))

        nom_preview_list = []
        ind_preview_list = []

        for p_idx, pt in enumerate(pts[:10]):
            target_r = start_row + PT_ROW_OFFSETS[p_idx]
            if target_r > max_row_limit:
                break

            nom_val_str = pt["nom"] if isinstance(pt["nom"], str) else format_number(pt["nom"], res_dec)

            if isinstance(pt["ind"], str):
                ind_val_str = pt["ind"]
            else:
                ind_base = format_number(pt["ind"], res_dec)
                sub_val = pt.get("sub", "-")
                if sub_val != "-" and sub_val != 0 and sub_val != "0":
                    ind_val_str = f"{ind_base} (가:{format_sub_weight(sub_val)})"
                else:
                    ind_val_str = ind_base

            nom_preview_list.append(nom_val_str)
            ind_preview_list.append(ind_val_str)

            if not del_nominal:
                ws_curr.cell(row=target_r, column=7, value=nom_val_str)
            if not del_data:
                ws_curr.cell(row=target_r, column=8, value=ind_val_str)

        ws_curr.cell(row=start_row, column=9, value="")

        preview_rows.append(
            {
                "No": inst["cert_file_no"] if inst["cert_file_no"] else "-",
                "분류": inst["type_kind"],
                "기기명": dev_name_to_write.replace("\n", " ") if dev_name_to_write else "(상동/서브채널)",
                "제조사": maker_to_write if maker_to_write else "(상동)",
                "모델": model_to_write if model_to_write else "-",
                "기기번호": serial_to_write if serial_to_write else "(상동)",
                "MAX / DIV": f"{inst['max_str']} / {inst['div_str']}".strip(" /"),
                "※(구분)": inst["gubun"] if inst["gubun"] else "-",
                "범위 (명목값)": " , ".join(nom_preview_list),
                "측정결과 (지시/평균값)": " , ".join(ind_preview_list),
            }
        )

    output_buffer = io.BytesIO()
    wb_out.save(output_buffer)
    output_buffer.seek(0)
    wb_out.close()

    return output_buffer, preview_rows, total_slots_used, total_pages_needed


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
# [실행부: 엑셀 파싱 및 기록지 생성]
# ==============================================================================
if uploaded_files and st.session_state.get("sort_enabled", False):
    def sort_key(file_obj):
        m = RE_SORT_KEY.search(file_obj.name)
        return (int(m.group(1)), int(m.group(2)), file_obj.name) if m else (999999, 0, file_obj.name)

    uploaded_files = sorted(uploaded_files, key=sort_key)

should_run = (auto_mode and uploaded_files) or (not auto_mode and uploaded_files and manual_run)

if not os.path.exists(TEMPLATE_FILE):
    st.error(f"⚠️ 작업 폴더에 '{TEMPLATE_FILE}' 양식 파일이 존재하지 않습니다. 파일을 확인해 주세요.")
elif should_run:
    with st.spinner(f"⚡ 성적서 데이터를 정밀 분석하여 {MAX_SLOTS_PER_PAGE}칸 기록지를 생성하고 있습니다..."):
        try:
            all_instruments, global_client_name, ref_cert_tags, error_files, validation_warnings = (
                process_uploaded_files(uploaded_files)
            )

            if error_files:
                st.warning(
                    "⚠️ 일부 파일을 처리하는 중 오류가 발생했습니다:\n- " + "\n- ".join(error_files)
                )

            if validation_warnings:
                st.warning(
                    "🔎 교차검증 확인 필요 항목이 발견되었습니다:\n- " + "\n- ".join(validation_warnings)
                )

            if all_instruments:
                output_buffer, preview_rows, total_slots_used, total_pages_needed = build_output_workbook(
                    template_file=TEMPLATE_FILE,
                    max_slots_per_page=MAX_SLOTS_PER_PAGE,
                    all_instruments=all_instruments,
                    global_client_name=global_client_name,
                    ref_cert_tags=ref_cert_tags,
                    del_number=del_number,
                    del_nominal=del_nominal,
                    del_data=del_data,
                )

                safe_client = RE_SAFE_FILENAME.sub("", str(global_client_name)) or "미상업체"
                out_name = f"기록지({MAX_SLOTS_PER_PAGE}칸)_{safe_client}_총{len(uploaded_files)}건_({total_pages_needed}P).xlsx"

                with download_placeholder:
                    st.markdown("<div style='margin-top: 0.85rem;'></div>", unsafe_allow_html=True)
                    st.download_button(
                        label=f"📥 [딸깍] {out_name} 다운로드",
                        data=output_buffer,
                        file_name=out_name,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        use_container_width=True,
                    )

                with bottom_result_container:
                    st.markdown("<div style='margin-top: 1.5rem;'></div>", unsafe_allow_html=True)
                    with st.container(border=True):
                        st.markdown(
                            f"""
                            <div class="section-header">
                                <div class="section-title">✅ {MAX_SLOTS_PER_PAGE}칸 기록지 변환 완료</div>
                            </div>
                            """,
                            unsafe_allow_html=True,
                        )

                        m_c1, m_c2, m_c3, m_c4 = st.columns(4, gap="small")
                        m_c1.metric("🏢 의뢰 업체명", str(global_client_name) if global_client_name else "미확인")
                        m_c2.metric("📑 처리된 성적서", f"{len(uploaded_files)} 건")
                        m_c3.metric("🎯 사용 슬롯", f"{total_slots_used} 칸 ({MAX_SLOTS_PER_PAGE}칸 양식)")
                        m_c4.metric("📄 생성 페이지", f"{total_pages_needed} 페이지")

                        st.markdown("<div style='margin-top: 1rem;'></div>", unsafe_allow_html=True)

                        with st.expander("🔍 추출 데이터 실시간 미리보기 (클릭하여 검수)", expanded=True):
                            df_preview = pd.DataFrame(preview_rows)
                            st.dataframe(
                                df_preview,
                                use_container_width=True,
                                hide_index=True,
                            )

        except Exception as e:
            st.error(f"❌ 분석 중 예기치 않은 오류가 발생했습니다: {e}")

st.markdown("<div style='margin-top: 3rem;'></div>", unsafe_allow_html=True)
st.caption("⚡ **딸깍 기록지** | Crafted by **D** | Automated Calibration Record Generator")
