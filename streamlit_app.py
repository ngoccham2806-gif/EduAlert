import hashlib
import hmac
import io
import sqlite3
from pathlib import Path
import os
from dotenv import load_dotenv

load_dotenv()

import data_store
import email_history
import re
import smtplib
import socket
import time
import unicodedata
import zipfile
from datetime import datetime, timezone
from email.message import EmailMessage
from email.utils import parseaddr

import pandas as pd
import plotly.express as px
import streamlit as st
from streamlit.errors import StreamlitSecretNotFoundError
from openpyxl.utils.exceptions import InvalidFileException
from xlrd.biffh import XLRDError

import email_service


st.set_page_config(
    page_title="EduAlert | Cảnh báo học tập",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded",
)

RISK_COLORS = {
    "Cảnh báo Đỏ": "#EF6A6A",
    "Cảnh báo Vàng": "#E8B44F",
    "An toàn": "#57B8A3",
}
RISK_STYLES = {
    "Cảnh báo Đỏ": ("#FDEBEC", "#A13D46"),
    "Cảnh báo Vàng": ("#FFF5DC", "#83621F"),
    "An toàn": ("#E8F5F1", "#2F7566"),
}
RISK_ORDER = list(RISK_COLORS)
DATABASE_PATH = Path(__file__).resolve().parent / "instance" / "edualert.sqlite"
@st.cache_resource
def initialize_database():
    history_connection = email_history.connect_history(DATABASE_PATH)
    history_connection.close()

    upload_connection = data_store.connect(DATABASE_PATH)
    upload_connection.close()

initialize_database()
PASSWORD_HASH_ITERATIONS = 310_000

ALIASES = {
    "student_id": {
        "student_id", "ma_sinh_vien", "ma_sv", "mssv", "id",
    },
    "full_name": {
        "full_name", "name", "ho_ten", "ho_va_ten", "ten_sinh_vien",
        "sinh_vien", "ho_ten_sinh_vien",
    },
    "email": {"email", "email_sinh_vien", "mail", "dia_chi_email"},
    "class": {
        "class", "lop", "lop_hoc", "lop_hoc_phan", "course", "section", "ten_hoc_phan",
    },
    "absence_count": {
        "absence_count", "absences", "so_buoi_vang", "so_buoi_nghi",
        "so_lan_vang", "so_buoi_vang_hoc", "vang", "vang_hoc",  "so_lan_vang_hoc",
    },
    "midterm_score": {
        "midterm_score", "diem_giua_ky", "diem_giua_ki", "diem_gk",
        "diem_kiem_tra_giua_ky", "midterm", "gk", "diem_thi_giua_ky",
    },
}

SAMPLE_NAMES = [
    "Nguyễn An Bình", "Trần Bảo Châu", "Lê Minh Đức", "Phạm Gia Hân",
    "Hoàng Quốc Huy", "Võ Ngọc Lan", "Đặng Tuấn Minh", "Bùi Khánh Ngân",
    "Đỗ Nhật Nam", "Hồ Thảo Nhi", "Phan Hoàng Phúc", "Vũ Quỳnh Anh",
    "Đinh Minh Quân", "Ngô Hà My", "Dương Thành Đạt", "Lý Bảo Trân",
    "Mai Hoàng Long", "Cao Ngọc Mai", "Trịnh Anh Khoa", "Tạ Phương Linh",
    "Nguyễn Đức Mạnh", "Trần Hải Yến", "Lê Quốc Bảo", "Phạm Thu Trang",
    "Hoàng Minh Khôi", "Võ Thanh Tâm", "Đặng Gia Bảo", "Bùi Ngọc Ánh",
    "Đỗ Thành Công", "Hồ Khánh Vy", "Phan Minh Tuấn", "Vũ Hải Đăng",
    "Đinh Bảo Ngọc",
]


def normalize_header(value):
    text = unicodedata.normalize("NFKD", str(value).strip().lower())
    text = "".join(char for char in text if not unicodedata.combining(char))
    text = text.replace("đ", "d")
    text = re.sub(r"[^a-z0-9]+", "_", text).strip("_")
    for canonical, aliases in ALIASES.items():
        if text in aliases:
            return canonical
    return text


def sample_students():
    absence_counts = [
        0, 0, 1, 2, 0, 3, 1, 2, 0, 4, 0, 1, 2, 0, 3, 1, 0,
        2, 1, 0, 3, 2, 0, 1, 4, 0, 2, 1, 0, 3, 1, 2, 0,
    ]
    midterm_scores = [
        7.5, 6.0, 4.2, 5.5, 8.0, 6.2, 2.5, 4.8, 6.5, 7.0, 5.0,
        8.5, 3.0, 6.7, 4.5, 7.2, 5.8, 2.8, 6.0, 9.0, 5.5, 4.0,
        7.0, 6.4, 5.2, 8.2, 3.5, 7.8, 6.1, 4.7, 5.0, 7.3, 6.8,
    ]
    classes = ["CTK44A", "CTK44B", "CTK44C"]
    return pd.DataFrame(
        {
            "student_id": [f"SV{2026001 + index}" for index in range(33)],
            "full_name": SAMPLE_NAMES,
            "email": [
                f"student{index + 1:02d}@example.invalid" for index in range(33)
            ],
            "class": [classes[index % len(classes)] for index in range(33)],
            "absence_count": absence_counts,
            "midterm_score": midterm_scores,
        }
    )


def get_excel_sheets(uploaded_file):
    workbook = pd.ExcelFile(
        io.BytesIO(uploaded_file.getvalue()),
        engine="xlrd" if uploaded_file.name.lower().endswith(".xls") else "openpyxl",
    )
    return workbook.sheet_names


def load_students(uploaded_file, sheet_name=None):
    if uploaded_file is None:
        data = sample_students()
    else:
        contents = uploaded_file.getvalue()
        if uploaded_file.name.lower().endswith(".csv"):
            try:
                data = pd.read_csv(
                    io.BytesIO(contents), sep=None, engine="python",
                    encoding="utf-8-sig",
                )
            except UnicodeDecodeError:
                data = pd.read_csv(
                    io.BytesIO(contents), sep=None, engine="python",
                    encoding="cp1258",
                )
        else:
            engine = (
                "xlrd" if uploaded_file.name.lower().endswith(".xls")
                else "openpyxl"
            )
            data = pd.read_excel(
                io.BytesIO(contents), sheet_name=sheet_name, engine=engine
            )

    data.columns = [normalize_header(column) for column in data.columns]

    if data.columns.duplicated().any():
        duplicates = data.columns[data.columns.duplicated()].unique().tolist()
        raise ValueError(f"Tên cột bị trùng sau khi chuẩn hóa: {duplicates}")
    if "full_name" not in data.columns:
        raise ValueError(
            "Thiếu cột họ tên. Hãy dùng 'Họ và tên', 'Họ tên' hoặc 'full_name'."
        )
    if not {"absence_count", "midterm_score"}.intersection(data.columns):
        raise ValueError(
            "Cần ít nhất một cột rủi ro: Số buổi vắng hoặc Điểm giữa kỳ."
        )

    for column in ("student_id", "email", "class"):
        if column not in data.columns:
            data[column] = ""
    for column in ("absence_count", "midterm_score"):
        if column not in data.columns:
            data[column] = pd.NA
        original_values = data[column]
        normalized_values = original_values.astype("string").str.strip()
        decimal_comma = normalized_values.str.fullmatch(r"\d+,\d+", na=False)
        normalized_values.loc[decimal_comma] = normalized_values.loc[
            decimal_comma
        ].str.replace(",", ".", regex=False)
        numeric_values = pd.to_numeric(normalized_values, errors="coerce")
        invalid_values = (
            original_values.notna()
            & original_values.astype(str).str.strip().ne("")
            & numeric_values.isna()
        )
        if invalid_values.any():
            invalid_rows = (data.index[invalid_values] + 2).tolist()[:5]
            raise ValueError(
                f"Cột '{column}' có giá trị không phải số ở dòng "
                f"{invalid_rows}. Hãy sửa dữ liệu trước khi phân loại."
            )
        data[column] = numeric_values

    if data["absence_count"].dropna().mod(1).ne(0).any():
        raise ValueError("Số buổi vắng phải là số nguyên.")
    data["full_name"] = data["full_name"].fillna("").astype(str).str.strip()
    data = data[data["full_name"].ne("")].copy()
    data["student_id"] = data["student_id"].fillna("").astype(str).str.strip()
    data["email"] = data["email"].fillna("").astype(str).str.strip()
    data["class"] = data["class"].fillna("").astype(str).str.strip()
    data.loc[data["class"].eq(""), "class"] = "Chưa phân lớp"

    missing_risk = data[["absence_count", "midterm_score"]].isna().all(axis=1)
    if missing_risk.any():
        missing_names = data.loc[missing_risk, "full_name"].tolist()[:5]
        raise ValueError(
            "Không thể phân loại vì thiếu cả số buổi vắng và điểm giữa kỳ cho: "
            f"{', '.join(missing_names)}."
        )
    if data["absence_count"].dropna().lt(0).any():
        raise ValueError("Số buổi vắng không thể là số âm.")
    if data["midterm_score"].dropna().lt(0).any() or data[
        "midterm_score"
    ].dropna().gt(10).any():
        raise ValueError("Điểm giữa kỳ phải nằm trong khoảng 0 đến 10.")
    if data.empty:
        raise ValueError("File không có dòng sinh viên hợp lệ.")
    return data.reset_index(drop=True)


def verify_password(password, salt, expected_hash):
    calculated_hash = hashlib.pbkdf2_hmac(
        "sha256",
        password.encode("utf-8"),
        bytes.fromhex(salt),
        PASSWORD_HASH_ITERATIONS,
    ).hex()

    return hmac.compare_digest(
        calculated_hash,
        expected_hash.lower(),
    )


def get_auth_users():
    teacher_email = os.getenv("EDUALERT_TEACHER_EMAIL", "").strip().lower()
    teacher_name = os.getenv("EDUALERT_TEACHER_NAME", "").strip()
    teacher_password = os.getenv("EDUALERT_TEACHER_PASSWORD", "")

    if not teacher_email or not teacher_password:
        return {}

    return {
        teacher_email: {
            "name": teacher_name or "Giảng viên",
            "role": "Giảng viên",
            "password": teacher_password,
        }
    }

def render_login():
    users = get_auth_users()

    st.markdown('<div class="login-shell">', unsafe_allow_html=True)
    left, right = st.columns([1.05, 0.95], gap="large")

    with left:
        st.markdown(
            """
            <div class="login-brand">
              <div class="login-logo"><span>E</span><strong>EduAlert</strong></div>
              <p class="login-eyebrow">NỀN TẢNG HỖ TRỢ HỌC TẬP</p>
              <h1>Đồng hành cùng<br>mỗi hành trình học tập.</h1>
              <p class="login-description">Không gian dành cho giảng viên theo dõi tín hiệu học tập và kết nối sinh viên với hỗ trợ phù hợp.</p>
              <div class="login-footnote">Công cụ hỗ trợ phát hiện sớm · Không thay thế đánh giá chuyên môn</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    with right:
        st.markdown('<div class="login-panel">', unsafe_allow_html=True)
        st.markdown('<p class="login-zone">KHU VỰC GIẢNG VIÊN</p>', unsafe_allow_html=True)
        st.markdown("<h2>Chào mừng trở lại</h2>", unsafe_allow_html=True)
        st.markdown('<p class="login-caption">Đăng nhập bằng tài khoản EduAlert của bạn</p>', unsafe_allow_html=True)

        if not users:
            st.warning("Chưa cấu hình tài khoản giảng viên trong biến môi trường .env.")
            submitted = False
        else:
            with st.form("login_form"):
                username = st.text_input("Địa chỉ email", placeholder="Nhập địa chỉ email của bạn")
                password = st.text_input("Mật khẩu", type="password")
                submitted = st.form_submit_button("Đăng nhập", type="primary", width="stretch")

        st.markdown('<p class="login-cookie-note">Phiên đăng nhập được quản lý bằng cơ chế bảo vệ cookie của Streamlit.</p>', unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('</div>', unsafe_allow_html=True)

    if submitted and users:
        user = users.get(username.strip().lower())
        if not user:
            st.error("Tên đăng nhập hoặc mật khẩu không chính xác.")
            return

        if not hmac.compare_digest(password, user["password"]):
            st.error("Tên đăng nhập hoặc mật khẩu không chính xác.")
            return

        st.session_state["authenticated_user"] = {
            "username": username.strip().lower(),
            "name": user["name"],
            "role": user["role"],
        }
        st.rerun()


def clear_uploaded_dataset():
    st.session_state["upload_generation"] = (
        st.session_state.get("upload_generation", 0) + 1
    )
    st.session_state.pop("active_students", None)
    st.session_state.pop("active_upload_fingerprint", None)
    st.session_state["active_file_name"] = "Dữ liệu mẫu (33 sinh viên)"


def logout():
    st.session_state.pop("authenticated_user", None)
    st.session_state.pop("sender_email", None)
    st.session_state.pop("app_password", None)
    clear_uploaded_dataset()


def classify_risk(row):
    absences = row["absence_count"]
    score = row["midterm_score"]
    if (pd.notna(absences) and absences >= 3) or (
        pd.notna(score) and score < 3.0
    ):
        return "Cảnh báo Đỏ"
    if (pd.notna(absences) and absences == 2) or (
        pd.notna(score) and 3.0 <= score < 5.0
    ):
        return "Cảnh báo Vàng"
    return "An toàn"

def classify_email_status(row):
    absences = row["absence_count"]
    score = row["midterm_score"]

    absence_violation = pd.notna(absences) and absences >= 2
    score_violation = pd.notna(score) and score < 5.0

    if absence_violation and score_violation:
        return "Cảnh báo nghiêm trọng"

    if pd.notna(absences) and absences >= 3:
        return "Cảnh báo đỏ"

    if pd.notna(absences) and absences == 2:
        return "Cảnh báo vàng"

    if pd.notna(score) and score < 3.0:
        return "Nguy cơ học lại"

    if pd.notna(score) and 3.0 <= score < 5.0:
        return "Nguy cơ cấm thi"

    return "An toàn"

def email_content(student):
    """Giao diện cũ dùng chung mẫu email hiện hành."""
    email_student = {
        "full_name": str(student["full_name"]),
        "student_id": str(student["student_id"]),
        "course": str(student["class"]),
        "absence_count": student["absence_count"],
        "midterm_score": student["midterm_score"],
        "overall_status": student["Trạng thái email"],
    }
    return email_service.alert_email_content(email_student)


def is_valid_email(value):
    address = parseaddr(value)[1]
    return (
        address == value.strip()
        and re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", address) is not None
    )


def row_style(row):
    background, foreground = RISK_STYLES[row["Mức cảnh báo"]]
    return [
        f"background-color: {background}; color: {foreground}; font-weight: 600"
    ] * len(row)


st.markdown(
    """
    <style>
    :root {
        --navy: #12355B;
        --navy-2: #1A4B80;
        --blue: #2779BE;
        --blue-strong: #1F6FB2;
        --blue-pale: #EAF3FA;
        --page: #F5F8FC;
        --surface: #FFFFFF;
        --border: #DCE7F1;
        --text: #17324D;
        --muted: #64778A;
    }

    html, body, [class*="css"] {
        font-family: "Segoe UI", "Helvetica Neue", Arial, sans-serif;
    }
    .stApp { background: var(--page); color: var(--text); }
    .block-container { max-width: 1400px; padding-top: 1.1rem; padding-bottom: 2.5rem; }
    #MainMenu, footer { visibility: hidden; }

    [data-testid="stSidebar"] {
        background: linear-gradient(180deg, #12355B 0%, #1A4B80 100%);
        border-right: 1px solid #0C2A48;
    }
    [data-testid="stSidebar"] > div:first-child { padding: 1.15rem 1rem 1.35rem; }
    [data-testid="stSidebar"] * { color: #F5FAFF; }
    [data-testid="stSidebar"] hr { border-color: rgba(255,255,255,.16); margin: .8rem 0; }
    [data-testid="stSidebar"] [data-testid="stCaptionContainer"] { color: #C7D8EA; }
    [data-testid="stSidebar"] [data-testid="stTextInput"] input,
    [data-testid="stSidebar"] [data-testid="stNumberInput"] input,
    [data-testid="stSidebar"] [data-testid="stSelectbox"] > div,
    [data-testid="stSidebar"] [data-testid="stFileUploader"] > div,
    [data-testid="stSidebar"] [data-testid="stSlider"] {
        background: #FFFFFF !important;
        color: var(--text) !important;
        border: 1px solid #C8D8E8 !important;
        border-radius: 8px !important;
    }

    .sidebar-brand { display:flex; align-items:center; gap:11px; margin-bottom:4px; }
    .sidebar-brand-mark {
        width:42px; height:42px; border-radius:10px; background:#FFFFFF;
        color:var(--navy) !important; display:flex; align-items:center;
        justify-content:center; font-size:1.25rem; font-weight:800;
    }
    .sidebar-brand-name { font-size:1.32rem; font-weight:800; line-height:1.1; }
    .sidebar-brand-name small { display:block; font-size:.68rem; letter-spacing:.12em; color:#C7D8EA; margin-top:5px; }
    .sidebar-nav-label { color:#AFC5DA !important; font-size:.72rem; letter-spacing:.10em; font-weight:700; margin:14px 0 7px; }

    .app-header {
        display:flex; align-items:center; justify-content:space-between;
        background:var(--navy); border-radius:12px; min-height:92px;
        padding:18px 24px; margin-bottom:16px;
    }
    .app-header h1 { color:#FFFFFF; font-size:1.55rem; margin:0 0 5px; }
    .app-header p { color:#C9DBEC; margin:0; }
    .app-header-badge { background:rgba(255,255,255,.10); border:1px solid rgba(255,255,255,.18); color:#FFFFFF; border-radius:20px; padding:8px 12px; font-size:.82rem; }

    [data-testid="stTabs"] { border-bottom:1px solid var(--border); }
    [data-baseweb="tab-list"] { gap:4px; }
    [data-baseweb="tab"] { height:46px; padding:0 11px; color:var(--muted); font-size:.88rem; border-radius:8px 8px 0 0; }
    [aria-selected="true"] { color:var(--blue-strong) !important; border-bottom-color:var(--blue-strong) !important; }

    [data-testid="stMetric"] { background:var(--surface); border:1px solid var(--border); border-radius:10px; padding:15px 17px; min-height:108px; box-shadow:0 3px 12px rgba(24,72,115,.04); }
    [data-testid="stMetricLabel"] { color:var(--muted); font-weight:600; }
    [data-testid="stMetricValue"] { color:var(--text); font-size:1.65rem; }

    [data-testid="stTextInput"] input,
    [data-testid="stNumberInput"] input,
    [data-testid="stSelectbox"] > div,
    [data-testid="stMultiselect"] > div,
    [data-testid="stFileUploader"] > div { border-radius:8px !important; border-color:var(--border) !important; background:var(--surface) !important; }

    .stButton > button, .stDownloadButton > button, [data-testid="stFormSubmitButton"] button {
        min-height:42px; border-radius:8px; border:1px solid #C8D8E8; background:#FFFFFF; color:var(--text); font-weight:650;
    }
    .stButton > button:hover, .stDownloadButton > button:hover, [data-testid="stFormSubmitButton"] button:hover { border-color:var(--blue); background:var(--blue-pale); color:var(--blue); }
    [data-testid="stFormSubmitButton"] button[kind="primary"], .stButton > button[kind="primary"] { background:var(--blue) !important; border-color:var(--blue) !important; color:#FFFFFF !important; }

    [data-testid="stDataFrame"] { border:1px solid var(--border); border-radius:9px; overflow:hidden; }
    [data-testid="stDataFrame"] th { background:#EDF4FA !important; color:var(--text) !important; }
    [data-testid="stAlert"] { border-radius:8px; }

    .section-card { background:var(--surface); border:1px solid var(--border); border-radius:10px; padding:16px 18px; margin-bottom:14px; box-shadow:0 3px 12px rgba(24,72,115,.025); }
    .section-card h3 { color:var(--text); font-size:1.08rem; margin:0 0 8px; }
    .section-card p { color:var(--muted); margin:4px 0; }

    .upload-card { background:#FFFFFF; border:1.5px dashed #AFCBE1; border-radius:12px; padding:22px; min-height:210px; text-align:center; }
    .upload-icon { width:52px; height:52px; border-radius:12px; background:#EAF3FA; color:#2779BE; display:flex; align-items:center; justify-content:center; margin:0 auto 12px; font-size:1.35rem; }
    .required-list { list-style:none; padding:0; margin:12px 0 0; }
    .required-list li { color:var(--muted); padding:7px 0; border-bottom:1px solid #EEF3F7; }
    .required-list li:last-child { border-bottom:none; }
    .required-list li span { color:#3A9A7B; font-weight:800; margin-right:8px; }

    .login-shell { min-height:92vh; display:flex; align-items:center; max-width:1220px; margin:0 auto; }
    .login-brand { min-height:520px; border-radius:14px 0 0 14px; padding:42px 48px; display:flex; flex-direction:column; justify-content:center; background:linear-gradient(145deg,#12355B 0%,#1C5C98 72%,#2779BE 100%); }
    .login-logo { display:flex; align-items:center; gap:10px; color:#FFFFFF; position:absolute; top:42px; }
    .login-logo span { width:38px; height:38px; border-radius:9px; background:#FFFFFF; color:#12355B; display:flex; align-items:center; justify-content:center; font-weight:800; }
    .login-logo strong { font-size:1.15rem; }
    .login-eyebrow { color:#D8E7F5 !important; font-size:.78rem !important; letter-spacing:.12em; font-weight:750; margin:24px 0 14px !important; }
    .login-brand h1 { color:#FFFFFF; font-size:2.55rem; line-height:1.15; margin:0 0 20px; }
    .login-description { color:#D7E7F6 !important; max-width:480px; line-height:1.72; }
    .login-footnote { color:#BED3E7; font-size:.78rem; position:absolute; bottom:36px; }

    .login-panel { min-height:520px; border:1px solid var(--border); border-left:none; border-radius:0 14px 14px 0; background:#FFFFFF; padding:54px 64px; display:flex; flex-direction:column; justify-content:center; }
    .login-zone { color:#2779BE !important; font-size:.78rem; font-weight:800; letter-spacing:.10em; margin:0 0 10px; }
    .login-panel h2 { color:var(--text); font-size:2rem; margin:0 0 6px; }
    .login-panel .login-caption { color:var(--muted); margin:0 0 24px; }
    .login-cookie-note { color:#7B8B9C; font-size:.75rem; text-align:center; margin-top:14px; }
    .login-panel [data-testid="stTextInput"] input { min-height:48px; }
    .login-panel [data-testid="stFormSubmitButton"] button { min-height:48px; }

    .status-pending { color:#80621A; background:#FFF7DF; border:1px solid #F1DEAA; border-radius:8px; padding:10px 12px; }
    .status-success { color:#2F7566; background:#EAF6F2; border:1px solid #CDE7DE; border-radius:8px; padding:10px 12px; }

    @media (max-width:900px) {
        .block-container { padding-left:.8rem; padding-right:.8rem; }
        .app-header { align-items:flex-start; padding:16px 18px; }
        .app-header-badge { display:none; }
        [data-testid="stMetric"] { min-height:96px; padding:12px 13px; }
        [data-testid="stMetricValue"] { font-size:1.45rem; }
        [data-baseweb="tab-list"] { overflow-x:auto; }
        .login-shell { min-height:auto; padding:18px 0; }
        .login-brand { min-height:250px; border-radius:14px 14px 0 0; padding:28px; }
        .login-logo { position:static; }
        .login-footnote { position:static; margin-top:28px; }
        .login-panel { min-height:auto; border-left:1px solid var(--border); border-top:none; border-radius:0 0 14px 14px; padding:32px 24px; }
    }
    </style>
    """,
    unsafe_allow_html=True,
)

if not st.session_state.get("authenticated_user"):
    render_login()
    st.stop()

with st.sidebar:
    st.markdown(
        '<div class="sidebar-brand"><div class="sidebar-brand-mark">E</div><div class="sidebar-brand-name">EduAlert<small>HỖ TRỢ HỌC TẬP</small></div></div>',
        unsafe_allow_html=True,
    )
    current_user = st.session_state["authenticated_user"]
    st.success(f"{current_user['name']} · {current_user['role']}")
    st.button("Đăng xuất", on_click=logout, width="stretch")

    st.markdown('<p class="sidebar-nav-label">KHÔNG GIAN LÀM VIỆC</p>', unsafe_allow_html=True)
    st.caption("Tổng quan · Dữ liệu · Phân tích · Email · Cài đặt")
    st.divider()

    st.subheader("Dữ liệu sinh viên")
    alert_period = st.text_input(
        "Đợt cảnh báo",
        placeholder="Ví dụ: HK1-2026-2027",
        key="alert_period",
        help="Dùng để phân biệt các đợt cảnh báo và tránh gửi email trùng.",
    )
    uploaded_file = st.file_uploader(
        "Tải Excel hoặc CSV",
        type=["xlsx", "xls", "csv"],
        key=f"student_file_{st.session_state.get('upload_generation', 0)}",
        help="Tải file mới để thay danh sách đang dùng. Hỗ trợ .xlsx, .xls, .csv.",
    )
    selected_sheet = None
    upload_error = None
    if uploaded_file is not None and not uploaded_file.name.lower().endswith(".csv"):
        try:
            sheet_options = get_excel_sheets(uploaded_file)
            if not sheet_options:
                raise ValueError("Workbook không có sheet nào.")
            selected_sheet = st.selectbox(
                "Sheet dữ liệu",
                options=sheet_options,
                key=f"excel_sheet_{hashlib.sha256(uploaded_file.getvalue()).hexdigest()[:12]}",
            )
        except (OSError, ValueError, zipfile.BadZipFile, InvalidFileException, XLRDError) as error:
            upload_error = f"Không đọc được danh sách sheet: {error}"
    if uploaded_file is not None:
        st.caption(f"File đang chọn: **{uploaded_file.name}**")
        st.button("Bỏ file, dùng dữ liệu mẫu", on_click=clear_uploaded_dataset, width="stretch")

    st.divider()
    st.subheader("Gmail SMTP")
    sender_email = st.text_input("Email người gửi", placeholder="ban@gmail.com", key="sender_email")
    app_password = st.text_input("App Password (16 ký tự)", type="password", help="Dùng mật khẩu ứng dụng Google, không dùng mật khẩu đăng nhập Gmail.", key="app_password")
    smtp_server = st.text_input("SMTP Server", value="smtp.gmail.com")
    smtp_port = st.number_input("SMTP Port", min_value=1, max_value=65535, value=587)
    delay_seconds = st.slider("Thời gian chờ giữa các email (giây)", 0.0, 10.0, 1.5, 0.5)
    st.caption("App Password chỉ được dùng trong phiên hiện tại, không lưu vào file.")
    st.caption("Quản lý cảnh báo học tập")

st.markdown(
    f"""
    <div class="app-header">
      <div>
        <h1>Trung tâm quản lý & hỗ trợ học tập</h1>
        <p>Theo dõi chuyên cần, kết quả giữa kỳ và tình trạng cảnh báo.</p>
      </div>
      <div class="app-header-badge">Đang sử dụng: {st.session_state.get('active_file_name', 'Dữ liệu mẫu (33 sinh viên)')}</div>
    </div>
    """,
    unsafe_allow_html=True,
)

if upload_error:
    st.error(upload_error)

if "pending_auto_send_fingerprint" not in st.session_state:
    st.session_state["pending_auto_send_fingerprint"] = None
if uploaded_file is None:
    if "active_students" not in st.session_state:
        st.session_state["active_students"] = sample_students()
        st.session_state["active_file_name"] = "Dữ liệu mẫu (33 sinh viên)"
        st.session_state.pop("active_upload_fingerprint", None)
elif upload_error is None:
    upload_bytes = uploaded_file.getvalue()
    upload_fingerprint = hashlib.sha256(
        uploaded_file.name.encode("utf-8")
        + b"\0"
        + str(selected_sheet).encode("utf-8")
        + b"\0"
        + upload_bytes
    ).hexdigest()
    if upload_fingerprint != st.session_state.get("active_upload_fingerprint"):
        try:
            replacement_students = load_students(uploaded_file, selected_sheet)
        except (
            ValueError,
            ImportError,
            OSError,
            zipfile.BadZipFile,
            pd.errors.ParserError,
            pd.errors.EmptyDataError,
            InvalidFileException,
            XLRDError,
        ) as error:
            st.error(f"Không thể nạp file mới; danh sách trước đó chưa bị thay đổi: {error}")
            if "active_students" not in st.session_state:
                st.stop()
        else:
            st.session_state["active_students"] = replacement_students
            st.session_state["active_file_name"] = uploaded_file.name
            st.session_state["active_upload_fingerprint"] = upload_fingerprint
            st.session_state["pending_auto_send_fingerprint"] = upload_fingerprint
            st.session_state.pop("active_upload_save_error", None)

            try:
                teacher_id = st.session_state["authenticated_user"]["username"]
                records = []
                for _, row in replacement_students.iterrows():
                    absence = None if pd.isna(row["absence_count"]) else int(row["absence_count"])
                    score = None if pd.isna(row["midterm_score"]) else float(row["midterm_score"])
                    records.append({
                        "student_id": str(row["student_id"]),
                        "full_name": str(row["full_name"]),
                        "email": str(row["email"]),
                        "course": str(row["class"]),
                        "absence_count": absence,
                        "midterm_score": score,
                    })
                connection = data_store.connect(DATABASE_PATH)
                try:
                    existing = data_store.list_upload_history(connection, teacher_id, limit=500)
                    if not any(item["fingerprint"] == upload_fingerprint for item in existing):
                        batch_id = data_store.save_upload(
                            connection,
                            teacher_id,
                            uploaded_file.name,
                            selected_sheet or "CSV",
                            records,
                            upload_fingerprint,
                        )
                        st.session_state["active_upload_batch_id"] = batch_id
                finally:
                    connection.close()
            except Exception as error:
                st.session_state["active_upload_save_error"] = str(error)

if "active_students" not in st.session_state:
    st.error("Chưa có danh sách sinh viên hợp lệ để hiển thị.")
    st.stop()

students = st.session_state["active_students"].copy()

students["Mức cảnh báo"] = students.apply(classify_risk, axis=1)
students["Trạng thái email"] = students.apply(
    classify_email_status, axis=1
)
red_count = int(students["Mức cảnh báo"].eq("Cảnh báo Đỏ").sum())
yellow_count = int(students["Mức cảnh báo"].eq("Cảnh báo Vàng").sum())
safe_count = int(students["Mức cảnh báo"].eq("An toàn").sum())
recipients = students[
    students["Mức cảnh báo"].ne("An toàn")
    & students["email"].map(is_valid_email)
    & students["email"].str.strip().str.lower().str.endswith("@gmail.com")
].copy()
required_fields_valid = (
    not recipients.empty
    and recipients["student_id"].notna().all()
    and recipients["student_id"].astype(str).str.strip().ne("").all()
    and recipients["class"].notna().all()
    and recipients["class"].astype(str).str.strip().ne("").all()
    and recipients["class"].ne("Chưa phân lớp").all()
)

alert_period_valid = bool(alert_period.strip())
pending_fingerprint = st.session_state.get(
    "pending_auto_send_fingerprint"
)
active_fingerprint = st.session_state.get("active_upload_fingerprint")

should_auto_send = (
    uploaded_file is not None
    and upload_error is None
    and pending_fingerprint is not None
    and pending_fingerprint == active_fingerprint
)

if should_auto_send:
    if not alert_period_valid:
        st.session_state["auto_send_summary"] = (
            "Chưa gửi email: vui lòng nhập Đợt cảnh báo trước."
        )

    elif recipients.empty or not required_fields_valid:
        st.session_state["pending_auto_send_fingerprint"] = None
        st.session_state["auto_send_summary"] = (
            "Không gửi email: danh sách người nhận thiếu dữ liệu bắt buộc "
            "hoặc không có người nhận hợp lệ."
        )

    elif not email_service.is_valid_smtp_sender_email(sender_email.strip()):
        st.session_state["auto_send_summary"] = (
            "Chưa gửi email: địa chỉ Gmail người gửi không hợp lệ."
        )

    elif len(app_password.replace(" ", "")) != 16:
        st.session_state["auto_send_summary"] = (
            "Chưa gửi email: App Password phải có đúng 16 ký tự."
        )

    elif not smtp_server.strip():
        st.session_state["auto_send_summary"] = (
            "Chưa gửi email: chưa nhập SMTP Server."
        )

    else:
        # Tiêu thụ dấu tải file trước khi xử lý để tránh gửi lặp.
        st.session_state["pending_auto_send_fingerprint"] = None

        connection = None
        claimed = []

        try:
            teacher_id = st.session_state["authenticated_user"]["username"]

            connection = email_history.connect_history(DATABASE_PATH)

            for _, row in recipients.iterrows():
                student = {
                    "student_id": str(row["student_id"]).strip(),
                    "full_name": str(row["full_name"]).strip(),
                    "email": str(row["email"]).strip(),
                    "course": str(row["class"]).strip(),
                    "alert_period": alert_period.strip(),
                    "absence_count": row["absence_count"],
                    "midterm_score": row["midterm_score"],
                    "overall_status": row["Trạng thái email"],
                }

                student["recipient_key"] = (
                    f"{student['student_id']}|"
                    f"{student['course']}|"
                    f"{student['alert_period']}|"
                    f"{student['email']}"
                )

                claim = email_history.claim_delivery(
                    connection,
                    teacher_id,
                    student,
                    sender_email.strip(),
                )

                if claim is not None:
                    history_id, attempt_number = claim
                    claimed.append((history_id, student))

            if not claimed:
                st.session_state["auto_send_summary"] = (
                    "Không có email mới cần gửi. Các email tương ứng "
                    "đã được gửi hoặc đang được xử lý."
                )

            else:
                claimed_students = [
                    student for _, student in claimed
                ]

                try:
                    results = email_service.send_alert_messages(
                        recipients=claimed_students,
                        sender_email=sender_email.strip(),
                        app_password=app_password,
                        smtp_host=smtp_server.strip(),
                        smtp_port=int(smtp_port),
                        delay_seconds=delay_seconds,
                    )

                except (smtplib.SMTPException, OSError, TimeoutError) as error:
                    failure_time = datetime.now(timezone.utc).isoformat()

                    for history_id, student in claimed:
                        email_history.fail_delivery(
                            connection,
                            teacher_id,
                            history_id,
                            student,
                            str(error),
                            failure_time,
                        )

                    st.session_state["auto_send_summary"] = (
                        f"Kết nối hoặc gửi email thất bại: {error}"
                    )

                else:
                    results_by_key = {
                        result["recipient_key"]: result
                        for result in results
                    }

                    sent = 0
                    failed = 0

                    for history_id, student in claimed:
                        result = results_by_key.get(
                            student["recipient_key"]
                        )

                        if result is None:
                            result = {
                                "status": "failed",
                                "sent_at": datetime.now(
                                    timezone.utc
                                ).isoformat(),
                                "reason": "Không nhận được kết quả gửi email.",
                                "subject": "",
                                "body": "",
                            }

                        email_history.finish_delivery(
                            connection,
                            teacher_id,
                            history_id,
                            student,
                            result,
                        )

                        if result["status"] == "sent":
                            sent += 1
                        else:
                            failed += 1

                    st.session_state["auto_send_summary"] = (
                        f"Đã xử lý {len(claimed)} email: "
                        f"gửi thành công {sent}, thất bại {failed}."
                    )

        except Exception as error:
            st.session_state["auto_send_summary"] = (
                f"Có lỗi khi xử lý gửi email: {error}"
            )

        finally:
            if connection is not None:
                connection.close()
overview_tab, upload_tab, upload_history_tab, analysis_tab, alert_tab, email_tab, email_history_tab, settings_tab = st.tabs(
    [
        "Tổng quan",
        "Tải dữ liệu",
        "Lịch sử tải",
        "Phân tích",
        "Danh sách cảnh báo",
        "Theo dõi email",
        "Lịch sử email",
        "Cài đặt",
    ]
)

with overview_tab:
    st.subheader("Tình hình chung")
    attention_count = int(students["Mức cảnh báo"].ne("An toàn").sum())
    serious_count = int(students["Trạng thái email"].eq("Cảnh báo nghiêm trọng").sum())
    retake_count = int(students["Trạng thái email"].eq("Nguy cơ học lại").sum())
    exam_count = int(students["Trạng thái email"].eq("Nguy cơ cấm thi").sum())

    sent_count, failed_count = 0, 0
    try:
        history_connection = email_history.connect_history(DATABASE_PATH)
        totals = email_history.delivery_totals(history_connection, st.session_state["authenticated_user"]["username"])
        sent_count = int(totals["sent"])
        failed_count = int(totals["failed"])
    finally:
        history_connection.close()

    metrics = st.columns(4)
    metrics[0].metric("Tổng sinh viên", f"{len(students):,}")
    metrics[1].metric("An toàn", f"{safe_count:,}")
    metrics[2].metric("Cần cảnh báo", f"{attention_count:,}")
    metrics[3].metric("Nguy cơ cao", f"{serious_count:,}")

    metrics2 = st.columns(3)
    metrics2[0].metric("Nguy cơ học lại", f"{retake_count:,}")
    metrics2[1].metric("Nguy cơ cấm thi", f"{exam_count:,}")
    metrics2[2].metric("Email gửi thành công / thất bại", f"{sent_count:,} / {failed_count:,}")

    chart_left, chart_right = st.columns([1, 1.15])
    chart_data = pd.DataFrame({"Mức cảnh báo": RISK_ORDER, "Số sinh viên": [red_count, yellow_count, safe_count]})
    with chart_left:
        st.markdown('<div class="section-card"><h3>Tỷ lệ phân bổ nguy cơ</h3></div>', unsafe_allow_html=True)
        donut = px.pie(chart_data, names="Mức cảnh báo", values="Số sinh viên", hole=0.58, color="Mức cảnh báo", color_discrete_map=RISK_COLORS)
        donut.update_traces(textposition="inside", textinfo="percent+label")
        donut.update_layout(margin=dict(l=8, r=8, t=8, b=8), legend_title_text="", paper_bgcolor="rgba(0,0,0,0)", font=dict(family="Segoe UI, Arial", size=12, color="#17324D"))
        st.plotly_chart(donut, width="stretch")

    with chart_right:
        st.markdown('<div class="section-card"><h3>Cảnh báo theo học phần</h3></div>', unsafe_allow_html=True)
        class_data = students.groupby(["class", "Mức cảnh báo"], as_index=False).size().rename(columns={"size": "Số sinh viên"})
        class_bar = px.bar(class_data, x="class", y="Số sinh viên", color="Mức cảnh báo", barmode="stack", category_orders={"Mức cảnh báo": RISK_ORDER}, color_discrete_map=RISK_COLORS, labels={"class": "Học phần"})
        class_bar.update_layout(margin=dict(l=8, r=8, t=8, b=8), paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)", legend_title_text="", font=dict(family="Segoe UI, Arial", size=12, color="#17324D"))
        st.plotly_chart(class_bar, width="stretch")

with upload_tab:
    st.subheader("Tải lên và kiểm tra dữ liệu sinh viên")
    left, right = st.columns([1.25, 0.75])

    with left:
        st.markdown(
            '<div class="section-card"><h3>Chọn tệp Excel</h3><div class="upload-card"><div class="upload-icon">↑</div><strong>Chọn tệp Excel hoặc CSV</strong><p>Hỗ trợ .xlsx, .xls và .csv. Chọn file trong thanh điều hướng bên trái.</p></div></div>',
            unsafe_allow_html=True,
        )

    with right:
        st.markdown(
            '<div class="section-card"><h3>Trường dữ liệu yêu cầu</h3><ul class="required-list">'
            '<li><span>✓</span>Mã sinh viên</li><li><span>✓</span>Họ và tên</li><li><span>✓</span>Email sinh viên</li>'
            '<li><span>✓</span>Tên học phần</li><li><span>✓</span>Số lần vắng học</li><li><span>✓</span>Điểm thi giữa kỳ</li></ul></div>',
            unsafe_allow_html=True,
        )

    st.markdown('<div class="section-card"><h3>Trạng thái xử lý tự động</h3></div>', unsafe_allow_html=True)
    if uploaded_file is None:
        st.info("Chưa chọn file. Hệ thống đang hiển thị dữ liệu mẫu 33 sinh viên; dữ liệu mẫu không được gửi email.")
    elif upload_error:
        st.error(f"Không thể xử lý file: {upload_error}")
    elif st.session_state.get("active_upload_save_error"):
        st.error(f"Đã phân tích dữ liệu nhưng không lưu được lịch sử tải: {st.session_state['active_upload_save_error']}")
    else:
        st.markdown('<div class="status-success">Đã đọc file · Đã kiểm tra dữ liệu · Đã phân tích sinh viên · Đã phân loại cảnh báo</div>', unsafe_allow_html=True)
        if st.session_state.get("auto_send_summary"):
            summary = st.session_state["auto_send_summary"]
            css_class = "status-success" if ("thành công" in summary or "Không có email mới" in summary) else "status-pending"
            st.markdown(f'<div class="{css_class}">{summary}</div>', unsafe_allow_html=True)

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Tổng sinh viên", f"{len(students):,}")
    c2.metric("Dòng hợp lệ", f"{len(students):,}")
    c3.metric("Cần cảnh báo", f"{attention_count:,}")
    c4.metric("Người nhận hợp lệ", f"{len(recipients):,}")

with upload_history_tab:
    st.subheader("Lịch sử tải Excel")
    connection = data_store.connect(DATABASE_PATH)
    try:
        upload_history = data_store.list_upload_history(connection, st.session_state["authenticated_user"]["username"], limit=500)
    finally:
        connection.close()

    if not upload_history:
        st.info("Chưa có lượt tải Excel được lưu cho tài khoản hiện tại.")
    else:
        history_df = pd.DataFrame([{
            "Tên file": item["filename"],
            "Sheet": item["sheet_name"],
            "Thời gian tải": item["uploaded_at"],
            "Tổng sinh viên": item["record_count"],
            "Học phần": ", ".join(item["courses"]),
            "Trạng thái": "Đã xử lý",
        } for item in upload_history])
        st.dataframe(history_df, hide_index=True, width="stretch")

with analysis_tab:
    st.subheader("Phân tích sinh viên")
    filter_left, filter_right = st.columns(2)
    with filter_left:
        selected_risks = st.multiselect("Lọc theo mức nguy cơ", options=RISK_ORDER, default=RISK_ORDER, key="student_risk_filter")
    with filter_right:
        class_options = sorted(students["class"].unique().tolist())
        selected_classes = st.multiselect("Lọc theo học phần", options=class_options, default=class_options, key="student_class_filter")

    filtered = students[students["Mức cảnh báo"].isin(selected_risks) & students["class"].isin(selected_classes)].copy()

    def classify_reason(row):
        absences = row["absence_count"]
        score = row["midterm_score"]
        if pd.notna(absences) and absences >= 3:
            return "Vắng từ 3 buổi"
        if pd.notna(absences) and absences == 2:
            return "Vắng đúng 2 buổi"
        if pd.notna(score) and score < 3:
            return "Điểm giữa kỳ dưới 3.0"
        if pd.notna(score) and score < 5:
            return "Điểm giữa kỳ từ 3.0 đến dưới 5.0"
        return "Không vi phạm ngưỡng cảnh báo"

    filtered["Lý do phân loại"] = filtered.apply(classify_reason, axis=1)
    st.caption(f"Hiển thị {len(filtered):,} / {len(students):,} sinh viên.")
    display_columns = ["student_id", "full_name", "email", "class", "absence_count", "midterm_score", "Mức cảnh báo", "Lý do phân loại"]
    display_names = {"student_id": "MSSV", "full_name": "Họ và tên", "email": "Email", "class": "Học phần", "absence_count": "Số buổi vắng", "midterm_score": "Điểm giữa kỳ"}
    styled = filtered[display_columns].rename(columns=display_names).style.apply(row_style, axis=1)
    st.dataframe(styled, hide_index=True, width="stretch")

    excel_buffer = io.BytesIO()
    with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
        filtered[display_columns].rename(columns=display_names).to_excel(writer, index=False, sheet_name="Danh sach")
    st.download_button("Tải danh sách đang lọc (.xlsx)", data=excel_buffer.getvalue(), file_name="danh_sach_canh_bao.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")

    st.markdown('<div class="section-card"><h3>Quy tắc phân loại đang áp dụng</h3><p>Đỏ: vắng từ 3 buổi hoặc điểm giữa kỳ dưới 3.0.</p><p>Vàng: vắng đúng 2 buổi hoặc điểm từ 3.0 đến dưới 5.0.</p><p>An toàn: các trường hợp còn lại.</p></div>', unsafe_allow_html=True)

with alert_tab:
    st.subheader("Danh sách cảnh báo")
    alert_filtered = students[students["Mức cảnh báo"].ne("An toàn")].copy()

    filter_left, filter_right = st.columns(2)
    with filter_left:
        class_options = sorted(alert_filtered["class"].unique().tolist())
        selected_alert_classes = st.multiselect("Lọc theo học phần", options=class_options, default=class_options, key="alert_class_filter")
    with filter_right:
        selected_statuses = st.multiselect("Lọc theo mức cảnh báo", options=["Cảnh báo Đỏ", "Cảnh báo Vàng"], default=["Cảnh báo Đỏ", "Cảnh báo Vàng"], key="alert_status_filter")

    alert_filtered = alert_filtered[alert_filtered["class"].isin(selected_alert_classes) & alert_filtered["Mức cảnh báo"].isin(selected_statuses)]
    st.caption(f"Có {len(alert_filtered):,} sinh viên thuộc diện cần theo dõi trong bộ lọc hiện tại.")

    display_columns = ["student_id", "full_name", "email", "class", "absence_count", "midterm_score", "Mức cảnh báo", "Trạng thái email"]
    display_names = {"student_id": "MSSV", "full_name": "Họ và tên", "email": "Email", "class": "Học phần", "absence_count": "Số buổi vắng", "midterm_score": "Điểm giữa kỳ", "Trạng thái email": "Loại cảnh báo"}
    if alert_filtered.empty:
        st.info("Không có sinh viên cảnh báo phù hợp với bộ lọc.")
    else:
        st.dataframe(alert_filtered[display_columns].rename(columns=display_names).style.apply(row_style, axis=1), hide_index=True, width="stretch")

with email_tab:
    st.subheader("Theo dõi gửi email tự động")
    metric_left, metric_right, metric_waiting = st.columns(3)
    metric_left.metric("Email cần gửi", f"{len(recipients):,}")
    metric_right.metric("Email đã gửi thành công", f"{0 if not st.session_state.get('auto_send_summary') else sent_count:,}")
    metric_waiting.metric("Email đang chờ", f"{0 if st.session_state.get('pending_auto_send_fingerprint') is None else len(recipients):,}")

    if st.session_state.get("auto_send_summary"):
        summary = st.session_state["auto_send_summary"]
        if "thất bại" in summary or "Chưa gửi" in summary or "Có lỗi" in summary:
            st.error(summary)
        elif "Không có email" in summary:
            st.info(summary)
        else:
            st.success(summary)

    if not alert_period_valid:
        st.warning("Chưa nhập đợt cảnh báo trong thanh điều hướng. Hệ thống chưa thực hiện lượt gửi tự động.")
    if recipients.empty:
        st.info("Không có người nhận Gmail hợp lệ thuộc diện cảnh báo trong danh sách hiện tại.")
    else:
        preview_options = recipients.index.tolist()
        preview_index = st.selectbox("Xem trước email cá nhân hóa", options=preview_options, format_func=lambda index: f"{recipients.loc[index, 'full_name']} — {recipients.loc[index, 'class']}")
        selected_student = recipients.loc[preview_index]
        subject, body = email_content(selected_student)
        left, right = st.columns([0.42, 0.58])
        with left:
            st.markdown('<div class="section-card"><h3>Thông tin người nhận</h3>', unsafe_allow_html=True)
            st.write(f"**Sinh viên:** {selected_student['full_name']}")
            st.write(f"**Mã sinh viên:** {selected_student['student_id']}")
            st.write(f"**Email:** {selected_student['email']}")
            st.write(f"**Học phần:** {selected_student['class']}")
            st.write(f"**Mức cảnh báo:** {selected_student['Trạng thái email']}")
            st.markdown('</div>', unsafe_allow_html=True)
        with right:
            st.markdown('<div class="section-card"><h3>Nội dung email</h3>', unsafe_allow_html=True)
            st.write(f"**Tiêu đề:** {subject}")
            st.text(body)
            st.markdown('</div>', unsafe_allow_html=True)

with email_history_tab:
    st.subheader("Lịch sử gửi email")
    teacher_id = st.session_state["authenticated_user"]["username"]
    connection = email_history.connect_history(DATABASE_PATH)
    try:
        totals = email_history.delivery_totals(connection, teacher_id)
        history_rows = email_history.list_email_history(connection, teacher_id, limit=500)
    finally:
        connection.close()

    sent_count = int(totals["sent"])
    failed_count = int(totals["failed"])
    c1, c2 = st.columns(2)
    c1.metric("Email gửi thành công", f"{sent_count:,}")
    c2.metric("Email gửi thất bại", f"{failed_count:,}")

    if not history_rows:
        st.info("Chưa có lượt gửi email trong lịch sử của tài khoản hiện tại.")
    else:
        history_df = pd.DataFrame([dict(row) for row in history_rows]).rename(columns={
            "student_id": "MSSV", "full_name": "Họ và tên", "recipient_email": "Người nhận",
            "sender_email": "Người gửi", "course": "Học phần", "alert_period": "Đợt cảnh báo",
            "overall_status": "Mức cảnh báo", "delivery_status": "Trạng thái", "sent_at": "Thời gian",
            "reason": "Lý do", "attempt_number": "Lần gửi",
        })
        st.dataframe(history_df, hide_index=True, width="stretch")

with settings_tab:
    st.subheader("Cài đặt tài khoản và hệ thống")
    user = st.session_state["authenticated_user"]
    account_col, smtp_col = st.columns(2)

    with account_col:
        st.markdown('<div class="section-card"><h3>Tài khoản giảng viên</h3>'f'<p><strong>Họ tên:</strong> {user["name"]}</p>'f'<p><strong>Tài khoản:</strong> {user["username"]}</p>'f'<p><strong>Vai trò:</strong> {user["role"]}</p></div>', unsafe_allow_html=True)
        if st.button("Đăng xuất khỏi EduAlert", width="stretch"):
            logout()
            st.rerun()

    with smtp_col:
        smtp_ready = bool(sender_email.strip()) and bool(app_password) and bool(smtp_server.strip())
        st.markdown('<div class="section-card"><h3>Cấu hình Gmail SMTP</h3>'f'<p><strong>Máy chủ:</strong> {smtp_server.strip() or "Chưa nhập"}</p>'f'<p><strong>Cổng:</strong> {int(smtp_port)}</p>'f'<p><strong>Email người gửi:</strong> {sender_email.strip() or "Chưa nhập"}</p>'f'<p><strong>Trạng thái cấu hình:</strong> {"Đã nhập đầy đủ" if smtp_ready else "Chưa nhập đầy đủ"}</p></div>', unsafe_allow_html=True)

    st.markdown('<div class="section-card"><h3>Hướng dẫn quy trình tự động</h3><p>1. Nhập đợt cảnh báo và cấu hình Gmail SMTP trong thanh điều hướng.</p><p>2. Tải file Excel/CSV; hệ thống tự đọc, kiểm tra, phân tích và phân loại.</p><p>3. Hệ thống tự gửi email đến sinh viên thuộc diện cảnh báo bằng cơ chế chống gửi trùng.</p><p>4. Theo dõi kết quả trong tab Theo dõi email và Lịch sử email.</p></div>', unsafe_allow_html=True)
