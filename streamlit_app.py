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
    "Cảnh báo Đỏ": "#DFA0A0",
    "Cảnh báo Vàng": "#E8C98B",
    "An toàn": "#86BEA8",
}
RISK_STYLES = {
    "Cảnh báo Đỏ": ("#F7E4E4", "#8A5555"),
    "Cảnh báo Vàng": ("#F7EFD7", "#806A3A"),
    "An toàn": ("#E3F1EB", "#4F7565"),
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
    st.write("DEBUG - Tên cột sau chuẩn hóa:", data.columns.tolist())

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

    if not users:
        st.warning(
            "Chưa cấu hình tài khoản. "
            "Hãy kiểm tra các biến đăng nhập trong file .env."
        )
        return

    login_left, login_right = st.columns([1.15, 0.85], gap="large")

    with login_left:
        st.markdown(
            """
            <div class="login-intro">
              <div class="login-kicker">QUẢN LÝ HỖ TRỢ HỌC TẬP</div>
              <h1>EduAlert</h1>
              <p>Hệ thống theo dõi chuyên cần và điểm giữa kỳ nhằm hỗ trợ giảng viên phát hiện sớm nguy cơ học tập.</p>
              <div class="login-feature-list">
                <span>Phân tích dữ liệu sinh viên</span>
                <span>Theo dõi mức cảnh báo</span>
                <span>Xác nhận trước khi gửi email</span>
              </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    with login_right:
        st.markdown(
            """
            <div class="login-heading">
              <h2>Đăng nhập hệ thống</h2>
              <p>Dành cho giảng viên và cố vấn học tập</p>
            </div>
            """,
            unsafe_allow_html=True,
        )
        with st.form("login_form"):
            username = st.text_input("Tên đăng nhập", placeholder="Email giảng viên")
            password = st.text_input("Mật khẩu", type="password")

            submitted = st.form_submit_button(
                "Đăng nhập",
                type="primary",
                width="stretch",
            )

    if submitted:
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
        --app-bg: #f4f7f6;
        --surface: #ffffff;
        --surface-soft: #f8faf9;
        --border: #dde7e3;
        --text: #2f3d4a;
        --text-muted: #6f7d86;
        --primary: #719c91;
        --primary-dark: #52796f;
        --primary-soft: #e8f1ee;
        --danger-soft: #f7e4e4;
        --danger: #8a5555;
        --warning-soft: #f7efd7;
        --warning: #806a3a;
    }

    html, body, [class*="css"] { font-family: "Segoe UI", Arial, sans-serif; }
    .stApp { background: var(--app-bg); color: var(--text); }
    .block-container {
        max-width: 1380px;
        padding-top: 1.35rem;
        padding-bottom: 2.5rem;
    }

    #MainMenu, footer { visibility: hidden; }

    [data-testid="stSidebar"] {
        background: #fbfcfb;
        border-right: 1px solid var(--border);
    }
    [data-testid="stSidebar"] > div:first-child {
        padding: 1.25rem 1rem 1.5rem;
    }
    [data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p,
    [data-testid="stSidebar"] [data-testid="stMarkdownContainer"] span,
    [data-testid="stSidebar"] label { color: var(--text); }
    [data-testid="stSidebar"] hr { border-color: var(--border); margin: 0.9rem 0; }

    .edualert-sidebar-brand {
        display: flex;
        align-items: center;
        gap: 10px;
        margin-bottom: 2px;
    }
    .edualert-sidebar-mark {
        width: 36px;
        height: 36px;
        border-radius: 10px;
        display: inline-grid;
        place-items: center;
        background: var(--primary-soft);
        color: var(--primary-dark);
        font-weight: 800;
        letter-spacing: -0.5px;
    }
    .edualert-sidebar-brand h2 {
        margin: 0;
        color: #34484c;
        font-size: 1.15rem;
        line-height: 1.2;
    }
    .edualert-user-card {
        margin: 12px 0 14px;
        padding: 10px 12px;
        border: 1px solid var(--border);
        border-radius: 10px;
        background: var(--surface);
        color: var(--text);
        font-size: 0.88rem;
    }

    [data-testid="stTabs"] { border-bottom: 1px solid var(--border); }
    [data-baseweb="tab-list"] { gap: 4px; }
    [data-baseweb="tab"] {
        height: 44px;
        padding: 0 14px;
        border-radius: 8px 8px 0 0;
        color: var(--text-muted);
        font-size: 0.92rem;
    }
    [aria-selected="true"] {
        color: var(--primary-dark) !important;
        border-bottom-color: var(--primary) !important;
    }

    [data-testid="stMetric"] {
        background: var(--surface);
        border: 1px solid var(--border);
        border-radius: 12px;
        padding: 16px 18px;
        box-shadow: none;
        min-height: 112px;
    }
    [data-testid="stMetricLabel"] { color: var(--text-muted); font-weight: 600; }
    [data-testid="stMetricValue"] { color: var(--text); font-size: 1.85rem; }
    [data-testid="stMetricDelta"] { color: var(--text-muted); }

    .hero {
        background: #edf4f1;
        border: 1px solid #dce8e3;
        border-radius: 14px;
        padding: 22px 26px;
        margin: 0 0 18px;
    }
    .hero h1 { color: #34484c; font-size: 1.65rem; margin: 0 0 5px; }
    .hero p { color: #66777a; margin: 0; }

    .login-intro {
        min-height: 390px;
        display: flex;
        flex-direction: column;
        justify-content: center;
        border: 1px solid #dce8e3;
        border-radius: 16px;
        padding: 42px;
        background: #edf4f1;
    }
    .login-kicker {
        color: var(--primary-dark);
        font-size: 0.76rem;
        font-weight: 800;
        letter-spacing: 1.2px;
        margin-bottom: 10px;
    }
    .login-intro h1 { color: #34484c; font-size: 2.25rem; margin: 0 0 12px; }
    .login-intro p { max-width: 500px; color: #66777a; line-height: 1.65; }
    .login-feature-list { display: flex; flex-wrap: wrap; gap: 8px; margin-top: 8px; }
    .login-feature-list span {
        border: 1px solid #d7e4df;
        border-radius: 20px;
        background: rgba(255,255,255,.75);
        color: #526963;
        font-size: 0.82rem;
        padding: 7px 10px;
    }
    .login-heading { margin: 8px 0 18px; }
    .login-heading h2 { font-size: 1.55rem; color: var(--text); margin: 0 0 5px; }
    .login-heading p { color: var(--text-muted); margin: 0; }

    [data-testid="stForm"] {
        background: var(--surface);
        border: 1px solid var(--border);
        border-radius: 14px;
        padding: 22px;
    }

    [data-testid="stTextInput"] input,
    [data-testid="stNumberInput"] input,
    [data-testid="stSelectbox"] > div,
    [data-testid="stMultiselect"] > div,
    [data-testid="stFileUploader"] > div {
        border-radius: 8px !important;
        border-color: var(--border) !important;
        background: var(--surface) !important;
        color: var(--text) !important;
    }

    .stButton > button,
    .stDownloadButton > button,
    [data-testid="stFormSubmitButton"] button {
        min-height: 42px;
        border-radius: 8px;
        border: 1px solid var(--border);
        background: var(--surface);
        color: var(--text);
        font-weight: 650;
        transition: background .15s ease, border-color .15s ease;
    }
    .stButton > button:hover,
    .stDownloadButton > button:hover,
    [data-testid="stFormSubmitButton"] button:hover {
        border-color: #b8ccc4;
        background: var(--primary-soft);
        color: var(--primary-dark);
    }
    [data-testid="stFormSubmitButton"] button[kind="primary"] {
        background: var(--primary) !important;
        border-color: var(--primary) !important;
        color: #ffffff !important;
    }

    [data-testid="stDataFrame"] {
        border: 1px solid var(--border);
        border-radius: 10px;
        overflow: hidden;
    }
    [data-testid="stDataFrame"] th { background: #edf3f1 !important; color: #52645f !important; }
    [data-testid="stDataFrame"] td { color: var(--text) !important; }

    [data-testid="stAlert"] {
        border-radius: 9px;
        border-width: 1px;
    }

    .edualert-section {
        background: var(--surface);
        border: 1px solid var(--border);
        border-radius: 12px;
        padding: 16px 18px;
        margin-bottom: 14px;
    }

    @media (max-width: 900px) {
        .block-container { padding-left: 1rem; padding-right: 1rem; }
        [data-testid="stMetric"] { min-height: 96px; padding: 13px 14px; }
        [data-testid="stMetricValue"] { font-size: 1.45rem; }
        .login-intro { min-height: 280px; padding: 28px; }
        [data-testid="stTabs"] { overflow-x: auto; }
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
        """
        <div class="edualert-sidebar-brand">
          <div class="edualert-sidebar-mark">EA</div>
          <h2>EduAlert</h2>
        </div>
        <p style="color:#74817d;font-size:.82rem;margin:4px 0 0 46px;">
          Cảnh báo nguy cơ học tập
        </p>
        """,
        unsafe_allow_html=True,
    )
    current_user = st.session_state["authenticated_user"]
    st.markdown(
        f"""
        <div class="edualert-user-card">
          <strong>{current_user['name']}</strong><br>
          <span style="color:#7a8783;font-size:.78rem;">{current_user['role']}</span>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.button(
        "Đăng xuất",
        on_click=logout,
        width="stretch",
    )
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
        help=(
            "Tải file mới để thay danh sách đang dùng. Hỗ trợ .xlsx, .xls, .csv; "
            "mỗi lần tải file mới, bảng và biểu đồ sẽ được cập nhật."
        ),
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
        except (
            OSError,
            ValueError,
            zipfile.BadZipFile,
            InvalidFileException,
            XLRDError,
        ) as error:
            upload_error = f"Không đọc được danh sách sheet: {error}"
    if uploaded_file is not None:
        st.caption(f"File đang chọn: **{uploaded_file.name}**")
        st.button(
            "Bỏ file, dùng dữ liệu mẫu",
            on_click=clear_uploaded_dataset,
            width="stretch",
        )
    st.divider()
    st.subheader("Gmail SMTP")
    sender_email = st.text_input(
        "Email người gửi", placeholder="ban@gmail.com", key="sender_email"
    )
    app_password = st.text_input(
        "App Password (16 ký tự)",
        type="password",
        help="Dùng mật khẩu ứng dụng Google, không dùng mật khẩu đăng nhập Gmail.",
        key="app_password",
    )
    smtp_server = st.text_input("SMTP Server", value="smtp.gmail.com")
    smtp_port = st.number_input("SMTP Port", min_value=1, max_value=65535, value=587)
    delay_seconds = st.slider(
        "Thời gian chờ giữa các email (giây)", 0.0, 10.0, 1.5, 0.5
    )

    st.caption("App Password chỉ được dùng trong phiên hiện tại, không lưu vào file.")

st.markdown(
    """
    <div class="hero">
      <h1>Trung tâm theo dõi và hỗ trợ học tập</h1>
      <p>Theo dõi chuyên cần, điểm giữa kỳ và tình trạng cảnh báo của sinh viên.</p>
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

if "active_students" not in st.session_state:
    st.error("Chưa có danh sách sinh viên hợp lệ để hiển thị.")
    st.stop()

students = st.session_state["active_students"].copy()
st.caption(f"Danh sách đang sử dụng: **{st.session_state['active_file_name']}**")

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
dashboard_tab, students_tab, email_tab, guide_tab = st.tabs(
    [
        "Dashboard",
        "Danh sách sinh viên",
        "Gửi email cảnh báo",
        "Hướng dẫn và cấu hình",
    ]
)

with dashboard_tab:
    metrics = st.columns(4)
    metrics[0].metric("Tổng sinh viên", f"{len(students):,}")
    metrics[1].metric("Cảnh báo đỏ", f"{red_count:,}")
    metrics[2].metric("Cảnh báo vàng", f"{yellow_count:,}")
    metrics[3].metric("An toàn", f"{safe_count:,}")

    chart_left, chart_right = st.columns(2)
    chart_data = pd.DataFrame(
        {
            "Mức cảnh báo": RISK_ORDER,
            "Số sinh viên": [red_count, yellow_count, safe_count],
        }
    )
    with chart_left:
        st.subheader("Tỷ lệ phân bổ nguy cơ")
        donut = px.pie(
            chart_data,
            names="Mức cảnh báo",
            values="Số sinh viên",
            hole=0.58,
            color="Mức cảnh báo",
            color_discrete_map=RISK_COLORS,
        )
        donut.update_traces(textposition="inside", textinfo="percent+label")
        donut.update_layout(
            margin=dict(l=8, r=8, t=10, b=8),
            legend_title_text="",
            paper_bgcolor="rgba(0,0,0,0)",
            font=dict(family="Segoe UI, Arial", size=12, color="#52605c"),
        )
        st.plotly_chart(donut, width="stretch")
    with chart_right:
        st.subheader("Phân bổ theo lớp học phần")
        class_data = (
            students.groupby(["class", "Mức cảnh báo"], as_index=False)
            .size()
            .rename(columns={"size": "Số sinh viên"})
        )
        class_bar = px.bar(
            class_data,
            x="class",
            y="Số sinh viên",
            color="Mức cảnh báo",
            barmode="stack",
            category_orders={"Mức cảnh báo": RISK_ORDER},
            color_discrete_map=RISK_COLORS,
            labels={"class": "Lớp học phần"},
        )
        class_bar.update_layout(
            margin=dict(l=8, r=8, t=10, b=8),
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="rgba(0,0,0,0)",
            legend_title_text="",
            font=dict(family="Segoe UI, Arial", size=12, color="#52605c"),
        )
        st.plotly_chart(class_bar, width="stretch")
    st.caption(
        "Đỏ: vắng từ 3 buổi hoặc điểm giữa kỳ dưới 3.0; "
        "Vàng: vắng đúng 2 buổi hoặc điểm từ 3.0 đến dưới 5.0."
    )

with students_tab:
    st.subheader("Danh sách sinh viên")
    filter_left, filter_right = st.columns(2)
    with filter_left:
        selected_risks = st.multiselect(
            "Lọc theo mức nguy cơ",
            options=RISK_ORDER,
            default=RISK_ORDER,
            key="student_risk_filter",
        )
    with filter_right:
        class_options = sorted(students["class"].unique().tolist())
        selected_classes = st.multiselect(
            "Lọc theo lớp học ph��n",
            options=class_options,
            default=class_options,
            key="student_class_filter",
        )
    filtered = students[
        students["Mức cảnh báo"].isin(selected_risks)
        & students["class"].isin(selected_classes)
    ].copy()
    st.caption(f"Hiển thị {len(filtered):,} / {len(students):,} sinh viên.")
    display_columns = [
        "student_id", "full_name", "email", "class",
        "absence_count", "midterm_score", "Mức cảnh báo",
    ]
    display_names = {
        "student_id": "MSSV",
        "full_name": "Họ và tên",
        "email": "Email",
        "class": "Lớp học phần",
        "absence_count": "Số buổi vắng",
        "midterm_score": "Điểm giữa kỳ",
    }
    styled = filtered[display_columns].rename(columns=display_names).style.apply(
        row_style, axis=1
    )
    st.dataframe(styled, hide_index=True, width="stretch")
    excel_buffer = io.BytesIO()
    with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
        filtered[display_columns].rename(columns=display_names).to_excel(
            writer, index=False, sheet_name="Danh sach"
        )
    st.download_button(
        "⬇️ Tải danh sách đang lọc (.xlsx)",
        data=excel_buffer.getvalue(),
        file_name="danh_sach_canh_bao.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

with email_tab:
    st.subheader("Trung tâm gửi email cảnh báo")

    total_card, valid_card = st.columns(2)
    total_card.metric("Sinh viên thuộc diện cảnh báo", f"{len(students[students['Mức cảnh báo'].ne('An toàn')]):,}")
    valid_card.metric("Người nhận Gmail hợp lệ", f"{len(recipients):,}")

    st.markdown('<div class="edualert-section">', unsafe_allow_html=True)
    st.info(
        f"Danh sách hiện có {len(recipients)} người nhận hợp lệ. "
        "Email chỉ được gửi sau khi nhập đợt cảnh báo và cấu hình SMTP đầy đủ."
    )

    if st.session_state.get("auto_send_summary"):
        st.success(st.session_state["auto_send_summary"])

    if not alert_period_valid:
        st.warning("Chưa nhập đợt cảnh báo.")

    if recipients.empty:
        st.warning("Không có sinh viên cần gửi email cảnh báo.")
    st.markdown('</div>', unsafe_allow_html=True)

with guide_tab:
    st.subheader("Định dạng file dữ liệu")
    st.markdown(
        '<div class="edualert-section">Tên cột được chuẩn hóa tự động, không phân biệt '
        'dấu tiếng Việt. File CSV và Excel nhiều sheet đều được hỗ trợ. MSSV, email và '
        'lớp có thể để trống. Sau khi tải file mới, danh sách và biểu đồ sẽ cập nhật.</div>',
        unsafe_allow_html=True,
    )
    template = pd.DataFrame(
        [
            {
                "Mã SV": "SV001",
                "Họ và tên": "Nguyễn Văn A",
                "Email": "sinhvien@example.edu.vn",
                "Lớp học phần": "CTK44A",
                "Số buổi vắng": 2,
                "Điểm giữa kỳ": 4.5,
            }
        ]
    )
    st.dataframe(template, hide_index=True, width="stretch")
    st.markdown(
        """
        <div class="edualert-section">
        <h3>Quy tắc phân loại</h3>
        <ul>
          <li><strong>Cảnh báo đỏ:</strong> vắng từ 3 buổi hoặc điểm giữa kỳ dưới 3.0.</li>
          <li><strong>Cảnh báo vàng:</strong> vắng đúng 2 buổi hoặc điểm từ 3.0 đến dưới 5.0.</li>
          <li><strong>An toàn:</strong> các trường hợp còn lại.</li>
        </ul>
        </div>

        <div class="edualert-section">
        <h3>Tạo Gmail App Password</h3>
        <ol>
          <li>Bật xác minh 2 bước cho tài khoản Google.</li>
          <li>Mở trang Google App Passwords và tạo mật khẩu ứng dụng.</li>
          <li>Nhập 16 ký tự vào ô App Password trên sidebar.</li>
          <li>Dùng <code>smtp.gmail.com</code>, cổng <code>587</code> và STARTTLS.</li>
        </ol>
        </div>

        <div class="edualert-section">
        <h3>Bảo mật</h3>
        <p>Chỉ dùng tài khoản gửi được ủy quyền. Không chia sẻ App Password và không lưu thông tin bí mật vào mã nguồn.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
