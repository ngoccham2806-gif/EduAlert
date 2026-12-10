import os
import io
import hmac
import hashlib
import json
import re
import smtplib
from datetime import datetime, timezone
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st
from dotenv import load_dotenv

load_dotenv()

import data_store
import email_history
import email_service
from web_app import (
    EXCEL_FIELDS,
    EXCEL_MAX_ROWS,
    analyze_dataset,
    read_excel_columns,
    suggest_excel_mapping,
    validate_excel_rows,
)

st.set_page_config(
    page_title="EduAlert | Cảnh báo học tập",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded",
)

if "authenticated_user" not in st.session_state:
    st.session_state["authenticated_user"] = None

PROJECT_DIR = Path(__file__).resolve().parent
DATA_DB = Path(os.getenv("EDUALERT_DATA_DB", PROJECT_DIR / "instance" / "edualert_data.sqlite3"))
EMAIL_DB = Path(os.getenv("EDUALERT_EMAIL_HISTORY_DB", PROJECT_DIR / "instance" / "email_history.sqlite3"))

NAV_ITEMS = [
    ("Tổng quan", "⌂"),
    ("Tải dữ liệu Excel", "⇧"),
    ("Lịch sử tải Excel", "◔"),
    ("Phân tích sinh viên", "⌕"),
    ("Danh sách cảnh báo", "⚑"),
    ("Gửi email cảnh báo", "➤"),
    ("Lịch sử gửi email", "✉"),
    ("Cài đặt tài khoản", "⚙"),
]

RISK_COLORS = {
    "An toàn": "#57B8A3",
    "Cảnh báo vàng": "#E8B44F",
    "Cảnh báo đỏ": "#EF6A6A",
    "Nguy cơ học lại": "#8B76B9",
    "Nguy cơ cấm thi": "#D69B62",
    "Cảnh báo nghiêm trọng": "#B95D67",
}


def secret_value(key, default=""):
    try:
        value = st.secrets.get(key)
        if value is not None:
            return str(value)
    except Exception:
        pass
    return os.getenv(key, default)


def get_auth_accounts():
    accounts = {}
    try:
        raw_users = st.secrets["auth"]["users"]
        for username, account in raw_users.items():
            if isinstance(account, dict):
                accounts[str(username).strip().casefold()] = {
                    "name": str(account.get("name", username)),
                    "role": str(account.get("role", "Giảng viên")),
                    "password": str(account.get("password", "")),
                    "salt": str(account.get("salt", "")),
                    "password_hash": str(account.get("password_hash", "")),
                }
    except Exception:
        pass

    teacher_email = secret_value("EDUALERT_TEACHER_EMAIL", "").strip().casefold()
    teacher_password = secret_value("EDUALERT_TEACHER_PASSWORD", "")
    teacher_name = secret_value("EDUALERT_TEACHER_NAME", "Giảng viên").strip() or "Giảng viên"
    if teacher_email and teacher_password:
        accounts[teacher_email] = {
            "name": teacher_name,
            "role": "Giảng viên",
            "password": teacher_password,
        }

    try:
        raw_json = secret_value("EDUALERT_TEACHER_ACCOUNTS", "")
        if raw_json:
            configured = json.loads(raw_json)
            if isinstance(configured, dict):
                for email, account in configured.items():
                    email = str(email).strip().casefold()
                    if isinstance(account, dict):
                        accounts[email] = {
                            "name": str(account.get("name", email)),
                            "role": str(account.get("role", "Giảng viên")),
                            "password": str(account.get("password", "")),
                        }
                    elif isinstance(account, str):
                        accounts[email] = {"name": email, "role": "Giảng viên", "password": account}
    except Exception:
        pass
    return accounts


def verify_account_password(account, password):
    configured_password = account.get("password", "")
    if configured_password:
        return hmac.compare_digest(password, configured_password)
    salt = account.get("salt", "")
    password_hash = account.get("password_hash", "")
    if salt and password_hash:
        try:
            calculated = hashlib.pbkdf2_hmac(
                "sha256",
                password.encode("utf-8"),
                bytes.fromhex(salt),
                310_000,
            ).hex()
            return hmac.compare_digest(calculated, password_hash.lower())
        except (TypeError, ValueError):
            return False
    return False


def is_valid_email(value):
    return re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", str(value).strip()) is not None


def initialize_databases():
    DATA_DB.parent.mkdir(parents=True, exist_ok=True)
    EMAIL_DB.parent.mkdir(parents=True, exist_ok=True)
    connection = data_store.connect(DATA_DB)
    connection.close()
    connection = email_history.connect_history(EMAIL_DB)
    connection.close()


initialize_databases()

# CSS ĐÃ SỬA SẠCH: Xóa khoảng trắng trên đỉnh, sửa lỗi nút sidebar trắng bóc, khôi phục đúng màu gốc
GLOBAL_CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

:root {
  --navy: #13314c;
  --navy-2: #1b4970;
  --primary: #2b72b8;
  --primary-hover: #225c96;
  --page: #f4f6f9;
  --surface: #ffffff;
  --border: #e2e8f0;
  --title: #1e293b;
  --muted: #64748b;
}

html, body, [class*="css"] {
  font-family: 'Inter', 'Segoe UI', Arial, sans-serif !important;
}

/* 1. XÓA TRIỆT ĐỂ KHOẢNG TRẮNG THỪA TRÊN ĐỈNH TRANG */
header[data-testid="stHeader"],
[data-testid="stToolbar"],
[data-testid="stDecoration"],
#MainMenu,
footer {
  display: none !important;
  height: 0 !important;
}

.stApp {
  background-color: var(--page) !important;
  color: var(--title) !important;
}

.main .block-container {
  padding-top: 0rem !important;
  padding-bottom: 1.5rem !important;
  padding-left: 1.5rem !important;
  padding-right: 1.5rem !important;
  max-width: 100% !important;
}

/* 2. SIDEBAR XANH THAN & SỬA LỖI NÚT TRẮNG CHÌM CHỮ */
section[data-testid="stSidebar"] {
  width: 260px !important;
  background-color: var(--navy) !important;
  border-right: 1px solid #0c263b !important;
}
section[data-testid="stSidebar"] > div:first-child {
  padding: 1.2rem 0.9rem 1rem 0.9rem !important;
}

.sidebar-logo {
  display: flex;
  align-items: center;
  gap: 12px;
  padding: 0 4px 18px 4px;
}
.sidebar-logo-mark {
  width: 40px;
  height: 40px;
  border-radius: 10px;
  background: #ffffff;
  color: var(--navy);
  display: flex;
  align-items: center;
  justify-content: center;
  font-size: 20px;
  font-weight: 800;
}
.sidebar-logo-name {
  font-size: 20px;
  font-weight: 800;
  color: #ffffff;
  line-height: 1.1;
}
.sidebar-logo-name small {
  display: block;
  font-size: 10px;
  letter-spacing: 0.12em;
  color: #b8c9d8;
  margin-top: 4px;
  font-weight: 700;
}
.sidebar-group {
  font-size: 11px;
  letter-spacing: 0.11em;
  color: #94a3b8;
  font-weight: 700;
  margin: 10px 6px 8px 6px;
}

/* Nút menu thường trong sidebar: nền trong suốt, chữ trắng sáng */
section[data-testid="stSidebar"] button[kind="secondary"] {
  background-color: transparent !important;
  border: none !important;
  box-shadow: none !important;
  color: #e2e8f0 !important;
  justify-content: flex-start !important;
  text-align: left !important;
  font-weight: 500 !important;
  font-size: 14px !important;
  padding: 0.55rem 0.85rem !important;
  border-radius: 8px !important;
  min-height: 40px !important;
}
section[data-testid="stSidebar"] button[kind="secondary"] p {
  color: #e2e8f0 !important;
  font-size: 14px !important;
}
section[data-testid="stSidebar"] button[kind="secondary"]:hover {
  background-color: rgba(255, 255, 255, 0.1) !important;
}
section[data-testid="stSidebar"] button[kind="secondary"]:hover p {
  color: #ffffff !important;
}

/* Nút menu ĐANG CHỌN (primary trong sidebar): nền trắng, chữ xanh than đậm */
section[data-testid="stSidebar"] button[kind="primary"] {
  background-color: #ffffff !important;
  border: none !important;
  box-shadow: 0 2px 6px rgba(0, 0, 0, 0.12) !important;
  color: var(--navy) !important;
  justify-content: flex-start !important;
  text-align: left !important;
  font-weight: 700 !important;
  font-size: 14px !important;
  padding: 0.55rem 0.85rem !important;
  border-radius: 8px !important;
  min-height: 42px !important;
}
section[data-testid="stSidebar"] button[kind="primary"] p {
  color: var(--navy) !important;
  font-weight: 700 !important;
  font-size: 14px !important;
}

/* Footer sidebar không đè lên menu */
.sidebar-footer {
  margin-top: 28px;
  padding-top: 14px;
  border-top: 1px solid rgba(255, 255, 255, 0.12);
  color: #e2e8f0;
  font-size: 13px;
  font-weight: 600;
}
.sidebar-footer-dot {
  display: inline-block;
  width: 9px;
  height: 9px;
  border-radius: 50%;
  background: #f5a623;
  margin-right: 8px;
}
.sidebar-footer small {
  display: block;
  color: #94a3b8;
  margin: 4px 0 0 17px;
  font-size: 11px;
  font-weight: 400;
}

/* 3. TOP HEADER BAR SÁT MÉP TRÊN */
.top-header-wrap {
  background: #ffffff;
  border-bottom: 1px solid var(--border);
  margin: 0 -1.5rem 16px -1.5rem;
  padding: 14px 28px;
  display: flex;
  align-items: center;
  justify-content: space-between;
}
.top-header-breadcrumb {
  color: #64748b;
  font-size: 11px;
  letter-spacing: 0.12em;
  font-weight: 700;
  margin-bottom: 4px;
}
.top-header-title {
  color: var(--title);
  font-size: 24px;
  font-weight: 800;
  margin: 0;
  line-height: 1.2;
}
.header-user {
  display: flex;
  align-items: center;
  gap: 10px;
}
.header-avatar {
  width: 38px;
  height: 38px;
  border-radius: 50%;
  background: var(--navy);
  color: #ffffff;
  display: flex;
  align-items: center;
  justify-content: center;
  font-weight: 700;
  font-size: 15px;
}
.header-user-name {
  line-height: 1.25;
  font-size: 14px;
  font-weight: 700;
  color: var(--title);
}
.header-user-name small {
  display: block;
  color: var(--muted);
  font-size: 12px;
  font-weight: 400;
}

/* 4. CARD & NỘI DUNG CHÍNH */
.card {
  background: #ffffff;
  border: 1px solid var(--border);
  border-radius: 12px;
  padding: 22px;
  box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04);
}
.card h3 {
  color: var(--title);
  font-size: 18px;
  font-weight: 700;
  margin: 0 0 4px 0;
}
.card-kicker {
  color: #64748b;
  font-size: 11px;
  letter-spacing: 0.11em;
  font-weight: 700;
  margin-bottom: 6px;
}
.card-description {
  color: var(--muted);
  font-size: 13px;
  margin: 0 0 16px 0;
  line-height: 1.5;
}
.status-badge {
  background: #f1f5f9;
  border: 1px solid #dbe4ee;
  color: #64748b;
  border-radius: 999px;
  padding: 6px 12px;
  font-size: 12px;
  font-weight: 500;
}
.status-badge.ready {
  background: #eaf6f2;
  border-color: #cce7dd;
  color: #2f7566;
}

.upload-card {
  border: 1.5px dashed #cbd5e1;
  border-radius: 10px;
  padding: 18px;
  text-align: center;
  background: #fafbfc;
  margin-bottom: 10px;
}
.upload-icon {
  width: 44px;
  height: 44px;
  border-radius: 10px;
  background: #edf4fb;
  color: var(--primary);
  display: flex;
  align-items: center;
  justify-content: center;
  margin: 0 auto 8px;
  font-size: 20px;
  font-weight: 700;
}
.upload-card strong {
  color: var(--title);
  font-size: 14px;
}
.upload-card p {
  color: var(--muted);
  font-size: 12px;
  margin: 4px 0 0 0;
}

.required-list {
  list-style: none;
  padding: 0;
  margin: 10px 0 0 0;
}
.required-list li {
  color: #334155;
  border-bottom: 1px solid #f1f5f9;
  padding: 8px 0;
  font-size: 13px;
}
.required-list li:last-child {
  border-bottom: 0;
}
.required-list li span {
  color: #16a34a;
  font-weight: 700;
  margin-right: 10px;
}
.info-box {
  background: #f1f5f9;
  border: 1px solid #e2e8f0;
  border-radius: 8px;
  padding: 12px 14px;
  color: #475569;
  font-size: 12px;
  line-height: 1.55;
  margin-top: 14px;
}

/* Nút bấm chính vùng nội dung */
.main button[kind="primary"] {
  background-color: var(--primary) !important;
  border-color: var(--primary) !important;
  color: #ffffff !important;
  border-radius: 8px !important;
  font-weight: 600 !important;
  min-height: 42px !important;
}
.main button[kind="primary"] p {
  color: #ffffff !important;
}
.main button[kind="primary"]:hover {
  background-color: var(--primary-hover) !important;
}
.main button[kind="secondary"] {
  background-color: #ffffff !important;
  border: 1px solid #cbd5e1 !important;
  color: var(--title) !important;
  border-radius: 8px !important;
  font-weight: 600 !important;
}

/* 5. MÀN HÌNH ĐĂNG NHẬP 2 CỘT GỌN ĐẸP KHÔNG CẦN CUỘN */
.login-left-box {
  background: linear-gradient(145deg, #13314c 0%, #1b4970 100%);
  color: #ffffff;
  padding: 44px 48px;
  border-radius: 14px;
  min-height: 580px;
  display: flex;
  flex-direction: column;
  justify-content: space-between;
}
.login-logo {
  display: flex;
  align-items: center;
  gap: 12px;
  font-size: 20px;
  font-weight: 800;
}
.login-logo-mark {
  width: 38px;
  height: 38px;
  border-radius: 8px;
  background: #ffffff;
  color: #13314c;
  display: flex;
  align-items: center;
  justify-content: center;
  font-weight: 900;
}
.login-eyebrow {
  font-size: 12px;
  letter-spacing: 0.14em;
  font-weight: 700;
  color: #cbd5e1;
  margin: 0 0 16px 0;
}
.login-left-box h1 {
  color: #ffffff !important;
  font-size: 40px !important;
  line-height: 1.18 !important;
  margin: 0 0 18px 0 !important;
  font-weight: 800 !important;
}
.login-description {
  color: #cbd5e1;
  font-size: 15px;
  line-height: 1.65;
  margin: 0;
}
.login-footnote {
  color: #94a3b8;
  font-size: 12px;
  margin: 0;
}
</style>
"""

st.markdown(GLOBAL_CSS, unsafe_allow_html=True)


def render_login_page():
    accounts = get_auth_accounts()
    st.markdown("<div style='height: 18px;'></div>", unsafe_allow_html=True)
    left, right = st.columns([1.05, 0.95], gap="large")

    with left:
        st.markdown("""
        <div class="login-left-box">
          <div class="login-logo"><span class="login-logo-mark">E</span><span>EduAlert</span></div>
          <div>
            <p class="login-eyebrow">NỀN TẢNG HỖ TRỢ HỌC TẬP</p>
            <h1>Đồng hành cùng mỗi hành trình học tập.</h1>
            <p class="login-description">Không gian dành cho giảng viên theo dõi tín hiệu học tập và kết nối sinh viên với hỗ trợ phù hợp.</p>
          </div>
          <p class="login-footnote">Công cụ hỗ trợ phát hiện sớm · Không thay thế đánh giá chuyên môn</p>
        </div>
        """, unsafe_allow_html=True)

    with right:
        st.markdown("<div style='padding: 48px 36px 0 24px;'>", unsafe_allow_html=True)
        st.markdown("""
        <p style='color:#64748b;font-size:12px;letter-spacing:0.12em;font-weight:700;margin:0 0 8px 0;'>KHU VỰC GIẢNG VIÊN</p>
        <h2 style='color:#1e293b;font-size:28px;font-weight:800;margin:0 0 6px 0;'>Chào mừng trở lại</h2>
        <p style='color:#64748b;font-size:14px;margin:0 0 24px 0;'>Đăng nhập bằng tài khoản EduAlert của bạn.</p>
        """, unsafe_allow_html=True)

        if not accounts:
            st.warning("Chưa cấu hình tài khoản. Hãy đặt EDUALERT_TEACHER_EMAIL, EDUALERT_TEACHER_PASSWORD và EDUALERT_TEACHER_NAME.")
            submitted = False
        else:
            with st.form("edualert_login"):
                email = st.text_input("Địa chỉ email", placeholder="Nhập địa chỉ email của bạn")
                password = st.text_input("Mật khẩu", type="password", placeholder="••••••••")
                submitted = st.form_submit_button("Đăng nhập", type="primary", use_container_width=True)

        st.markdown("<p style='color:#94a3b8;font-size:12px;text-align:center;margin-top:16px;'>Phiên đăng nhập được quản lý bảo mật trên hệ thống EduAlert.</p>", unsafe_allow_html=True)
        st.markdown("</div>", unsafe_allow_html=True)

    if submitted:
        normalized = email.strip().casefold()
        account = accounts.get(normalized)
        if not account or not verify_account_password(account, password):
            st.error("Tên đăng nhập hoặc mật khẩu chưa chính xác.")
            return
        st.session_state["authenticated_user"] = {
            "email": normalized,
            "name": account["name"],
            "role": account["role"],
        }
        st.rerun()


authenticated_user = st.session_state.get("authenticated_user")
if authenticated_user is None:
    render_login_page()
    st.stop()


if "active_nav" not in st.session_state:
    st.session_state["active_nav"] = "Tải dữ liệu Excel"
if "processed_fingerprint" not in st.session_state:
    st.session_state["processed_fingerprint"] = None
if "active_students" not in st.session_state:
    st.session_state["active_students"] = []


with st.sidebar:
    st.markdown(
        "<div class='sidebar-logo'><span class='sidebar-logo-mark'>E</span><span class='sidebar-logo-name'>EduAlert<small>HỖ TRỢ HỌC TẬP</small></span></div>",
        unsafe_allow_html=True,
    )
    st.markdown("<div class='sidebar-group'>KHÔNG GIAN LÀM VIỆC</div>", unsafe_allow_html=True)

    for item, icon in NAV_ITEMS:
        active = st.session_state["active_nav"] == item
        btn_type = "primary" if active else "secondary"
        if st.button(f"{icon}   {item}", key=f"nav_{item}", type=btn_type, use_container_width=True):
            st.session_state["active_nav"] = item
            st.rerun()

    st.markdown(
        "<div class='sidebar-footer'><span class='sidebar-footer-dot'></span>Quản lý cảnh báo học tập<small>Tự động gửi email sau khi sàng lọc</small></div>",
        unsafe_allow_html=True,
    )


user = authenticated_user
page_name = st.session_state["active_nav"]
avatar = user["name"].strip()[0].upper() if user["name"].strip() else "G"

# Thanh Header sát đỉnh trang + Nút đăng xuất cùng hàng
st.markdown(
    f"""
    <div class="top-header-wrap">
      <div>
        <div class="top-header-breadcrumb">EDUALERT · DỮ LIỆU HỌC PHẦN</div>
        <h2 class="top-header-title">{page_name}</h2>
      </div>
      <div class="header-user">
        <div class="header-avatar">{avatar}</div>
        <div class="header-user-name">{user['name']}<small>{user['role']}</small></div>
      </div>
    </div>
    """,
    unsafe_allow_html=True,
)

students = st.session_state["active_students"]
analyzed = []
counts = {"total": 0, "safe": 0, "attendance_yellow": 0, "attendance_red": 0, "retake_risk": 0, "exam_ban_risk": 0, "serious": 0}
if students:
    analyzed, counts, overall_counts, bars = analyze_dataset(students)
else:
    overall_counts = {status: 0 for status in RISK_COLORS}

top_bar_left, top_bar_right = st.columns([6, 1.2])
with top_bar_left:
    if page_name == "Tải dữ liệu Excel":
        badge_cls = "status-badge ready" if students else "status-badge"
        badge_txt = "Có dữ liệu đã xác nhận" if students else "Chưa có dữ liệu xem trước"
        st.markdown(f"<div style='padding-top:6px;'><span class='{badge_cls}'>{badge_txt}</span></div>", unsafe_allow_html=True)
with top_bar_right:
    if st.button("Đăng xuất", use_container_width=True):
        st.session_state.clear()
        st.rerun()


if page_name == "Tải dữ liệu Excel":
    left, right = st.columns([2.1, 1], gap="large")

    with left:
        st.markdown(
            '<div class="card"><div class="card-kicker">NHẬP DANH SÁCH HỌC PHẦN</div>'
            '<h3>Tải lên và kiểm tra dữ liệu sinh viên</h3>'
            '<p class="card-description">Chọn tệp Excel, kiểm tra ánh xạ cột, rồi xem trước các dòng hợp lệ.</p>',
            unsafe_allow_html=True,
        )
        st.markdown(
            '<div class="upload-card"><div class="upload-icon">↑</div>'
            '<strong>Chọn tệp Excel</strong>'
            '<p>Hỗ trợ .xlsx và .xlsm · Kích thước tối đa 10 MB</p></div>',
            unsafe_allow_html=True,
        )
        uploaded = st.file_uploader("Tệp Excel", type=["xlsx", "xlsm"], label_visibility="collapsed")

        if uploaded:
            if len(uploaded.getvalue()) > 10 * 1024 * 1024:
                st.error("Tệp vượt quá giới hạn 10 MB.")
            else:
                try:
                    import openpyxl
                    workbook = openpyxl.load_workbook(io.BytesIO(uploaded.getvalue()), read_only=True, data_only=True)
                    sheet_names = workbook.sheetnames
                    workbook.close()
                    sheet_name = st.selectbox("Sheet dữ liệu", sheet_names)
                    columns = read_excel_columns(uploaded.getvalue(), sheet_name)
                    suggested = suggest_excel_mapping(columns)

                    st.markdown("<div class='card-description' style='margin-top:12px'><strong>Ánh xạ cột Excel</strong></div>", unsafe_allow_html=True)
                    mapping = {}
                    mapping_cols = st.columns(2)
                    for index, (field, definition) in enumerate(EXCEL_FIELDS.items()):
                        with mapping_cols[index % 2]:
                            options = [""] + columns
                            current = suggested.get(field, "")
                            mapping[field] = st.selectbox(
                                definition["label"],
                                options=options,
                                index=options.index(current) if current in options else 0,
                                key=f"map_{field}",
                            )

                    missing_mapping = [EXCEL_FIELDS[field]["label"] for field, column in mapping.items() if not column]
                    if missing_mapping:
                        st.warning("Chưa ánh xạ: " + ", ".join(missing_mapping))
                    else:
                        records, issues = validate_excel_rows(uploaded.getvalue(), sheet_name, mapping)
                        if issues:
                            st.error("Dữ liệu chưa hợp lệ.")
                            for issue in issues:
                                st.write(f"Dòng {issue['row']} · {issue['field']}: {issue['message']}")
                        else:
                            preview = pd.DataFrame(records)
                            st.success(f"Đã kiểm tra hợp lệ {len(records):,} dòng dữ liệu.")
                            st.dataframe(preview, hide_index=True, use_container_width=True)

                            if st.button("Xác nhận dữ liệu và phân tích tự động →", type="primary", use_container_width=True):
                                fingerprint = hashlib.sha256(
                                    uploaded.name.encode("utf-8") + b"\0" + str(sheet_name).encode("utf-8") + b"\0" + uploaded.getvalue()
                                ).hexdigest()
                                if st.session_state["processed_fingerprint"] == fingerprint:
                                    st.info("File này đã được xử lý trước đó. Không gửi lại email trùng.")
                                else:
                                    analyzed_records, result_counts, _, _ = analyze_dataset(records)
                                    st.session_state["active_students"] = records
                                    st.session_state["processed_fingerprint"] = fingerprint

                                    teacher_id = user["email"]
                                    connection = data_store.connect(DATA_DB)
                                    try:
                                        data_store.save_upload(connection, teacher_id, uploaded.name, sheet_name, records, fingerprint)
                                    finally:
                                        connection.close()

                                    alert_period = f"Tự động {datetime.now().strftime('%Y-%m-%d')}"
                                    recipients = [
                                        {
                                            "student_id": str(row["student_id"]).strip(),
                                            "full_name": str(row["full_name"]).strip(),
                                            "email": str(row["email"]).strip(),
                                            "course": str(row["course"]).strip(),
                                            "alert_period": alert_period,
                                            "absence_count": row["absence_count"],
                                            "midterm_score": row["midterm_score"],
                                            "overall_status": row["overall_status"],
                                            "recipient_key": f"{str(row['student_id']).strip()}|{str(row['course']).strip()}|{alert_period}|{str(row['email']).strip()}",
                                        }
                                        for row in analyzed_records
                                        if row["overall_status"] != "An toàn"
                                        and is_valid_email(row["email"])
                                        and str(row["email"]).strip().casefold().endswith("@gmail.com")
                                    ]

                                    sender_email = (st.session_state.get("smtp_sender") or secret_value("SMTP_SENDER_EMAIL", "")).strip()
                                    app_password = str(st.session_state.get("smtp_app_password") or secret_value("SMTP_APP_PASSWORD", ""))
                                    smtp_host = st.session_state.get("smtp_server") or secret_value("SMTP_SERVER", "smtp.gmail.com")
                                    smtp_port = int(st.session_state.get("smtp_port") or secret_value("SMTP_PORT", "587") or 587)
                                    delay_seconds = float(secret_value("SMTP_DELAY_SECONDS", "1.5") or 1.5)

                                    sent = failed = 0
                                    if not recipients:
                                        st.info("Danh sách hợp lệ không có sinh viên cảnh báo hoặc email Gmail hợp lệ; không thực hiện gửi.")
                                    elif not email_service.is_valid_smtp_sender_email(sender_email):
                                        st.warning("Chưa có email Gmail người gửi hợp lệ. Cấu hình SMTP trong Cài đặt tài khoản.")
                                    elif len(app_password.replace(" ", "")) != 16:
                                        st.warning("Chưa có App Password Gmail hợp lệ gồm 16 ký tự. Cấu hình SMTP trong Cài đặt tài khoản.")
                                    else:
                                        history_connection = email_history.connect_history(EMAIL_DB)
                                        claimed = []
                                        try:
                                            for student in recipients:
                                                claim = email_history.claim_delivery(history_connection, teacher_id, student, sender_email)
                                                if claim:
                                                    claimed.append((claim[0], student))
                                            if claimed:
                                                try:
                                                    results = email_service.send_alert_messages(
                                                        recipients=[student for _, student in claimed],
                                                        sender_email=sender_email,
                                                        app_password=app_password,
                                                        smtp_host=smtp_host,
                                                        smtp_port=smtp_port,
                                                        delay_seconds=delay_seconds,
                                                    )
                                                except (smtplib.SMTPException, OSError, TimeoutError) as error:
                                                    failure_time = datetime.now(timezone.utc).isoformat()
                                                    for history_id, student in claimed:
                                                        email_history.fail_delivery(history_connection, teacher_id, history_id, student, str(error), failure_time)
                                                    st.error(f"Gửi email tự động thất bại: {error}")
                                                else:
                                                    result_map = {result["recipient_key"]: result for result in results}
                                                    for history_id, student in claimed:
                                                        result = result_map.get(student["recipient_key"])
                                                        if result:
                                                            email_history.finish_delivery(history_connection, teacher_id, history_id, student, result)
                                                            if result["status"] == "sent":
                                                                sent += 1
                                                            else:
                                                                failed += 1
                                                    st.success(f"Đã xử lý tự động {len(claimed)} email: thành công {sent}, thất bại {failed}.")
                                            else:
                                                st.info("Không có email mới; lượt gửi tương ứng đã tồn tại hoặc đang được xử lý.")
                                        finally:
                                            history_connection.close()
                                    st.session_state["active_students"] = [
                                        {
                                            "student_id": row["student_id"],
                                            "full_name": row["full_name"],
                                            "email": row["email"],
                                            "course": row["course"],
                                            "absence_count": row["absence_count"],
                                            "midterm_score": row["midterm_score"],
                                        }
                                        for row in analyzed_records
                                    ]
                                    st.rerun()
                except Exception as error:
                    st.error(f"Không thể đọc tệp: {error}")

        st.markdown("<p style='color:#64748b;font-size:12px;margin-top:14px'>File gốc không bị sửa; dữ liệu đã xác nhận sẽ được lưu vào SQLite của tài khoản bạn.</p>", unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)

    with right:
        st.markdown(
            '<div class="card"><div style="display:flex;align-items:center;gap:10px;margin-bottom:8px;">'
            '<div style="width:26px;height:26px;border-radius:6px;background:#edf4fb;color:#2b72b8;display:flex;align-items:center;justify-content:center;font-weight:800;">i</div>'
            '<h3 style="margin:0;">Trường dữ liệu yêu cầu</h3></div>',
            unsafe_allow_html=True,
        )
        st.markdown("<p class='card-description'>Mỗi file tương ứng một học phần. Hãy đảm bảo mỗi sinh viên chỉ xuất hiện một lần trong file.</p>", unsafe_allow_html=True)
        st.markdown("<ul class='required-list'><li><span>✓</span>Mã sinh viên</li><li><span>✓</span>Họ và tên</li><li><span>✓</span>Email sinh viên</li><li><span>✓</span>Tên học phần</li><li><span>✓</span>Số lần vắng học</li><li><span>✓</span>Điểm thi giữa kỳ</li></ul>", unsafe_allow_html=True)
        st.markdown("<div class='info-box'>Điểm giữa kỳ được kiểm tra trong khoảng 0–10; số lần vắng phải là số nguyên không âm. Sau khi sàng lọc, hệ thống sẽ tự động gửi email cảnh báo.</div>", unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)

elif page_name == "Tổng quan":
    if not analyzed:
        st.info("Chưa có dữ liệu đã xác nhận. Vào Tải dữ liệu Excel để bắt đầu.")
    else:
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Tổng sinh viên", counts["total"])
        c2.metric("An toàn", counts["safe"])
        c3.metric("Cần cảnh báo", counts["total"] - counts["safe"])
        c4.metric("Nguy cơ nghiêm trọng", counts["serious"])
        chart_left, chart_right = st.columns(2)
        chart_df = pd.DataFrame({"Mức cảnh báo": list(overall_counts.keys()), "Số sinh viên": list(overall_counts.values())})
        with chart_left:
            fig = px.pie(chart_df, names="Mức cảnh báo", values="Số sinh viên", hole=.58, color="Mức cảnh báo", color_discrete_map=RISK_COLORS)
            fig.update_layout(paper_bgcolor="rgba(0,0,0,0)", margin=dict(l=8, r=8, t=8, b=8))
            st.plotly_chart(fig, use_container_width=True)
        with chart_right:
            course_df = pd.DataFrame(analyzed)
            if not course_df.empty:
                group = course_df.groupby(["course", "overall_status"], as_index=False).size().rename(columns={"size": "Số sinh viên"})
                fig = px.bar(group, x="course", y="Số sinh viên", color="overall_status", barmode="stack", color_discrete_map=RISK_COLORS)
                fig.update_layout(paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)", margin=dict(l=8, r=8, t=8, b=8))
                st.plotly_chart(fig, use_container_width=True)

elif page_name in {"Phân tích sinh viên", "Danh sách cảnh báo"}:
    if not analyzed:
        st.info("Chưa có dữ liệu phân tích.")
    else:
        frame = pd.DataFrame(analyzed)
        if page_name == "Danh sách cảnh báo":
            frame = frame[frame["overall_status"] != "An toàn"]
        if frame.empty:
            st.info("Không có sinh viên phù hợp.")
        else:
            frame = frame.rename(columns={
                "student_id": "Mã sinh viên", "full_name": "Họ và tên", "email": "Email",
                "course": "Học phần", "absence_count": "Số lần vắng", "midterm_score": "Điểm giữa kỳ",
                "overall_status": "Mức cảnh báo",
            })
            st.dataframe(frame[["Mã sinh viên", "Họ và tên", "Email", "Học phần", "Số lần vắng", "Điểm giữa kỳ", "Mức cảnh báo"]], hide_index=True, use_container_width=True)

elif page_name == "Lịch sử tải Excel":
    connection = data_store.connect(DATA_DB)
    try:
        history = data_store.list_upload_history(connection, user["email"], limit=500)
    finally:
        connection.close()
    if not history:
        st.info("Chưa có lượt tải Excel được lưu.")
    else:
        frame = pd.DataFrame([{
            "Tên file": row["filename"], "Sheet": row["sheet_name"], "Thời gian": row["uploaded_at"],
            "Tổng sinh viên": row["record_count"], "Học phần": ", ".join(row["courses"]), "Trạng thái": "Đã xử lý",
        } for row in history])
        st.dataframe(frame, hide_index=True, use_container_width=True)

elif page_name == "Gửi email cảnh báo":
    st.subheader("Theo dõi gửi email cảnh báo")
    connection = email_history.connect_history(EMAIL_DB)
    try:
        totals = email_history.delivery_totals(connection, user["email"])
        history = email_history.list_email_history(connection, user["email"], limit=500)
    finally:
        connection.close()
    c1, c2, c3 = st.columns(3)
    c1.metric("Email thành công", totals["sent"])
    c2.metric("Email thất bại", totals["failed"])
    c3.metric("Tổng lượt gửi", totals["sent"] + totals["failed"])
    if not history:
        st.info("Chưa có email cảnh báo được gửi hoặc ghi nhận trong lịch sử.")

elif page_name == "Lịch sử gửi email":
    connection = email_history.connect_history(EMAIL_DB)
    try:
        rows = email_history.list_email_history(connection, user["email"], limit=500)
    finally:
        connection.close()
    if not rows:
        st.info("Chưa có lịch sử gửi email.")
    else:
        frame = pd.DataFrame([dict(row) for row in rows]).rename(columns={
            "student_id": "Mã sinh viên", "full_name": "Họ và tên", "recipient_email": "Người nhận",
            "course": "Học phần", "alert_period": "Đợt cảnh báo", "overall_status": "Loại cảnh báo",
            "delivery_status": "Trạng thái", "sent_at": "Thời gian", "reason": "Lý do", "attempt_number": "Lần gửi",
        })
        st.dataframe(frame, hide_index=True, use_container_width=True)

elif page_name == "Cài đặt tài khoản":
    left, right = st.columns(2)
    with left:
        st.markdown('<div class="card"><h3>Tài khoản giảng viên</h3>', unsafe_allow_html=True)
        st.write(f"**Họ tên:** {user['name']}")
        st.write(f"**Email:** {user['email']}")
        st.write(f"**Vai trò:** {user['role']}")
        st.markdown('</div>', unsafe_allow_html=True)
    with right:
        st.markdown('<div class="card"><h3>Cấu hình Gmail SMTP</h3>', unsafe_allow_html=True)
        sender = st.text_input("Email người gửi", value=secret_value("SMTP_SENDER_EMAIL", st.session_state.get("smtp_sender", "")), key="smtp_sender")
        password = st.text_input("App Password 16 ký tự", type="password", value="", key="smtp_app_password")
        server = st.text_input("SMTP Server", value=secret_value("SMTP_SERVER", "smtp.gmail.com"), key="smtp_server")
        port = st.number_input("SMTP Port", min_value=1, max_value=65535, value=int(secret_value("SMTP_PORT", "587") or 587), key="smtp_port")
        st.caption("Thông tin mật khẩu chỉ lưu trong phiên Streamlit và không hiển thị lại.")
        st.markdown('</div>', unsafe_allow_html=True)
