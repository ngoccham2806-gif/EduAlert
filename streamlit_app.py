import hashlib
import hmac
import io
import re
import smtplib
import socket
import time
import unicodedata
import zipfile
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
    "Cảnh báo Đỏ": "#FF4B4B",
    "Cảnh báo Vàng": "#FFAA00",
    "An toàn": "#00CC96",
}
RISK_STYLES = {
    "Cảnh báo Đỏ": ("#FFD2D2", "#990000"),
    "Cảnh báo Vàng": ("#FFF2CC", "#805B00"),
    "An toàn": ("#D4EFDF", "#176B3A"),
}
RISK_ORDER = list(RISK_COLORS)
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
        "class", "lop", "lop_hoc", "lop_hoc_phan", "course", "section",
    },
    "absence_count": {
        "absence_count", "absences", "so_buoi_vang", "so_buoi_nghi",
        "so_lan_vang", "so_buoi_vang_hoc", "vang", "vang_hoc",
    },
    "midterm_score": {
        "midterm_score", "diem_giua_ky", "diem_giua_ki", "diem_gk",
        "diem_kiem_tra_giua_ky", "midterm", "gk",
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
    return hmac.compare_digest(calculated_hash, expected_hash.lower())


def get_auth_users():
    try:
        users = st.secrets["auth"]["users"]
    except (KeyError, TypeError, StreamlitSecretNotFoundError):
        return {}
    return users if hasattr(users, "items") else {}


def render_login():
    st.markdown(
        """
        <div class="hero">
          <h1>Đăng nhập EduAlert</h1>
          <p>Dành cho giảng viên và cố vấn học tập được cấp tài khoản.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    users = get_auth_users()
    if not users:
        st.warning(
            "Chưa cấu hình tài khoản. Sao chép "
            "`.streamlit/secrets.toml.example` thành "
            "`.streamlit/secrets.toml`, điền hash mật khẩu rồi khởi động lại."
        )
        st.markdown(
            """
            Tạo salt và mã băm mật khẩu bằng lệnh sau trong Terminal:

            ```bash
            python -c "import secrets,hashlib; p=input('Mật khẩu mới: '); s=secrets.token_hex(16); h=hashlib.pbkdf2_hmac('sha256',p.encode(),bytes.fromhex(s),310000).hex(); print('salt:',s); print('password_hash:',h)"
            ```

            Thay salt và password_hash trong bản sao
            `.streamlit/secrets.toml` (có sẵn file mẫu trong `.streamlit/`):

            ```toml
            [auth.users.giang_vien]
            name = "Giảng viên"
            role = "Giảng viên"
            salt = "DAN_SALT_VAO_DAY"
            password_hash = "DAN_HASH_VAO_DAY"
            ```

            Có thể thêm nhiều tài khoản bằng các mục riêng như
            `[auth.users.co_van]`. Không đưa `secrets.toml` lên Git.
            """
        )
        return

    with st.form("login_form"):
        username = st.text_input("Tên đăng nhập")
        password = st.text_input("Mật khẩu", type="password")
        submitted = st.form_submit_button(
            "Đăng nhập", type="primary", width="stretch"
        )
    if submitted:
        user = users.get(username.strip())
        if not user:
            st.error("Tên đăng nhập hoặc mật khẩu không chính xác.")
            return
        try:
            salt = str(user["salt"])
            password_hash = str(user["password_hash"])
            is_valid = verify_password(password, salt, password_hash)
        except (KeyError, TypeError, ValueError):
            st.error("Cấu hình tài khoản không hợp lệ. Hãy kiểm tra secrets.toml.")
            return
        if not is_valid:
            st.error("Tên đăng nhập hoặc mật khẩu không chính xác.")
            return
        st.session_state["authenticated_user"] = {
            "username": username.strip(),
            "name": str(user.get("name", username.strip())),
            "role": str(user.get("role", "Giảng viên")),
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


def email_content(student):
    name = student["full_name"]
    risk = student["Mức cảnh báo"]
    absence = (
        f"{int(student['absence_count'])} buổi"
        if pd.notna(student["absence_count"]) else "chưa có dữ liệu"
    )
    score = (
        f"{student['midterm_score']:.1f}/10"
        if pd.notna(student["midterm_score"]) else "chưa có dữ liệu"
    )
    body = (
        f"Chào {name},\n\n"
        "Hệ thống cảnh báo sớm ghi nhận một số dấu hiệu cần lưu ý trong quá "
        "trình học tập của bạn.\n\n"
        f"Mức cảnh báo: {risk}\n"
        f"Số buổi vắng: {absence}\n"
        f"Điểm giữa kỳ: {score}\n\n"
        "Bạn hãy chủ động trao đổi với giảng viên hoặc cố vấn học tập để được "
        "hỗ trợ và xây dựng kế hoạch cải thiện phù hợp. Đây là thông báo hỗ trợ "
        "sớm, không phải kết luận về kết quả học tập.\n\n"
        "Trân trọng,\nHệ thống Cảnh báo Nguy cơ Học tập"
    )
    return f"[EduAlert] Thông tin hỗ trợ học tập dành cho {name}", body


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
    .stApp { background: #f5f7fb; }
    .block-container { padding-top: 1.5rem; padding-bottom: 3rem; max-width: 1440px; }
    [data-testid="stSidebar"] { background: #101b35; }
    [data-testid="stSidebar"] * { color: #eef3ff; }
    [data-testid="stMetric"] {
        background: #fff; border: 1px solid #e8edf5; border-radius: 16px;
        padding: 18px 20px; box-shadow: 0 5px 18px rgba(28, 43, 74, .05);
    }
    [data-testid="stMetricLabel"] { color: #68758c; }
    [data-testid="stMetricValue"] { color: #17233f; }
    .hero {
        background: linear-gradient(115deg, #172647 0%, #274678 65%, #3479a8 100%);
        border-radius: 22px; padding: 26px 32px; color: white; margin-bottom: 20px;
    }
    .hero h1 { color: white; font-size: 2rem; margin: 0 0 6px 0; }
    .hero p { color: #d7e5ff; margin: 0; }
    </style>
    """,
    unsafe_allow_html=True,
)

if not st.session_state.get("authenticated_user"):
    render_login()
    st.stop()

with st.sidebar:
    st.markdown("## 🎓 EduAlert")
    st.caption("Hệ thống Cảnh báo Nguy cơ Học tập")
    current_user = st.session_state["authenticated_user"]
    st.success(f"{current_user['name']} · {current_user['role']}")
    st.button(
        "Đăng xuất",
        on_click=logout,
        width="stretch",
    )
    st.divider()
    st.subheader("📂 Dữ liệu sinh viên")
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
    st.subheader("✉️ Gmail SMTP")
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
    dry_run = st.checkbox("Dry-run — không gửi thư thật", value=True)
    st.caption("App Password chỉ được dùng trong phiên hiện tại, không lưu vào file.")

st.markdown(
    """
    <div class="hero">
      <h1>Trung tâm theo dõi & hỗ trợ học tập</h1>
      <p>Phát hiện sớm tín hiệu rủi ro và kết nối sinh viên với hỗ trợ phù hợp.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

if upload_error:
    st.error(upload_error)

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

if "active_students" not in st.session_state:
    st.error("Chưa có danh sách sinh viên hợp lệ để hiển thị.")
    st.stop()

students = st.session_state["active_students"].copy()
st.caption(f"📄 Danh sách đang sử dụng: **{st.session_state['active_file_name']}**")

students["Mức cảnh báo"] = students.apply(classify_risk, axis=1)
red_count = int(students["Mức cảnh báo"].eq("Cảnh báo Đỏ").sum())
yellow_count = int(students["Mức cảnh báo"].eq("Cảnh báo Vàng").sum())
safe_count = int(students["Mức cảnh báo"].eq("An toàn").sum())
recipients = students[
    students["Mức cảnh báo"].ne("An toàn")
    & students["email"].map(is_valid_email)
    & ~students["email"].str.lower().str.endswith(".invalid")
].copy()

dashboard_tab, students_tab, email_tab, guide_tab = st.tabs(
    [
        "📊 Dashboard & Thống Kê",
        "📋 Danh Sách & Tra Cứu Sinh Viên",
        "✉️ Trung Tâm Gửi Email Cảnh Báo",
        "⚙️ Hướng Dẫn & Cấu Hình",
    ]
)

with dashboard_tab:
    metrics = st.columns(4)
    metrics[0].metric("Tổng số sinh viên", f"{len(students):,}")
    metrics[1].metric("🔴 Cảnh báo Đỏ", f"{red_count:,}")
    metrics[2].metric("🟡 Cảnh báo Vàng", f"{yellow_count:,}")
    metrics[3].metric("🟢 An toàn", f"{safe_count:,}")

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
        )
        st.plotly_chart(donut, width="stretch")
    with chart_right:
        st.subheader("Phân bổ mức cảnh báo theo lớp")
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
        )
        st.plotly_chart(class_bar, width="stretch")
    st.caption(
        "Phân loại: Đỏ nếu vắng từ 3 buổi hoặc điểm giữa kỳ dưới 3; "
        "Vàng nếu vắng đúng 2 buổi hoặc điểm từ 3 đến dưới 5."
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
            "Lọc theo lớp học phần",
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
    st.info(
        f"Có {len(recipients)} sinh viên thuộc diện cảnh báo với email gửi được. "
        "Địa chỉ mẫu có đuôi .invalid được loại trừ để tránh gửi nhầm."
    )
    if recipients.empty:
        st.warning(
            "Không có người nhận hợp lệ. Hãy tải file có cột Email thật của sinh viên."
        )
    else:
        preview_student = st.selectbox(
            "Chọn sinh viên để xem trước email",
            options=recipients.index.tolist(),
            format_func=lambda index: (
                f"{recipients.loc[index, 'full_name']} — "
                f"{recipients.loc[index, 'email']}"
            ),
        )
        selected_student = recipients.loc[preview_student]
        subject, body = email_content(selected_student)
        with st.container(border=True):
            st.markdown(f"**Người nhận:** {selected_student['email']}")
            st.markdown(f"**Tiêu đề:** {subject}")
            st.text(body)

    send_button = st.button(
        "🚀 Chạy thử gửi (Dry-Run)" if dry_run else "🚀 Gửi email cảnh báo hàng loạt",
        type="primary",
        width="stretch",
        disabled=recipients.empty,
    )
    if send_button:
        if dry_run:
            st.success(
                f"Dry-run hoàn tất: mô phỏng {len(recipients)} thư; "
                "không email nào được gửi."
            )
        elif not is_valid_email(sender_email):
            st.error("Email người gửi không đúng định dạng.")
        elif len(app_password.replace(" ", "")) != 16:
            st.error("App Password cần có đúng 16 ký tự.")
        elif not smtp_server.strip():
            st.error("Vui lòng nhập SMTP Server.")
        else:
            progress = st.progress(0, text="Đang chuẩn bị kết nối SMTP...")
            log_placeholder = st.empty()
            log_lines = []
            sent = 0
            failed = 0
            try:
                with email_service.smtp_connection(
                    smtp_server.strip(),
                    int(smtp_port),
                    sender_email.strip(),
                    app_password,
                ) as server:
                    for number, (_, student) in enumerate(
                        recipients.iterrows(), start=1
                    ):
                        subject, body = email_content(student)
                        message = EmailMessage()
                        message["Subject"] = subject
                        message["From"] = sender_email.strip()
                        message["To"] = student["email"]
                        message.set_content(body)
                        try:
                            refused = server.send_message(message)
                            if refused:
                                failed += 1
                                log_lines.append(
                                    f"❌ {student['full_name']} — máy chủ từ chối "
                                    f"người nhận: {refused}"
                                )
                            else:
                                sent += 1
                                log_lines.append(
                                    f"✅ {student['full_name']} — "
                                    f"{student['email']}"
                                )
                        except smtplib.SMTPRecipientsRefused as error:
                            failed += 1
                            log_lines.append(
                                f"❌ {student['full_name']} — email người nhận "
                                f"bị máy chủ từ chối: {error}"
                            )
                        except (smtplib.SMTPException, OSError) as error:
                            failed += 1
                            log_lines.append(
                                f"❌ {student['full_name']} — lỗi gửi email: {error}"
                            )
                        progress.progress(
                            int(number * 100 / len(recipients)),
                            text=f"Đã xử lý {number}/{len(recipients)} email",
                        )
                        log_placeholder.markdown("\n\n".join(log_lines))
                        if number < len(recipients) and delay_seconds:
                            time.sleep(delay_seconds)
            except smtplib.SMTPAuthenticationError as error:
                st.error(
                    "Gmail từ chối xác thực. Hãy bật xác minh 2 bước và nhập đúng "
                    f"App Password 16 ký tự. Chi tiết SMTP: {error}"
                )
            except smtplib.SMTPRecipientsRefused as error:
                st.error(f"Máy chủ từ chối địa chỉ email người nhận: {error}")
            except (smtplib.SMTPConnectError, smtplib.SMTPServerDisconnected) as error:
                st.error(f"Không kết nối được SMTP: {error}")
            except (socket.timeout, TimeoutError) as error:
                st.error(f"Kết nối SMTP quá thời gian chờ: {error}")
            except (socket.gaierror, ConnectionError, OSError) as error:
                st.error(f"Lỗi mạng khi kết nối SMTP: {error}")
            except smtplib.SMTPException as error:
                st.error(f"Lỗi SMTP: {error}")
            else:
                st.success(f"Hoàn tất: gửi thành công {sent}, thất bại {failed}.")

with guide_tab:
    st.subheader("Định dạng file dữ liệu")
    st.markdown(
        "Tên cột được chuẩn hóa tự động, không phân biệt dấu tiếng Việt. "
        "File CSV, Excel nhiều sheet đều được hỗ trợ; chọn đúng sheet ở sidebar. "
        "Các cột MSSV, email và lớp có thể để trống. Sau khi tải file mới, "
        "danh sách và biểu đồ sẽ cập nhật; chọn **Bỏ file, dùng dữ liệu mẫu** "
        "để quay về dữ liệu mẫu."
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
        **Quy tắc phân loại**
        - 🔴 **Cảnh báo Đỏ:** vắng từ 3 buổi **hoặc** điểm giữa kỳ dưới 3.0.
        - 🟡 **Cảnh báo Vàng:** vắng đúng 2 buổi **hoặc** điểm từ 3.0 đến dưới 5.0.
        - 🟢 **An toàn:** các trường hợp còn lại.

        **Tạo Gmail App Password**
        1. Bật xác minh 2 bước cho tài khoản Google.
        2. Mở trang [Google App Passwords](https://myaccount.google.com/apppasswords).
        3. Tạo mật khẩu ứng dụng, nhập 16 ký tự đó vào ô App Password trên sidebar.
        4. Dùng `smtp.gmail.com`, cổng `587` và kết nối STARTTLS.

        **Bảo mật:** chỉ dùng tài khoản gửi được ủy quyền; không chia sẻ App Password.
        Chạy Dry-run trước khi bỏ chọn chế độ thử nghiệm.

        **Cấu hình đăng nhập giảng viên/cố vấn**
        - Tạo tài khoản trong `.streamlit/secrets.toml`; định dạng và lệnh tạo
          password hash được hiển thị tại màn hình đăng nhập khi chưa cấu hình.
        - Mỗi tài khoản có `name`, `role`, `salt`, `password_hash`; mật khẩu
          được xác minh bằng PBKDF2-HMAC-SHA256.
        - File secrets đã được thêm vào `.gitignore`; tuyệt đối không commit
          thông tin đăng nhập lên kho mã nguồn.
        """
    )
