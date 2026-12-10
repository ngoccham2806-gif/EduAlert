import io
import hmac
import hashlib
import json
import math
import os
import re
import secrets
import smtplib
import sqlite3
import unicodedata
import zipfile
from datetime import datetime, timezone
from io import BytesIO
from functools import wraps

import pandas as pd
from flask import (
    Flask,
    flash,
    redirect,
    render_template,
    request,
    send_file,
    session,
    url_for,
)
from openpyxl.utils.exceptions import InvalidFileException
from werkzeug.exceptions import RequestEntityTooLarge
from werkzeug.utils import secure_filename

import email_history
import email_service
import data_store

from dotenv import load_dotenv

load_dotenv()


EXCEL_FIELDS = {
    "student_id": {
        "label": "Mã sinh viên",
        "aliases": {
            "student_id", "studentid", "ma_sinh_vien", "ma_sv", "mssv", "id",
        },
    },
    "full_name": {
        "label": "Họ và tên",
        "aliases": {
            "full_name", "fullname", "ho_ten", "ho_va_ten", "ten_sinh_vien",
            "sinh_vien",
        },
    },
    "email": {
        "label": "Email sinh viên",
        "aliases": {"email", "email_sinh_vien", "mail", "dia_chi_email"},
    },
    "course": {
        "label": "Tên học phần",
        "aliases": {
            "course", "course_name", "ten_hoc_phan", "hoc_phan", "mon_hoc",
            "ten_mon_hoc",
        },
    },
    "absence_count": {
        "label": "Số lần vắng học",
        "aliases": {
            "absence_count", "absences", "so_lan_vang", "so_lan_vang_hoc",
            "so_buoi_vang", "so_buoi_nghi", "vang_hoc",
        },
    },
    "midterm_score": {
        "label": "Điểm thi giữa kỳ",
        "aliases": {
            "midterm_score", "midterm", "diem_giua_ky", "diem_giua_ki",
            "diem_gk", "diem_thi_giua_ky",
        },
    },
}
EXCEL_EXTENSIONS = {".xlsx", ".xlsm"}
EXCEL_MAX_ROWS = 10000
RISK_STATUS_ORDER = [
    "An toàn",
    "Cảnh báo vàng",
    "Cảnh báo đỏ",
    "Nguy cơ học lại",
    "Nguy cơ cấm thi",
    "Cảnh báo nghiêm trọng",
]
RISK_STATUS_STYLES = {
    "An toàn": {
        "color": "#2f8a65",
        "background": "#e7f5ee",
        "css_class": "risk-safe",
    },
    "Cảnh báo vàng": {
        "color": "#a56a16",
        "background": "#fff4dc",
        "css_class": "risk-yellow",
    },
    "Cảnh báo đỏ": {
        "color": "#b94b52",
        "background": "#fbeaec",
        "css_class": "risk-red",
    },
    "Nguy cơ học lại": {
        "color": "#755ca7",
        "background": "#f0ecfb",
        "css_class": "risk-repeat",
    },
    "Nguy cơ cấm thi": {
        "color": "#b36b37",
        "background": "#fff0e4",
        "css_class": "risk-exam",
    },
    "Cảnh báo nghiêm trọng": {
        "color": "#9f313a",
        "background": "#f8dfe2",
        "css_class": "risk-critical",
    },
}


def analyze_student(student):
    """Phân loại theo chuyên cần, điểm giữa kỳ và quy tắc tổng hợp."""
    absences = student["absence_count"]
    score = student["midterm_score"]

    if absences >= 3:
        attendance_status = "Cảnh báo đỏ"
    elif absences == 2:
        attendance_status = "Cảnh báo vàng"
    else:
        attendance_status = "An toàn"

    if score < 3:
        score_status = "Nguy cơ học lại"
    elif score < 5:
        score_status = "Nguy cơ cấm thi"
    else:
        score_status = "An toàn"

    attendance_violation = attendance_status != "An toàn"
    score_violation = score_status != "An toàn"
    reasons = []
    suggestions = []

    if absences == 2:
        reasons.append("Vắng học 2 lần (mức cảnh báo vàng về chuyên cần).")
    elif absences >= 3:
        reasons.append(f"Vắng học {absences} lần (mức cảnh báo đỏ về chuyên cần).")

    if score < 3:
        reasons.append(f"Điểm giữa kỳ {score:g}/10, thuộc ngưỡng nguy cơ học lại.")
    elif score < 5:
        reasons.append(f"Điểm giữa kỳ {score:g}/10, thuộc ngưỡng nguy cơ cấm thi.")

    if attendance_violation and score_violation:
        overall_status = "Cảnh báo nghiêm trọng"
        suggestions = [
            "Chủ động trao đổi riêng với sinh viên để tìm hiểu tình hình.",
            "Thống nhất kế hoạch hỗ trợ về chuyên cần và học tập.",
            "Theo dõi tiến độ và phối hợp với đơn vị hỗ trợ phù hợp.",
        ]
    elif attendance_violation:
        overall_status = attendance_status
        suggestions = [
            "Trao đổi về nguyên nhân vắng học và khả năng tham gia các buổi tiếp theo.",
            "Theo dõi chuyên cần trong thời gian tới.",
        ]
    elif score_violation:
        overall_status = score_status
        suggestions = [
            "Trao đổi về n���i dung học tập đang gặp khó khăn.",
            "Đề xuất kế hoạch ôn tập và theo dõi tiến độ học tập.",
        ]
    else:
        overall_status = "An toàn"
        reasons.append("Chưa vi phạm các ngưỡng chuyên cần và điểm giữa kỳ.")
        suggestions = ["Tiếp tục theo dõi kết quả học tập định kỳ."]

    return {
        **student,
        "attendance_status": attendance_status,
        "score_status": score_status,
        "overall_status": overall_status,
        "reasons": reasons,
        "suggestions": suggestions,
    }


def analyze_dataset(records):
    """Tạo kết quả theo từng sinh viên và thống kê không cộng trùng tổng."""
    analyzed = [analyze_student(student) for student in records]
    overall_counts = {status: 0 for status in RISK_STATUS_ORDER}

    # Các chỉ số theo từng tiêu chí được giữ riêng; chỉ số tổng hợp là các nhóm loại trừ nhau.
    counts = {
        "total": len(analyzed),
        "safe": 0,
        "attendance_yellow": 0,
        "attendance_red": 0,
        "retake_risk": 0,
        "exam_ban_risk": 0,
        "serious": 0,
    }

    for student in analyzed:
        overall_counts[student["overall_status"]] += 1
        counts["safe"] += student["overall_status"] == "An toàn"
        counts["attendance_yellow"] += (
            student["attendance_status"] == "Cảnh báo vàng"
        )
        counts["attendance_red"] += student["attendance_status"] == "Cảnh báo đỏ"
        counts["retake_risk"] += student["score_status"] == "Nguy cơ học lại"
        counts["exam_ban_risk"] += student["score_status"] == "Nguy cơ cấm thi"
        counts["serious"] += student["overall_status"] == "Cảnh báo nghiêm trọng"

    bars = [
        {
            "label": status,
            "count": overall_counts[status],
            **RISK_STATUS_STYLES[status],
        }
        for status in RISK_STATUS_ORDER
    ]
    largest_bar = max((bar["count"] for bar in bars), default=0)
    for bar in bars:
        bar["width"] = (bar["count"] / largest_bar * 100) if largest_bar else 0

    return analyzed, counts, overall_counts, bars


def normalize_excel_header(value):
    """Chuẩn hóa tên cột tiếng Việt để dò các cách đặt tên phổ biến."""
    text = unicodedata.normalize("NFKD", str(value).strip().lower())
    text = "".join(char for char in text if not unicodedata.combining(char))
    text = text.replace("đ", "d")
    return re.sub(r"[^a-z0-9]+", "_", text).strip("_")


def suggest_excel_mapping(columns):
    """Tự chọn cột phù hợp khi tên cột khớp một trong các bí danh đã biết."""
    mapping = {}
    for field, definition in EXCEL_FIELDS.items():
        aliases = definition["aliases"]
        mapping[field] = next(
            (
                column
                for column in columns
                if normalize_excel_header(column) in aliases
            ),
            "",
        )
    return mapping


def read_excel_columns(file_content, sheet_name):
    """Đọc tiêu đề của sheet Excel bằng Pandas và OpenPyXL."""
    frame = pd.read_excel(
        io.BytesIO(file_content),
        sheet_name=sheet_name,
        engine="openpyxl",
        nrows=0,
    )
    columns = [str(column) for column in frame.columns]
    if not columns:
        raise ValueError("Sheet này không có hàng tiêu đề.")
    if len(set(columns)) != len(columns):
        raise ValueError("Sheet có tên cột bị trùng; hãy sửa tiêu đề trong Excel.")
    return columns


def validate_excel_rows(file_content, sheet_name, mapping):
    """Đọc sheet đã ánh xạ, kiểm tra dữ liệu và tạo các bản ghi hiển thị."""
    frame = pd.read_excel(
        io.BytesIO(file_content),
        sheet_name=sheet_name,
        engine="openpyxl",
        dtype=object,
    )
    frame.columns = [str(column) for column in frame.columns]
    if frame.empty:
        return [], [{"row": "-", "field": "Tệp", "message": "Sheet không có dữ liệu."}]
    if len(frame) > EXCEL_MAX_ROWS:
        return [], [
            {
                "row": "-",
                "field": "Tệp",
                "message": (
                    f"Sheet có {len(frame)} dòng; giới hạn hiện tại là "
                    f"{EXCEL_MAX_ROWS} dòng."
                ),
            }
        ]

    issues = []
    records = []
    seen_student_ids = set()

    for index, row in frame.iterrows():
        excel_row = int(index) + 2
        values = {field: row[column] for field, column in mapping.items()}
        if all(pd.isna(value) or str(value).strip() == "" for value in values.values()):
            continue

        def add_issue(field, message):
            issues.append(
                {
                    "row": excel_row,
                    "field": EXCEL_FIELDS[field]["label"],
                    "message": message,
                }
            )

        student_id_value = values["student_id"]
        if pd.isna(student_id_value) or not str(student_id_value).strip():
            add_issue("student_id", "Không được để trống mã sinh viên.")
            student_id = ""
        else:
            student_id = str(student_id_value).strip()
            if isinstance(student_id_value, float) and student_id_value.is_integer():
                student_id = str(int(student_id_value))

        full_name_value = values["full_name"]
        full_name = "" if pd.isna(full_name_value) else str(full_name_value).strip()
        if not full_name:
            add_issue("full_name", "Không được để trống họ và tên.")

        email_value = values["email"]
        email = "" if pd.isna(email_value) else str(email_value).strip()
        if not email:
            add_issue("email", "Thiếu email sinh viên.")
        elif re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", email) is None:
            add_issue("email", "Email không đúng định dạng.")

        course_value = values["course"]
        course = "" if pd.isna(course_value) else str(course_value).strip()
        if not course:
            add_issue("course", "Không được để trống tên học phần.")

        absence_value = values["absence_count"]
        absence_count = None
        if pd.isna(absence_value) or str(absence_value).strip() == "":
            add_issue("absence_count", "Thiếu số lần vắng học.")
        elif isinstance(absence_value, bool):
            add_issue("absence_count", "Số lần vắng phải là số nguyên không âm.")
        else:
            try:
                numeric_absence = float(absence_value)
            except (OverflowError, TypeError, ValueError):
                add_issue("absence_count", "Số lần vắng không phải là số hợp lệ.")
            else:
                if (
                    not math.isfinite(numeric_absence)
                    or numeric_absence < 0
                    or not numeric_absence.is_integer()
                ):
                    add_issue(
                        "absence_count",
                        "Số lần vắng phải là số nguyên không âm.",
                    )
                else:
                    absence_count = int(numeric_absence)

        score_value = values["midterm_score"]
        midterm_score = None
        if pd.isna(score_value) or str(score_value).strip() == "":
            add_issue("midterm_score", "Thiếu điểm thi giữa kỳ.")
        elif isinstance(score_value, bool):
            add_issue("midterm_score", "Điểm giữa kỳ phải là số từ 0 đến 10.")
        else:
            try:
                midterm_score = float(score_value)
            except (TypeError, ValueError):
                add_issue("midterm_score", "Điểm giữa kỳ không phải là số hợp lệ.")
                midterm_score = None
            else:
                if not math.isfinite(midterm_score) or not 0 <= midterm_score <= 10:
                    add_issue("midterm_score", "Điểm giữa kỳ phải nằm trong 0–10.")
                    midterm_score = None

        if student_id:
            normalized_id = student_id.casefold()
            if normalized_id in seen_student_ids:
                add_issue("student_id", "Mã sinh viên bị trùng trong file.")
            else:
                seen_student_ids.add(normalized_id)

        if not any(issue["row"] == excel_row for issue in issues):
            records.append(
                {
                    "student_id": student_id,
                    "full_name": full_name,
                    "email": email,
                    "course": course,
                    "absence_count": absence_count,
                    "midterm_score": midterm_score,
                }
            )

    if not records and not issues:
        issues.append(
            {"row": "-", "field": "Tệp", "message": "Không tìm thấy dòng sinh viên."}
        )
    return records, issues


def create_app(test_config=None):
    """Khởi tạo website Flask mà không ảnh hưởng ứng dụng Streamlit hiện tại."""
    app = Flask(__name__)
    app.config.from_mapping(
        SECRET_KEY=os.environ.get("EDUALERT_SECRET_KEY") or secrets.token_hex(32),
        TEACHER_EMAIL=os.environ.get("EDUALERT_TEACHER_EMAIL", ""),
        TEACHER_NAME=(
            "Đặng Chúc An"
            if os.environ.get("EDUALERT_TEACHER_NAME", "Đặng Chúc An").strip() in {"", "Đặng Chúc An"}
            else os.environ.get("EDUALERT_TEACHER_NAME", "Đặng Chúc An").strip()
        ),
        TEACHER_PASSWORD=os.environ.get("EDUALERT_TEACHER_PASSWORD", ""),
        MAX_CONTENT_LENGTH=10 * 1024 * 1024,
        SESSION_COOKIE_HTTPONLY=True,
        SESSION_COOKIE_SAMESITE="Lax",
        SESSION_COOKIE_SECURE=(
            os.environ.get("EDUALERT_SESSION_COOKIE_SECURE", "").lower() == "true"
        ),
        EMAIL_HISTORY_DB=os.path.join(
            os.environ.get(
                "EDUALERT_EMAIL_HISTORY_DB",
                os.path.join(
                    os.path.dirname(os.path.abspath(__file__)),
                    "instance",
                    "email_history.sqlite3",
                ),
            )
        ),
        DATA_DB=os.environ.get(
            "EDUALERT_DATA_DB",
            os.path.join(
                os.path.dirname(os.path.abspath(__file__)),
                "instance",
                "edualert_data.sqlite3",
            ),
        ),
        TEACHER_ACCOUNTS=os.environ.get("EDUALERT_TEACHER_ACCOUNTS", ""),
        SMTP_FACTORY=smtplib.SMTP,
        SMTP_DELAY_SECONDS=1.5,
    )
    if test_config:
        app.config.update(test_config)

    app.extensions["edualert_excel_uploads"] = {}
    app.extensions["edualert_excel_datasets"] = {}
    app.extensions["edualert_smtp_credentials"] = {}

    def csrf_token():
        token = session.get("_csrf_token")
        if token is None:
            token = secrets.token_urlsafe(32)
            session["_csrf_token"] = token
        return token

    def valid_csrf_token():
        expected = session.get("_csrf_token", "")
        supplied = request.form.get("csrf_token", "")
        return bool(expected) and hmac.compare_digest(expected, supplied)

    def login_required(view):
        @wraps(view)
        def wrapped_view(**kwargs):
            if "teacher" not in session:
                flash("Vui lòng đăng nhập để truy cập khu vực quản trị.", "info")
                return redirect(url_for("login"))
            return view(**kwargs)

        return wrapped_view

    def get_upload_owner():
        owner = session.get("_excel_upload_owner")
        if owner is None:
            owner = secrets.token_urlsafe(24)
            session["_excel_upload_owner"] = owner
        return owner

    def get_smtp_config():
        owner = session.get("_smtp_owner")
        if owner is None:
            return None
        return app.extensions["edualert_smtp_credentials"].get(owner)

    def get_teacher_id():
        return session.get("teacher", "")

    def load_selected_batch(batch_id=None, course=None):
        teacher_id = get_teacher_id()
        connection = data_store.connect(app.config["DATA_DB"])
        try:
            if batch_id is not None:
                try:
                    requested_id = int(batch_id)
                except (TypeError, ValueError):
                    return None
                batch = data_store.get_batch(connection, teacher_id, requested_id)
                if batch is None:
                    return None
                if course:
                    batch["records"] = data_store.filter_records_by_course(
                        batch["records"], course
                    )
                    if not batch["records"]:
                        return None
                return batch

            if course:
                for batch in data_store.latest_batches_by_course(
                    connection, teacher_id
                ):
                    if batch["course_name"].casefold() == course.casefold():
                        return batch
                return None

            history = data_store.list_upload_history(connection, teacher_id, limit=1)
            if not history:
                return None
            return data_store.get_batch(connection, teacher_id, history[0]["id"])
        finally:
            connection.close()

    def get_analysis_scope(course=None, batch_id=None):
        teacher_id = get_teacher_id()
        if course is None:
            course = request.args.get("course", "").strip()
        if batch_id is None:
            batch_id = request.args.get("batch_id", "").strip()
        connection = data_store.connect(app.config["DATA_DB"])
        try:
            courses = data_store.course_names(connection, teacher_id)
            if batch_id:
                try:
                    batch = data_store.get_batch(connection, teacher_id, int(batch_id))
                except ValueError:
                    batch = None
                if batch is None:
                    flash("Không tìm thấy lần tải thuộc tài khoản của bạn.", "error")
                    return None, [], courses, "", ""
                available_courses = sorted(
                    {record["course"].strip() for record in batch["records"]},
                    key=str.casefold,
                )
                if course and course.casefold() not in {
                    name.casefold() for name in available_courses
                }:
                    flash("Học phần không thuộc lần tải đã chọn.", "error")
                    return None, [], courses, "", ""
                if course:
                    batch["records"] = data_store.filter_records_by_course(
                        batch["records"], course
                    )
                    if not batch["records"]:
                        flash("Học phần không có trong lần tải đã chọn.", "error")
                        return None, [], courses, "", ""
                else:
                    course = ""
                batch["records"] = [
                    {**student, "_batch_id": batch["id"]}
                    for student in batch["records"]
                ]
                return batch, batch["records"], courses, course, str(batch["id"])

            if course:
                batch = next(
                    (
                        item
                        for item in data_store.latest_batches_by_course(
                            connection, teacher_id
                        )
                        if item["course_name"].casefold() == course.casefold()
                    ),
                    None,
                )
                if batch is None:
                    flash("Không tìm thấy dữ liệu cho học phần đã chọn.", "error")
                    return None, [], courses, "", ""
                batch["records"] = [
                    {**student, "_batch_id": batch["id"]}
                    for student in batch["records"]
                ]
                return batch, batch["records"], courses, course, ""

            latest_batches = data_store.latest_batches_by_course(
                connection, teacher_id
            )
            records = [
                {**student, "_batch_id": batch["id"]}
                for batch in latest_batches
                for student in batch["records"]
            ]
            dataset = (
                {
                    "filename": f"Dữ liệu mới nhất của {len(latest_batches)} học phần",
                    "sheet_name": "",
                    "records": records,
                }
                if latest_batches
                else None
            )
            return dataset, records, courses, "", ""
        finally:
            connection.close()

    def get_upload_preview_batch():
        if session.get("_clear_upload_preview"):
            return None
        batch_id = session.get("_active_batch_id")
        if batch_id:
            batch = load_selected_batch(batch_id=batch_id)
            if batch is not None:
                return batch
        return load_selected_batch()

    def get_teacher_upload_history(limit=100):
        connection = data_store.connect(app.config["DATA_DB"])
        try:
            return data_store.list_upload_history(
                connection, get_teacher_id(), limit=limit
            )
        finally:
            connection.close()

    def get_course_batch_options(course, history=None):
        if not course:
            return []
        history = history if history is not None else get_teacher_upload_history()
        return [
            item
            for item in history
            if any(name.casefold() == course.casefold() for name in item["courses"])
        ]

    def dataset_fingerprint(dataset):
        payload = json.dumps(
            {
                "filename": dataset["filename"],
                "sheet_name": dataset["sheet_name"],
                "records": dataset["records"],
            },
            ensure_ascii=False,
            sort_keys=True,
            separators=(",", ":"),
        ).encode("utf-8")
        return hashlib.sha256(payload).hexdigest()

    def get_alert_recipients(analyzed, alert_period):
        recipients = []

        for student in analyzed:
            attendance_risk = (
                    student["attendance_status"] == "Cảnh báo đỏ"
            )

            retake_risk = (
                    student["score_status"] == "Nguy cơ học lại"
            )

            # Chỉ gửi email cho ba trường hợp được yêu cầu.
            # Không gửi cho sinh viên an toàn, cảnh báo vàng
            # hoặc chỉ có nguy cơ cấm thi do điểm giữa kỳ.
            if not attendance_risk and not retake_risk:
                continue

            recipient_identity = json.dumps(
                [
                    student.get("_batch_id", ""),
                    student["course"].strip().casefold(),
                    student["student_id"].strip().casefold(),
                ],
                ensure_ascii=False,
                separators=(",", ":"),
            ).encode("utf-8")

            recipients.append(
                {
                    **student,
                    "alert_period": alert_period,
                    "recipient_key": hashlib.sha256(
                        recipient_identity
                    ).hexdigest(),
                    "status_style": RISK_STATUS_STYLES[
                        student["overall_status"]
                    ],
                }
            )

        return recipients

    def upload_template_context(**extra):
        owner = get_upload_owner()
        pending = app.extensions["edualert_excel_uploads"].get(owner)
        dataset = get_upload_preview_batch()
        context = {
            "active_page": "upload",
            "page_title": "Tải dữ liệu Excel",
            "excel_fields": EXCEL_FIELDS,
            "pending_upload": pending,
            "column_mapping": pending.get("suggested_mapping", {}) if pending else {},
            "selected_sheet": pending.get("selected_sheet", "") if pending else "",
            "upload_errors": [],
            "records": dataset.get("records", []) if dataset else [],
            "dataset_name": dataset.get("filename") if dataset else None,
            "dataset_sheet": dataset.get("sheet_name") if dataset else None,
        }
        context.update(extra)
        return context

    def get_analyzed_records():
        dataset, records, courses, selected_course, selected_batch_id = (
            get_analysis_scope()
        )
        analyzed, counts, overall_counts, bars = analyze_dataset(records)
        return (
            dataset,
            analyzed,
            counts,
            overall_counts,
            bars,
            courses,
            selected_course,
            selected_batch_id,
        )

    def filter_analysis_rows(analyzed, default_status):
        selected_status = request.args.get("status", default_status).strip()
        allowed_statuses = {"all", "attention", *RISK_STATUS_ORDER}
        if default_status == "attention":
            allowed_statuses.remove("all")
            allowed_statuses.remove("An toàn")
        if selected_status not in allowed_statuses:
            selected_status = default_status
        query = request.args.get("q", "").strip()
        normalized_query = query.casefold()
        rows = []

        for student in analyzed:
            if selected_status == "attention" and student["overall_status"] == "An toàn":
                continue
            if selected_status not in {"all", "attention"} and (
                student["overall_status"] != selected_status
            ):
                continue
            if normalized_query and (
                normalized_query not in student["student_id"].casefold()
                and normalized_query not in student["full_name"].casefold()
            ):
                continue
            rows.append(
                {
                    **student,
                    "status_style": RISK_STATUS_STYLES[student["overall_status"]],
                }
            )

        return rows, selected_status, query

    @app.context_processor
    def inject_template_values():
        return {
            "csrf_token": csrf_token,
            "teacher": session.get("teacher_name") or session.get("teacher"),
            "teacher_email": session.get("teacher"),
            "risk_status_styles": RISK_STATUS_STYLES,
        }

    @app.get("/")
    def index():
        if "teacher" in session:
            return redirect(url_for("dashboard"))
        return redirect(url_for("login"))

    @app.route("/login", methods=["GET", "POST"])
    def login():
        try:
            raw_accounts = json.loads(app.config["TEACHER_ACCOUNTS"] or "{}")
        except (TypeError, json.JSONDecodeError):
            raw_accounts = {}
        configured_accounts = {}
        if isinstance(raw_accounts, dict):
            for account_email, account in raw_accounts.items():
                normalized_email = str(account_email).strip().casefold()
                if re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", normalized_email):
                    configured_accounts[normalized_email] = account

        configured_email = app.config["TEACHER_EMAIL"].strip().casefold()
        configured_password = app.config["TEACHER_PASSWORD"]
        configured_name = app.config["TEACHER_NAME"].strip() or "Đặng Chúc An"
        single_account_configured = bool(
            re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", configured_email)
            and configured_password
        )
        credentials_configured = single_account_configured or bool(configured_accounts)
        if request.method == "POST":
            if not valid_csrf_token():
                flash("Phiên đăng nhập không hợp lệ. Vui lòng thử lại.", "error")
                return redirect(url_for("login"))
            if not credentials_configured:
                flash(
                    "Chưa cấu hình tài khoản. Hãy đặt EDUALERT_TEACHER_EMAIL, "
                    "EDUALERT_TEACHER_NAME "
                    "và EDUALERT_TEACHER_PASSWORD trước khi đăng nhập.",
                    "error",
                )
            else:
                login_email = request.form.get("email", "").strip().casefold()
                password = request.form.get("password", "")
                valid_email = bool(
                    re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", login_email)
                )
                account = configured_accounts.get(login_email)
                if login_email == configured_email and single_account_configured:
                    account_password = configured_password
                    display_name = configured_name
                elif isinstance(account, dict):
                    account_password = account.get("password", "")
                    display_name = account.get("name", login_email)
                elif isinstance(account, str):
                    account_password = account
                    display_name = (
                        configured_name
                        if login_email == configured_email
                        else login_email
                    )
                else:
                    account_password = ""
                    display_name = ""
                if not isinstance(account_password, str):
                    account_password = ""
                password_ok = hmac.compare_digest(password, account_password)
                if valid_email and account_password and password_ok:
                    session.clear()
                    session["teacher"] = login_email
                    session["teacher_name"] = display_name
                    session["_smtp_owner"] = secrets.token_urlsafe(24)
                    session["_excel_upload_owner"] = secrets.token_urlsafe(24)
                    csrf_token()
                    return redirect(url_for("dashboard"))
                flash("Tên đăng nhập hoặc mật khẩu chưa chính xác.", "error")

        return render_template(
            "login.html",
            credentials_configured=credentials_configured,
        )

    @app.post("/logout")
    @login_required
    def logout():
        if not valid_csrf_token():
            flash("Phiên thao tác không hợp lệ. Vui lòng thử lại.", "error")
            return redirect(url_for("dashboard"))
        smtp_owner = session.get("_smtp_owner")
        if smtp_owner is not None:
            app.extensions["edualert_smtp_credentials"].pop(smtp_owner, None)
        upload_owner = session.get("_excel_upload_owner")
        if upload_owner is not None:
            app.extensions["edualert_excel_uploads"].pop(upload_owner, None)
            app.extensions["edualert_excel_datasets"].pop(upload_owner, None)
        session.clear()
        flash("Bạn đã đăng xuất.", "success")
        return redirect(url_for("login"))

    @app.get("/dashboard")
    @login_required
    def dashboard():
        (
            dataset,
            analyzed,
            counts,
            overall_counts,
            bars,
            courses,
            selected_course,
            selected_batch_id,
        ) = get_analyzed_records()
        rows, selected_status, query = filter_analysis_rows(analyzed, "attention")
        connection = email_history.connect_history(app.config["EMAIL_HISTORY_DB"])
        try:
            email_totals = email_history.delivery_totals(
                connection, get_teacher_id()
            )
        finally:
            connection.close()
        history_connection = data_store.connect(app.config["DATA_DB"])
        try:
            upload_history = data_store.list_upload_history(
                history_connection, get_teacher_id(), limit=100
            )
        finally:
            history_connection.close()
        course_total = len({student["course"].strip().casefold() for student in analyzed})
        batch_options = [
            item
            for item in upload_history
            if selected_course
            and any(
                name.casefold() == selected_course.casefold()
                for name in item["courses"]
            )
        ]
        return render_template(
            "dashboard.html",
            active_page="dashboard",
            page_title="Tổng quan",
            dataset_name=dataset.get("filename") if dataset else None,
            counts=counts,
            overall_counts=overall_counts,
            bars=bars,
            rows=rows,
            status_options=RISK_STATUS_ORDER,
            selected_status=selected_status,
            query=query,
            filter_action=url_for("dashboard"),
            export_action=url_for("export_alerts"),
            attention_only=True,
            courses=courses,
            selected_course=selected_course,
            selected_batch_id=selected_batch_id,
            course_total=course_total,
            email_totals=email_totals,
            batch_options=batch_options,
        )

    @app.get("/upload")
    @login_required
    def upload_page():
        return render_template("upload.html", **upload_template_context())

    @app.get("/upload-history")
    @login_required
    def upload_history_page():
        return render_template(
            "upload_history.html",
            active_page="upload_history",
            page_title="Lịch sử tải Excel",
            history=get_teacher_upload_history(),
        )

    @app.post("/upload")
    @login_required
    def upload_excel():
        if not valid_csrf_token():
            flash("Phiên tải dữ liệu không hợp lệ. Vui lòng tải lại trang.", "error")
            return redirect(url_for("upload_page"))

        owner = get_upload_owner()
        uploads = app.extensions["edualert_excel_uploads"]
        datasets = app.extensions["edualert_excel_datasets"]
        action = request.form.get("action", "upload")

        if action == "clear":
            uploads.pop(owner, None)
            datasets.pop(owner, None)
            session.pop("_active_batch_id", None)
            session["_clear_upload_preview"] = True
            flash(
                "Đã ẩn bản xem trước. Lịch sử tải và dữ liệu trong SQLite vẫn được giữ nguyên.",
                "success",
            )
            return redirect(url_for("upload_page"))

        if action == "sheet":
            pending = uploads.get(owner)
            if pending is None:
                flash("Phiên tải file đã hết hạn. Vui lòng chọn file lại.", "error")
                return redirect(url_for("upload_page"))
            sheet_name = request.form.get("sheet_name", "")
            if sheet_name not in pending["sheets"]:
                flash("Sheet được chọn không tồn tại trong file.", "error")
                return redirect(url_for("upload_page"))
            try:
                columns = read_excel_columns(pending["content"], sheet_name)
            except (
                OSError,
                ValueError,
                zipfile.BadZipFile,
                InvalidFileException,
            ) as error:
                upload_errors = [
                    {
                        "row": "-",
                        "field": "Sheet",
                        "message": f"Không đọc được tiêu đề: {error}",
                    }
                ]
                return render_template(
                    "upload.html",
                    **upload_template_context(
                        upload_errors=upload_errors,
                        column_mapping={},
                        selected_sheet=sheet_name,
                    ),
                )
            pending["columns"] = columns
            pending["selected_sheet"] = sheet_name
            pending["suggested_mapping"] = suggest_excel_mapping(columns)
            return render_template("upload.html", **upload_template_context())

        if action == "map":
            pending = uploads.get(owner)
            if pending is None:
                flash("Phiên tải file đã hết hạn. Vui lòng chọn file lại.", "error")
                return redirect(url_for("upload_page"))

            sheet_name = request.form.get("sheet_name", "")
            if sheet_name not in pending["sheets"]:
                flash("Sheet được chọn không tồn tại trong file.", "error")
                return redirect(url_for("upload_page"))

            mapping = {
                field: request.form.get(f"column_{field}", "")
                for field in EXCEL_FIELDS
            }
            if any(column not in pending["columns"] for column in mapping.values()):
                upload_errors = [
                    {
                        "row": "-",
                        "field": "Ánh xạ cột",
                        "message": "Hãy chọn một cột hợp lệ cho từng trường.",
                    }
                ]
                return render_template(
                    "upload.html",
                    **upload_template_context(
                        upload_errors=upload_errors,
                        column_mapping=mapping,
                        selected_sheet=sheet_name,
                    ),
                )
            if len(set(mapping.values())) != len(mapping):
                upload_errors = [
                    {
                        "row": "-",
                        "field": "Ánh xạ cột",
                        "message": "Mỗi trường cần ánh xạ tới một cột Excel riêng.",
                    }
                ]
                return render_template(
                    "upload.html",
                    **upload_template_context(
                        upload_errors=upload_errors,
                        column_mapping=mapping,
                        selected_sheet=sheet_name,
                    ),
                )

            try:
                records, upload_errors = validate_excel_rows(
                    pending["content"], sheet_name, mapping
                )
            except (
                OSError,
                ValueError,
                KeyError,
                zipfile.BadZipFile,
                InvalidFileException,
            ) as error:
                upload_errors = [
                    {
                        "row": "-",
                        "field": "Sheet",
                        "message": f"Không đọc được dữ liệu: {error}",
                    }
                ]
                records = []

            pending["selected_sheet"] = sheet_name
            pending["suggested_mapping"] = mapping
            if upload_errors:
                return render_template(
                    "upload.html",
                    **upload_template_context(
                        upload_errors=upload_errors,
                        column_mapping=mapping,
                        selected_sheet=sheet_name,
                    ),
                )

            saved_dataset = {
                "filename": pending["filename"],
                "sheet_name": sheet_name,
                "records": records,
            }
            fingerprint = dataset_fingerprint(saved_dataset)
            connection = data_store.connect(app.config["DATA_DB"])
            try:
                batch_id = data_store.save_upload(
                    connection,
                    get_teacher_id(),
                    pending["filename"],
                    sheet_name,
                    records,
                    fingerprint,
                )
            finally:
                connection.close()
            saved_dataset["id"] = batch_id
            datasets[owner] = saved_dataset
            session["_active_batch_id"] = batch_id
            session.pop("_clear_upload_preview", None)
            flash(
                f"Đã lưu và phân tích {len(records)} dòng hợp lệ vào lịch sử SQLite. "
                "File gốc không bị thay đổi.",
                "success",
            )
            return redirect(url_for("upload_page"))

        uploaded_file = request.files.get("excel_file")
        if uploaded_file is None or not uploaded_file.filename:
            flash("Vui lòng chọn file Excel cần tải lên.", "error")
            return redirect(url_for("upload_page"))

        filename = secure_filename(uploaded_file.filename)
        extension = os.path.splitext(filename)[1].lower()
        if extension not in EXCEL_EXTENSIONS:
            flash("Chỉ hỗ trợ file Excel .xlsx hoặc .xlsm.", "error")
            return redirect(url_for("upload_page"))

        file_content = uploaded_file.read()
        if not file_content:
            flash("File được chọn đang trống.", "error")
            return redirect(url_for("upload_page"))

        try:
            workbook = pd.ExcelFile(
                io.BytesIO(file_content),
                engine="openpyxl",
            )
            sheets = workbook.sheet_names
            workbook.close()
            if not sheets:
                raise ValueError("Workbook không có sheet dữ liệu.")
            sheet_name = sheets[0]
            columns = read_excel_columns(file_content, sheet_name)
        except (
            OSError,
            ValueError,
            ImportError,
            zipfile.BadZipFile,
            InvalidFileException,
        ) as error:
            flash(f"Không đọc được file Excel: {error}", "error")
            return redirect(url_for("upload_page"))

        uploads[owner] = {
            "filename": filename,
            "content": file_content,
            "sheets": sheets,
            "columns": columns,
            "selected_sheet": sheet_name,
            "suggested_mapping": suggest_excel_mapping(columns),
        }
        return render_template("upload.html", **upload_template_context())

    @app.errorhandler(RequestEntityTooLarge)
    def handle_large_upload(error):
        flash("File vượt quá giới hạn 10 MB.", "error")
        if "teacher" in session:
            return redirect(url_for("upload_page"))
        return redirect(url_for("login"))

    @app.get("/analysis")
    @login_required
    def analysis_page():
        (
            dataset,
            analyzed,
            counts,
            overall_counts,
            bars,
            courses,
            selected_course,
            selected_batch_id,
        ) = get_analyzed_records()
        rows, selected_status, query = filter_analysis_rows(analyzed, "all")
        upload_history = get_teacher_upload_history()
        return render_template(
            "analysis.html",
            active_page="analysis",
            page_title="Phân tích sinh viên",
            heading="Kết quả phân tích nguy cơ",
            description=(
                "Mỗi hồ sơ được phân tích riêng theo tiêu chí chuyên cần và "
                "điểm giữa kỳ, sau đó xếp vào một nhóm tổng hợp duy nhất."
            ),
            dataset_name=dataset.get("filename") if dataset else None,
            rows=rows,
            status_options=RISK_STATUS_ORDER,
            selected_status=selected_status,
            query=query,
            filter_action=url_for("analysis_page"),
            export_action=url_for("export_alerts"),
            attention_only=False,
            courses=courses,
            selected_course=selected_course,
            selected_batch_id=selected_batch_id,
            batch_options=get_course_batch_options(selected_course, upload_history),
        )

    @app.get("/alerts")
    @login_required
    def alerts_page():
        (
            dataset,
            analyzed,
            counts,
            overall_counts,
            bars,
            courses,
            selected_course,
            selected_batch_id,
        ) = get_analyzed_records()
        rows, selected_status, query = filter_analysis_rows(analyzed, "attention")
        upload_history = get_teacher_upload_history()
        return render_template(
            "analysis.html",
            active_page="alerts",
            page_title="Danh sách cảnh báo",
            heading="Sinh viên cần được quan tâm",
            description=(
                "Danh sách chỉ gồm sinh viên chưa được xếp nhóm an toàn. "
                "Một sinh viên vi phạm cả hai tiêu chí xuất hiện một lần với "
                "nhóm cảnh báo nghiêm trọng."
            ),
            dataset_name=dataset.get("filename") if dataset else None,
            rows=rows,
            status_options=RISK_STATUS_ORDER,
            selected_status=selected_status,
            query=query,
            filter_action=url_for("alerts_page"),
            export_action=url_for("export_alerts"),
            attention_only=True,
            courses=courses,
            selected_course=selected_course,
            selected_batch_id=selected_batch_id,
            batch_options=get_course_batch_options(selected_course, upload_history),
        )

    @app.get("/export-alerts.xlsx")
    @login_required
    def export_alerts():
        _, analyzed, _, _, _, _, _, _ = get_analyzed_records()
        rows, _, _ = filter_analysis_rows(analyzed, "attention")
        rows = [student for student in rows if student["overall_status"] != "An toàn"]
        if not rows:
            flash("Không có sinh viên cảnh báo phù hợp để xuất.", "info")
            return redirect(url_for("alerts_page", **request.args))

        report_rows = [
            {
                "Mã sinh viên": student["student_id"],
                "Họ và tên": student["full_name"],
                "Email": student["email"],
                "Học phần": student["course"],
                "Số lần vắng": student["absence_count"],
                "Điểm giữa kỳ": student["midterm_score"],
                "Chuyên cần": student["attendance_status"],
                "Kết quả điểm": student["score_status"],
                "Mức cảnh báo tổng hợp": student["overall_status"],
                "Lý do": " ".join(student["reasons"]),
                "Gợi ý hỗ trợ": " ".join(student["suggestions"]),
            }
            for student in rows
        ]
        output = BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            pd.DataFrame(report_rows).to_excel(
                writer,
                index=False,
                sheet_name="Danh sach canh bao",
            )
        output.seek(0)
        return send_file(
            output,
            as_attachment=True,
            download_name="EduAlert_danh_sach_canh_bao.xlsx",
            mimetype=(
                "application/vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
            ),
        )

    @app.get("/student/<int:batch_id>/<student_id>")
    @login_required
    def student_detail_page(batch_id, student_id):
        course = request.args.get("course", "").strip()
        batch = load_selected_batch(batch_id=batch_id, course=course)
        if batch is None:
            flash("Không tìm thấy sinh viên thuộc dữ liệu của tài khoản bạn.", "error")
            return redirect(url_for("analysis_page"))
        raw_student = next(
            (
                student
                for student in batch["records"]
                if student["student_id"].casefold() == student_id.casefold()
            ),
            None,
        )
        if raw_student is None:
            flash("Sinh viên không thuộc học phần/lần tải đã chọn.", "error")
            return redirect(url_for("analysis_page"))
        analyzed_student = analyze_student(raw_student)
        student = {
            **analyzed_student,
            "status_style": RISK_STATUS_STYLES[analyzed_student["overall_status"]],
        }
        return render_template(
            "student_detail.html",
            active_page="analysis",
            page_title="Chi tiết sinh viên",
            student=student,
            batch=batch,
        )

    @app.get("/email-history")
    @login_required
    def email_history_page():
        connection = email_history.connect_history(app.config["EMAIL_HISTORY_DB"])
        try:
            history = email_history.list_email_history(
                connection, get_teacher_id()
            )
        finally:
            connection.close()
        return render_template(
            "email_history.html",
            active_page="email_history",
            page_title="Lịch sử gửi email",
            history=history,
        )

    @app.route("/settings", methods=["GET", "POST"])
    @login_required
    def settings_page():
        config = get_smtp_config()
        if request.method == "POST":
            if not valid_csrf_token():
                flash("Phiên cài đặt không hợp lệ. Vui lòng tải lại trang.", "error")
                return redirect(url_for("settings_page"))

            action = request.form.get("action", "save")
            owner = session.get("_smtp_owner")
            if action == "clear":
                if owner is not None:
                    app.extensions["edualert_smtp_credentials"].pop(owner, None)
                flash("Đã xóa cấu hình SMTP khỏi bộ nhớ phiên làm việc.", "success")
                return redirect(url_for("settings_page"))

            sender_email = request.form.get("sender_email", "").strip()
            smtp_host = request.form.get("smtp_host", "smtp.gmail.com").strip()
            smtp_port_text = request.form.get("smtp_port", "587").strip()
            app_password = request.form.get("app_password", "")
            normalized_app_password = app_password.replace(" ", "").strip()

            if not email_service.is_valid_smtp_sender_email(sender_email):
                flash(
                    "Email người gửi SMTP phải là Gmail cá nhân có đuôi @gmail.com.",
                    "error",
                )
            elif (
                not smtp_host
                or len(smtp_host) > 253
                or re.fullmatch(r"[A-Za-z0-9.-]+", smtp_host) is None
            ):
                flash("Hãy nhập tên máy chủ SMTP hợp lệ.", "error")
            else:
                try:
                    smtp_port = int(smtp_port_text)
                except (OverflowError, ValueError):
                    smtp_port = 0
                if not 1 <= smtp_port <= 65535:
                    flash("Cổng SMTP phải là số từ 1 đến 65535.", "error")
                elif not normalized_app_password and not (
                    config and config.get("app_password")
                ):
                    flash("Vui lòng nhập Google App Password gồm 16 ký tự.", "error")
                elif normalized_app_password and len(normalized_app_password) != 16:
                    flash("Google App Password SMTP phải gồm 16 ký tự sau khi bỏ dấu cách.", "error")
                else:
                    if owner is None:
                        owner = secrets.token_urlsafe(24)
                        session["_smtp_owner"] = owner
                    existing_password = (
                        config["app_password"].replace(" ", "")
                        if config and config.get("app_password")
                        else ""
                    )
                    saved_config = {
                        "sender_email": sender_email,
                        "smtp_host": smtp_host or "smtp.gmail.com",
                        "smtp_port": smtp_port,
                        "app_password": normalized_app_password or existing_password,
                    }
                    app.extensions["edualert_smtp_credentials"][owner] = saved_config
                    flash(
                        "Đã lưu cấu hình SMTP trong bộ nhớ của phiên hiện tại. "
                        "Mật khẩu không được ghi vào file hoặc cookie.",
                        "success",
                    )
                    return redirect(url_for("settings_page"))

            config = get_smtp_config()

        return render_template(
            "settings.html",
            active_page="settings",
            page_title="Cài đặt tài khoản",
            smtp_config=config,
        )

    @app.route("/email-review", methods=["GET", "POST"])
    @login_required
    def email_review_page():
        (
            dataset,
            analyzed,
            counts,
            overall_counts,
            bars,
            courses,
            selected_course,
            selected_batch_id,
        ) = get_analyzed_records()
        alert_period = request.values.get("alert_period", "").strip()
        if request.method == "POST":
            if not valid_csrf_token():
                flash("Phiên xem trước không hợp lệ. Vui lòng thử lại.", "error")
                return redirect(url_for("email_review_page"))
            if dataset is None:
                flash("Hãy tải và phân tích file Excel trước khi lập danh sách gửi.", "error")
                return redirect(url_for("upload_page"))
            if not 1 <= len(alert_period) <= 100:
                flash("Hãy nhập tên đợt cảnh báo (tối đa 100 ký tự).", "error")
                return redirect(url_for("email_review_page"))
            return redirect(
                url_for(
                    "email_review_page",
                    alert_period=alert_period,
                    course=request.form.get("course", "").strip(),
                    batch_id=request.form.get("batch_id", "").strip(),
                )
            )

        recipients = get_alert_recipients(analyzed, alert_period) if dataset else []
        upload_history = get_teacher_upload_history()
        review_rows = []
        if alert_period and recipients:
            connection = email_history.connect_history(app.config["EMAIL_HISTORY_DB"])
            try:
                for student in recipients:
                    previous = email_history.get_previous_deliveries(
                        connection,
                        get_teacher_id(),
                        [student],
                        student["course"],
                        alert_period,
                    )
                    student["previous"] = previous.get(student["student_id"])
            finally:
                connection.close()
            for student in recipients:
                subject, body = email_service.alert_email_content(student)
                review_rows.append(
                    {
                        **student,
                        "subject": subject,
                        "body": body,
                        "previous": student.get("previous"),
                        "placeholder_email": email_service.is_placeholder_email(
                            student["email"]
                        ),
                    }
                )

        return render_template(
            "email_review.html",
            active_page="email_review",
            page_title="Xem trước và gửi email",
            dataset=dataset,
            alert_period=alert_period,
            review_rows=review_rows,
            smtp_config=get_smtp_config(),
            dataset_fingerprint=dataset_fingerprint(dataset) if dataset else "",
            selected_course=selected_course,
            selected_batch_id=selected_batch_id,
            courses=courses,
            batch_options=get_course_batch_options(selected_course, upload_history),
        )

    @app.post("/email-send")
    @login_required
    def send_alert_emails():
        if not valid_csrf_token() or request.form.get("confirm_send") != "yes":
            flash("Yêu cầu gửi chưa được xác nhận hoặc phiên đã hết hạn.", "error")
            return redirect(url_for("email_review_page"))

        course = request.form.get("course", "").strip()
        batch_id = request.form.get("batch_id", "").strip()
        dataset, scoped_records, _, _, _ = get_analysis_scope(
            course=course,
            batch_id=batch_id,
        )
        if dataset is None:
            flash("Không tìm thấy dữ liệu phân tích đã lưu.", "error")
            return redirect(url_for("upload_page"))
        if request.form.get("dataset_fingerprint") != dataset_fingerprint(dataset):
            flash(
                "Dữ liệu đã thay đổi sau khi xem trước. Hãy kiểm tra lại danh sách nhận.",
                "error",
            )
            return redirect(url_for("email_review_page"))

        alert_period = request.form.get("alert_period", "").strip()
        if not 1 <= len(alert_period) <= 100:
            flash("Tên đợt cảnh báo không hợp lệ.", "error")
            return redirect(url_for("email_review_page"))

        smtp_config = get_smtp_config()
        if not smtp_config:
            flash("Hãy cấu hình tài khoản SMTP trước khi gửi email.", "error")
            return redirect(url_for("settings_page"))

        analyzed, _, _, _ = analyze_dataset(scoped_records)
        eligible = {
            student["recipient_key"]: student
            for student in get_alert_recipients(analyzed, alert_period)
            if not email_service.is_placeholder_email(student["email"])
        }
        new_ids = request.form.getlist("student_ids")
        resend_ids = request.form.getlist("resend_student_ids")
        selected_ids = new_ids + resend_ids
        if not selected_ids:
            flash("Chưa chọn sinh viên nào để gửi email.", "error")
            return redirect(
                url_for("email_review_page", alert_period=alert_period)
            )
        if (
            len(selected_ids) != len(set(selected_ids))
            or any(student_id not in eligible for student_id in selected_ids)
        ):
            flash("Danh sách người nhận không hợp lệ. Vui lòng xem trước lại.", "error")
            return redirect(
                url_for("email_review_page", alert_period=alert_period)
            )

        selected_recipients = [
            (eligible[student_id], student_id in resend_ids)
            for student_id in selected_ids
        ]
        connection = email_history.connect_history(app.config["EMAIL_HISTORY_DB"])
        claimed = []
        skipped = 0
        try:
            for student, is_explicit_resend in selected_recipients:
                previous = email_history.get_previous_deliveries(
                    connection,
                    get_teacher_id(),
                    [student],
                    student["course"],
                    alert_period,
                ).get(student["student_id"])
                if previous and not is_explicit_resend:
                    skipped += 1
                    continue
                if is_explicit_resend and not previous:
                    skipped += 1
                    continue
                claim = email_history.claim_delivery(
                    connection,
                    get_teacher_id(),
                    student,
                    smtp_config["sender_email"],
                )
                if claim is None:
                    skipped += 1
                else:
                    history_id, attempt_number = claim
                    claimed.append((history_id, attempt_number, student))
        finally:
            connection.close()

        if not claimed:
            flash(
                f"Không có email mới được gửi; đã bỏ qua {skipped} người nhận "
                "đang có lượt gửi xử lý hoặc chưa được chọn gửi lại.",
                "info",
            )
            return redirect(url_for("email_history_page"))

        results_by_key = {}
        try:
            results = email_service.send_alert_messages(
                [student for _, _, student in claimed],
                smtp_config["sender_email"],
                smtp_config["app_password"],
                smtp_config["smtp_host"],
                smtp_config["smtp_port"],
                smtp_factory=app.config["SMTP_FACTORY"],
                delay_seconds=app.config["SMTP_DELAY_SECONDS"],
            )
            results_by_key = {
                result["recipient_key"]: result
                for result in results
            }
        except (OSError, smtplib.SMTPException, ValueError) as error:
            error_reason = f"Không thể kết nối/xác thực SMTP: {error}"
            timestamp = datetime.now(timezone.utc).isoformat()
            for _, _, student in claimed:
                subject, body = email_service.alert_email_content(student)
                results_by_key[student["recipient_key"]] = {
                    "recipient_key": student["recipient_key"],
                    "status": "failed",
                    "reason": error_reason,
                    "subject": subject,
                    "body": body,
                    "sent_at": timestamp,
                }

        connection = email_history.connect_history(app.config["EMAIL_HISTORY_DB"])
        try:
            for history_id, _, student in claimed:
                result = results_by_key.get(student["recipient_key"])
                if result is None:
                    subject, body = email_service.alert_email_content(student)
                    result = {
                        "recipient_key": student["recipient_key"],
                        "status": "failed",
                        "reason": "SMTP không trả về kết quả cho người nhận này.",
                        "subject": subject,
                        "body": body,
                        "sent_at": datetime.now(timezone.utc).isoformat(),
                    }
                email_history.finish_delivery(
                    connection,
                    get_teacher_id(),
                    history_id,
                    student,
                    result,
                )
        finally:
            connection.close()

        sent_count = sum(
            result["status"] == "sent" for result in results_by_key.values()
        )
        failed_count = sum(
            result["status"] == "failed" for result in results_by_key.values()
        )
        flash(
            f"Hoàn tất: gửi thành công {sent_count}, thất bại {failed_count}, "
            f"bỏ qua {skipped} người nhận đã có lượt gửi đang xử lý.",
            "success" if failed_count == 0 else "error",
        )
        return redirect(url_for("email_history_page"))

    @app.post("/reset-data")
    @login_required
    def reset_data():
        if not valid_csrf_token():
            flash("Phiên thao tác không hợp lệ. Không có dữ liệu nào bị xóa.", "error")
            return redirect(url_for("upload_history_page"))
        if request.form.get("confirm_reset") != "yes":
            flash("Đã hủy. Toàn bộ dữ liệu cũ được giữ nguyên.", "info")
            return redirect(url_for("upload_history_page"))

        owner = get_upload_owner()
        try:
            connection = data_store.connect(app.config["DATA_DB"])
            try:
                deleted_count = data_store.delete_upload_history(connection, get_teacher_id())
            finally:
                connection.close()
        except (OSError, sqlite3.Error) as error:
            flash(f"Không thể làm mới dữ liệu: {error}", "error")
            return redirect(url_for("upload_history_page"))

        app.extensions["edualert_excel_uploads"].pop(owner, None)
        app.extensions["edualert_excel_datasets"].pop(owner, None)
        session.pop("_active_batch_id", None)
        session["_clear_upload_preview"] = True
        flash(
            f"Đã xóa {deleted_count} lượt tải Excel và kết quả xem trước. "
            "Lịch sử gửi email, tài khoản và cấu hình SMTP được giữ nguyên.",
            "success",
        )
        return redirect(url_for("upload_page"))


    return app


app = create_app()


if __name__ == "__main__":
    app.run(
        host=os.environ.get("EDUALERT_HOST", "127.0.0.1"),
        port=int(os.environ.get("EDUALERT_PORT", "5000")),
        debug=os.environ.get("EDUALERT_DEBUG", "").lower() == "true",
    )
