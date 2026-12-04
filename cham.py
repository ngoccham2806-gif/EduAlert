import sqlite3
from contextlib import contextmanager
from datetime import date
from pathlib import Path

import pandas as pd
import streamlit as st


DB_PATH = Path(__file__).with_name("diem_danh.db")
PRESENT = "Có mặt"
ABSENT = "Vắng"
STATUSES = [PRESENT, ABSENT]


@contextmanager
def get_connection():
    connection = sqlite3.connect(DB_PATH)
    connection.row_factory = sqlite3.Row
    try:
        with connection:
            yield connection
    finally:
        connection.close()


def initialize_database():
    with get_connection() as connection:
        connection.execute(
            """
            CREATE TABLE IF NOT EXISTS students (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL COLLATE NOCASE UNIQUE
            )
            """
        )
        connection.execute(
            """
            CREATE TABLE IF NOT EXISTS attendance (
                student_id INTEGER NOT NULL REFERENCES students(id) ON DELETE CASCADE,
                attendance_date TEXT NOT NULL,
                status TEXT NOT NULL CHECK (status IN ('Có mặt', 'Vắng')),
                PRIMARY KEY (student_id, attendance_date)
            )
            """
        )


def get_students(search=""):
    with get_connection() as connection:
        return connection.execute(
            "SELECT id, name FROM students WHERE name LIKE ? ORDER BY name COLLATE NOCASE",
            (f"%{search.strip()}%",),
        ).fetchall()


def get_attendance_for_date(attendance_date):
    with get_connection() as connection:
        rows = connection.execute(
            """
            SELECT student_id, status
            FROM attendance
            WHERE attendance_date = ?
            """,
            (attendance_date.isoformat(),),
        ).fetchall()
    return {row["student_id"]: row["status"] for row in rows}


def save_attendance(attendance_date, attendance):
    with get_connection() as connection:
        connection.executemany(
            """
            INSERT INTO attendance (student_id, attendance_date, status)
            VALUES (?, ?, ?)
            ON CONFLICT(student_id, attendance_date)
            DO UPDATE SET status = excluded.status
            """,
            [
                (student_id, attendance_date.isoformat(), status)
                for student_id, status in attendance.items()
            ],
        )


def add_student(name):
    with get_connection() as connection:
        connection.execute(
            "INSERT INTO students (name) VALUES (?)",
            (name.strip(),),
        )


st.set_page_config(page_title="Sổ chuyên cần lớp", page_icon="📝", layout="wide")
initialize_database()

st.title("📝 Sổ chuyên cần lớp")
st.caption(
    "Công cụ dành cho giáo viên chủ nhiệm theo dõi sĩ số và chuyên cần của lớp mỗi ngày."
)

with st.sidebar:
    st.header("Thêm học sinh")
    with st.form("add_student_form", clear_on_submit=True):
        student_name = st.text_input("Họ và tên")
        add_submitted = st.form_submit_button(
            "Thêm vào danh sách", use_container_width=True
        )
    if add_submitted:
        if not student_name.strip():
            st.error("Vui lòng nhập họ và tên học sinh.")
        else:
            try:
                add_student(student_name)
            except sqlite3.IntegrityError:
                st.error("Học sinh này đã có trong danh sách.")
            else:
                st.success(f"Đã thêm học sinh {student_name.strip()}.")

selected_date = st.date_input("Ngày điểm danh", value=date.today())
students = get_students()
saved_statuses = get_attendance_for_date(selected_date)
marked_count = sum(student["id"] in saved_statuses for student in students)
absent_count = sum(
    saved_statuses.get(student["id"]) == ABSENT for student in students
)

summary_columns = st.columns(4)
summary_columns[0].metric("Sĩ số lớp", len(students))
summary_columns[1].metric("Đã điểm danh", marked_count)
summary_columns[2].metric("Có mặt", marked_count - absent_count)
summary_columns[3].metric("Vắng", absent_count)

attendance_tab, absent_tab, search_tab = st.tabs(
    ["Điểm danh", "Danh sách vắng", "Tìm học sinh"]
)

with attendance_tab:
    st.subheader(f"Điểm danh ngày {selected_date.strftime('%d/%m/%Y')}")
    if not students:
        st.info("Chưa có học sinh. Hãy thêm học sinh bằng biểu mẫu bên trái.")
    else:
        with st.form("attendance_form"):
            chosen_statuses = {}
            for student in students:
                default_status = saved_statuses.get(student["id"], PRESENT)
                chosen_statuses[student["id"]] = st.selectbox(
                    student["name"],
                    STATUSES,
                    index=STATUSES.index(default_status),
                    key=f"attendance_{selected_date.isoformat()}_{student['id']}",
                )
            if st.form_submit_button("Lưu điểm danh", type="primary"):
                save_attendance(selected_date, chosen_statuses)
                st.success("Đã lưu điểm danh.")

with absent_tab:
    st.subheader(f"Học sinh vắng ngày {selected_date.strftime('%d/%m/%Y')}")
    with get_connection() as connection:
        absent_students = connection.execute(
            """
            SELECT s.name
            FROM students AS s
            JOIN attendance AS a ON a.student_id = s.id
            WHERE a.attendance_date = ? AND a.status = ?
            ORDER BY s.name COLLATE NOCASE
            """,
            (selected_date.isoformat(), ABSENT),
        ).fetchall()
    if absent_students:
        st.dataframe(
            pd.DataFrame({"Họ và tên": [student["name"] for student in absent_students]}),
            hide_index=True,
            use_container_width=True,
        )
        st.metric("Tổng số học sinh vắng", len(absent_students))
    else:
        st.info("Chưa có học sinh vắng trong ngày này.")

with search_tab:
    st.subheader("Tìm học sinh theo tên")
    query = st.text_input("Nhập tên hoặc một phần tên", key="student_search")
    matching_students = get_students(query)
    if matching_students:
        st.dataframe(
            pd.DataFrame({"Họ và tên": [student["name"] for student in matching_students]}),
            hide_index=True,
            use_container_width=True,
        )
        st.caption(f"Tìm thấy {len(matching_students)} học sinh.")
    elif query.strip():
        st.info("Không tìm thấy học sinh phù hợp.")
    else:
        st.info("Nhập tên để tìm trong danh sách học sinh.")