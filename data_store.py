import json
import sqlite3
from pathlib import Path


SCHEMA = """
CREATE TABLE IF NOT EXISTS excel_upload_batches (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    teacher_id TEXT NOT NULL,
    filename TEXT NOT NULL,
    sheet_name TEXT NOT NULL,
    uploaded_at TEXT NOT NULL DEFAULT (datetime('now')),
    record_count INTEGER NOT NULL,
    fingerprint TEXT NOT NULL,
    records_json TEXT NOT NULL
);

CREATE INDEX IF NOT EXISTS idx_upload_batches_teacher_date
ON excel_upload_batches(teacher_id, uploaded_at DESC, id DESC);
CREATE INDEX IF NOT EXISTS idx_upload_batches_teacher_fingerprint
ON excel_upload_batches(teacher_id, fingerprint);
"""


def connect(database_path):
    """Mở cơ sở dữ liệu EduAlert và bảo đảm bảng lịch sử tải đã tồn tại."""
    path = Path(database_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    connection = sqlite3.connect(path, timeout=15)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA busy_timeout = 15000")
    connection.execute("PRAGMA foreign_keys = ON")
    connection.executescript(SCHEMA)
    return connection


def save_upload(connection, teacher_id, filename, sheet_name, records, fingerprint):
    """Lưu một lần tải thành bản ghi bất biến để có thể mở lại sau này."""
    cursor = connection.execute(
        """
        INSERT INTO excel_upload_batches (
            teacher_id, filename, sheet_name, record_count, fingerprint, records_json
        ) VALUES (?, ?, ?, ?, ?, ?)
        """,
        (
            teacher_id,
            filename,
            sheet_name,
            len(records),
            fingerprint,
            json.dumps(records, ensure_ascii=False, separators=(",", ":")),
        ),
    )
    connection.commit()
    return cursor.lastrowid


def _batch_from_row(row):
    if row is None:
        return None
    batch = dict(row)
    batch["records"] = json.loads(batch.pop("records_json"))
    return batch


def get_batch(connection, teacher_id, batch_id):
    row = connection.execute(
        """
        SELECT id, teacher_id, filename, sheet_name, uploaded_at,
               record_count, fingerprint, records_json
        FROM excel_upload_batches
        WHERE teacher_id = ? AND id = ?
        """,
        (teacher_id, batch_id),
    ).fetchone()
    return _batch_from_row(row)


def list_upload_history(connection, teacher_id, limit=500):
    rows = connection.execute(
        """
        SELECT id, filename, sheet_name, uploaded_at, record_count, fingerprint,
               records_json
        FROM excel_upload_batches
        WHERE teacher_id = ?
        ORDER BY uploaded_at DESC, id DESC
        LIMIT ?
        """,
        (teacher_id, limit),
    ).fetchall()
    history = []
    for row in rows:
        entry = dict(row)
        records = json.loads(entry.pop("records_json"))
        entry["courses"] = sorted(
            {student["course"].strip() for student in records},
            key=str.casefold,
        )
        history.append(entry)
    return history


def course_names(connection, teacher_id):
    """Liệt kê học phần duy nhất từ dữ liệu thực của giảng viên."""
    courses = set()
    rows = connection.execute(
        """
        SELECT records_json
        FROM excel_upload_batches
        WHERE teacher_id = ?
        ORDER BY uploaded_at DESC, id DESC
        """,
        (teacher_id,),
    )
    for row in rows:
        for student in json.loads(row["records_json"]):
            courses.add(student["course"].strip())
    return sorted(courses, key=str.casefold)


def latest_batches_by_course(connection, teacher_id):
    """Chọn dữ liệu tải mới nhất của từng học phần, không yêu cầu JSON1."""
    latest = {}
    rows = connection.execute(
        """
        SELECT id, teacher_id, filename, sheet_name, uploaded_at,
               record_count, fingerprint, records_json
        FROM excel_upload_batches
        WHERE teacher_id = ?
        ORDER BY uploaded_at DESC, id DESC
        """,
        (teacher_id,),
    )
    for row in rows:
        batch = _batch_from_row(row)
        courses = {
            student["course"].strip().casefold(): student["course"].strip()
            for student in batch["records"]
        }
        for course_key, course_name in courses.items():
            if course_key not in latest:
                latest[course_key] = {
                    **batch,
                    "course_name": course_name,
                    "records": filter_records_by_course(batch["records"], course_name),
                }
    return list(latest.values())


def filter_records_by_course(records, course):
    if not course:
        return list(records)
    normalized_course = course.strip().casefold()
    return [
        student
        for student in records
        if student["course"].strip().casefold() == normalized_course
    ]


def delete_upload_history(connection, teacher_id):
    """Xóa tất cả lượt tải Excel thuộc một giảng viên trong transaction."""
    try:
        connection.execute("BEGIN IMMEDIATE")
        cursor = connection.execute(
            "DELETE FROM excel_upload_batches WHERE teacher_id = ?",
            (teacher_id,),
        )
        connection.commit()
        return cursor.rowcount
    except Exception:
        connection.rollback()
        raise

