import sqlite3
from pathlib import Path


SCHEMA = """
CREATE TABLE IF NOT EXISTS email_delivery_keys_v2 (
    teacher_id TEXT NOT NULL,
    student_id_key TEXT NOT NULL,
    course_key TEXT NOT NULL,
    alert_period_key TEXT NOT NULL,
    status TEXT NOT NULL CHECK (status IN ('sending', 'sent', 'failed')),
    attempt_count INTEGER NOT NULL,
    updated_at TEXT NOT NULL,
    PRIMARY KEY (teacher_id, student_id_key, course_key, alert_period_key)
);

CREATE TABLE IF NOT EXISTS email_send_history_v2 (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    teacher_id TEXT NOT NULL,
    student_id_key TEXT NOT NULL,
    course_key TEXT NOT NULL,
    alert_period_key TEXT NOT NULL,
    student_id TEXT NOT NULL,
    full_name TEXT NOT NULL,
    recipient_email TEXT NOT NULL,
    sender_email TEXT NOT NULL,
    course TEXT NOT NULL,
    alert_period TEXT NOT NULL,
    overall_status TEXT NOT NULL,
    delivery_status TEXT NOT NULL CHECK (delivery_status IN ('sending', 'sent', 'failed')),
    sent_at TEXT NOT NULL,
    reason TEXT NOT NULL DEFAULT '',
    subject TEXT NOT NULL,
    body TEXT NOT NULL,
    attempt_number INTEGER NOT NULL
);

CREATE INDEX IF NOT EXISTS idx_email_history_v2_sent_at
ON email_send_history_v2(teacher_id, sent_at DESC);
CREATE INDEX IF NOT EXISTS idx_email_history_v2_course_period
ON email_send_history_v2(teacher_id, course, alert_period);
"""


def connect_history(database_path):
    """Mở DB lịch sử và đảm bảo schema tồn tại."""
    path = Path(database_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    connection = sqlite3.connect(path, timeout=15)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA busy_timeout = 15000")
    connection.executescript(SCHEMA)
    return connection


def delivery_key(student):
    return (
        student["student_id"].strip().casefold(),
        student["course"].strip().casefold(),
        student["alert_period"].strip().casefold(),
    )


def get_previous_deliveries(connection, teacher_id, recipients, course, alert_period):
    """Lấy trạng thái gần nhất cho từng sinh viên trong một đợt học phần."""
    result = {}
    course_key = course.strip().casefold()
    period_key = alert_period.strip().casefold()
    for student in recipients:
        student_key = student["student_id"].strip().casefold()
        row = connection.execute(
            """
            SELECT k.status AS delivery_status, k.attempt_count AS attempt_number,
                   h.sent_at, h.reason
            FROM email_delivery_keys_v2 AS k
            LEFT JOIN email_send_history_v2 AS h
              ON h.teacher_id = k.teacher_id
             AND h.student_id_key = k.student_id_key
             AND h.course_key = k.course_key
             AND h.alert_period_key = k.alert_period_key
             AND h.attempt_number = k.attempt_count
            WHERE k.teacher_id = ?
              AND k.student_id_key = ?
              AND k.course_key = ?
              AND k.alert_period_key = ?
            LIMIT 1
            """,
            (teacher_id, student_key, course_key, period_key),
        ).fetchone()
        if row is not None:
            result[student["student_id"]] = dict(row)
    return result

def claim_delivery(connection, teacher_id, student, sender_email):
    """Khóa một lượt gửi để ngăn gửi đồng thời cùng sinh viên/học phần/đợt."""
    student_key, course_key, period_key = delivery_key(student)
    connection.execute("BEGIN IMMEDIATE")
    key = connection.execute(
        """
        SELECT status, attempt_count
        FROM email_delivery_keys_v2
        WHERE teacher_id = ? AND student_id_key = ? AND course_key = ? AND alert_period_key = ?
        """,
        (teacher_id, student_key, course_key, period_key),
    ).fetchone()
    if key is not None and key["status"] in ("sending", "sent"):
        connection.rollback()
        return None

    attempt_number = 1 if key is None else key["attempt_count"] + 1
    if key is None:
        connection.execute(
            """
            INSERT INTO email_delivery_keys_v2
                (teacher_id, student_id_key, course_key, alert_period_key, status, attempt_count, updated_at)
            VALUES (?, ?, ?, ?, 'sending', ?, datetime('now'))
            """,
            (teacher_id, student_key, course_key, period_key, attempt_number),
        )
    else:
        connection.execute(
            """
            UPDATE email_delivery_keys_v2
            SET status = 'sending', attempt_count = ?, updated_at = datetime('now')
            WHERE teacher_id = ? AND student_id_key = ? AND course_key = ? AND alert_period_key = ?
            """,
            (attempt_number, teacher_id, student_key, course_key, period_key),
        )

    cursor = connection.execute(
        """
        INSERT INTO email_send_history_v2 (
            teacher_id, student_id_key, course_key, alert_period_key, student_id, full_name,
            recipient_email, sender_email, course, alert_period, overall_status,
            delivery_status, sent_at, reason, subject, body, attempt_number
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'sending', datetime('now'), '', '', '', ?)
        """,
        (
            teacher_id,
            student_key,
            course_key,
            period_key,
            student["student_id"],
            student["full_name"],
            student["email"],
            sender_email,
            student["course"],
            student["alert_period"],
            student["overall_status"],
            attempt_number,
        ),
    )
    connection.commit()
    return cursor.lastrowid, attempt_number


def finish_delivery(connection, teacher_id, history_id, student, result):
    """Ghi kết quả gửi và giải phóng khóa lượt gửi."""
    connection.execute("BEGIN IMMEDIATE")
    connection.execute(
        """
        UPDATE email_send_history_v2
        SET delivery_status = ?, sent_at = ?, reason = ?, subject = ?, body = ?
        WHERE id = ?
        """,
        (
            result["status"],
            result["sent_at"],
            result["reason"],
            result["subject"],
            result["body"],
            history_id,
        ),
    )
    student_key, course_key, period_key = delivery_key(student)
    connection.execute(
        """
        UPDATE email_delivery_keys_v2
        SET status = ?, updated_at = datetime('now')
        WHERE teacher_id = ? AND student_id_key = ? AND course_key = ? AND alert_period_key = ?
        """,
        (result["status"], teacher_id, student_key, course_key, period_key),
    )
    connection.commit()


def fail_delivery(connection, teacher_id, history_id, student, reason, sent_at):
    finish_delivery(
        connection,
        teacher_id,
        history_id,
        student,
        {
            "status": "failed",
            "sent_at": sent_at,
            "reason": reason,
            "subject": "",
            "body": "",
        },
    )


def list_email_history(connection, teacher_id, limit=500):
    return connection.execute(
        """
        SELECT student_id, full_name, recipient_email, sender_email, course,
               alert_period, overall_status, delivery_status, sent_at, reason,
               subject, attempt_number
        FROM email_send_history_v2
        WHERE teacher_id = ?
        ORDER BY id DESC
        LIMIT ?
        """,
        (teacher_id, limit),
    ).fetchall()


def delivery_totals(connection, teacher_id):
    rows = connection.execute(
        """
        SELECT delivery_status, COUNT(*) AS total
        FROM email_send_history_v2
        WHERE teacher_id = ?
        GROUP BY delivery_status
        """,
        (teacher_id,),
    ).fetchall()
    totals = {"sent": 0, "failed": 0}
    for row in rows:
        if row["delivery_status"] in totals:
            totals[row["delivery_status"]] = row["total"]
    return totals
