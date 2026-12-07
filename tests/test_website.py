import hashlib
import json
import re
import smtplib
import tempfile
import unittest
from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook

import data_store
import email_history
import email_service
from web_app import analyze_dataset, create_app, suggest_excel_mapping, validate_excel_rows


FIXTURE_PATH = Path(__file__).parent / "fixtures" / "edualert_test_cases.xlsx"
FIELD_COLUMNS = {
    "student_id": "student_id",
    "full_name": "full_name",
    "email": "email",
    "course": "course",
    "absence_count": "absence_count",
    "midterm_score": "midterm_score",
}


class MockSMTP:
    sent_messages = []
    fail_for = set()

    def __init__(self, host, port, timeout=0):
        self.connection = (host, port, timeout)

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc_value, traceback):
        return False

    def ehlo(self):
        return 250, b"ready"

    def starttls(self, context=None):
        return 220, b"ready"

    def login(self, username, password):
        if username != "lecturer@gmail.com" or password != "abcdefghijklmnop":
            raise smtplib.SMTPAuthenticationError(535, b"invalid mock credentials")
        return 235, b"authenticated"

    def send_message(self, message):
        type(self).sent_messages.append(message)
        if message["To"] in type(self).fail_for:
            return {message["To"]: (550, b"mock recipient rejected")}
        return {}


class EduAlertWebsiteTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        if not FIXTURE_PATH.is_file():
            raise FileNotFoundError(f"Không tìm thấy workbook kiểm thử: {FIXTURE_PATH}")

    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.data_path = str(Path(self.temp_dir.name) / "data.sqlite3")
        self.email_path = str(Path(self.temp_dir.name) / "email.sqlite3")
        MockSMTP.sent_messages = []
        MockSMTP.fail_for = set()
        self.accounts = {
            "teacher-a@example.test": {
                "password": "password-a",
                "name": "Đặng Chúc An",
            },
            "teacher-b@example.test": {
                "password": "password-b",
                "name": "Giảng viên B",
            },
        }
        self.app = create_app(
            {
                "TESTING": True,
                "SECRET_KEY": "test-secret-key",
                "TEACHER_ACCOUNTS": json.dumps(self.accounts),
                "DATA_DB": self.data_path,
                "EMAIL_HISTORY_DB": self.email_path,
                "SMTP_FACTORY": MockSMTP,
                "SMTP_DELAY_SECONDS": 0,
            }
        )
        self.client = self.app.test_client()

    def tearDown(self):
        self.temp_dir.cleanup()

    def _login(self, username="teacher-a@example.test", password=None):
        login_page = self.client.get("/login")
        self.assertEqual(login_page.status_code, 200)
        csrf = re.search(
            rb'name="csrf_token" value="([^"]+)"',
            login_page.data,
        ).group(1).decode("ascii")
        response = self.client.post(
            "/login",
            data={
                "csrf_token": csrf,
                "email": username,
                "password": password or self.accounts[username]["password"],
            },
        )
        self.assertEqual(response.status_code, 302)
        self.assertEqual(response.location, "/dashboard")
        dashboard = self.client.get("/dashboard").get_data(as_text=True)
        self.assertIn("Đặng Chúc An", dashboard)
        upload_page = self.client.get("/upload")
        return re.search(
            rb'name="csrf_token" value="([^"]+)"',
            upload_page.data,
        ).group(1).decode("ascii")

    def _upload_sheet(self, sheet_name, filename):
        workbook = load_workbook(FIXTURE_PATH, read_only=True, data_only=True)
        try:
            self.assertIn(sheet_name, workbook.sheetnames)
            output = BytesIO()
            writable = load_workbook(FIXTURE_PATH)
            writable.save(output)
            output.seek(0)
        finally:
            workbook.close()
            if "writable" in locals():
                writable.close()

        upload_response = self.client.post(
            "/upload",
            data={
                "csrf_token": self.csrf,
                "action": "upload",
                "excel_file": (output, filename),
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(upload_response.status_code, 200)
        # Reloading the requested sheet populates the exact column names for mapping.
        sheet_response = self.client.post(
            "/upload",
            data={
                "csrf_token": self.csrf,
                "action": "sheet",
                "sheet_name": sheet_name,
            },
        )
        self.assertEqual(sheet_response.status_code, 200)
        mapped = self.client.post(
            "/upload",
            data={
                "csrf_token": self.csrf,
                "action": "map",
                "sheet_name": sheet_name,
                **{
                    f"column_{field}": column
                    for field, column in FIELD_COLUMNS.items()
                },
            },
        )
        return mapped

    def _current_batch(self, teacher_id="teacher-a@example.test"):
        connection = data_store.connect(self.data_path)
        try:
            history = data_store.list_upload_history(connection, teacher_id, limit=1)
            return data_store.get_batch(connection, teacher_id, history[0]["id"])
        finally:
            connection.close()

    def test_analysis_thresholds_and_non_overlapping_overall_groups(self):
        workbook = load_workbook(FIXTURE_PATH, read_only=True, data_only=True)
        try:
            sheet = workbook["Valid scenarios"]
            headers = [cell.value for cell in next(sheet.iter_rows(min_row=1, max_row=1))]
        finally:
            workbook.close()
        mapping = suggest_excel_mapping(headers)
        records, errors = validate_excel_rows(
            FIXTURE_PATH.read_bytes(),
            "Valid scenarios",
            mapping,
        )
        self.assertEqual(errors, [])
        self.assertEqual(len(records), 8)
        analyzed, counts, overall_counts, _ = analyze_dataset(records)
        by_id = {student["student_id"]: student for student in analyzed}
        self.assertEqual(by_id["SAFE"]["overall_status"], "An toàn")
        self.assertEqual(by_id["YELLOW"]["overall_status"], "Cảnh báo vàng")
        self.assertEqual(by_id["RED"]["overall_status"], "Cảnh báo đỏ")
        self.assertEqual(by_id["RETAKE"]["overall_status"], "Nguy cơ học lại")
        self.assertEqual(by_id["EXAM"]["overall_status"], "Nguy cơ cấm thi")
        self.assertEqual(by_id["BOTH_YELLOW"]["overall_status"], "Cảnh báo nghiêm trọng")
        self.assertEqual(by_id["BOTH_RED"]["overall_status"], "Cảnh báo nghiêm trọng")
        self.assertEqual(by_id["BOUNDARY"]["overall_status"], "An toàn")
        self.assertEqual(counts["total"], 8)
        self.assertEqual(counts["serious"], 2)
        self.assertEqual(sum(overall_counts.values()), 8)
        self.assertEqual(overall_counts["Cảnh báo vàng"], 1)
        self.assertEqual(overall_counts["Cảnh báo đỏ"], 1)
        self.assertEqual(overall_counts["Nguy cơ học lại"], 1)
        self.assertEqual(overall_counts["Nguy cơ cấm thi"], 1)

    def test_email_login_uses_email_as_identity_and_display_name_only_for_ui(self):
        app = create_app(
            {
                "TESTING": True,
                "SECRET_KEY": "single-account-test",
                "TEACHER_EMAIL": "lecturer@tc.gmail.com",
                "TEACHER_NAME": "Đặng Chúc An",
                "TEACHER_PASSWORD": "private-password",
                "DATA_DB": self.data_path,
                "EMAIL_HISTORY_DB": self.email_path,
            }
        )
        client = app.test_client()
        login_page = client.get("/login")
        page_text = login_page.get_data(as_text=True)
        self.assertIn("Địa chỉ email", page_text)
        self.assertIn("Nhập địa chỉ email của bạn", page_text)
        self.assertNotIn("Tên đăng nhập", page_text)

        csrf = re.search(
            rb'name="csrf_token" value="([^"]+)"',
            login_page.data,
        ).group(1).decode("ascii")
        invalid_email = client.post(
            "/login",
            data={
                "csrf_token": csrf,
                "email": "not-an-email",
                "password": "private-password",
            },
        )
        self.assertEqual(invalid_email.status_code, 200)
        with client.session_transaction() as state:
            self.assertNotIn("teacher", state)

        display_name_login = client.post(
            "/login",
            data={
                "csrf_token": csrf,
                "email": "Đặng Chúc An",
                "password": "private-password",
            },
        )
        self.assertEqual(display_name_login.status_code, 200)
        with client.session_transaction() as state:
            self.assertNotIn("teacher", state)

        successful_login = client.post(
            "/login",
            data={
                "csrf_token": csrf,
                "email": "LECTURER@tc.gmail.com",
                "password": "private-password",
            },
        )
        self.assertEqual(successful_login.location, "/dashboard")
        with client.session_transaction() as state:
            self.assertEqual(state["teacher"], "lecturer@tc.gmail.com")
            self.assertEqual(state["teacher_name"], "Đặng Chúc An")
        dashboard = client.get("/dashboard").get_data(as_text=True)
        self.assertIn("Đặng Chúc An", dashboard)

    def test_invalid_excel_rows_are_rejected_with_clear_issues(self):
        errors = validate_excel_rows(
            FIXTURE_PATH.read_bytes(),
            "Invalid scenarios",
            suggest_excel_mapping(
                ["student_id", "full_name", "email", "course", "absence_count", "midterm_score"]
            ),
        )[1]
        self.assertTrue(errors)
        messages = " ".join(issue["message"] for issue in errors)
        self.assertIn("email", messages.lower())
        self.assertIn("trùng", messages.lower())
        self.assertIn("vắng", messages.lower())
        self.assertIn("giữa kỳ", messages.lower())

    def test_login_excel_upload_dashboard_and_export(self):
        self.csrf = self._login()
        response = self._upload_sheet("Valid scenarios", "test-cases.xlsx")
        self.assertEqual(response.status_code, 302)
        self.assertEqual(len(self._current_batch()["records"]), 8)

        dashboard = self.client.get("/dashboard")
        self.assertEqual(dashboard.status_code, 200)
        dashboard_html = dashboard.get_data(as_text=True)
        self.assertEqual(dashboard_html.count("metric-card"), 10)
        for marker in (
            "Sinh viên đã phân tích",
            "Học phần",
            "Cảnh báo vàng",
            "Cảnh báo đỏ",
            "Nguy cơ học lại",
            "Nguy cơ cấm thi",
            "Cảnh báo nghiêm trọng",
            "Email gửi thành công",
            "Email gửi thất bại",
        ):
            self.assertIn(marker, dashboard_html)

        analysis = self.client.get("/analysis?course=Course%20Test&status=all")
        self.assertEqual(analysis.status_code, 200)
        self.assertIn("BOTH_YELLOW", analysis.get_data(as_text=True))
        search = self.client.get(
            "/analysis?course=Course%20Test&status=all&q=YELLOW"
        )
        self.assertIn("BOTH_YELLOW", search.get_data(as_text=True))
        self.assertNotIn("RETAKE", search.get_data(as_text=True))

        details = self.client.get(
            f"/student/{self._current_batch()['id']}/BOTH_YELLOW?course=Course%20Test"
        )
        self.assertEqual(details.status_code, 200)
        self.assertIn("Cảnh báo nghiêm trọng", details.get_data(as_text=True))

        report = self.client.get(
            "/export-alerts.xlsx?course=Course%20Test&status=attention"
        )
        self.assertEqual(report.status_code, 200)
        result_book = load_workbook(BytesIO(report.data), read_only=True)
        try:
            rows = list(result_book["Danh sach canh bao"].values)
        finally:
            result_book.close()
        self.assertEqual(len(rows), 7)
        self.assertIn("BOTH_YELLOW", {row[0] for row in rows[1:]})
        self.assertNotIn("SAFE", {row[0] for row in rows[1:]})

    def test_invalid_upload_is_not_persisted(self):
        self.csrf = self._login()
        response = self._upload_sheet("Invalid scenarios", "invalid-cases.xlsx")
        self.assertEqual(response.status_code, 200)
        self.assertIn("Chưa thể xác nhận dữ liệu", response.get_data(as_text=True))
        connection = data_store.connect(self.data_path)
        try:
            rows = data_store.list_upload_history(
                connection, "teacher-a@example.test"
            )
        finally:
            connection.close()
        self.assertEqual(rows, [])

    def test_upload_and_analysis_persist_across_app_restart_and_are_private(self):
        self.csrf = self._login()
        self.assertEqual(
            self._upload_sheet("Valid scenarios", "persistent.xlsx").status_code,
            302,
        )
        restarted = create_app(
            {
                "TESTING": True,
                "SECRET_KEY": "test-secret-key",
                "TEACHER_ACCOUNTS": json.dumps(self.accounts),
                "DATA_DB": self.data_path,
                "EMAIL_HISTORY_DB": self.email_path,
            }
        )
        teacher_a = restarted.test_client()
        with teacher_a.session_transaction() as state:
            state["teacher"] = "teacher-a@example.test"
            state["teacher_name"] = "Đặng Chúc An"
            state["_csrf_token"] = "csrf-teacher-a@example.test"
        self.assertIn("persistent.xlsx", teacher_a.get("/upload-history").get_data(as_text=True))
        self.assertIn("BOTH_YELLOW", teacher_a.get("/analysis?course=Course%20Test&status=all").get_data(as_text=True))

        teacher_b = restarted.test_client()
        with teacher_b.session_transaction() as state:
            state["teacher"] = "teacher-b@example.test"
            state["teacher_name"] = "Giảng viên B"
            state["_csrf_token"] = "csrf-teacher-b@example.test"
        self.assertNotIn("persistent.xlsx", teacher_b.get("/upload-history").get_data(as_text=True))
        self.assertNotIn("BOTH_YELLOW", teacher_b.get("/dashboard").get_data(as_text=True))

    def test_smtp_confirmation_history_dashboard_totals_and_email_isolation(self):
        self.csrf = self._login()
        self.assertEqual(
            self._upload_sheet("Valid scenarios", "email-cases.xlsx").status_code,
            302,
        )
        app_owner = self.client.session_transaction()
        with app_owner as state:
            smtp_owner = state["_smtp_owner"]
        self.app.extensions["edualert_smtp_credentials"][smtp_owner] = {
            "sender_email": "lecturer@gmail.com",
            "smtp_host": "smtp.gmail.com",
            "smtp_port": 587,
            "app_password": "abcdefghijklmnop",
        }

        period = "test-campaign-1"
        preview = self.client.get(f"/email-review?course=Course%20Test&alert_period={period}")
        html = preview.get_data(as_text=True)
        self.assertIn("recipient-checkbox", html)
        self.assertNotIn("safe@example.invalid", html)
        fingerprint = re.search(
            r'name="dataset_fingerprint" value="([a-f0-9]+)"',
            html,
        ).group(1)
        recipient_keys = re.findall(
            r'name="student_ids"\s+value="([a-f0-9]+)"',
            html,
        )
        self.assertEqual(len(recipient_keys), 6)

        send_response = self.client.post(
            "/email-send",
            data={
                "csrf_token": self.csrf,
                "confirm_send": "yes",
                "course": "Course Test",
                "alert_period": period,
                "dataset_fingerprint": fingerprint,
                "student_ids": recipient_keys,
            },
        )
        self.assertEqual(send_response.status_code, 302)
        self.assertEqual(len(MockSMTP.sent_messages), 6)
        self.assertEqual(
            {message["To"] for message in MockSMTP.sent_messages},
            {f"student{number}@example.test" for number in range(2, 8)},
        )

        connection = email_history.connect_history(self.email_path)
        try:
            history = email_history.list_email_history(
                connection, "teacher-a@example.test"
            )
            self.assertEqual(len(history), 6)
            self.assertEqual(
                email_history.delivery_totals(
                    connection, "teacher-a@example.test"
                )["sent"],
                6,
            )
            self.assertEqual(
                len(
                    email_history.list_email_history(
                        connection, "teacher-b@example.test"
                    )
                ),
                0,
            )
        finally:
            connection.close()
        dashboard = self.client.get("/dashboard").get_data(as_text=True)
        self.assertIn(">6</strong>", dashboard)
        self.assertIn("Email gửi thành công", dashboard)

    def test_five_dynamic_alert_email_templates(self):
        scenarios = {
            "Cảnh báo vàng": (2, 6.0, "Nhắc nhở chuyên cần"),
            "Cảnh báo đỏ": (3, 6.0, "điều kiện dự thi"),
            "Nguy cơ học lại": (0, 2.5, "nguy cơ học lại"),
            "Nguy cơ cấm thi": (1, 4.0, "nguy cơ cấm thi"),
            "Cảnh báo nghiêm trọng": (3, 4.0, "Cảnh báo nghiêm trọng"),
        }

        for status, (absences, score, subject_marker) in scenarios.items():
            student = {
                "full_name": "Sinh viên kiểm thử",
                "student_id": f"SV-{status}",
                "course": "Quản lý giáo dục",
                "absence_count": absences,
                "midterm_score": score,
                "overall_status": status,
            }
            subject, body = email_service.alert_email_content(student)

            self.assertIn("[EduAlert]", subject)
            self.assertIn("Quản lý giáo dục", subject)
            self.assertIn(subject_marker, subject)
            self.assertIn("Kính gửi sinh viên Sinh viên kiểm thử", body)
            self.assertIn(f"SV-{status}", body)
            self.assertIn("Tên học phần: Quản lý giáo dục", body)
            self.assertIn(f"Số buổi vắng: {absences} buổi", body)
            self.assertIn(f"Điểm giữa kỳ: {score:.1f}/10", body)
            self.assertIn(f"Mức cảnh báo: {status}", body)
            self.assertIn("Đánh giá nguy cơ:", body)
            self.assertIn("Khuyến nghị:", body)
            self.assertIn("Hệ thống EduAlert", body)
            self.assertIn("không phải kết luận chính thức", body)


if __name__ == "__main__":
    unittest.main()