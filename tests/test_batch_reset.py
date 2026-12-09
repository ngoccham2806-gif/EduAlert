import tempfile
import unittest

import data_store
import email_history
from web_app import analyze_dataset


class BatchResetTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.data_path = self.temp.name + "/data.sqlite3"
        self.email_path = self.temp.name + "/email.sqlite3"

    def tearDown(self):
        self.temp.cleanup()

    def test_batch_duplicate_reset_failure_safe_and_history(self):
        data = data_store.connect(self.data_path)
        email_db = email_history.connect_history(self.email_path)
        try:
            batch1 = data_store.save_upload(data, "teacher@example.test", "a.xlsx", "Sheet1", [{"student_id":"A","full_name":"A","email":"a@example.test","course":"QLGD","absence_count":3,"midterm_score":6}], "fp1")
            student1 = {"_batch_id":batch1,"student_id":"A","full_name":"A","email":"a@example.test","course":"QLGD","absence_count":3,"midterm_score":6,"alert_period":"Dot1","overall_status":"Cảnh báo đỏ"}
            claim1 = email_history.claim_delivery(email_db, "teacher@example.test", student1, "lecturer@gmail.com")
            self.assertIsNotNone(claim1)
            email_history.finish_delivery(email_db, "teacher@example.test", claim1[0], student1, {"status":"sent","sent_at":"2026-12-09T00:00:00Z","reason":"","subject":"[EduAlert]","body":"Noi dung"})
            self.assertIsNone(email_history.claim_delivery(email_db, "teacher@example.test", student1, "lecturer@gmail.com"))

            batch2 = data_store.save_upload(data, "teacher@example.test", "a.xlsx", "Sheet1", [{"student_id":"A","full_name":"A","email":"a@example.test","course":"QLGD","absence_count":3,"midterm_score":6}], "fp2")
            student2 = {**student1, "_batch_id":batch2, "alert_period":"Dot2"}
            claim2 = email_history.claim_delivery(email_db, "teacher@example.test", student2, "lecturer@gmail.com")
            self.assertIsNotNone(claim2)
            email_history.finish_delivery(email_db, "teacher@example.test", claim2[0], student2, {"status":"sent","sent_at":"2026-12-09T00:01:00Z","reason":"","subject":"[EduAlert]","body":"Noi dung 2"})

            safe = analyze_dataset([{"student_id":"SAFE","full_name":"SAFE","email":"safe@example.test","course":"QLGD","absence_count":0,"midterm_score":8}])[0][0]
            self.assertEqual(safe["overall_status"], "An toàn")

            failed = {**student2, "student_id":"FAIL","email":"fail@example.test"}
            failed_claim = email_history.claim_delivery(email_db, "teacher@example.test", failed, "lecturer@gmail.com")
            email_history.fail_delivery(email_db, "teacher@example.test", failed_claim[0], failed, "SMTP reject", "2026-12-09T00:02:00Z")

            before = len(email_history.list_email_history(email_db, "teacher@example.test"))
            self.assertEqual(data_store.delete_upload_history(data, "teacher@example.test"), 2)
            self.assertEqual(data_store.list_upload_history(data, "teacher@example.test"), [])
            self.assertEqual(len(email_history.list_email_history(email_db, "teacher@example.test")), before)
        finally:
            data.close()
            email_db.close()


if __name__ == "__main__":
    unittest.main()

