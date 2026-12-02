import json
import re
import smtplib
import ssl
import time
from contextlib import contextmanager
from datetime import datetime, timezone
from email.message import EmailMessage
from email.utils import parseaddr


TEACHER_EMAIL_PATTERN = re.compile(r"^[^@\s]+@tc\.gmail\.com$", re.IGNORECASE)


SMTP_SENDER_EMAIL_PATTERN = re.compile(
    r"^[^@\s]+@gmail\.com$",
    re.IGNORECASE,
)


@contextmanager
def smtp_connection(
    smtp_host,
    smtp_port,
    sender_email,
    app_password,
    smtp_factory=smtplib.SMTP,
):
    """Mở kết nối STARTTLS theo đúng quy trình SMTP đang dùng trong Streamlit."""
    with smtp_factory(smtp_host, int(smtp_port), timeout=25) as server:
        server.ehlo()
        server.starttls(context=ssl.create_default_context())
        server.ehlo()
        server.login(sender_email, app_password.replace(" ", ""))
        yield server


def is_valid_teacher_email(value):
    """Kiểm tra email đăng nhập giảng viên thuộc miền giả lập tc.gmail.com."""
    address = parseaddr(value)[1]
    return (
        address == value.strip()
        and TEACHER_EMAIL_PATTERN.fullmatch(address) is not None
    )


def is_valid_smtp_sender_email(value):
    """Chấp nhận Gmail cá nhân @gmail.com làm địa chỉ người gửi SMTP."""
    address = parseaddr(value)[1]
    return (
        address == value.strip()
        and SMTP_SENDER_EMAIL_PATTERN.fullmatch(address) is not None
    )


def is_placeholder_email(value):
    domain = value.rsplit("@", 1)[-1].strip().lower()
    return domain == "example.invalid" or domain.endswith(".invalid")


def alert_email_content(student):
    """Tạo nội dung riêng cho từng nhóm cảnh báo."""
    name = student["full_name"]
    student_id = student["student_id"]
    course = student["course"]
    absences = student["absence_count"]
    score = student["midterm_score"]
    status = student["overall_status"]

    if status == "Cảnh báo vàng":
        subject = f"[EduAlert] Nhắc nhở chuyên cần - {course}"
        guidance = (
            "Bạn vui lòng trao đổi với giảng viên nếu có khó khăn ảnh hưởng đến "
            "việc tham dự lớp và chủ động tham gia đầy đủ các buổi học tiếp theo."
        )
    elif status == "Cảnh báo đỏ":
        subject = f"[EduAlert] Cần lưu ý điều kiện dự thi - {course}"
        guidance = (
            "Số buổi vắng hiện ở ngưỡng cảnh báo đỏ. Bạn cần sớm liên hệ giảng "
            "viên để xác minh chuyên cần và được hướng dẫn về điều kiện dự thi."
        )
    elif status == "Nguy cơ học lại":
        subject = f"[EduAlert] Trao đổi kết quả giữa kỳ - {course}"
        guidance = (
            "Bạn nên liên hệ giảng viên để xem lại nội dung giữa kỳ, xác định "
            "phần kiến thức cần củng cố và thống nhất kế hoạch học tập."
        )
    elif status == "Nguy cơ cấm thi":
        subject = f"[EduAlert] Cần trao đổi về kết quả học phần - {course}"
        guidance = (
            "Bạn vui lòng sớm liên hệ giảng viên để trao đổi về điểm giữa kỳ, "
            "các yêu cầu đánh giá và kế hoạch học tập phù hợp."
        )
    elif status == "Cảnh báo nghiêm trọng":
        subject = f"[EduAlert] Cần liên hệ giảng viên sớm - {course}"
        guidance = (
            "Bạn vui lòng sớm liên hệ giảng viên để cùng trao đổi về chuyên cần "
            "và kết quả giữa kỳ, xác minh thông tin và thống nhất hướng hỗ trợ."
        )
    else:
        raise ValueError("Không gửi cảnh báo cho sinh viên thuộc nhóm an toàn.")

    body = (
        f"Chào {name},\n\n"
        "EduAlert gửi thông tin hỗ trợ sớm về tình hình học tập của bạn.\n\n"
        f"Mã sinh viên: {student_id}\n"
        f"Học phần: {course}\n"
        f"Số lần vắng học: {absences}\n"
        f"Điểm giữa kỳ: {score:g}/10\n"
        f"Mức cảnh báo: {status}\n\n"
        f"{guidance}\n\n"
        "Các ngưỡng cảnh báo chỉ nhằm gợi ý trao đổi và hỗ trợ sớm, không phải "
        "kết luận chính thức về năng lực hoặc hoàn cảnh của sinh viên. Nếu "
        "thông tin chưa chính xác, vui lòng phản hồi giảng viên phụ trách.\n\n"
        "Trân trọng,\n"
        "Giảng viên phụ trách học phần"
    )
    return subject, body


def send_alert_messages(
    recipients,
    sender_email,
    app_password,
    smtp_host,
    smtp_port,
    smtp_factory=smtplib.SMTP,
    delay_seconds=0,
    sleep=time.sleep,
):
    """Gửi hàng loạt qua STARTTLS theo quy trình SMTP hiện có của Streamlit."""
    results = []
    with smtp_connection(
        smtp_host,
        smtp_port,
        sender_email,
        app_password,
        smtp_factory=smtp_factory,
    ) as server:
        for index, student in enumerate(recipients):
            subject, body = alert_email_content(student)
            recipient_key = student.get("recipient_key") or json.dumps(
                [
                    student["student_id"],
                    student["course"],
                    student["email"],
                ],
                ensure_ascii=False,
                separators=(",", ":"),
            )
            message = EmailMessage()
            message["Subject"] = subject
            message["From"] = sender_email
            message["To"] = student["email"]
            message.set_content(body)

            try:
                refused = server.send_message(message)
                if refused:
                    results.append(
                        {
                            "student_id": student["student_id"],
                            "recipient_key": recipient_key,
                            "status": "failed",
                            "reason": f"Máy chủ từ chối người nhận: {refused}",
                            "subject": subject,
                            "body": body,
                            "sent_at": datetime.now(timezone.utc).isoformat(),
                        }
                    )
                else:
                    results.append(
                        {
                            "student_id": student["student_id"],
                            "recipient_key": recipient_key,
                            "status": "sent",
                            "reason": "",
                            "subject": subject,
                            "body": body,
                            "sent_at": datetime.now(timezone.utc).isoformat(),
                        }
                    )
            except smtplib.SMTPRecipientsRefused as error:
                results.append(
                    {
                        "student_id": student["student_id"],
                        "recipient_key": recipient_key,
                        "status": "failed",
                        "reason": f"Máy chủ từ chối người nhận: {error}",
                        "subject": subject,
                        "body": body,
                        "sent_at": datetime.now(timezone.utc).isoformat(),
                    }
                )
            except (smtplib.SMTPException, OSError) as error:
                results.append(
                    {
                        "student_id": student["student_id"],
                        "recipient_key": recipient_key,
                        "status": "failed",
                        "reason": f"Lỗi SMTP khi gửi thư: {error}",
                        "subject": subject,
                        "body": body,
                        "sent_at": datetime.now(timezone.utc).isoformat(),
                    }
                )

            if index + 1 < len(recipients) and delay_seconds:
                sleep(delay_seconds)

    return results
