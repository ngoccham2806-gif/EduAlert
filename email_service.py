import json
import re
import smtplib
import ssl
import time
from datetime import datetime, timezone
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
    """Tạo tiêu đề và nội dung email riêng cho từng mức cảnh báo."""
    name = str(student["full_name"]).strip()
    student_id = str(student["student_id"]).strip()
    course = str(student["course"]).strip()
    absences = student["absence_count"]
    score = student["midterm_score"]
    status = student["overall_status"]

    try:
        absence_text = f"{int(absences)} buổi"
    except (TypeError, ValueError, OverflowError):
        absence_text = "chưa có dữ liệu"

    try:
        score_text = f"{float(score):.1f}/10"
    except (TypeError, ValueError, OverflowError):
        score_text = "chưa có dữ liệu"

    if status == "Cảnh báo vàng":
        subject = f"[EduAlert] Nhắc nhở chuyên cần - {course}"
        assessment = (
            "Số buổi vắng hiện là 2 buổi, nằm trong ngưỡng cảnh báo vàng. "
            "Hệ thống ghi nhận dấu hiệu chuyên cần cần được theo dõi thêm."
        )
        guidance = (
            "Sinh viên cần chủ động tham dự đầy đủ các buổi học tiếp theo, hoàn thành "
            "nhiệm vụ học tập và trao đổi với giảng viên nếu có khó khăn ảnh hưởng "
            "đến việc tham dự."
        )
    elif status == "Cảnh báo đỏ":
        subject = f"[EduAlert] Cảnh báo nguy cơ không đủ điều kiện dự thi - {course}"
        assessment = (
            "Số buổi vắng từ 3 buổi trở lên đang nằm trong ngưỡng cảnh báo đỏ. "
            "Cần lưu ý khả năng không đáp ứng yêu cầu chuyên cần hoặc điều kiện dự thi."
        )
        guidance = (
            "Sinh viên vui lòng liên hệ giảng viên sớm để đối chiếu chuyên cần, cập nhật "
            "thông tin chính xác và tìm hướng hỗ trợ phù hợp."
        )
    elif status == "Nguy cơ học lại":
        subject = f"[EduAlert] Cảnh báo nguy cơ học lại - {course}"
        assessment = (
            "Điểm giữa kỳ dưới 3.0 cho thấy có nguy cơ không đạt học phần. Sinh viên "
            "cần lưu ý khả năng phải thi lại hoặc học lại theo quy định của cơ sở đào tạo."
        )
        guidance = (
            "Sinh viên nên liên hệ giảng viên để xem lại kết quả, bổ sung kiến thức còn "
            "hạn chế và xây dựng kế hoạch ôn tập cụ thể."
        )
    elif status == "Nguy cơ cấm thi":
        subject = f"[EduAlert] Cảnh báo nguy cơ cấm thi - {course}"
        assessment = (
            "Điểm giữa kỳ trong khoảng từ 3.0 đến dưới 5.0 cho thấy có nguy cơ chưa đáp "
            "ứng yêu cầu học tập hoặc điều kiện dự thi. Hãy coi đây là tín hiệu hỗ trợ sớm."
        )
        guidance = (
            "Sinh viên cần chủ động trao đổi với giảng viên để xác nhận thông tin, trao đổi "
            "về yêu cầu đánh giá và cải thiện kết quả trong giai đoạn còn lại."
        )
    elif status == "Cảnh báo nghiêm trọng":
        subject = f"[EduAlert] Cảnh báo nghiêm trọng chuyên cần và kết quả học tập - {course}"
        assessment = (
            "Sinh viên đồng thời có dấu hiệu vắng nhiều và điểm giữa kỳ dưới 5.0. Hệ thống "
            "ghi nhận nguy cơ nghiêm trọng về chuyên cần cũng như kết quả học tập."
        )
        guidance = (
            "Sinh viên nên liên hệ giảng viên ngay để kiểm tra dữ liệu, xác định khó khăn "
            "đang gặp và thống nhất kế hoạch hỗ trợ, bổ sung kiến thức và cải thiện chuyên cần."
        )
    else:
        raise ValueError("Không gửi cảnh báo cho sinh viên thuộc nhóm An toàn.")

    body = (
        f"Kính gửi sinh viên {name},\n\n"
        "EduAlert gửi thông tin cảnh báo sớm để hỗ trợ bạn theo dõi tình hình học tập.\n\n"
        f"Mã sinh viên: {student_id}\n"
        f"Tên học phần: {course}\n"
        f"Số buổi vắng: {absence_text}\n"
        f"Điểm giữa kỳ: {score_text}\n"
        f"Mức cảnh báo: {status}\n\n"
        f"Đánh giá nguy cơ:\n{assessment}\n\n"
        f"Khuyến nghị:\n{guidance}\n\n"
        "Đây là cảnh báo hỗ trợ sớm dựa trên dữ liệu hiện có, không phải kết luận chính thức "
        "về cấm thi, thi lại, học lại hoặc kết quả học phần. Nếu thông tin chưa chính xác, "
        "vui lòng phản hồi giảng viên phụ trách để được kiểm tra và hỗ trợ.\n\n"
        "Trân trọng,\n"
        "Hệ thống EduAlert"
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
