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
from html import escape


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


def _safe_text(value, fallback="chưa có dữ liệu"):
    text = str(value).strip() if value is not None else ""
    return text or fallback


def _safe_number(value, suffix=""):
    try:
        if isinstance(value, float) and value.is_integer():
            return f"{int(value)}{suffix}"
        return f"{float(value):.1f}{suffix}"
    except (TypeError, ValueError, OverflowError):
        return "chưa có dữ liệu"



def _build_alert_email_content(student):
    """Tạo email theo đúng ba trường hợp cảnh báo cần gửi."""

    name = _safe_text(student.get("full_name"), "Sinh viên")
    student_id = _safe_text(student.get("student_id"))
    course = _safe_text(student.get("course"))
    absences = _safe_number(student.get("absence_count"), " buổi")
    score = _safe_number(student.get("midterm_score"), "/10")

    attendance_status = str(
        student.get("attendance_status", "")
    ).strip()

    score_status = str(
        student.get("score_status", "")
    ).strip()

    attendance_risk = attendance_status == "Cảnh báo đỏ"
    retake_risk = score_status == "Nguy cơ học lại"

    # Không gửi email cho sinh viên không thuộc ba trường hợp cảnh báo.
    if not attendance_risk and not retake_risk:
        raise ValueError(
            "Sinh viên không thuộc diện nhận email cảnh báo."
        )

    if attendance_risk and retake_risk:
        subject = (
            "[EduAlert] Cảnh báo nghiêm trọng về tình trạng học tập"
        )

        assessment = (
            f"Sinh viên đang đồng thời gặp hai nguy cơ: "
            f"(1) Vắng học {absences}, từ 3 buổi trở lên, "
            f"có nguy cơ không đủ điều kiện dự thi do chuyên cần; "
            f"(2) Điểm giữa kỳ hiện tại là {score}, "
            f"thấp hơn 3/10, thuộc ngưỡng nguy cơ phải học lại học phần."
        )

        guidance = (
            "Sinh viên cần sớm liên hệ giảng viên phụ trách học phần "
            "để đối chiếu dữ liệu chuyên cần, tìm hiểu nguyên nhân "
            "kết quả học tập chưa đạt yêu cầu và thống nhất kế hoạch "
            "cải thiện tình hình."
        )

    elif attendance_risk:
        subject = (
            "[EduAlert] Cảnh báo nguy cơ không đủ điều kiện dự thi"
        )

        assessment = (
            f"Sinh viên đã vắng học {absences}, từ 3 buổi trở lên. "
            "Theo ngưỡng phân tích của EduAlert, tình trạng chuyên cần "
            "này thuộc diện cảnh báo nguy cơ không đủ điều kiện dự thi."
        )

        guidance = (
            "Sinh viên nên chủ động liên hệ giảng viên để kiểm tra "
            "số buổi vắng, trao đổi về nguyên nhân và tham gia đầy đủ "
            "các buổi học tiếp theo."
        )

    else:
        subject = (
            "[EduAlert] Cảnh báo nguy cơ phải học lại học phần"
        )

        assessment = (
            f"Điểm giữa kỳ hiện tại của sinh viên là {score}, "
            "thấp hơn 3/10. Theo ngưỡng phân tích của EduAlert, "
            "kết quả này thuộc diện nguy cơ phải học lại học phần."
        )

        guidance = (
            "Sinh viên nên chủ động liên hệ giảng viên để xác định "
            "những nội dung còn hạn chế, xây dựng kế hoạch ôn tập "
            "và cải thiện kết quả trong thời gian còn lại."
        )

    body = (
        f"Kính gửi sinh viên {name},\n\n"
        "EduAlert gửi email cảnh báo sớm nhằm hỗ trợ sinh viên "
        "theo dõi tình hình học tập.\n\n"
        f"Mã sinh viên: {student_id}\n"
        f"Họ và tên: {name}\n"
        f"Tên học phần: {course}\n"
        f"Số buổi vắng hiện tại: {absences}\n"
        f"Điểm giữa kỳ: {score}\n\n"
        f"NỘI DUNG CẢNH BÁO:\n{assessment}\n\n"
        f"KHUYẾN NGHỊ:\n{guidance}\n\n"
        "Lưu ý: Đây là cảnh báo hỗ trợ sớm dựa trên dữ liệu hiện có, "
        "không phải kết luận chính thức về việc cấm thi, học lại "
        "hoặc kết quả học phần. Quyết định chính thức phụ thuộc "
        "vào quy chế nhà trường và dữ liệu được xác minh đầy đủ.\n\n"
        "Trân trọng,\n"
        "Hệ thống EduAlert"
    )

    safe_name = escape(name)
    safe_id = escape(student_id)
    safe_course = escape(course)
    safe_absences = escape(absences)
    safe_score = escape(score)
    safe_assessment = escape(assessment)
    safe_guidance = escape(guidance)

    html = f"""
    <!doctype html>
    <html lang="vi">
    <head>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
    </head>
    <body style="
        margin:0;
        padding:20px;
        background:#F4F6FA;
        font-family:'Segoe UI',Arial,sans-serif;
        color:#202B3C;
    ">
        <table role="presentation" width="100%"
               cellspacing="0" cellpadding="0">
            <tr>
                <td align="center">
                    <table role="presentation" width="620"
                           cellspacing="0" cellpadding="0"
                           style="
                               max-width:620px;
                               width:100%;
                               background:#FFFFFF;
                               border-radius:12px;
                               overflow:hidden;
                               border:1px solid #E4E9F0;
                           ">
                        <tr>
                            <td style="
                                background:#173750;
                                padding:22px 26px;
                                color:#FFFFFF;
                                font-size:21px;
                                font-weight:700;
                            ">
                                EduAlert
                            </td>
                        </tr>
                        <tr>
                            <td style="padding:26px;">
                                <p>Kính gửi sinh viên
                                    <strong>{safe_name}</strong>,
                                </p>

                                <p>
                                    EduAlert gửi email cảnh báo sớm
                                    nhằm hỗ trợ bạn theo dõi tình hình
                                    học tập.
                                </p>

                                <table role="presentation" width="100%"
                                       cellspacing="0" cellpadding="9"
                                       style="
                                           margin:18px 0;
                                           background:#F8FAFC;
                                           border:1px solid #E4E9F0;
                                           border-radius:8px;
                                       ">
                                    <tr>
                                        <td>Mã sinh viên</td>
                                        <td><strong>{safe_id}</strong></td>
                                    </tr>
                                    <tr>
                                        <td>Họ và tên</td>
                                        <td><strong>{safe_name}</strong></td>
                                    </tr>
                                    <tr>
                                        <td>Học phần</td>
                                        <td><strong>{safe_course}</strong></td>
                                    </tr>
                                    <tr>
                                        <td>Số buổi vắng</td>
                                        <td><strong>{safe_absences}</strong></td>
                                    </tr>
                                    <tr>
                                        <td>Điểm giữa kỳ</td>
                                        <td><strong>{safe_score}</strong></td>
                                    </tr>
                                </table>

                                <h3 style="font-size:16px;">
                                    Nội dung cảnh báo
                                </h3>
                                <p style="line-height:1.7;">
                                    {safe_assessment}
                                </p>

                                <h3 style="font-size:16px;">
                                    Khuyến nghị
                                </h3>
                                <p style="line-height:1.7;">
                                    {safe_guidance}
                                </p>

                                <p style="
                                    padding:13px;
                                    border-radius:8px;
                                    background:#FFF8E9;
                                    color:#80622D;
                                    line-height:1.6;
                                    font-size:13px;
                                ">
                                    Đây là cảnh báo hỗ trợ sớm, không
                                    phải kết luận chính thức về cấm thi,
                                    học lại hoặc kết quả học phần.
                                    Quyết định chính thức phụ thuộc vào
                                    quy chế nhà trường và dữ liệu xác minh.
                                </p>

                                <p style="margin-top:22px;">
                                    Trân trọng,<br>
                                    <strong>Hệ thống EduAlert</strong>
                                </p>
                            </td>
                        </tr>
                    </table>
                </td>
            </tr>
        </table>
    </body>
    </html>
    """

    return subject, body, html



def alert_email_content(student):
    """API hai giá trị dùng cho xem trước và các phần hiện có."""
    subject, body, _ = _build_alert_email_content(student)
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
            subject, body, html = _build_alert_email_content(student)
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
            message.add_alternative(html, subtype="html")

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
