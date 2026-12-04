import streamlit as st
import pandas as pd
import plotly.express as px
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
import time

st.set_page_config(
    page_title="Hệ Thống Cảnh Báo Nguy Cơ Học Tập",
    page_icon="🎓",
    layout="wide"
)

st.title("🎓 Hệ Thống Cảnh Báo Nguy Cơ Học Tập & Tự Động Gửi Email")
st.markdown("---")

DEFAULT_STUDENTS = [
    {"mssv": "SV001", "ho_ten": "Nguyễn Văn An", "email": "an.nv@student.edu.vn", "lop": "Python_K15_01", "vangs": 0,
     "diem": 8.5},
    {"mssv": "SV002", "ho_ten": "Trần Thị Bình", "email": "binh.tt@student.edu.vn", "lop": "Python_K15_01", "vangs": 3,
     "diem": 2.5},
    {"mssv": "SV003", "ho_ten": "Lê Hoàng Cường", "email": "cuong.lh@student.edu.vn", "lop": "Python_K15_01",
     "vangs": 1, "diem": 6.0},
    {"mssv": "SV004", "ho_ten": "Phạm Minh Đức", "email": "duc.pm@student.edu.vn", "lop": "Python_K15_01", "vangs": 2,
     "diem": 4.5},
    {"mssv": "SV005", "ho_ten": "Hoàng Thị Em", "email": "em.ht@student.edu.vn", "lop": "Python_K15_01", "vangs": 0,
     "diem": 9.0},
    {"mssv": "SV006", "ho_ten": "Vũ Quốc Phương", "email": "phuong.vq@student.edu.vn", "lop": "Python_K15_01",
     "vangs": 4, "diem": 7.0},
    {"mssv": "SV007", "ho_ten": "Đặng Tiến Giang", "email": "giang.dt@student.edu.vn", "lop": "Python_K15_01",
     "vangs": 0, "diem": 3.5},
    {"mssv": "SV008", "ho_ten": "Bùi Thiện Hải", "email": "hai.bt@student.edu.vn", "lop": "Python_K15_01", "vangs": 1,
     "diem": 7.5},
    {"mssv": "SV009", "ho_ten": "Đỗ Quang Hùng", "email": "hung.dq@student.edu.vn", "lop": "Python_K15_01", "vangs": 3,
     "diem": 5.5},
    {"mssv": "SV010", "ho_ten": "Ngô Văn Khoa", "email": "khoa.nv@student.edu.vn", "lop": "Python_K15_01", "vangs": 0,
     "diem": 8.0},
    {"mssv": "SV011", "ho_ten": "Dương Thị Thu Lâm", "email": "lam.dt@student.edu.vn", "lop": "Python_K15_01",
     "vangs": 2, "diem": 3.8},
    {"mssv": "SV012", "ho_ten": "Lý Văn Mạnh", "email": "manh.lv@student.edu.vn", "lop": "Python_K15_01", "vangs": 5,
     "diem": 2.0},
    {"mssv": "SV013", "ho_ten": "Mai Thị Nguyệt", "email": "nguyet.mt@student.edu.vn", "lop": "Python_K15_01",
     "vangs": 0, "diem": 9.5},
    {"mssv": "SV014", "ho_ten": "Phan Thanh Nam", "email": "nam.pt@student.edu.vn", "lop": "Python_K15_01", "vangs": 1,
     "diem": 6.5},
    {"mssv": "SV015", "ho_ten": "Nguyễn Thị Oanh", "email": "oanh.nt@student.edu.vn", "lop": "Python_K15_01",
     "vangs": 2, "diem": 4.0},
    {"mssv": "SV016", "ho_ten": "Trịnh Quốc Phúc", "email": "phuc.tq@student.edu.vn", "lop": "Python_K15_02",
     "vangs": 0, "diem": 7.0},
    {"mssv": "SV017", "ho_ten": "Võ Tấn Quân", "email": "quan.vt@student.edu.vn", "lop": "Python_K15_02", "vangs": 3,
     "diem": 4.0},
    {"mssv": "SV018", "ho_ten": "Nguyễn Văn Sơn", "email": "son.nv@student.edu.vn", "lop": "Python_K15_02", "vangs": 1,
     "diem": 8.0},
    {"mssv": "SV019", "ho_ten": "Trần Ngọc Tâm", "email": "tam.tn@student.edu.vn", "lop": "Python_K15_02", "vangs": 0,
     "diem": 5.0},
    {"mssv": "SV020", "ho_ten": "Lê Thị Uyên", "email": "uyen.lt@student.edu.vn", "lop": "Python_K15_02", "vangs": 2,
     "diem": 6.0},
    {"mssv": "SV021", "ho_ten": "Phạm Hoàng Việt", "email": "viet.ph@student.edu.vn", "lop": "Python_K15_02",
     "vangs": 4, "diem": 1.5},
    {"mssv": "SV022", "ho_ten": "Đinh Văn Xuân", "email": "xuan.dv@student.edu.vn", "lop": "Python_K15_02", "vangs": 0,
     "diem": 7.5},
    {"mssv": "SV023", "ho_ten": "Hoàng Như Ý", "email": "y.hn@student.edu.vn", "lop": "Python_K15_02", "vangs": 1,
     "diem": 8.5},
    {"mssv": "SV024", "ho_ten": "Bùi Phương Anh", "email": "anh.bp@student.edu.vn", "lop": "Python_K15_02", "vangs": 0,
     "diem": 4.5},
    {"mssv": "SV025", "ho_ten": "Đỗ Bảo Chi", "email": "chi.db@student.edu.vn", "lop": "Python_K15_02", "vangs": 3,
     "diem": 8.0},
    {"mssv": "SV026", "ho_ten": "Vũ Thành Danh", "email": "danh.vt@student.edu.vn", "lop": "Python_K15_02", "vangs": 1,
     "diem": 5.5},
    {"mssv": "SV027", "ho_ten": "Đặng Hoài Giang", "email": "giang.dh@student.edu.vn", "lop": "Python_K15_02",
     "vangs": 2, "diem": 3.2},
    {"mssv": "SV028", "ho_ten": "Nguyễn Hương Giang", "email": "giang.nh@student.edu.vn", "lop": "Python_K15_02",
     "vangs": 0, "diem": 9.0},
    {"mssv": "SV029", "ho_ten": "Trịnh Văn Khánh", "email": "khanh.tv@student.edu.vn", "lop": "Python_K15_02",
     "vangs": 0, "diem": 2.8},
    {"mssv": "SV030", "ho_ten": "Mai Đức Long", "email": "long.md@student.edu.vn", "lop": "Python_K15_02", "vangs": 1,
     "diem": 6.8},
    {"mssv": "SV031", "ho_ten": "Nguyễn Ngọc Châm", "email": "ngoccham2806@gmail.com", "lop": "Python_K15_02",
     "vangs": 2, "diem": 2.7},
    {"mssv": "SV032", "ho_ten": "Trần Khánh Linh", "email": "linhkt080807@gmail.com", "lop": "Python_K15_02",
     "vangs": 3, "diem": 5.0},
    {"mssv": "SV039", "ho_ten": "Lê Minh Đức", "email": "duc.lm@student.edu.vn", "lop": "Python_K15_02", "vangs": 1,
     "diem": 9.0}
]


def classify_student(row):
    vangs = row['vangs']
    diem = row['diem']

    if vangs >= 3 or diem < 3.0:
        ly_do = []
        if vangs >= 3: ly_do.append(f"Vắng {vangs}/15 buổi (Nguy cơ cấm thi)")
        if diem < 3.0: ly_do.append(f"Điểm giữa kỳ thấp ({diem}/10)")
        return pd.Series(["🔴 Cảnh báo Đỏ", " & ".join(ly_do), "Đỏ"])
    elif vangs == 2 or (3.0 <= diem < 5.0):
        if vangs == 2 and diem < 5.0:
            ghi_chu = f"Vắng 2 buổi & Điểm thành phần chưa cao ({diem})"
        elif vangs == 2:
            ghi_chu = "Vắng 2 buổi (Cần lưu ý chuyên cần)"
        else:
            ghi_chu = f"Điểm giữa kỳ thấp ({diem}), cần tăng điểm thi cuối kỳ"
        return pd.Series(["🟡 Cảnh báo Vàng", ghi_chu, "Vàng"])
    else:
        return pd.Series(["🟢 An toàn", "Đạt yêu cầu học tập", "An toàn"])


def load_data(uploaded_file):
    if uploaded_file is not None:
        try:
            if uploaded_file.name.endswith('.xlsx'):
                df = pd.read_excel(uploaded_file)
            else:
                df = pd.read_csv(uploaded_file)
            df.columns = [c.lower().strip() for c in df.columns]
            column_map = {
                'stt': 'stt', 'mssv': 'mssv', 'họ và tên': 'ho_ten', 'tên': 'ho_ten',
                'email': 'email', 'lớp học phần': 'lop', 'lớp': 'lop',
                'số buổi vắng': 'vangs', 'vắng': 'vangs',
                'điểm giữa kỳ': 'diem', 'điểm': 'diem'
            }
            df = df.rename(columns=column_map)
        except Exception as e:
            st.error(f"Lỗi đọc file: {e}")
            df = pd.DataFrame(DEFAULT_STUDENTS)
    else:
        df = pd.DataFrame(DEFAULT_STUDENTS)

    df[['canh_bao', 'ghi_chu', 'level']] = df.apply(classify_student, axis=1)
    return df


st.sidebar.header("⚙️ Cấu hình Gmail SMTP")

# <<< ĐIỀN EMAIL GMAIL CỦA BẠN VÀO ĐÂY (HOẶC NHẬP TRÊN GIAO DIỆN WEB) >>>
sender_email = st.sidebar.text_input("Email người gửi (Gmail):", value="email_giang_vien@gmail.com")

# <<< ĐIỀN MẬT KHẨU ỨNG DỤNG APP PASSWORD 16 KÝ TỰ VÀO ĐÂY (HOẶC NHẬP TRÊN GIAO DIỆN WEB) >>>
sender_password = st.sidebar.text_input("Mật khẩu ứng dụng (16 ký tự):", type="password")

# <<< ĐIỀN THÔNG TIN MÁY CHỦ SMTP NẾU DÙNG DỊCH VỤ KHÁC GMAIL >>>
smtp_server = st.sidebar.text_input("Máy chủ SMTP:", value="smtp.gmail.com")
smtp_port = st.sidebar.number_input("Cổng SMTP:", value=587)

delay_seconds = st.sidebar.slider("Thời gian hoãn giữa các mail (giây):", 0.5, 5.0, 1.5)
dry_run = st.sidebar.checkbox("🧪 Chế độ chạy thử nghiệm (Dry-run)", value=True)

st.header("📂 Nạp Dữ Liệu Sinh Viên")
uploaded_file = st.file_uploader("Tải lên file dữ liệu sinh viên (.xlsx hoặc .csv):", type=["xlsx", "csv"])

df = load_data(uploaded_file)

col1, col2, col3, col4 = st.columns(4)
total_sv = len(df)
red_count = len(df[df['level'] == 'Đỏ'])
yellow_count = len(df[df['level'] == 'Vàng'])
safe_count = len(df[df['level'] == 'An toàn'])

col1.metric("Tổng Số Sinh Viên", total_sv)
col2.metric("🔴 Cảnh Báo Đỏ", red_count, delta=f"{red_count / total_sv * 100:.1f}%", delta_color="inverse")
col3.metric("🟡 Cảnh Báo Vàng", yellow_count, delta=f"{yellow_count / total_sv * 100:.1f}%", delta_color="off")
col4.metric("🟢 An Toàn", safe_count, delta_color="normal")

st.markdown("---")

c1, c2 = st.columns(2)

with c1:
    st.subheader("📊 Biểu Đồ Phân Bổ Mức Độ Nguy Cơ")
    fig = px.pie(
        df,
        names='canh_bao',
        color='canh_bao',
        color_discrete_map={
            '🔴 Cảnh báo Đỏ': '#FF4B4B',
            '🟡 Cảnh báo Vàng': '#FFAA00',
            '🟢 An toàn': '#00CC96'
        },
        hole=0.4
    )
    st.plotly_chart(fig, use_container_width=True)

with c2:
    st.subheader("🎯 Thống Kê Theo Lớp Học Phần")
    if 'lop' in df.columns:
        fig_bar = px.histogram(
            df,
            x='lop',
            color='canh_bao',
            barmode='group',
            color_discrete_map={
                '🔴 Cảnh báo Đỏ': '#FF4B4B',
                '🟡 Cảnh báo Vàng': '#FFAA00',
                '🟢 An toàn': '#00CC96'
            }
        )
        st.plotly_chart(fig_bar, use_container_width=True)

st.markdown("---")

st.subheader("📋 Danh Sách Phân Loại Sinh Viên")

filter_col1, filter_col2 = st.columns(2)
with filter_col1:
    selected_level = st.multiselect(
        "Lọc theo mức độ cảnh báo:",
        options=["🔴 Cảnh báo Đỏ", "🟡 Cảnh báo Vàng", "🟢 An toàn"],
        default=["🔴 Cảnh báo Đỏ", "🟡 Cảnh báo Vàng", "🟢 An toàn"]
    )
with filter_col2:
    if 'lop' in df.columns:
        all_lops = list(df['lop'].unique())
        selected_lops = st.multiselect("Lọc theo lớp học phần:", options=all_lops, default=all_lops)
    else:
        selected_lops = []

filtered_df = df[df['canh_bao'].isin(selected_level)]
if selected_lops and 'lop' in df.columns:
    filtered_df = filtered_df[filtered_df['lop'].isin(selected_lops)]


def highlight_risk(val):
    if 'Đỏ' in str(val):
        return 'background-color: #FFD2D2; color: #900C3F; font-weight: bold;'
    elif 'Vàng' in str(val):
        return 'background-color: #FFF2CC; color: #B7950B; font-weight: bold;'
    elif 'An toàn' in str(val):
        return 'background-color: #D4EFDF; color: #196F3D;'
    return ''


st.dataframe(
    filtered_df.style.map(highlight_risk, subset=['canh_bao']),
    use_container_width=True,
    height=400
)

st.markdown("---")

st.subheader("✉️ Thực Thi Tự Động Gửi Email Cảnh Báo")

target_students = df[df['level'].isin(['Đỏ', 'Vàng'])]
st.info(
    f"Hiện có **{len(target_students)} sinh viên** nằm trong diện cần phát hành email cảnh báo ({len(df[df['level'] == 'Đỏ'])} Cảnh báo Đỏ & {len(df[df['level'] == 'Vàng'])} Cảnh báo Vàng).")

if st.button("🚀 BẮT ĐẦU GỬI EMAIL CẢNH BÁO", type="primary"):
    if not dry_run and (not sender_email or not sender_password):
        st.error("❌ Vui lòng nhập đầy đủ Email người gửi và Mật khẩu ứng dụng trong Sidebar trước khi gửi email thật!")
    else:
        progress_bar = st.progress(0)
        status_text = st.empty()
        log_container = st.container()

        success_count = 0
        failed_count = 0

        server = None
        if not dry_run:
            try:
                status_text.text("📡 Đang kết nối tới máy chủ SMTP...")
                server = smtplib.SMTP(smtp_server, smtp_port, timeout=10)
                server.starttls()
                server.login(sender_email, sender_password)
                st.success("✅ Kết nối máy chủ Gmail SMTP thành công!")
            except Exception as e:
                st.error(f"❌ Kết nối SMTP thất bại: {e}")
                server = None

        for idx, (_, sv) in enumerate(target_students.iterrows()):
            pct = (idx + 1) / len(target_students)
            progress_bar.progress(pct)
            status_text.text(f"Đang xử lý ({idx + 1}/{len(target_students)}): {sv['ho_ten']} ({sv['email']})...")

            # <<< CÓ THỂ CHỈNH SỬA TIÊU ĐỀ & NỘI DUNG EMAIL CẢNH BÁO ĐỎ TẠI ĐÂY >>>
            if sv['level'] == 'Đỏ':
                subject = f"[KHẨN CẤP] Cảnh báo nguy cơ cấm thi / học lại môn Nhập môn Lập trình Python"
                body = f"""Kính gửi sinh viên {sv['ho_ten']} (MSSV: {sv['mssv']}),

Ban giảng huấn môn Nhập môn Lập trình Python thông báo: Hiện tại tình hình học tập của bạn đang ở mức 🔴 CẢNH BẢO ĐỎ với thông tin chi tiết:
- Số buổi nghỉ học: {sv['vangs']}/15 buổi
- Điểm kiểm tra giữa kỳ: {sv['diem']}/10
- Lý do chính: {sv['ghi_chu']}

Đề nghị bạn khẩn trương liên hệ với Giảng viên phụ trách để phản hồi và nhận hướng dẫn xử lý.

Trân trọng,
Ban giảng huấn môn học"""
            # <<< CÓ THỂ CHỈNH SỬA TIÊU ĐỀ & NỘI DUNG EMAIL CẢNH BÁO VÀNG TẠI ĐÂY >>>
            else:
                subject = f"[THÔNG BÁO HỌC TẬP] Nhắc nhở chuyên cần môn Nhập môn Lập trình Python"
                body = f"""Kính gửi sinh viên {sv['ho_ten']} (MSSV: {sv['mssv']}),

Ban giảng huấn môn Nhập môn Lập trình Python gửi thông báo nhắc nhở: Tình hình học tập của bạn đang ở mức 🟡 CẢNH BẢO VÀNG với thông tin chi tiết:
- Số buổi nghỉ học: {sv['vangs']}/15 buổi
- Điểm kiểm tra giữa kỳ: {sv['diem']}/10
- Ghi chú: {sv['ghi_chu']}

Nhắc nhở bạn chú ý tham gia đầy đủ các buổi học còn lại và ôn tập kỹ cho bài thi cuối kỳ.

Trân trọng,
Giảng viên phụ trách"""

            if dry_run:
                time.sleep(0.1)
                log_container.write(
                    f"🧪 [DRY-RUN] Đã lập lịch gửi mail tới: **{sv['ho_ten']}** (`{sv['email']}`) - {sv['canh_bao']}")
                success_count += 1
            else:
                if server:
                    try:
                        msg = MIMEMultipart()
                        msg['From'] = sender_email
                        msg['To'] = sv['email']
                        msg['Subject'] = subject
                        msg.attach(MIMEText(body, 'plain', 'utf-8'))

                        server.send_message(msg)
                        log_container.write(
                            f"✅ [SUCCESS] Đã gửi mail thành công tới: **{sv['ho_ten']}** (`{sv['email']}`)")
                        success_count += 1
                        time.sleep(delay_seconds)
                    except Exception as err:
                        log_container.write(
                            f"❌ [FAILED] Gửi thất bại tới: **{sv['ho_ten']}** ({sv['email']}) - Lỗi: {err}")
                        failed_count += 1
                else:
                    log_container.write(f"❌ [SKIPPED] Bỏ qua {sv['ho_ten']} do không có kết nối SMTP.")
                    failed_count += 1

        if server:
            try:
                server.quit()
            except:
                pass

        status_text.text("🎉 Hoàn tất tiến trình gửi email!")
        st.balloons()
        st.success(f"Kết quả: Đã xử lý {success_count} thành công, {failed_count} thất bại.")
