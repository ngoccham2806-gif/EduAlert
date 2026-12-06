# EduAlert

EduAlert là ứng dụng web dùng Flask dành cho giảng viên để hỗ trợ theo dõi nguy cơ học tập dựa trên số lần vắng học và điểm thi giữa kỳ. Chương trình đọc dữ liệu Excel, kiểm tra dữ liệu đầu vào, phân loại mức độ cần quan tâm và hỗ trợ xem trước, xuất danh sách hoặc gửi email cảnh báo cho sinh viên.

> Đây là công cụ hỗ trợ dự báo và theo dõi. **Nguy cơ cấm thi hoặc nguy cơ học lại không đồng nghĩa với kết luận cấm thi/học lại chính thức**. Quyết định chính thức phải dựa trên quy chế của cơ sở đào tạo, dữ liệu xác minh đầy đủ và thẩm quyền của bộ phận phụ trách.

## 1. Giới thiệu chương trình và bài toán cần giải quyết

Trong quá trình học tập, sinh viên có thể gặp khó khăn về chuyên cần hoặc kết quả giữa kỳ. Việc theo dõi thủ công trên nhiều bảng Excel, đánh giá từng sinh viên và liên hệ kịp thời có thể tốn thời gian và dễ bỏ sót trường hợp cần hỗ trợ.

EduAlert giải quyết bài toán bằng cách:

- Tập trung dữ liệu chuyên cần và điểm thi giữa kỳ theo từng học phần;
- Áp dụng các ngưỡng phân loại minh bạch, có thể đối chiếu;
- Hiển thị lý do và gợi ý hỗ trợ cho từng sinh viên;
- Lưu các lần tải dữ liệu và lịch sử gửi email theo tài khoản giảng viên;
- Hỗ trợ gửi email hàng loạt sau khi giảng viên xem trước và xác nhận.

## 2. Mục tiêu và đối tượng sử dụng

### Mục tiêu

- Hỗ trợ giảng viên phát hiện sớm sinh viên cần trao đổi hoặc hỗ trợ;
- Cung cấp cái nhìn tổng hợp theo từng lần tải hoặc từng học phần;
- Giảm công sức tổng hợp và tìm kiếm trong Excel;
- Lưu lại lịch sử dữ liệu và lịch sử gửi email để kiểm tra;
- Giúp giảng viên chủ động theo dõi kết quả học tập trong chương trình Quản lý giáo dục.

### Đối tượng sử dụng

- Giảng viên phụ trách học phần;
- Cán bộ học vụ hoặc quản lý giáo dục khi được cấp tài khoản sử dụng;
- Sinh viên là người nhận thông tin hỗ trợ cảnh báo qua email.

Ứng dụng hiện phân quyền ở mức tài khoản giảng viên được cấu hình trong môi trường chạy chương trình. Chưa có cơ chế quản trị hệ thống hoàn chỉnh, phân vai trò hành chính hoặc đăng ký tài khoản tự động.

## 3. Các chức năng chính

### Đăng nhập dành cho giảng viên

- Đăng nhập bằng email và mật khẩu được cấu hình qua biến môi trường;
- Hỗ trợ một tài khoản hoặc một danh sách tài khoản;
- Đăng xuất có cơ chế kiểm tra CSRF;
- Dữ liệu tải và lịch sử email được truy vấn theo tài khoản đang đăng nhập;
- Mỗi phiên có chuỗi CSRF riêng và kiểm tra đăng nhập cho các trang quản trị.

### Tải dữ liệu sinh viên bằng Excel

- Nhận file `.xlsx` hoặc `.xlsm`;
- Giới hạn dung lượng 10 MB và tối đa 10.000 dòng dữ liệu trong một sheet;
- Đọc danh sách sheet và tiêu đề cột;
- Tự gợi ý ánh xạ nếu tên cột phù hợp với bí danh đã biết;
- Cho phép giảng viên tự chọn cột cho từng trường;
- Hiển thị lỗi theo dòng khi dữ liệu không hợp lệ;
- Lưu lần tải hợp lệ vào SQLite sau khi xác nhận.

Trường bắt buộc:

1. Mã sinh viên
2. Họ và tên
3. Email sinh viên
4. Tên học phần
5. Số lần vắng học
6. Điểm thi giữa kỳ

Mỗi mã sinh viên không được trùng trong cùng một sheet. Số lần vắng phải là số nguyên không âm. Điểm giữa kỳ phải nằm trong khoảng 0–10.

### Phân tích chuyên cần và điểm thi giữa kỳ

Ứng dụng phân loại độc lập theo hai tiêu chí; các mốc 3 và 5 trong bảng sau được kiểm tra theo điều kiện nghiêm ngặt của code:

| Tiêu chí | Điều kiện | Trạng thái |
|---|---|---|
| Chuyên cần | `0–1` lần vắng | An toàn |
| Chuyên cần | Chính xác `2` lần vắng | Cảnh báo vàng |
| Chuyên cần | Từ `3` lần vắng trở lên | Cảnh báo đỏ |
| Điểm giữa kỳ | `0 ≤ điểm < 3` | Nguy cơ học lại |
| Điểm giữa kỳ | `3 ≤ điểm < 5` | Nguy cơ cấm thi |
| Điểm giữa kỳ | `5 ≤ điểm ≤ 10` | An toàn |

Sau đó, chương trình xếp sinh viên vào **một nhóm tổng hợp duy nhất**:

- Không vi phạm tiêu chí nào: **An toàn**;
- Chỉ vi phạm chuyên cần: **Cảnh báo vàng** hoặc **Cảnh báo đỏ**;
- Chỉ vi phạm điểm: **Nguy cơ học lại** hoặc **Nguy cơ cấm thi**;
- Vi phạm cả chuyên cần lẫn điểm: **Cảnh báo nghiêm trọng**.

Các mức trên là quy tắc minh họa trong mã nguồn để hỗ trợ cảnh báo sớm, không phải kết quả xét cấm thi/học lại chính thức của nhà trường.

### Phát hiện sinh viên cần quan tâm

- Trang Phân tích sinh viên hiển thị toàn bộ kết quả;
- Trang Danh sách cảnh báo chỉ hiển thị sinh viên không thuộc nhóm An toàn;
- Có thể lọc theo mức cảnh báo, học phần, lần tải, mã sinh viên hoặc họ tên;
- Có trang chi tiết cho từng sinh viên;
- Có thể xuất danh sách cảnh báo hiện tại ra file Excel.

### Gửi email cảnh báo theo quy trình xác nhận

- Cấu hình SMTP trong trang Cài đặt tài khoản;
- Xem trước người nhận, mức cảnh báo và nội dung thư;
- Loại sinh viên thuộc nhóm An toàn khỏi danh sách;
- Không gửi đến địa chỉ miền `.invalid`, trong đó có `example.invalid`;
- Giảng viên nhập đợt cảnh báo, chủ động chọn từng người nhận và xác nhận thao tác gửi;
- Gửi qua SMTP bằng STARTTLS;
- Ghi trạng thái gửi thành công hoặc thất bại theo từng sinh viên.

Việc tải hoặc phân tích file Excel **không tự động gửi email**. Chỉ khi giảng viên vào trang xem trước, chọn người nhận và xác nhận gửi thì chương trình mới thực hiện kết nối SMTP và ghi lượt gửi.

Email hiện được tạo riêng cho các mức Cảnh báo vàng, Cảnh báo đỏ, Nguy cơ học lại, Nguy cơ cấm thi và Cảnh báo nghiêm trọng. Nội dung nhấn mạnh việc trao đổi và hỗ trợ; thư không tuyên bố kết luận chính thức.

### Theo dõi lịch sử gửi email

- Lưu lịch sử trong SQLite riêng;
- Ghi trạng thái `sending`, `sent` hoặc `failed`;
- Ghi số lần gửi, người gửi, người nhận, học phần, đợt cảnh báo và lý do thất bại;
- Chống gửi trùng trong cùng tài khoản giảng viên, học phần, đợt cảnh báo và mã sinh viên;
- Cho phép chủ động gửi lại bằng một ô lựa chọn riêng;
- Trang tổng quan thống kê số lượt thành công/thất bại từ lịch sử.

## 4. Quy trình hoạt động của chương trình

1. Giảng viên đăng nhập bằng tài khoản đã cấu hình.
2. Tải file Excel dữ liệu sinh viên.
3. Chọn sheet và ánh xạ sáu cột bắt buộc.
4. Hệ thống kiểm tra trùng mã, email, số lần vắng, điểm giữa kỳ và các trường bắt buộc.
5. Chỉ khi dữ liệu hợp lệ, lần tải được lưu vào SQLite và đưa vào phần xem trước.
6. Giảng viên chọn học phần, lần tải, mức cảnh báo hoặc từ khóa tìm kiếm để xem phân tích.
7. Giảng viên xem chi tiết, xuất danh sách hoặc chuẩn bị gửi email.
8. Cấu hình SMTP, nhập tên đợt cảnh báo và xem trước nội dung thư.
9. Giảng viên chủ động chọn người nhận và xác nhận gửi.
10. Kết quả từng lượt gửi được ghi trong lịch sử và hiển thị tại trang quản trị.

## 5. Công nghệ sử dụng

- Python;
- Flask 3.x để xây dựng ứng dụng web;
- Pandas và OpenPyXL để đọc, kiểm tra và xuất Excel;
- SQLite để lưu lần tải dữ liệu và lịch sử email;
- Jinja2 trong các template HTML;
- CSS và JavaScript cho giao diện;
- SMTP với STARTTLS để gửi email;
- Gunicorn khi triển khai trên Linux/Render;
- Streamlit, Plotly và xlrd hiện có trong `requirements.txt` cho các ứng dụng hoặc tập tin Python cũ trong workspace, không phải phần bắt buộc của luồng Flask EduAlert chính.

Phiên bản phụ thuộc được khai báo trong `requirements.txt`.

## 6. Cấu trúc thư mục dự án

```text
ED2024-Nhom14-FinalProject/
.
├── web_app.py             # Ứng dụng Flask, route, quy tắc phân loại và quy trình gửi
├── data_store.py          # Lưu và truy vấn các lần tải Excel bằng SQLite
├── email_history.py       # Lưu lịch sử, khóa gửi trùng và thống kê email
├── email_service.py       # Tạo nội dung email và gửi qua SMTP STARTTLS
├── requirements.txt       # Các thư viện Python
├── render.yaml            # Cấu hình Blueprint triển khai Render
├── sinh_vien.json         # Dữ liệu cũ; không bắt buộc và Flask hiện tại không đọc
├── instance/              # SQLite được tạo tự động cho website
├── templates/             # Giao diện Jinja2
├── static/
│   ├── css/style.css      # Định dạng giao diện
│   └── js/app.js          # Điều khiển giao diện phía trình duyệt
├── tests/                 # Kiểm thử tự động và workbook dữ liệu thử nghiệm
└── README.md
```

`sinh_vien.json` thuộc dữ liệu hoặc luồng cũ của dự án; ứng dụng Flask EduAlert hiện tại lưu dữ liệu Excel vào SQLite thay vì đọc file này. Vì vậy, `sinh_vien.json` không bắt buộc để cài đặt hoặc khởi chạy Flask và không cần đưa lên GitHub, đặc biệt nếu file chứa tên, email hoặc dữ liệu cá nhân. Khi dùng GitHub, chỉ đưa mã nguồn, tài liệu và dữ liệu thử nghiệm không chứa thông tin thật.

Các route chính của website:

- `/login`, `/logout`: đăng nhập và đăng xuất;
- `/dashboard`: tổng quan;
- `/upload`, `/upload-history`: tải và xem lịch sử Excel;
- `/analysis`, `/alerts`: phân tích và danh sách cảnh báo;
- `/export-alerts.xlsx`: xuất danh sách cảnh báo;
- `/student/<batch_id>/<student_id>`: chi tiết sinh viên;
- `/email-review`, `/email-send`: xem trước và gửi email;
- `/email-history`: lịch sử gửi;
- `/settings`: cấu hình SMTP cho phiên làm việc.

## 7. Hướng dẫn cài đặt trên máy tính mới

### Yêu cầu

- Python và `pip`;
- Windows PowerShell hoặc terminal tương thích;
- `openpyxl` được cài qua `requirements.txt` để đọc workbook Excel;
- trình duyệt web.

Mã nguồn không khai báo rõ một phiên bản Python bắt buộc trong `requirements.txt`. Nên sử dụng môi trường Python ổn định và thử nghiệm ứng dụng trước khi triển khai.

### Tạo môi trường ảo

Mở PowerShell tại thư mục dự án:

```powershell
py -3 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
```

Nếu PowerShell không cho kích hoạt môi trường ảo:

```powershell
.\.venv\Scripts\python.exe -m pip install --upgrade pip
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

Nếu chính sách PowerShell chặn lệnh kích hoạt, có thể không kích hoạt môi trường và chạy trực tiếp bằng đường dẫn `.\.venv\Scripts\python.exe`.

### Cấu hình biến môi trường

Tài khoản giảng viên được cấu hình trước khi khởi động ứng dụng.

#### Một tài khoản giảng viên

```powershell
$env:EDUALERT_SECRET_KEY = "thay-bang-chuoi-ngau-nhien-dai-va-rieng"
$env:EDUALERT_TEACHER_EMAIL = "giangvien@example.com"
$env:EDUALERT_TEACHER_PASSWORD = "thay-bang-mat-khau-manh"
$env:EDUALERT_TEACHER_NAME = "Tên giảng viên"
```

#### Nhiều tài khoản giảng viên

```powershell
$env:EDUALERT_SECRET_KEY = "thay-bang-chuoi-ngau-nhien-dai-va-rieng"
$env:EDUALERT_TEACHER_ACCOUNTS = '{"gv1@example.com":{"password":"mat-khau-1","name":"Giảng viên A"},"gv2@example.com":{"password":"mat-khau-2","name":"Giảng viên B"}}'
```

Định dạng JSON cũng hỗ trợ ánh xạ email sang chuỗi mật khẩu, ví dụ:

```json
{"gv1@example.com":"mat-khau-1","gv2@example.com":"mat-khau-2"}
```

| Biến môi trường | Mục đích | Mặc định hoặc ghi chú |
|---|---|---|
| `EDUALERT_SECRET_KEY` | Khóa ký phiên Flask | Tạo ngẫu nhiên khi ứng dụng khởi động nếu không đặt |
| `EDUALERT_TEACHER_EMAIL` | Email tài khoản giảng viên đơn | Chuỗi rỗng nếu không đặt |
| `EDUALERT_TEACHER_PASSWORD` | Mật khẩu tài khoản đơn | Chuỗi rỗng nếu không đặt |
| `EDUALERT_TEACHER_NAME` | Tên hiển thị tài khoản đơn | `Đặng Chúc An` |
| `EDUALERT_TEACHER_ACCOUNTS` | Danh sách tài khoản dưới dạng JSON | Chuỗi rỗng nếu không đặt |
| `EDUALERT_SESSION_COOKIE_SECURE` | Bật cookie phiên an toàn trên HTTPS | `true` khi giá trị bằng `true` |
| `EDUALERT_DATA_DB` | Đường dẫn SQLite dữ liệu tải | `instance/edualert_data.sqlite3` |
| `EDUALERT_EMAIL_HISTORY_DB` | Đường dẫn SQLite lịch sử email | `instance/email_history.sqlite3` |
| `EDUALERT_HOST` | Host của server Flask khi chạy trực tiếp | `127.0.0.1` |
| `EDUALERT_PORT` | Cổng của server Flask khi chạy trực tiếp | `5000` |
| `EDUALERT_DEBUG` | Bật chế độ debug Flask | Chỉ bật khi giá trị bằng `true` |

Giá trị ví dụ trên chỉ là ký hiệu minh họa. Không đưa tài khoản, mật khẩu hoặc dữ liệu sinh viên thật vào README hoặc mã nguồn.

### Khởi chạy ứng dụng

Cách mã nguồn khởi chạy trực tiếp trong môi trường local:

```powershell
.\.venv\Scripts\python.exe .\web_app.py
```

Sau đó truy cập:

```text
http://127.0.0.1:5000
```

Có thể đổi host và cổng:

```powershell
$env:EDUALERT_HOST = "127.0.0.1"
$env:EDUALERT_PORT = "5000"
$env:EDUALERT_DEBUG = "false"
.\.venv\Scripts\python.exe .\web_app.py
```

Chế độ debug chỉ nên dùng trong môi trường phát triển nội bộ, không bật trên máy công khai.

## 8. Hướng dẫn sử dụng chương trình

1. Mở trang đăng nhập và đăng nhập bằng tài khoản giảng viên đã cấu hình.
2. Chọn **Tải dữ liệu Excel**.
3. Chọn file `.xlsx` hoặc `.xlsm`, sau đó chọn sheet cần đọc.
4. Kiểm tra ánh xạ sáu trường dữ liệu và điều chỉnh nếu cần.
5. Chọn kiểm tra dữ liệu. Chỉ các sheet không có lỗi mới được lưu.
6. Mở **Tổng quan**, **Phân tích sinh viên** hoặc **Danh sách cảnh báo** để xem kết quả.
7. Chọn học phần hoặc lần tải dữ liệu để xem dữ liệu cũ/mới.
8. Tìm kiếm theo mã sinh viên hoặc họ tên và lọc theo mức cảnh báo.
9. Mở trang chi tiết sinh viên để xem lý do và gợi ý hỗ trợ.
10. Chọn **Xuất Excel** để tải danh sách cảnh báo phù hợp với bộ lọc hiện tại.
11. Chọn **Xem trước và gửi email** để lập danh sách người nhận.
12. Kiểm tra lịch sử gửi tại **Lịch sử gửi email**.

## 9. Hướng dẫn cấu hình chức năng gửi email

### Cấu hình SMTP trong trang web

Chức năng SMTP không đọc mật khẩu hoặc máy chủ email từ biến môi trường. Giảng viên nhập cấu hình tại trang **Cài đặt tài khoản**:

- email người gửi: bắt buộc là địa chỉ Gmail cá nhân có đuôi `@gmail.com`;
- máy chủ SMTP;
- cổng SMTP;
- Google App Password gồm 16 ký tự sau khi bỏ khoảng trắng.

Mã nguồn dùng kết nối `smtp_factory(host, port, timeout=25)`, sau đó thực hiện `STARTTLS` bằng `ssl.create_default_context()` và đăng nhập bằng địa chỉ người gửi cùng App Password.

Mặc định giao diện gợi ý:

- máy chủ: `smtp.gmail.com`;
- cổng: `587`.

Google App Password là mật khẩu ứng dụng do tài khoản Google cấp, không phải mật khẩu đăng nhập thông thường. Việc tài khoản có thể tạo và sử dụng App Password phụ thuộc vào việc tài khoản được bật xác minh hai bước hoặc chính sách tài khoản Google; điều kiện cụ thể này phải kiểm tra trên tài khoản Google thực tế và không được ứng dụng EduAlert tự xác minh. Gmail hoặc chính sách tổ chức cũng có thể chặn SMTP, giới hạn gửi hoặc yêu cầu điều chỉnh tài khoản. Không lưu App Password trong README, mã nguồn, SQLite hay cookie.

Cấu hình được lưu trong bộ nhớ của tiến trình và gắn với phiên người dùng. Cấu hình có thể mất khi tiến trình khởi động lại hoặc hết phiên. Giá trị này không được ghi vào SQLite hay cookie.

### Quy trình gửi

1. Cấu hình SMTP tại trang Cài đặt tài khoản.
2. Chọn học phần hoặc lần tải dữ liệu và nhập tên đợt cảnh báo.
3. Xem trước danh sách người nhận, mức cảnh báo và nội dung thư.
4. Bỏ chọn người không cần gửi; địa chỉ miền `.invalid` đã bị vô hiệu hóa.
5. Với người đã gửi trong cùng đợt, đánh dấu ô gửi lại nếu muốn chủ động tạo lượt gửi mới.
6. Xác nhận hộp thoại gửi để bắt đầu kết nối SMTP.
7. Kiểm tra trạng thái thành công, thất bại và lý do tại lịch sử email.

Chương trình không gửi email ngay sau khi tải Excel. Việc gửi chỉ xảy ra sau bước xem trước, chọn người nhận và xác nhận gửi. Cơ chế khóa gửi trùng dựa trên tài khoản giảng viên, mã sinh viên, học phần và đợt cảnh báo; khi đang có một lượt trạng thái `sending`, lượt trùng mới sẽ bị bỏ qua cho đến khi lượt đó hoàn tất.

## 10. Lưu ý về bảo mật và dữ liệu cá nhân

- không lưu mật khẩu giảng viên trong file cấu hình Python;
- dùng giá trị `EDUALERT_SECRET_KEY` dài, ngẫu nhiên và riêng cho môi trường triển khai;
- không đưa Excel chứa dữ liệu thật, database SQLite, `.env`, mật khẩu, App Password hoặc API key vào Git;
- giới hạn truy cập website bằng HTTPS trong môi trường triển khai thực tế;
- chỉ bật Secure cookie trên kết nối HTTPS;
- dữ liệu Excel và lịch sử được phân tách theo email tài khoản giảng viên;
- ứng dụng lưu dữ liệu sinh viên trong SQLite dưới dạng bản ghi JSON trong bảng lần tải;
- App Password SMTP không lưu vào SQLite hay cookie, nhưng lưu tạm trong bộ nhớ của tiến trình;
- tài khoản giảng viên được lưu trong biến môi trường; cần kiểm soát quyền đọc cấu hình của máy chủ hoặc nền tảng triển khai;
- sử dụng dữ liệu và gửi email đúng mục đích quản lý giáo dục, tuân thủ quy định bảo vệ dữ liệu cá nhân của tổ chức;
- hạn chế chia sẻ báo cáo, export Excel và danh sách email; xóa dữ liệu khi không còn cần thiết theo chính sách lưu trữ;
- xem kết quả EduAlert là gợi ý hỗ trợ sớm, không công khai kết luận cấm thi hoặc học lại nếu chưa có thẩm quyền xác nhận.

Thư mục `instance/` và file SQLite nên được sao lưu và bảo vệ. Chương trình không mã hóa nội dung SQLite mặc định.

## 11. Hướng phát triển trong tương lai

Các hướng phát triển sau là đề xuất cho giai đoạn tiếp theo, không phải chức năng đã có trong phiên bản hiện tại:

- quản lý tài khoản bằng cơ sở dữ liệu thay vì biến môi trường;
- phân quyền giảng viên, trợ giảng và quản trị viên;
- hỗ trợ đăng nhập đơn vị hoặc xác thực tập trung;
- mã hóa hoặc quản lý bí mật SMTP bằng hệ thống secret manager;
- thay SQLite bằng cơ sở dữ liệu dành cho nhiều máy chủ khi triển khai quy mô lớn;
- đưa hàng đợi gửi email bất đồng bộ và giới hạn tốc độ gửi;
- tích hợp API email của cơ sở khi không cho phép SMTP;
- thêm audit log chi tiết cho thao tác đăng nhập và quản lý dữ liệu;
- bổ sung biện pháp sao lưu, khôi phục và chính sách lưu giữ dữ liệu;
- mở rộng các ngưỡng cảnh báo thành quy tắc cấu hình theo từng học phần hoặc quy chế;
- bổ sung mô hình dự báo khi có đủ dữ liệu lịch sử và quy trình đánh giá mô hình;
- phát triển dashboard phân tích xu hướng theo học kỳ;
- hoàn thiện kiểm thử tự động cho giao diện và quy trình triển khai.

## Thông tin triển khai Render hiện có

Tệp `render.yaml` khai báo rõ:

- lệnh build: `pip install -r requirements.txt`;
- lệnh khởi chạy: `gunicorn web_app:app --bind 0.0.0.0:$PORT --workers 1 --threads 4`;
- health check: `/login`;
- gói dịch vụ là `starter`;
- disk có tên `edualert-data`, dung lượng khai báo 1 GB, gắn tại `/var/data`;
- SQLite dữ liệu tại `/var/data/edualert_data.sqlite3`;
- SQLite lịch sử email tại `/var/data/email_history.sqlite3`;
- biến `EDUALERT_SESSION_COOKIE_SECURE=true`.

Việc gói `starter`, persistent disk và disk 1 GB có thể còn phụ thuộc vào chính sách, khu vực, tình trạng gói dịch vụ và giá/điều khoản Render tại thời điểm triển khai. Những điều kiện này không thể xác minh chỉ từ repository và `render.yaml`; người triển khai cần kiểm tra tài khoản và giao diện Render trước khi tạo dịch vụ.

`render.yaml` yêu cầu nhập `EDUALERT_TEACHER_EMAIL` và `EDUALERT_TEACHER_PASSWORD`; `EDUALERT_SECRET_KEY` được Render tạo. Cấu hình SMTP không nằm trong `render.yaml` và phải nhập lại trong trang Cài đặt tài khoản sau khi tiến trình khởi động mới.

Render hoặc chính sách mạng của nền tảng cũng có thể ảnh hưởng đến kết nối SMTP. Trước khi gửi thực tế, cần kiểm tra quyền egress, SMTP của tài khoản Google và chính sách tổ chức. Không thể xác nhận việc Gmail chấp nhận gửi qua mạng Render chỉ từ mã nguồn hoặc tệp cấu hình.

Phiên bản hiện dùng SQLite và cấu hình/cấu trúc bộ nhớ theo một tiến trình. Không nên chạy nhiều worker, nhiều instance hoặc cơ chế load balancer mà chưa cập nhật lưu trữ và cơ chế khóa.
