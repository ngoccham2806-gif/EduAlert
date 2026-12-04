import json
import math
from pathlib import Path
import tkinter as tk
from tkinter import messagebox, ttk


# Tệp dữ liệu được đặt cạnh tệp Python để dễ tìm trong PyCharm.
DATA_FILE = Path(__file__).with_name("sinh_vien.json")

students = []
storage_ready = True
root = None
student_table = None
search_entry = None
detail_text = None
statistics_labels = {}
add_button = None
edit_button = None
delete_button = None


def get_warning(student):
    """Trả về trạng thái, lý do và gợi ý hỗ trợ cho một sinh viên."""
    reasons = []

    if student["gpa"] < 2.0:
        reasons.append("GPA dưới 2.0")
    if student["absence_rate"] >= 25:
        reasons.append("Tỷ lệ vắng học từ 25% trở lên")
    if student["incomplete_assignments"] >= 3:
        reasons.append("Có từ 3 bài tập chưa hoàn thành")

    if len(reasons) == 0:
        status = "Chưa có dấu hiệu theo tiêu chí"
        suggestions = ["Tiếp tục theo dõi kết quả học tập định kỳ."]
    elif len(reasons) == 1:
        status = "Cần theo dõi"
        suggestions = [
            "Trao đổi với sinh viên để tìm hiểu khó khăn hiện tại.",
            "Theo dõi lại tiêu chí cần quan tâm trong thời gian tới.",
        ]
    else:
        status = "Ưu tiên xem xét hỗ trợ"
        suggestions = [
            "Mời sinh viên trao đổi riêng để tìm hiểu nguyên nhân.",
            "Cùng thống nhất kế hoạch học tập và hỗ trợ phù hợp.",
            "Theo dõi tiến độ và kết nối với đơn vị hỗ trợ khi cần.",
        ]

    return status, reasons, suggestions


def load_students():
    """Đọc dữ liệu JSON và kiểm tra cấu trúc cơ bản của từng bản ghi."""
    if not DATA_FILE.exists():
        return []

    with DATA_FILE.open("r", encoding="utf-8") as file:
        data = json.load(file)

    if not isinstance(data, list):
        raise ValueError("Dữ liệu JSON phải là một danh sách sinh viên.")

    required_keys = {
        "student_id",
        "full_name",
        "gpa",
        "absence_rate",
        "incomplete_assignments",
    }
    loaded_students = []
    seen_ids = set()

    for row_number, student in enumerate(data, start=1):
        if not isinstance(student, dict) or not required_keys.issubset(student):
            raise ValueError(
                f"Bản ghi số {row_number} thiếu thông tin hoặc không đúng định dạng."
            )

        student_id = student["student_id"]
        full_name = student["full_name"]
        gpa = student["gpa"]
        absence_rate = student["absence_rate"]
        incomplete = student["incomplete_assignments"]

        if not isinstance(student_id, str) or not student_id.strip():
            raise ValueError(f"Mã sinh viên ở bản ghi số {row_number} không hợp lệ.")
        if not isinstance(full_name, str) or not full_name.strip():
            raise ValueError(f"Họ tên ở bản ghi số {row_number} không hợp lệ.")
        if not isinstance(gpa, (int, float)) or isinstance(gpa, bool):
            raise ValueError(f"GPA ở bản ghi số {row_number} không hợp lệ.")
        if not isinstance(absence_rate, (int, float)) or isinstance(
            absence_rate, bool
        ):
            raise ValueError(
                f"Tỷ lệ vắng ở bản ghi số {row_number} không hợp lệ."
            )
        if not isinstance(incomplete, int) or isinstance(incomplete, bool):
            raise ValueError(
                f"Số bài tập ở bản ghi số {row_number} không hợp lệ."
            )
        if not math.isfinite(gpa) or not 0 <= gpa <= 4:
            raise ValueError(f"GPA ở bản ghi số {row_number} phải từ 0 đến 4.")
        if not math.isfinite(absence_rate) or not 0 <= absence_rate <= 100:
            raise ValueError(
                f"Tỷ lệ vắng ở bản ghi số {row_number} phải từ 0 đến 100."
            )
        if incomplete < 0:
            raise ValueError(
                f"Số bài tập ở bản ghi số {row_number} không được âm."
            )

        normalized_id = student_id.strip().casefold()
        if normalized_id in seen_ids:
            raise ValueError(f"Mã sinh viên bị trùng ở bản ghi số {row_number}.")
        seen_ids.add(normalized_id)
        loaded_students.append(
            {
                "student_id": student_id.strip(),
                "full_name": full_name.strip(),
                "gpa": float(gpa),
                "absence_rate": float(absence_rate),
                "incomplete_assignments": incomplete,
            }
        )

    return loaded_students


def save_students():
    """Lưu toàn bộ dữ liệu; báo lỗi nếu tệp không thể được ghi."""
    if not storage_ready:
        messagebox.showerror(
            "Không thể lưu",
            "Dữ liệu ban đầu chưa đọc được. Hãy sửa hoặc khôi phục "
            "sinh_vien.json rồi mở lại chương trình.",
        )
        return False

    try:
        with DATA_FILE.open("w", encoding="utf-8") as file:
            json.dump(students, file, ensure_ascii=False, indent=4)
    except OSError as error:
        messagebox.showerror("Lỗi lưu dữ liệu", f"Không thể lưu tệp JSON:\n{error}")
        return False

    return True


def find_student(student_id):
    """Tìm sinh viên bằng mã, không phân biệt chữ hoa và chữ thường."""
    for student in students:
        if student["student_id"].casefold() == student_id.casefold():
            return student
    return None


def get_visible_students():
    """Lọc danh sách theo mã sinh viên hoặc họ tên."""
    keyword = search_entry.get().strip().casefold()
    matching_students = []

    for student in students:
        if (
            keyword in student["student_id"].casefold()
            or keyword in student["full_name"].casefold()
        ):
            matching_students.append(student)
    return matching_students


def update_statistics():
    """Cập nhật số lượng sinh viên ở từng trạng thái cảnh báo."""
    counts = {
        "Tổng số sinh viên": len(students),
        "Chưa có dấu hiệu theo tiêu chí": 0,
        "Cần theo dõi": 0,
        "Ưu tiên xem xét hỗ trợ": 0,
    }

    for student in students:
        status, reasons, suggestions = get_warning(student)
        counts[status] += 1

    for status, label in statistics_labels.items():
        label.config(text=str(counts[status]))


def show_student_details(event=None):
    """Hiển thị lý do và gợi ý của dòng đang được chọn."""
    selected_items = student_table.selection()
    if not selected_items:
        detail_text.config(state="normal")
        detail_text.delete("1.0", tk.END)
        detail_text.insert(
            tk.END,
            "Chọn một sinh viên trong bảng để xem lý do cảnh báo và gợi ý hỗ trợ.\n"
            "Đây là tiêu chí minh họa, không phải kết luận chính thức về sinh viên.",
        )
        detail_text.config(state="disabled")
        edit_button.config(state="disabled")
        delete_button.config(state="disabled")
        return

    student_id = selected_items[0]
    student = find_student(student_id)
    if student is None:
        return

    status, reasons, suggestions = get_warning(student)
    if reasons:
        reason_text = "\n".join(f"- {reason}" for reason in reasons)
    else:
        reason_text = "- Chưa có dấu hiệu theo các tiêu chí minh họa."
    suggestion_text = "\n".join(f"- {suggestion}" for suggestion in suggestions)

    detail_text.config(state="normal")
    detail_text.delete("1.0", tk.END)
    detail_text.insert(
        tk.END,
        f"Trạng thái: {status}\n"
        f"Lý do:\n{reason_text}\n"
        f"Gợi ý hỗ trợ:\n{suggestion_text}\n\n"
        "Lưu ý: Đây chỉ là quy tắc minh họa, không phải kết luận chính thức.",
    )
    detail_text.config(state="disabled")
    button_state = "normal" if storage_ready else "disabled"
    edit_button.config(state=button_state)
    delete_button.config(state=button_state)


def refresh_table():
    """Vẽ lại bảng và thống kê sau khi dữ liệu thay đổi."""
    for item in student_table.get_children():
        student_table.delete(item)

    for student in get_visible_students():
        status, reasons, suggestions = get_warning(student)
        if status == "Cần theo dõi":
            row_tag = "watch"
        elif status == "Ưu tiên xem xét hỗ trợ":
            row_tag = "priority"
        else:
            row_tag = "clear"
        student_table.insert(
            "",
            tk.END,
            iid=student["student_id"],
            values=(
                student["student_id"],
                student["full_name"],
                f'{student["gpa"]:.2f}',
                f'{student["absence_rate"]:.1f}',
                student["incomplete_assignments"],
                status,
            ),
            tags=(row_tag,),
        )

    update_statistics()
    show_student_details()


def validate_form(student_id, full_name, gpa_text, absence_text, incomplete_text):
    """Kiểm tra biểu mẫu và trả về dữ liệu đã chuẩn hóa hoặc thông báo lỗi."""
    student_id = student_id.strip()
    full_name = full_name.strip()

    if not student_id:
        return None, "Vui lòng nhập mã sinh viên."
    if not full_name:
        return None, "Vui lòng nhập họ và tên."

    try:
        gpa = float(gpa_text.strip())
    except ValueError:
        return None, "GPA phải là một số, ví dụ: 3.25."
    if not math.isfinite(gpa) or not 0 <= gpa <= 4:
        return None, "GPA phải nằm trong khoảng từ 0 đến 4."

    try:
        absence_rate = float(absence_text.strip())
    except ValueError:
        return None, "Tỷ lệ vắng phải là một số, ví dụ: 25."
    if not math.isfinite(absence_rate) or not 0 <= absence_rate <= 100:
        return None, "Tỷ lệ vắng phải nằm trong khoảng từ 0 đến 100."

    try:
        incomplete = int(incomplete_text.strip())
    except ValueError:
        return None, "Số bài tập chưa hoàn thành phải là số nguyên."
    if incomplete < 0:
        return None, "Số bài tập chưa hoàn thành không được âm."

    return {
        "student_id": student_id,
        "full_name": full_name,
        "gpa": gpa,
        "absence_rate": absence_rate,
        "incomplete_assignments": incomplete,
    }, None


def open_student_form(existing_student=None):
    """Mở biểu mẫu thêm mới hoặc chỉnh sửa sinh viên."""
    is_editing = existing_student is not None
    form = tk.Toplevel(root)
    form.title("Sửa thông tin sinh viên" if is_editing else "Thêm sinh viên")
    form.resizable(False, False)
    form.configure(background="#F1F5F9")
    form.transient(root)
    form.grab_set()
    form.columnconfigure(0, weight=1)

    ttk.Label(
        form,
        text="Nhập thông tin hồ sơ sinh viên",
        style="FormTitle.TLabel",
    ).grid(row=0, column=0, padx=16, pady=(16, 3), sticky="w")
    ttk.Label(
        form,
        text="Điền đầy đủ các thông tin bên dưới.",
        style="FormHint.TLabel",
    ).grid(row=1, column=0, padx=16, pady=(0, 10), sticky="w")
    form_fields = ttk.LabelFrame(form, text="Thông tin sinh viên", padding=10)
    form_fields.grid(row=2, column=0, padx=14, pady=4, sticky="ew")
    form_fields.columnconfigure(1, weight=1)

    fields = [
        ("Mã sinh viên", "student_id"),
        ("Họ và tên", "full_name"),
        ("GPA (0–4)", "gpa"),
        ("Tỷ lệ vắng (%)", "absence_rate"),
        ("Bài tập chưa hoàn thành", "incomplete_assignments"),
    ]
    entries = {}

    for row_number, (label_text, field_name) in enumerate(fields):
        ttk.Label(form_fields, text=label_text, style="Form.TLabel").grid(
            row=row_number, column=0, padx=8, pady=6, sticky="w"
        )
        entry = ttk.Entry(form_fields, width=32, style="Form.TEntry")
        entry.grid(row=row_number, column=1, padx=8, pady=6, sticky="ew")
        entries[field_name] = entry

    if is_editing:
        entries["student_id"].insert(0, existing_student["student_id"])
        entries["student_id"].config(state="disabled")
        entries["full_name"].insert(0, existing_student["full_name"])
        entries["gpa"].insert(0, str(existing_student["gpa"]))
        entries["absence_rate"].insert(0, str(existing_student["absence_rate"]))
        entries["incomplete_assignments"].insert(
            0, str(existing_student["incomplete_assignments"])
        )

    def submit_form():
        student_id = (
            existing_student["student_id"]
            if is_editing
            else entries["student_id"].get()
        )
        new_student, error = validate_form(
            student_id,
            entries["full_name"].get(),
            entries["gpa"].get(),
            entries["absence_rate"].get(),
            entries["incomplete_assignments"].get(),
        )
        if error:
            messagebox.showerror("Dữ liệu chưa hợp lệ", error, parent=form)
            return

        duplicate = find_student(new_student["student_id"])
        if duplicate is not None and duplicate is not existing_student:
            messagebox.showerror(
                "Mã sinh viên bị trùng",
                "Mã sinh viên này đã tồn tại.",
                parent=form,
            )
            return

        if is_editing:
            index = students.index(existing_student)
            old_student = students[index]
            students[index] = new_student
        else:
            old_student = None
            students.append(new_student)

        if not save_students():
            if is_editing:
                students[index] = old_student
            else:
                students.remove(new_student)
            return

        form.destroy()
        refresh_table()
        if not is_editing and student_table.exists(new_student["student_id"]):
            student_table.selection_set(new_student["student_id"])
            student_table.focus(new_student["student_id"])
            show_student_details()

    form_actions = ttk.Frame(form)
    form_actions.grid(row=3, column=0, padx=14, pady=(8, 14), sticky="ew")
    form_actions.columnconfigure(0, weight=1)
    form_actions.columnconfigure(1, weight=1)
    ttk.Button(
        form_actions, text="Lưu thông tin", command=submit_form, style="Primary.TButton"
    ).grid(row=0, column=0, padx=(0, 5), sticky="ew")
    ttk.Button(
        form_actions, text="Hủy", command=form.destroy, style="Secondary.TButton"
    ).grid(row=0, column=1, padx=(5, 0), sticky="ew")
    entries["student_id"].focus_set()


def edit_selected_student():
    """Mở biểu mẫu sửa sinh viên đang được chọn."""
    selected_items = student_table.selection()
    if not selected_items:
        messagebox.showinfo("Chưa chọn sinh viên", "Hãy chọn một dòng trong bảng.")
        return

    student = find_student(selected_items[0])
    if student is not None:
        open_student_form(student)


def delete_selected_student():
    """Xóa sinh viên sau khi người dùng xác nhận."""
    selected_items = student_table.selection()
    if not selected_items:
        messagebox.showinfo("Chưa chọn sinh viên", "Hãy chọn một dòng trong bảng.")
        return

    student = find_student(selected_items[0])
    if student is None:
        return

    confirmed = messagebox.askyesno(
        "Xác nhận xóa",
        f'Bạn có chắc muốn xóa sinh viên {student["full_name"]} '
        f'({student["student_id"]}) không?',
    )
    if not confirmed:
        return

    index = students.index(student)
    students.pop(index)
    if not save_students():
        students.insert(index, student)
        return
    refresh_table()


def configure_dashboard_styles():
    """Thiết lập kiểu chữ, màu sắc và khoảng cách cho các thành phần ttk."""
    style = ttk.Style(root)
    if "clam" in style.theme_names():
        style.theme_use("clam")

    style.configure("TFrame", background="#F1F5F9")
    style.configure(
        "TLabel",
        background="#F1F5F9",
        foreground="#1E293B",
        font=("Segoe UI", 10),
    )
    style.configure(
        "Form.TLabel",
        background="#F1F5F9",
        foreground="#334155",
        font=("Segoe UI", 10),
    )
    style.configure(
        "FormTitle.TLabel",
        background="#F1F5F9",
        foreground="#142D4E",
        font=("Segoe UI", 15, "bold"),
    )
    style.configure(
        "FormHint.TLabel",
        background="#F1F5F9",
        foreground="#64748B",
        font=("Segoe UI", 9),
    )
    style.configure(
        "TLabelFrame",
        background="#FFFFFF",
        bordercolor="#D9E2EF",
        relief="solid",
    )
    style.configure(
        "TLabelFrame.Label",
        background="#FFFFFF",
        foreground="#142D4E",
        font=("Segoe UI", 10, "bold"),
    )
    style.configure(
        "TEntry",
        fieldbackground="#FFFFFF",
        foreground="#142D4E",
        padding=(9, 7),
        bordercolor="#CBD5E1",
    )
    style.configure("Form.TEntry", padding=(9, 7))
    style.configure(
        "TButton",
        font=("Segoe UI", 9, "bold"),
        padding=(12, 8),
        background="#E2E8F0",
        foreground="#142D4E",
        borderwidth=0,
    )
    style.map(
        "TButton",
        background=[("active", "#CBD5E1"), ("disabled", "#E2E8F0")],
        foreground=[("disabled", "#94A3B8")],
    )
    style.configure(
        "Primary.TButton",
        background="#2563EB",
        foreground="#FFFFFF",
        padding=(12, 9),
    )
    style.map(
        "Primary.TButton",
        background=[("active", "#1D4ED8"), ("disabled", "#93C5FD")],
        foreground=[("disabled", "#EFF6FF")],
    )
    style.configure(
        "Danger.TButton",
        background="#FEE2E2",
        foreground="#B91C1C",
    )
    style.map("Danger.TButton", background=[("active", "#FECACA")])
    style.configure(
        "Treeview",
        background="#FFFFFF",
        fieldbackground="#FFFFFF",
        foreground="#1E293B",
        rowheight=36,
        font=("Segoe UI", 9),
        borderwidth=0,
    )
    style.configure(
        "Treeview.Heading",
        background="#EAF0F8",
        foreground="#142D4E",
        font=("Segoe UI", 9, "bold"),
        padding=(8, 11),
        relief="flat",
    )
    style.map(
        "Treeview.Heading",
        background=[("active", "#DCE7F5")],
    )
    style.map(
        "Treeview",
        background=[("selected", "#DBEAFE")],
        foreground=[("selected", "#142D4E")],
    )
    style.configure(
        "Vertical.TScrollbar",
        background="#CBD5E1",
        troughcolor="#F1F5F9",
        borderwidth=0,
        arrowsize=12,
    )
    style.configure(
        "Horizontal.TScrollbar",
        background="#CBD5E1",
        troughcolor="#F1F5F9",
        borderwidth=0,
        arrowsize=12,
    )


def start_application():
    """Tạo giao diện chính và chạy vòng lặp Tkinter."""
    global students, storage_ready, root, student_table, search_entry
    global detail_text, statistics_labels, add_button, edit_button, delete_button

    root = tk.Tk()
    root.title("EduAlert - Cảnh báo sớm học tập")
    root.geometry("1180x760")
    root.minsize(850, 560)
    root.configure(background="#F1F5F9")
    configure_dashboard_styles()

    try:
        students = load_students()
    except (OSError, json.JSONDecodeError, ValueError) as error:
        storage_ready = False
        students = []
        messagebox.showerror(
            "Không đọc được dữ liệu",
            f"Không thể đọc {DATA_FILE.name}:\n{error}\n\n"
            "Chương trình mở ở chế độ chỉ xem để tránh ghi đè dữ liệu. "
            "Hãy sửa hoặc khôi phục tệp rồi khởi động lại.",
            parent=root,
        )

    header = tk.Frame(root, background="#102A43", padx=24, pady=18)
    header.pack(fill="x")
    header.grid_columnconfigure(0, weight=1)
    tk.Label(
        header,
        text="EduAlert",
        background="#102A43",
        foreground="#FFFFFF",
        font=("Segoe UI", 22, "bold"),
    ).grid(row=0, column=0, sticky="w")
    tk.Label(
        header,
        text="HỆ THỐNG CẢNH BÁO SỚM SINH VIÊN",
        background="#102A43",
        foreground="#93C5FD",
        font=("Segoe UI", 9, "bold"),
    ).grid(row=1, column=0, sticky="w", pady=(1, 4))
    tk.Label(
        header,
        text="Theo dõi tín hiệu học tập và kết nối sinh viên với hỗ trợ phù hợp.",
        background="#102A43",
        foreground="#D9E7F5",
        font=("Segoe UI", 10),
    ).grid(row=2, column=0, sticky="w")
    tk.Label(
        header,
        text="DASHBOARD CỐ VẤN HỌC TẬP",
        background="#1E3A5F",
        foreground="#DBEAFE",
        font=("Segoe UI", 8, "bold"),
        padx=12,
        pady=8,
    ).grid(row=0, column=1, rowspan=3, sticky="e", padx=(12, 0))

    content = ttk.Frame(root, padding=(18, 14, 18, 14))
    content.pack(fill="both", expand=True)

    section_heading = ttk.Frame(content)
    section_heading.pack(fill="x", pady=(0, 8))
    ttk.Label(
        section_heading,
        text="Tổng quan sinh viên",
        font=("Segoe UI", 13, "bold"),
        foreground="#142D4E",
    ).pack(side="left")
    ttk.Label(
        section_heading,
        text="Cập nhật theo hồ sơ hiện có",
        foreground="#64748B",
    ).pack(side="right", pady=(3, 0))

    statistics_frame = tk.Frame(content, background="#F1F5F9")
    statistics_frame.pack(fill="x", pady=(0, 12))
    for column in range(4):
        statistics_frame.grid_columnconfigure(column, weight=1, uniform="stat_card")
    statuses = [
        "Tổng số sinh viên",
        "Chưa có dấu hiệu theo tiêu chí",
        "Cần theo dõi",
        "Ưu tiên xem xét hỗ trợ",
    ]
    card_colors = {
        statuses[0]: ("#2563EB", "#DBEAFE"),
        statuses[1]: ("#16A34A", "#DCFCE7"),
        statuses[2]: ("#D97706", "#FEF3C7"),
        statuses[3]: ("#DC2626", "#FEE2E2"),
    }
    for column, status in enumerate(statuses):
        accent, tint = card_colors[status]
        card = tk.Frame(
            statistics_frame,
            background="#FFFFFF",
            highlightbackground="#D9E2EF",
            highlightthickness=1,
        )
        card.grid(
            row=0,
            column=column,
            sticky="nsew",
            padx=(0 if column == 0 else 5, 0 if column == 3 else 5),
        )
        tk.Frame(card, background=accent, height=4).pack(fill="x")
        card_body = tk.Frame(card, background="#FFFFFF", padx=15, pady=11)
        card_body.pack(fill="both", expand=True)
        tk.Label(
            card_body,
            text=status,
            background="#FFFFFF",
            foreground="#475569",
            font=("Segoe UI", 9, "bold"),
            anchor="w",
            wraplength=220,
            justify="left",
        ).pack(fill="x")
        label = tk.Label(
            card_body,
            text="0",
            background=tint,
            foreground=accent,
            font=("Segoe UI", 22, "bold"),
            padx=10,
            pady=2,
            anchor="w",
        )
        label.pack(anchor="w", pady=(8, 0))
        statistics_labels[status] = label

    controls = ttk.LabelFrame(
        content, text="Quản lý hồ sơ sinh viên", padding=(12, 9)
    )
    controls.pack(fill="x", pady=(0, 10))
    search_area = ttk.Frame(controls)
    search_area.pack(side="left", fill="x", expand=True)
    ttk.Label(search_area, text="Tìm kiếm").pack(side="left", padx=(0, 8))
    search_entry = ttk.Entry(search_area, width=30)
    search_entry.pack(side="left", padx=(0, 6), ipady=1, fill="x", expand=True)
    search_entry.bind("<KeyRelease>", lambda event: refresh_table())
    ttk.Label(search_area, text="Theo mã hoặc họ tên", foreground="#64748B").pack(
        side="left", padx=(0, 8)
    )

    add_button = ttk.Button(
        controls,
        text="+  Thêm sinh viên",
        command=lambda: open_student_form(),
        style="Primary.TButton",
    )
    add_button.pack(side="right", padx=(8, 0))
    edit_button = ttk.Button(
        controls,
        text="Sửa thông tin",
        command=edit_selected_student,
        state="disabled",
    )
    delete_button = ttk.Button(
        controls,
        text="Xóa",
        command=delete_selected_student,
        state="disabled",
        style="Danger.TButton",
    )
    delete_button.pack(side="right", padx=(8, 0))
    edit_button.pack(side="right")

    if not storage_ready:
        add_button.config(state="disabled")
        edit_button.config(state="disabled")
        delete_button.config(state="disabled")

    table_section = ttk.Frame(content)
    table_section.pack(fill="both", expand=True, pady=(0, 10))
    ttk.Label(
        table_section,
        text="Danh sách theo dõi",
        font=("Segoe UI", 11, "bold"),
        foreground="#142D4E",
    ).pack(anchor="w", pady=(0, 7))
    table_panel = tk.Frame(
        table_section,
        background="#FFFFFF",
        highlightbackground="#D9E2EF",
        highlightthickness=1,
    )
    table_panel.pack(fill="both", expand=True)
    table_frame = ttk.Frame(table_panel)
    table_frame.pack(fill="both", expand=True, padx=1, pady=1)
    columns = (
        "student_id",
        "full_name",
        "gpa",
        "absence_rate",
        "incomplete_assignments",
        "status",
    )
    student_table = ttk.Treeview(
        table_frame, columns=columns, show="headings", selectmode="browse"
    )
    headings = {
        "student_id": "Mã sinh viên",
        "full_name": "Họ và tên",
        "gpa": "GPA",
        "absence_rate": "Vắng (%)",
        "incomplete_assignments": "Bài tập chưa xong",
        "status": "Trạng thái cảnh báo",
    }
    widths = {
        "student_id": 120,
        "full_name": 190,
        "gpa": 75,
        "absence_rate": 95,
        "incomplete_assignments": 145,
        "status": 270,
    }
    for column in columns:
        student_table.heading(column, text=headings[column])
        student_table.column(
            column,
            width=widths[column],
            minwidth=75,
            anchor="center",
            stretch=True,
        )
    student_table.tag_configure("clear", background="#FFFFFF", foreground="#166534")
    student_table.tag_configure("watch", background="#FFFBEB", foreground="#92400E")
    student_table.tag_configure(
        "priority", background="#FEF2F2", foreground="#991B1B"
    )

    vertical_scrollbar = ttk.Scrollbar(
        table_frame, orient="vertical", command=student_table.yview
    )
    horizontal_scrollbar = ttk.Scrollbar(
        table_frame, orient="horizontal", command=student_table.xview
    )
    student_table.configure(
        yscrollcommand=vertical_scrollbar.set,
        xscrollcommand=horizontal_scrollbar.set,
    )
    table_frame.grid_rowconfigure(0, weight=1)
    table_frame.grid_columnconfigure(0, weight=1)
    student_table.grid(row=0, column=0, sticky="nsew")
    vertical_scrollbar.grid(row=0, column=1, sticky="ns")
    horizontal_scrollbar.grid(row=1, column=0, sticky="ew")
    student_table.bind("<<TreeviewSelect>>", show_student_details)

    details_frame = tk.Frame(
        content,
        background="#FFFFFF",
        highlightbackground="#D9E2EF",
        highlightthickness=1,
    )
    details_frame.pack(fill="x")
    tk.Label(
        details_frame,
        text="PHÂN TÍCH VÀ GỢI Ý HỖ TRỢ",
        background="#FFFFFF",
        foreground="#142D4E",
        font=("Segoe UI", 10, "bold"),
        anchor="w",
    ).pack(fill="x", padx=14, pady=(10, 4))
    detail_text = tk.Text(
        details_frame,
        height=6,
        wrap="word",
        state="disabled",
        background="#F8FAFC",
        foreground="#334155",
        relief="flat",
        padx=11,
        pady=9,
        font=("Segoe UI", 9),
        selectbackground="#BFDBFE",
    )
    detail_text.pack(fill="x", padx=10, pady=(0, 10))

    refresh_table()
    root.mainloop()


if __name__ == "__main__":
    start_application()