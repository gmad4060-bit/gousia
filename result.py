import customtkinter as ctk
from tkinter import ttk, messagebox, filedialog
import sqlite3
import os
import sys
import subprocess
import traceback
import tempfile
import threading
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
from datetime import datetime

# PDF generation imports
from reportlab.lib.pagesizes import letter, A4, landscape
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak, Image as RLImage, KeepTogether
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors

# QR Code generation (ঐচ্ছিক — না থাকলে QR ছাড়াই মার্কশিট তৈরি হবে)
try:
    import qrcode
    HAS_QRCODE = True
except ImportError:
    HAS_QRCODE = False

DB_NAME = "school.db"

import settings_helper as sh
from openpyxl.drawing.image import Image as XLImage
import ai_assistant as ai


def stamp_logo(ws, anchor_cell="A1", header_row=1, size=40, col_width=9):
    """
    ws এর হেডারে বামপাশের কলামে (ডিফল্ট column A) Institute Logo বসিয়ে দেয়।
    এই কলামটা টেক্সট থেকে আলাদা রাখা হয় (নাম/ঠিকানা লেখা শুরু হয় column B থেকে)
    -- ফলে লোগো আর টেক্সট কখনো একে অপরের উপর ওভারল্যাপ করে না, দেখতে
    একদম প্রফেশনাল লেটারহেডের মতো লাগে।
    সব Excel export (Marks Template, One-Page Report, Individual Mark Sheet)
    এই একই ফাংশন কল করে যাতে লোগো সব জায়গায় সমানভাবে অটো বসে।
    """
    logo_path = sh.get_setting("logo_path")
    if not logo_path or not os.path.exists(logo_path):
        return
    try:
        img = XLImage(logo_path)
        img.width = size
        img.height = size
        ws.column_dimensions["A"].width = col_width
        ws.row_dimensions[header_row].height = max(ws.row_dimensions[header_row].height or 0, size * 0.85)
        ws.add_image(img, anchor_cell)
    except Exception:
        pass


def generate_marksheet_qr(data_text, box_size=6):
    """মার্কশিট ভেরিফিকেশনের জন্য একটা QR Code ইমেজ তৈরি করে temp ফাইলে সেভ করে
    এবং ফাইল পাথ রিটার্ন করে। qrcode লাইব্রেরি না থাকলে None রিটার্ন করে।
    ব্যবহারের পর কলার চাইলে os.remove() দিয়ে temp ফাইল মুছে দিতে পারবে।
    """
    if not HAS_QRCODE:
        return None
    try:
        qr = qrcode.QRCode(
            version=None,
            error_correction=qrcode.constants.ERROR_CORRECT_M,
            box_size=box_size,
            border=2,
        )
        qr.add_data(data_text)
        qr.make(fit=True)
        img = qr.make_image(fill_color="black", back_color="white")
        tmp_fd, tmp_path = tempfile.mkstemp(suffix="_marksheet_qr.png")
        os.close(tmp_fd)
        img.save(tmp_path)
        return tmp_path
    except Exception:
        return None


def build_qr_payload(institute_name, student_class, exam_label, record):
    """QR কোডে এনকোড করার জন্য স্টুডেন্টের রেজাল্ট-ভেরিফিকেশন তথ্য তৈরি করে।"""
    return (
        f"{institute_name}\n"
        f"Name: {record.get('name', '')}\n"
        f"Roll: {record.get('roll', '')}\n"
        f"Class: {student_class}\n"
        f"Exam: {exam_label}\n"
        f"Total: {fmt_num(record.get('total_obtained', 0))}\n"
        f"GPA: {record.get('gpa', 0):.2f}\n"
        f"Grade: {record.get('grade', '-')}\n"
        f"Result: {record.get('status', '-')}\n"
        f"Position: {record.get('position', '-')}"
    )


# ================= Modern UI Theme =================

class Theme:
    """অ্যাপের সমস্ত পেজ জুড়ে একই রকম আধুনিক লুক দেয়ার জন্য কালার প্যালেট।"""
    PRIMARY = "#3E5C9A"        # গাঢ় ইন্ডিগো-ব্লু
    PRIMARY_HOVER = "#2F4779"
    PRIMARY_DARK = "#1F2E52"
    ACCENT = "#17A2B8"         # টিল অ্যাকসেন্ট
    ACCENT_HOVER = "#128294"
    SUCCESS = "#22A06B"
    SUCCESS_HOVER = "#1B8459"
    DANGER = "#E5484D"
    DANGER_HOVER = "#C13539"
    WARNING = "#D9822B"
    WARNING_HOVER = "#B56A1F"
    PURPLE = "#8854D0"
    PURPLE_HOVER = "#6C3FB0"
    NEUTRAL = "#8A94A6"
    NEUTRAL_HOVER = "#6E7889"

    CARD = ("#FFFFFF", "#232A3B")
    CARD_BORDER = ("#E3E7EE", "#333C52")
    PAGE_BG = ("#F3F5F9", "#1A1F2C")
    HEADER_ROW = "#2F3B57"
    ROW_EVEN = ("#F1F4FA", "#26304A")
    ROW_ODD = ("#FFFFFF", "#1E2536")
    TEXT_MUTED = ("#5B6472", "#9AA5B8")

    FONT_TITLE = ("Segoe UI", 27, "bold")
    FONT_SUBTITLE = ("Segoe UI", 13)
    FONT_SECTION = ("Segoe UI", 15, "bold")
    FONT_LABEL = ("Segoe UI", 13, "bold")
    FONT_BODY = ("Segoe UI", 12)
    RADIUS = 14
    RADIUS_SM = 10


def style_treeviews():
    """সব ttk.Treeview কে CustomTkinter থিমের সাথে মানানসই আধুনিক লুক দেয়।"""
    style = ttk.Style()
    try:
        style.theme_use("clam")
    except Exception:
        pass

    style.configure(
        "Modern.Treeview",
        background=Theme.ROW_ODD[0],
        fieldbackground=Theme.ROW_ODD[0],
        foreground="#1F2937",
        rowheight=30,
        borderwidth=0,
        font=("Segoe UI", 11),
    )
    style.configure(
        "Modern.Treeview.Heading",
        background=Theme.HEADER_ROW,
        foreground="white",
        font=("Segoe UI", 11, "bold"),
        borderwidth=0,
        relief="flat",
        padding=(6, 8),
    )
    style.map(
        "Modern.Treeview.Heading",
        background=[("active", Theme.PRIMARY_HOVER)],
    )
    style.map(
        "Modern.Treeview",
        background=[("selected", Theme.PRIMARY)],
        foreground=[("selected", "white")],
    )
    return style

# student.py এর সাথে মিল রেখে Class অর্ডার
CLASS_ORDER = [
    "One", "Two", "Three", "Four", "Five",
    "Six", "Seven", "Eight", "Nine", "Ten"
]


def class_sort_key(cls):
    if cls in CLASS_ORDER:
        return (0, CLASS_ORDER.index(cls))
    return (1, cls)


# ================= Bangladesh GPA-5 Grading System =================

GRADE_TABLE = [
    (80, "A+", 5.00),
    (70, "A", 4.00),
    (60, "A-", 3.50),
    (50, "B", 3.00),
    (40, "C", 2.00),
    (33, "D", 1.00),
    (0, "F", 0.00),
]


def fmt_num(value):
    """মার্কস/টোটাল দেখানোর সময় পূর্ণসংখ্যা হলে দশমিক ছাড়া (যেমন 500), নাহলে সর্বোচ্চ ২ ঘর দশমিক দেখায়।"""
    if value is None or value == "-":
        return "-" if value is None else value
    try:
        f = float(value)
    except (TypeError, ValueError):
        return value
    if f == int(f):
        return int(f)
    return round(f, 2)


def norm_roll(value):
    """রোল নাম্বার সংখ্যা বা টেক্সট যেকোনো ফরম্যাটে থাকুক, তুলনার জন্য একই ফরম্যাটে আনে (যেমন 5.0 → '5')।"""
    if value is None:
        return ""
    try:
        return str(int(float(value)))
    except (TypeError, ValueError):
        return str(value).strip()


def get_grade(obtained, full_marks):
    """একটা বিষয়ের marks থেকে (grade, grade_point) বের করে।"""
    try:
        obtained = float(obtained)
        full_marks = float(full_marks)
    except (TypeError, ValueError):
        return "-", 0.00

    if full_marks <= 0:
        return "-", 0.00

    percentage = (obtained / full_marks) * 100

    for min_percent, grade, point in GRADE_TABLE:
        if percentage >= min_percent:
            return grade, point

    return "F", 0.00


COMMENT_TABLE = {
    "A+": "Excellent",
    "A": "Very Good",
    "A-": "Good",
    "B": "Satisfactory",
    "C": "Average",
    "D": "Needs Improvement",
    "F": "Fail",
}


def comment_for_result(grade, status):
    """গ্রেড ও Result Status অনুযায়ী মার্কশিটের নিচে দেখানোর Comment/Remark তৈরি করে
    (ইমেজে দেখানো 'Comment: Excellent' বক্সের মতো)।"""
    if status and status != "Pass":
        return "Needs Improvement — Failed in one or more subjects"
    return COMMENT_TABLE.get(grade, "Result Published")


def calculate_overall(subject_results):
    """subject_results: list of (obtained, full_marks) প্রতিটা বিষয়ের জন্য।
    রিটার্ন করে (total_obtained, total_full, gpa, overall_grade, result_status)।
    """
    if not subject_results:
        return 0, 0, 0.00, "-", "-"

    total_obtained = 0.0
    total_full = 0.0
    points = []
    has_fail = False

    for obtained, full_marks in subject_results:
        total_obtained += float(obtained or 0)
        total_full += float(full_marks or 0)
        grade, point = get_grade(obtained, full_marks)
        points.append(point)
        if grade == "F":
            has_fail = True

    if has_fail:
        gpa = 0.00
    else:
        gpa = round(sum(points) / len(points), 2) if points else 0.00

    overall_grade = "-"
    for min_gpa, grade, _ in [(5.00, "A+", 5.00), (4.00, "A", 4.00), (3.50, "A-", 3.50),
                               (3.00, "B", 3.00), (2.00, "C", 2.00), (1.00, "D", 1.00), (0.00, "F", 0.00)]:
        if gpa >= min_gpa:
            overall_grade = grade
            break

    result_status = "Fail" if has_fail else "Pass"

    return total_obtained, total_full, gpa, overall_grade, result_status


def gpa_to_grade(gpa):
    """GPA থেকে Letter Grade বের করে (Overall Result Grade এর জন্য)।"""
    for min_gpa, grade, _ in [(5.00, "A+", 5.00), (4.00, "A", 4.00), (3.50, "A-", 3.50),
                               (3.00, "B", 3.00), (2.00, "C", 2.00), (1.00, "D", 1.00), (0.00, "F", 0.00)]:
        if gpa >= min_gpa:
            return grade
    return "F"


# ৪র্থ বিষয়ের (Optional) GPA বোনাস শুধুমাত্র Class Nine ও Ten এর জন্য প্রযোজ্য (BD নিয়ম)।
# Four থেকে Eight পর্যন্ত ৪র্থ বিষয় থাকলেও তার মার্কস Total এ যোগ হবে, কিন্তু GPA বোনাস যোগ হবে না।
FOURTH_SUBJECT_BONUS_CLASSES = {"Nine", "Ten"}


def calculate_final_gpa(main_gpa, fourth_subject_point, num_main_groups):
    """অফিসিয়াল নিয়ম: Final GPA = (মূল বিষয়গুলোর মোট পয়েন্ট + ৪র্থ বিষয়ের বোনাস) ÷ মূল বিষয়ের সংখ্যা।
    অর্থাৎ বোনাস (৪র্থ বিষয়ের পয়েন্ট থেকে ২.০০ বাদ দিয়ে যা থাকে) সরাসরি GPA-তে যোগ হয় না —
    সেটাও মূল বিষয়ের সংখ্যা দিয়ে ভাগ হয়ে তারপর যোগ হয়। ফাইনাল GPA কখনো ৫.০০-এর বেশি হয় না।
    উদাহরণ: ৮টা মূল বিষয়ের মোট পয়েন্ট ৩৬ (GPA=4.50), ৪র্থ বিষয়ে A+ (5.00) হলে বোনাস = 5.00-2.00 = 3.00,
    Final GPA = (36 + 3.00) / 8 = 39/8 = 4.87"""
    if not num_main_groups:
        return round(main_gpa, 2)
    extra_gp = max(0.0, fourth_subject_point - 2.0)
    final_gpa = main_gpa + (extra_gp / num_main_groups)
    if final_gpa > 5.0:
        final_gpa = 5.0
    return round(final_gpa, 2)


def evaluate_paper(cq_full, mcq_full, cq_pass, mcq_pass, pass_marks, cq_ob, mcq_ob, total_ob):
    """একটা একক পত্র (paper) এর (paper_total, paper_pass) বের করে।
    - CQ+MCQ split মোডে থাকলে উভয় অংশ আলাদা করে Pass চেক হবে।
    - CQ-only পত্রে (যেমন Quran Majid) শুধু CQ Pass Mark চেক হবে।
    - পুরনো/Legacy সাবজেক্টে (CQ/MCQ সেট করা নাই) মোট Pass Marks দিয়ে চেক হবে।
    """
    if cq_full and cq_full > 0 and mcq_full and mcq_full > 0:
        cq_val = cq_ob if cq_ob is not None else 0.0
        mcq_val = mcq_ob if mcq_ob is not None else 0.0
        paper_pass = (cq_ob is not None) and (mcq_ob is not None) and cq_val >= cq_pass and mcq_val >= mcq_pass
        paper_total = cq_val + mcq_val
    elif cq_full and cq_full > 0:
        cq_val = cq_ob if cq_ob is not None else (total_ob if total_ob is not None else None)
        if cq_val is None:
            return 0.0, False
        paper_pass = cq_val >= cq_pass
        paper_total = cq_val
    else:
        val = total_ob if total_ob is not None else None
        if val is None:
            return 0.0, False
        paper_pass = val >= pass_marks
        paper_total = val

    return paper_total, paper_pass


def get_exam_subject_settings(cur, exam_id, subj_row):
    """একটা Subject-এর জন্য Exam-ভিত্তিক Override থাকলে সেটা রিটার্ন করে,
    না থাকলে Subject-এর ডিফল্ট (Class-wise) সেটিংস রিটার্ন করে (fallback)।
    subj_row ফরম্যাট: (id, subject_name, full_marks, pass_marks, is_optional,
                        cq_marks, mcq_marks, cq_pass_marks, mcq_pass_marks, combine_group)
    রিটার্ন করে: (full_marks, pass_marks, cq_marks, mcq_marks, cq_pass_marks, mcq_pass_marks, is_override)
    """
    subj_id = subj_row[0]
    default_full, default_pass = subj_row[2], subj_row[3]
    default_cq, default_mcq = subj_row[5], subj_row[6]
    default_cq_pass, default_mcq_pass = subj_row[7], subj_row[8]

    if exam_id is None:
        return default_full, default_pass, default_cq, default_mcq, default_cq_pass, default_mcq_pass, False

    cur.execute(
        "SELECT full_marks, pass_marks, cq_marks, mcq_marks, cq_pass_marks, mcq_pass_marks "
        "FROM exam_subject_settings WHERE exam_id=? AND subject_id=?",
        (exam_id, subj_id)
    )
    override = cur.fetchone()
    if override is None:
        return default_full, default_pass, default_cq, default_mcq, default_cq_pass, default_mcq_pass, False

    full_marks = override[0] if override[0] is not None else default_full
    pass_marks = override[1] if override[1] is not None else default_pass
    cq_marks = override[2] if override[2] is not None else default_cq
    mcq_marks = override[3] if override[3] is not None else default_mcq
    cq_pass_marks = override[4] if override[4] is not None else default_cq_pass
    mcq_pass_marks = override[5] if override[5] is not None else default_mcq_pass
    return full_marks, pass_marks, cq_marks, mcq_marks, cq_pass_marks, mcq_pass_marks, True


# ================= Database Init =================

def init_result_db():
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()

    cur.execute("""
        CREATE TABLE IF NOT EXISTS subjects (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            subject_name TEXT NOT NULL,
            student_class TEXT NOT NULL,
            full_marks REAL DEFAULT 100,
            pass_marks REAL DEFAULT 33,
            is_optional INTEGER DEFAULT 0
        )
    """)

    try:
        cur.execute("ALTER TABLE subjects ADD COLUMN is_optional INTEGER DEFAULT 0")
    except sqlite3.OperationalError:
        pass

    try:
        cur.execute("ALTER TABLE subjects ADD COLUMN cq_marks REAL DEFAULT 0")
    except sqlite3.OperationalError:
        pass

    try:
        cur.execute("ALTER TABLE subjects ADD COLUMN mcq_marks REAL DEFAULT 0")
    except sqlite3.OperationalError:
        pass

    try:
        cur.execute("ALTER TABLE subjects ADD COLUMN cq_pass_marks REAL DEFAULT 0")
    except sqlite3.OperationalError:
        pass

    try:
        cur.execute("ALTER TABLE subjects ADD COLUMN mcq_pass_marks REAL DEFAULT 0")
    except sqlite3.OperationalError:
        pass

    try:
        cur.execute("ALTER TABLE subjects ADD COLUMN combine_group TEXT DEFAULT NULL")
    except sqlite3.OperationalError:
        pass

    try:
        cur.execute("ALTER TABLE subjects ADD COLUMN pra_marks REAL DEFAULT 0")
    except sqlite3.OperationalError:
        pass

    try:
        cur.execute("ALTER TABLE subjects ADD COLUMN pra_pass_marks REAL DEFAULT 0")
    except sqlite3.OperationalError:
        pass

    cur.execute("""
        CREATE TABLE IF NOT EXISTS exams (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            exam_name TEXT NOT NULL,
            student_class TEXT NOT NULL,
            session TEXT
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS marks (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            exam_id INTEGER NOT NULL,
            student_id INTEGER NOT NULL,
            subject_id INTEGER NOT NULL,
            marks_obtained REAL,
            UNIQUE(exam_id, student_id, subject_id)
        )
    """)

    try:
        cur.execute("ALTER TABLE marks ADD COLUMN cq_obtained REAL")
    except sqlite3.OperationalError:
        pass

    try:
        cur.execute("ALTER TABLE marks ADD COLUMN mcq_obtained REAL")
    except sqlite3.OperationalError:
        pass

    # Exam-ভিত্তিক Subject Override (Exam Setting ট্যাব) — একই সাবজেক্টের জন্য
    # ভিন্ন ভিন্ন Exam-এ ভিন্ন Full Marks / Pass Marks / CQ-MCQ Pass Marks বসানো যায়।
    # কোনো ফিল্ড NULL থাকলে সেটা Subject-এর ডিফল্ট (Class-wise) মান থেকে নেয়া হয়।
    cur.execute("""
        CREATE TABLE IF NOT EXISTS exam_subject_settings (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            exam_id INTEGER NOT NULL,
            subject_id INTEGER NOT NULL,
            full_marks REAL,
            pass_marks REAL,
            cq_marks REAL,
            mcq_marks REAL,
            cq_pass_marks REAL,
            mcq_pass_marks REAL,
            UNIQUE(exam_id, subject_id)
        )
    """)

    try:
        cur.execute("ALTER TABLE exam_subject_settings ADD COLUMN pra_marks REAL")
    except sqlite3.OperationalError:
        pass

    try:
        cur.execute("ALTER TABLE exam_subject_settings ADD COLUMN pra_pass_marks REAL")
    except sqlite3.OperationalError:
        pass

    conn.commit()
    conn.close()


# ================= Class Nine-Ten (Alim) Default Subjects =================
# চূড়ান্ত ১৩টি পত্র — প্রতিটির CQ/MCQ Pass নিয়ম ও Combine Group সহ।
# ফরম্যাট: (subject_name, cq_marks, mcq_marks, full_marks, cq_pass, mcq_pass, combine_group, is_optional)
# combine_group = None মানে একক (Single Subject); is_optional=1 মানে ৪র্থ বিষয় (Mantiq)
NINE_TEN_SUBJECTS = [
    ("Quran Majid", 100, 0, 100, 33, 0, "quran_hadith", 0),
    ("Hadith Sharif", 100, 0, 100, 33, 0, "quran_hadith", 0),
    ("Arabic 1st", 100, 0, 100, 33, 0, "arabic", 0),
    ("Arabic 2nd", 100, 0, 100, 33, 0, "arabic", 0),
    ("Aqaid & Fiqh", 70, 30, 100, 22, 10, None, 0),
    ("English 1st", 100, 0, 100, 33, 0, "english", 0),
    ("English 2nd", 100, 0, 100, 33, 0, "english", 0),
    ("Bengali 1st", 70, 30, 100, 22, 10, "bengali", 0),
    ("Bengali 2nd", 70, 30, 100, 22, 10, "bengali", 0),
    ("Mathematics", 70, 30, 100, 22, 10, None, 0),
    ("Islamic History", 70, 30, 100, 22, 10, None, 0),
    ("ICT", 25, 25, 50, 8, 8, None, 0),
    ("Additional Subject: Mantiq", 100, 0, 100, 33, 0, None, 1),
]


# ================= Helper Functions =================

HEADER_FILL = PatternFill(start_color="2C3E50", end_color="2C3E50", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
THIN_BORDER = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin")
)
CENTER = Alignment(horizontal="center", vertical="center")


def style_header_row(ws, row_idx, col_count):
    for c in range(1, col_count + 1):
        cell = ws.cell(row=row_idx, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER
        cell.border = THIN_BORDER


def open_file_in_default_app(file_path):
    try:
        if sys.platform.startswith("win"):
            os.startfile(file_path)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", file_path])
        else:
            subprocess.Popen(["xdg-open", file_path])
    except Exception:
        pass


def autofit_columns(ws):
    """কলামের প্রশস্ততা কনটেন্ট অনুযায়ী অটো-সেট করে। Merged cell (যেমন হেডার টাইটেল)
    থাকলেও যেন এরর না হয়, তাই কলাম ইনডেক্স ধরে ধরে কাজ করে — কোনো cell.column_letter এর উপর নির্ভর করে না।"""
    max_col = ws.max_column
    for col_idx in range(1, max_col + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for row_idx in range(1, ws.max_row + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            try:
                if cell.value is not None:
                    max_len = max(max_len, len(str(cell.value)))
            except Exception:
                pass
        ws.column_dimensions[col_letter].width = max(10, max_len + 3)


# ================= Main Page View =================

class ResultsPage(ctk.CTkFrame):

    def __init__(self, parent):
        super().__init__(parent, fg_color=Theme.PAGE_BG)

        init_result_db()
        style_treeviews()

        # ---------- হেডার ব্যানার ----------
        header = ctk.CTkFrame(
            self, corner_radius=Theme.RADIUS, fg_color=Theme.PRIMARY_DARK, height=92
        )
        header.pack(fill="x", padx=20, pady=(18, 16))
        header.pack_propagate(False)

        accent_bar = ctk.CTkFrame(header, fg_color=Theme.ACCENT, width=6, corner_radius=3)
        accent_bar.pack(side="left", fill="y", padx=(16, 14), pady=16)

        text_col = ctk.CTkFrame(header, fg_color="transparent")
        text_col.pack(side="left", fill="y", pady=14)

        ctk.CTkLabel(
            text_col,
            text="🎓  Result Management",
            font=Theme.FONT_TITLE,
            text_color="white",
            anchor="w",
        ).pack(anchor="w")

        ctk.CTkLabel(
            text_col,
            text="সাবজেক্ট, মার্কস এন্ট্রি ও রেজাল্ট / মেরিট লিস্ট — একই জায়গায় পরিচালনা করুন",
            font=Theme.FONT_SUBTITLE,
            text_color="#C9D3E8",
            anchor="w",
        ).pack(anchor="w", pady=(2, 0))

        # ---------- ট্যাব ভিউ ----------
        self.tabview = ctk.CTkTabview(
            self,
            width=1200,
            corner_radius=Theme.RADIUS,
            fg_color=Theme.CARD,
            segmented_button_fg_color=Theme.PAGE_BG,
            segmented_button_selected_color=Theme.PRIMARY,
            segmented_button_selected_hover_color=Theme.PRIMARY_HOVER,
            segmented_button_unselected_color=Theme.PAGE_BG,
            text_color=("#1F2937", "white"),
        )
        self.tabview.pack(fill="both", expand=True, padx=20, pady=(0, 20))
        self.tabview._segmented_button.configure(font=("Segoe UI", 13, "bold"), height=38)

        self.tab_subjects = self.tabview.add("📚 Subjects")
        self.tab_examset = self.tabview.add("⚙ Exam Setting")
        self.tab_marks = self.tabview.add("📝 Marks Entry")
        self.tab_results = self.tabview.add("🏆 Result / Merit List")
        self.tab_ai = self.tabview.add("🤖 AI Assistant")

        self.build_subjects_tab(self.tab_subjects)
        self.build_exam_setting_tab(self.tab_examset)
        self.build_marks_tab(self.tab_marks)
        self.build_results_tab(self.tab_results)
        self.build_ai_tab(self.tab_ai)

    # ================= TAB 1 : SUBJECTS =====================
    def build_subjects_tab(self, parent):
        self.subj_editing_id = None
        self._subj_cell_editor = None

        form = ctk.CTkFrame(
            parent, corner_radius=Theme.RADIUS, fg_color=Theme.CARD,
            border_width=1, border_color=Theme.CARD_BORDER
        )
        form.pack(fill="x", padx=10, pady=(15, 10))

        ctk.CTkLabel(
            form, text="📚  নতুন সাবজেক্ট / এডিট", font=Theme.FONT_SECTION,
            text_color=Theme.PRIMARY, anchor="w"
        ).grid(row=0, column=0, columnspan=6, padx=12, pady=(14, 4), sticky="w")

        # ---- Row 1 : নাম, ক্লাস, CQ, MCQ, Full Marks ----
        self.subj_name_entry = ctk.CTkEntry(form, placeholder_text="Subject Name", width=260, corner_radius=Theme.RADIUS_SM, height=34)
        self.subj_name_entry.grid(row=1, column=0, padx=8, pady=6)

        self.subj_class_combo = ctk.CTkComboBox(form, values=CLASS_ORDER, width=110, state="readonly", corner_radius=Theme.RADIUS_SM, height=34, button_color=Theme.PRIMARY, button_hover_color=Theme.PRIMARY_HOVER)
        self.subj_class_combo.set("One")
        self.subj_class_combo.grid(row=1, column=1, padx=8, pady=6)

        self.subj_cq_entry = ctk.CTkEntry(form, placeholder_text="CQ Marks", width=100, corner_radius=Theme.RADIUS_SM, height=34)
        self.subj_cq_entry.insert(0, "70")
        self.subj_cq_entry.grid(row=1, column=2, padx=8, pady=6)

        self.subj_mcq_entry = ctk.CTkEntry(form, placeholder_text="MCQ Marks", width=100, corner_radius=Theme.RADIUS_SM, height=34)
        self.subj_mcq_entry.insert(0, "30")
        self.subj_mcq_entry.grid(row=1, column=3, padx=8, pady=6)

        self.subj_full_entry = ctk.CTkEntry(form, placeholder_text="Full Marks", width=100, corner_radius=Theme.RADIUS_SM, height=34)
        self.subj_full_entry.insert(0, "100")
        self.subj_full_entry.grid(row=1, column=4, padx=8, pady=6)

        # ---- Row 2 : CQ Pass, MCQ Pass, Pass Marks(মোট), Combine Group, Optional ----
        self.subj_cq_pass_entry = ctk.CTkEntry(form, placeholder_text="CQ Pass Mark", width=110, corner_radius=Theme.RADIUS_SM, height=34)
        self.subj_cq_pass_entry.insert(0, "22")
        self.subj_cq_pass_entry.grid(row=2, column=0, padx=8, pady=6, sticky="w")

        self.subj_mcq_pass_entry = ctk.CTkEntry(form, placeholder_text="MCQ Pass Mark", width=110, corner_radius=Theme.RADIUS_SM, height=34)
        self.subj_mcq_pass_entry.insert(0, "10")
        self.subj_mcq_pass_entry.grid(row=2, column=1, padx=8, pady=6, sticky="w")

        self.subj_pass_entry = ctk.CTkEntry(form, placeholder_text="Pass Marks (মোট)", width=110, corner_radius=Theme.RADIUS_SM, height=34)
        self.subj_pass_entry.insert(0, "33")
        self.subj_pass_entry.grid(row=2, column=2, padx=8, pady=6, sticky="w")

        self.subj_group_entry = ctk.CTkEntry(
            form, placeholder_text="Combine Group (যেমন: bengali) - ঐচ্ছিক", width=230, corner_radius=Theme.RADIUS_SM, height=34
        )
        self.subj_group_entry.grid(row=2, column=3, columnspan=2, padx=8, pady=6, sticky="w")

        self.subj_optional_var = ctk.BooleanVar(value=False)
        self.subj_optional_check = ctk.CTkCheckBox(
            form, text="৪র্থ বিষয় / Optional\n(এভারেজে গণনা হবেনা, শুধু বোনাস GPA)",
            variable=self.subj_optional_var, width=200, fg_color=Theme.PRIMARY, hover_color=Theme.PRIMARY_HOVER
        )
        self.subj_optional_check.grid(row=2, column=5, padx=8, pady=6, sticky="w")

        # ---- Row 3 : বাটন সমূহ ----
        self.subj_save_btn = ctk.CTkButton(
            form, text="➕ Add Subject", width=150, height=36, corner_radius=Theme.RADIUS_SM,
            fg_color=Theme.PRIMARY, hover_color=Theme.PRIMARY_HOVER, font=("Segoe UI", 13, "bold"),
            command=self.save_subject
        )
        self.subj_save_btn.grid(row=3, column=0, padx=8, pady=(10, 16), sticky="w")

        self.subj_cancel_btn = ctk.CTkButton(
            form, text="✖ Cancel", width=100, height=36, corner_radius=Theme.RADIUS_SM,
            fg_color=Theme.NEUTRAL, hover_color=Theme.NEUTRAL_HOVER, font=("Segoe UI", 13, "bold"),
            command=self.cancel_subject_edit
        )

        ctk.CTkButton(
            form, text="🗑 Delete Selected", width=160, height=36, corner_radius=Theme.RADIUS_SM,
            fg_color=Theme.DANGER, hover_color=Theme.DANGER_HOVER, font=("Segoe UI", 13, "bold"),
            command=self.delete_subject
        ).grid(row=3, column=2, columnspan=2, padx=8, pady=(10, 16), sticky="w")

        ctk.CTkButton(
            form, text="📥 Load Nine-Ten Subjects", width=200, height=36, corner_radius=Theme.RADIUS_SM,
            fg_color=Theme.SUCCESS, hover_color=Theme.SUCCESS_HOVER, font=("Segoe UI", 13, "bold"),
            command=self.load_nine_ten_subjects
        ).grid(row=3, column=4, columnspan=2, padx=8, pady=(10, 16), sticky="w")

        toolbar = ctk.CTkFrame(parent, fg_color="transparent")
        toolbar.pack(fill="x", padx=10, pady=(0, 10))

        ctk.CTkLabel(toolbar, text="🔍 Filter Class:", font=Theme.FONT_LABEL, text_color=Theme.PRIMARY).pack(side="left", padx=(0, 8))
        self.subj_filter_combo = ctk.CTkComboBox(
            toolbar, values=["All"] + CLASS_ORDER, width=150, state="readonly",
            corner_radius=Theme.RADIUS_SM, height=34, button_color=Theme.PRIMARY, button_hover_color=Theme.PRIMARY_HOVER,
            command=lambda choice: self.load_subjects()
        )
        self.subj_filter_combo.set("All")
        self.subj_filter_combo.pack(side="left")

        table_frame = ctk.CTkFrame(
            parent, corner_radius=Theme.RADIUS, fg_color=Theme.CARD,
            border_width=1, border_color=Theme.CARD_BORDER
        )
        table_frame.pack(fill="both", expand=True, padx=10, pady=(0, 15))

        columns = ("sl", "subject_name", "student_class", "cq_marks", "mcq_marks",
                   "full_marks", "cq_pass", "mcq_pass", "combine_group", "is_optional")
        self.subj_tree = ttk.Treeview(table_frame, columns=columns, show="headings", height=12, style="Modern.Treeview")

        headings = {
            "sl": "SL", "subject_name": "Subject Name", "student_class": "Class",
            "cq_marks": "CQ", "mcq_marks": "MCQ", "full_marks": "Full Marks",
            "cq_pass": "CQ Pass", "mcq_pass": "MCQ Pass",
            "combine_group": "Combine Group", "is_optional": "4th/Optional"
        }
        widths = {
            "sl": 40, "subject_name": 230, "student_class": 80,
            "cq_marks": 60, "mcq_marks": 60, "full_marks": 90,
            "cq_pass": 75, "mcq_pass": 80, "combine_group": 120, "is_optional": 95
        }

        for col in columns:
            self.subj_tree.heading(col, text=headings[col])
            anchor = "w" if col == "subject_name" else "center"
            self.subj_tree.column(col, width=widths[col], anchor=anchor)

        self.subj_tree.tag_configure("evenrow", background=Theme.ROW_EVEN[0])
        self.subj_tree.tag_configure("oddrow", background=Theme.ROW_ODD[0])
        self.subj_tree.pack(fill="both", expand=True, padx=10, pady=10)
        self.subj_tree.bind("<<TreeviewSelect>>", self.on_subject_select)
        self.subj_tree.bind("<Double-1>", self.on_subject_tree_double_click)

        self.load_subjects()

    def load_subjects(self):
        for row in self.subj_tree.get_children():
            self.subj_tree.delete(row)

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()

        selected_class = self.subj_filter_combo.get()
        if selected_class and selected_class != "All":
            cur.execute(
                "SELECT id, subject_name, student_class, cq_marks, mcq_marks, full_marks, "
                "cq_pass_marks, mcq_pass_marks, combine_group, is_optional "
                "FROM subjects WHERE student_class = ? ORDER BY id",
                (selected_class,)
            )
        else:
            cur.execute(
                "SELECT id, subject_name, student_class, cq_marks, mcq_marks, full_marks, "
                "cq_pass_marks, mcq_pass_marks, combine_group, is_optional "
                "FROM subjects"
            )

        rows = cur.fetchall()
        conn.close()

        rows.sort(key=lambda r: (class_sort_key(r[2]), r[0]))

        for index, row in enumerate(rows, start=1):
            db_id = row[0]
            (subj_name, student_class, cq_marks, mcq_marks, full_marks,
             cq_pass, mcq_pass, combine_group, is_optional) = row[1:]
            cq_display = int(cq_marks) if cq_marks else "–"
            mcq_display = int(mcq_marks) if mcq_marks else "–"
            cq_pass_display = int(cq_pass) if cq_pass else "–"
            mcq_pass_display = int(mcq_pass) if mcq_pass else "–"
            display_values = (index, subj_name, student_class, cq_display, mcq_display, full_marks,
                               cq_pass_display, mcq_pass_display, combine_group or "–",
                               "Yes" if is_optional else "No")
            tag = "evenrow" if index % 2 == 0 else "oddrow"
            self.subj_tree.insert("", "end", iid=str(db_id), values=display_values, tags=(tag,))

    # ================= INLINE (Excel-স্টাইল) EDIT =================
    def on_subject_tree_double_click(self, event):
        region = self.subj_tree.identify("region", event.x, event.y)
        if region != "cell":
            return

        row_id = self.subj_tree.identify_row(event.y)
        col_id = self.subj_tree.identify_column(event.x)
        if not row_id or not col_id:
            return

        columns = self.subj_tree["columns"]
        col_index = int(col_id.replace("#", "")) - 1
        if col_index < 0 or col_index >= len(columns):
            return
        col_name = columns[col_index]

        if col_name == "sl":
            return  # SL কলাম এডিট করা যাবে না, এটা অটো-গণনা হয়

        bbox = self.subj_tree.bbox(row_id, col_id)
        if not bbox:
            return
        x, y, width, height = bbox
        current_value = self.subj_tree.set(row_id, col_name)

        # আগে থেকে খোলা কোনো এডিটর থাকলে বন্ধ করে দাও
        if hasattr(self, "_subj_cell_editor") and self._subj_cell_editor is not None:
            try:
                self._subj_cell_editor.destroy()
            except Exception:
                pass
            self._subj_cell_editor = None

        if col_name == "student_class":
            editor = ttk.Combobox(self.subj_tree, values=CLASS_ORDER, state="readonly")
            editor.set(current_value if current_value in CLASS_ORDER else CLASS_ORDER[0])
        elif col_name == "is_optional":
            editor = ttk.Combobox(self.subj_tree, values=["No", "Yes"], state="readonly")
            editor.set(current_value if current_value in ("Yes", "No") else "No")
        else:
            editor = ttk.Entry(self.subj_tree)
            editor.insert(0, "" if current_value in ("–", "-") else current_value)
            editor.select_range(0, "end")

        editor.place(x=x, y=y, width=width, height=height)
        editor.focus_set()
        self._subj_cell_editor = editor

        def commit_edit(evt=None):
            if self._subj_cell_editor is None:
                return
            new_value = editor.get().strip()
            editor.destroy()
            self._subj_cell_editor = None
            self.update_subject_field(row_id, col_name, new_value)

        def cancel_edit(evt=None):
            if self._subj_cell_editor is not None:
                editor.destroy()
                self._subj_cell_editor = None

        editor.bind("<Return>", commit_edit)
        editor.bind("<KP_Enter>", commit_edit)
        editor.bind("<FocusOut>", commit_edit)
        editor.bind("<Escape>", cancel_edit)
        if col_name in ("student_class", "is_optional"):
            editor.bind("<<ComboboxSelected>>", commit_edit)

    def update_subject_field(self, row_id, col_name, new_value):
        db_id = int(row_id)

        field_map = {
            "subject_name": "subject_name",
            "student_class": "student_class",
            "cq_marks": "cq_marks",
            "mcq_marks": "mcq_marks",
            "full_marks": "full_marks",
            "cq_pass": "cq_pass_marks",
            "mcq_pass": "mcq_pass_marks",
            "combine_group": "combine_group",
            "is_optional": "is_optional",
        }
        db_col = field_map.get(col_name)
        if not db_col:
            return

        numeric_cols = {"cq_marks", "mcq_marks", "full_marks", "cq_pass_marks", "mcq_pass_marks"}

        if db_col in numeric_cols:
            try:
                new_value = float(new_value) if new_value != "" else 0.0
            except ValueError:
                messagebox.showwarning("Invalid Input", "এই ঘরে শুধু সংখ্যা দেওয়া যাবে।")
                self.load_subjects()
                return
        elif db_col == "is_optional":
            new_value = 1 if new_value.strip().lower() == "yes" else 0
        elif db_col == "combine_group":
            new_value = new_value if new_value else None
        elif db_col == "subject_name":
            if not new_value:
                messagebox.showwarning("Missing Info", "Subject Name খালি রাখা যাবে না।")
                self.load_subjects()
                return
        elif db_col == "student_class":
            if new_value not in CLASS_ORDER:
                messagebox.showwarning("Invalid Class", "সঠিক Class সিলেক্ট করুন।")
                self.load_subjects()
                return

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(f"UPDATE subjects SET {db_col}=? WHERE id=?", (new_value, db_id))
        conn.commit()
        conn.close()

        self.load_subjects()
        self.refresh_marks_class_options()
        self.refresh_results_class_options()

    def save_subject(self):
        name = self.subj_name_entry.get().strip()
        student_class = self.subj_class_combo.get().strip()
        cq_marks = self.subj_cq_entry.get().strip() or "0"
        mcq_marks = self.subj_mcq_entry.get().strip() or "0"
        full_marks = self.subj_full_entry.get().strip() or "100"
        cq_pass = self.subj_cq_pass_entry.get().strip() or "0"
        mcq_pass = self.subj_mcq_pass_entry.get().strip() or "0"
        pass_marks = self.subj_pass_entry.get().strip() or "33"
        combine_group = self.subj_group_entry.get().strip() or None
        is_optional = 1 if self.subj_optional_var.get() else 0

        if not name:
            messagebox.showwarning("Missing Info", "Subject Name অবশ্যই দিতে হবে।")
            return

        try:
            cq_marks = float(cq_marks)
            mcq_marks = float(mcq_marks)
            full_marks = float(full_marks)
            cq_pass = float(cq_pass)
            mcq_pass = float(mcq_pass)
            pass_marks = float(pass_marks)
        except ValueError:
            messagebox.showwarning("Invalid Input", "CQ / MCQ / Full Marks / Pass Marks সংখ্যা হতে হবে।")
            return

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()

        if self.subj_editing_id is None:
            cur.execute(
                "INSERT INTO subjects (subject_name, student_class, cq_marks, mcq_marks, full_marks, "
                "cq_pass_marks, mcq_pass_marks, pass_marks, combine_group, is_optional) "
                "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                (name, student_class, cq_marks, mcq_marks, full_marks,
                 cq_pass, mcq_pass, pass_marks, combine_group, is_optional)
            )
        else:
            cur.execute(
                "UPDATE subjects SET subject_name=?, student_class=?, cq_marks=?, mcq_marks=?, full_marks=?, "
                "cq_pass_marks=?, mcq_pass_marks=?, pass_marks=?, combine_group=?, is_optional=? WHERE id=?",
                (name, student_class, cq_marks, mcq_marks, full_marks,
                 cq_pass, mcq_pass, pass_marks, combine_group, is_optional, self.subj_editing_id)
            )

        conn.commit()
        conn.close()

        self.clear_subject_form()
        self.load_subjects()
        self.refresh_marks_class_options()
        self.refresh_results_class_options()

    def load_nine_ten_subjects(self):
        """চূড়ান্ত নিয়ম অনুযায়ী Class Nine ও Ten এর জন্য ১৩টি পত্র
        (CQ/MCQ Pass Rule ও Combine Group সহ) সম্পূর্ণরূপে REPLACE করে বসিয়ে দেয়।"""
        confirm = messagebox.askyesno(
            "Confirm - পুরনো ডেটা মুছে যাবে",
            "Class Nine ও Ten এর বর্তমান সব সাবজেক্ট মুছে ফেলে চূড়ান্ত নিয়ম অনুযায়ী "
            "১৩টি পত্র (Quran Majid, Hadith Sharif, Arabic 1st/2nd, Aqaid & Fiqh, "
            "English 1st/2nd, Bengali 1st/2nd, Mathematics, Islamic History, ICT, "
            "Additional Subject: Mantiq) — প্রতিটির CQ/MCQ Pass Rule ও Combine Group সহ "
            "বসানো হবে।\n\nএগিয়ে যেতে চান?"
        )
        if not confirm:
            return

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()

        # আগের Nine/Ten সাবজেক্ট গুলো সম্পূর্ণ মুছে ফেলা হচ্ছে (নাম/মার্কস যাই থাকুক না কেন)
        cur.execute("DELETE FROM subjects WHERE student_class IN ('Nine', 'Ten')")

        added_count = 0
        for student_class in ["Nine", "Ten"]:
            for subj_name, cq_marks, mcq_marks, full_marks, cq_pass, mcq_pass, combine_group, is_optional in NINE_TEN_SUBJECTS:
                pass_marks = cq_pass + mcq_pass
                cur.execute(
                    "INSERT INTO subjects (subject_name, student_class, cq_marks, mcq_marks, full_marks, "
                    "cq_pass_marks, mcq_pass_marks, pass_marks, combine_group, is_optional) "
                    "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    (subj_name, student_class, cq_marks, mcq_marks, full_marks,
                     cq_pass, mcq_pass, pass_marks, combine_group, is_optional)
                )
                added_count += 1

        conn.commit()
        conn.close()

        self.load_subjects()
        self.subj_filter_combo.set("Nine")
        self.load_subjects()
        self.refresh_marks_class_options()
        self.refresh_results_class_options()
        messagebox.showinfo(
            "Done",
            f"✅ Class Nine ও Ten এর পুরনো সাবজেক্ট মুছে ফেলে {added_count}টি "
            f"নতুন পত্র (CQ/MCQ Pass Rule ও Combine Group সহ) বসানো হয়েছে।"
        )

    def on_subject_select(self, event):
        selected = self.subj_tree.selection()
        if not selected:
            return
        db_id = int(selected[0])

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(
            "SELECT subject_name, student_class, cq_marks, mcq_marks, full_marks, "
            "cq_pass_marks, mcq_pass_marks, pass_marks, combine_group, is_optional "
            "FROM subjects WHERE id=?", (db_id,)
        )
        row = cur.fetchone()
        conn.close()

        if row is None:
            return

        self.subj_editing_id = db_id
        self.subj_name_entry.delete(0, "end")
        self.subj_name_entry.insert(0, row[0])
        self.subj_class_combo.set(row[1])
        self.subj_cq_entry.delete(0, "end")
        self.subj_cq_entry.insert(0, str(row[2]))
        self.subj_mcq_entry.delete(0, "end")
        self.subj_mcq_entry.insert(0, str(row[3]))
        self.subj_full_entry.delete(0, "end")
        self.subj_full_entry.insert(0, str(row[4]))
        self.subj_cq_pass_entry.delete(0, "end")
        self.subj_cq_pass_entry.insert(0, str(row[5]))
        self.subj_mcq_pass_entry.delete(0, "end")
        self.subj_mcq_pass_entry.insert(0, str(row[6]))
        self.subj_pass_entry.delete(0, "end")
        self.subj_pass_entry.insert(0, str(row[7]))
        self.subj_group_entry.delete(0, "end")
        if row[8]:
            self.subj_group_entry.insert(0, row[8])
        self.subj_optional_var.set(bool(row[9]))

        self.subj_save_btn.configure(text="💾 Update Subject", fg_color=Theme.SUCCESS, hover_color=Theme.SUCCESS_HOVER)
        self.subj_cancel_btn.grid(row=3, column=1, padx=8, pady=(10, 16), sticky="w")

    def cancel_subject_edit(self):
        self.clear_subject_form()

    def clear_subject_form(self):
        self.subj_editing_id = None
        self.subj_name_entry.delete(0, "end")
        self.subj_cq_entry.delete(0, "end")
        self.subj_cq_entry.insert(0, "70")
        self.subj_mcq_entry.delete(0, "end")
        self.subj_mcq_entry.insert(0, "30")
        self.subj_full_entry.delete(0, "end")
        self.subj_full_entry.insert(0, "100")
        self.subj_cq_pass_entry.delete(0, "end")
        self.subj_cq_pass_entry.insert(0, "22")
        self.subj_mcq_pass_entry.delete(0, "end")
        self.subj_mcq_pass_entry.insert(0, "10")
        self.subj_pass_entry.delete(0, "end")
        self.subj_pass_entry.insert(0, "33")
        self.subj_group_entry.delete(0, "end")
        self.subj_optional_var.set(False)
        self.subj_save_btn.configure(text="➕ Add Subject", fg_color=Theme.PRIMARY, hover_color=Theme.PRIMARY_HOVER)
        self.subj_cancel_btn.grid_forget()
        self.subj_tree.selection_remove(self.subj_tree.selection())

    def delete_subject(self):
        selected = self.subj_tree.selection()
        if not selected:
            messagebox.showwarning("No Selection", "Delete করার জন্য একটা Subject সিলেক্ট করুন।")
            return

        db_id = int(selected[0])
        confirm = messagebox.askyesno("Confirm Delete", "আপনি কি নিশ্চিত এই Subject ডিলিট করতে চান?\nএর সাথে সম্পর্কিত সব marks-ও মুছে যাবে।")
        if not confirm:
            return

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute("DELETE FROM subjects WHERE id=?", (db_id,))
        cur.execute("DELETE FROM marks WHERE subject_id=?", (db_id,))
        conn.commit()
        conn.close()

        self.clear_subject_form()
        self.load_subjects()
        self.refresh_marks_class_options()
        self.refresh_results_class_options()


    # ================= TAB 1.5 : EXAM SETTING (Exam-wise Override) =============
    EXAMSET_COLS = [
        ("sl", "S.L", 50, "center"),
        ("subject_name", "Subject Name", 240, "w"),
        ("cq", "CQ", 75, "center"),
        ("mcq", "MCQ", 75, "center"),
        ("pra", "Pra.", 75, "center"),
        ("cq_pass", "CQ Pass\nMark", 90, "center"),
        ("mcq_pass", "MCQ Pass\nMark", 90, "center"),
        ("pra_pass", "Pra. Pass\nMark", 90, "center"),
        ("total", "Total", 85, "center"),
        ("total_pass", "Total Pass\nMark", 95, "center"),
        ("combined_sub", "Combined Sub", 160, "center"),
        ("reset", "", 50, "center"),
    ]

    def build_exam_setting_tab(self, parent):
        self._examset_exam_lookup = {}
        self._examset_row_widgets = {}   # subj_id -> {col_key: widget}
        self._examset_row_frames = {}    # subj_id -> row CTkFrame (for zebra re-color)

        # ---------- টেবিলের সব কলাম একসাথে (স্ক্রল ছাড়াই) দেখানোর জন্য মেইন উইন্ডো যথেষ্ট চওড়া করে দেওয়া হচ্ছে ----------
        # (এখানে কোনো কলাম/ফন্ট/এন্ট্রি ছোট করা হচ্ছে না — শুধু উইন্ডোটাই বড় করে সবকিছু একসাথে দেখানো হচ্ছে)
        table_min_width = sum(w for _, _, w, _ in self.EXAMSET_COLS) + 140  # কলামগুলোর যোগফল + সাইড মার্জিন
        needed_w = max(1500, table_min_width)
        needed_h = 900
        try:
            root = self.winfo_toplevel()
            root.minsize(needed_w, needed_h)
            cur_w = root.winfo_width()
            cur_h = root.winfo_height()
            if cur_w < needed_w or cur_h < needed_h:
                root.geometry(f"{max(cur_w, needed_w)}x{max(cur_h, needed_h)}")
        except Exception:
            pass

        # ---------- হেডার কার্ড ----------
        top = ctk.CTkFrame(
            parent, corner_radius=Theme.RADIUS, fg_color=Theme.CARD,
            border_width=1, border_color=Theme.CARD_BORDER
        )
        top.pack(fill="x", padx=12, pady=(16, 12))

        title_row = ctk.CTkFrame(top, fg_color="transparent")
        title_row.pack(fill="x", padx=18, pady=(18, 4))
        ctk.CTkLabel(
            title_row, text="⚙", font=("Segoe UI", 26), text_color=Theme.ACCENT
        ).pack(side="left", padx=(0, 10))
        ctk.CTkLabel(
            title_row, text="Exam Setting", font=("Segoe UI", 24, "bold"), text_color=Theme.PRIMARY, anchor="w"
        ).pack(side="left")
        ctk.CTkLabel(
            title_row, text="●  Live Editing", font=("Segoe UI", 11, "bold"), text_color=Theme.SUCCESS,
            fg_color=("#E4F7EE", "#123324"), corner_radius=20, width=110, height=26
        ).pack(side="left", padx=(14, 0))

        self.examset_summary_label = ctk.CTkLabel(
            title_row, text="", font=("Segoe UI", 12, "bold"), text_color=Theme.TEXT_MUTED[0],
            fg_color=Theme.PAGE_BG, corner_radius=20, width=190, height=28
        )
        self.examset_summary_label.pack(side="right", padx=(0, 4))

        ctk.CTkLabel(
            top,
            text="একটা নির্দিষ্ট Exam-এর জন্য সাবজেক্টের CQ / MCQ / Pra. মার্ক ও পাস মার্ক সরাসরি এখানে বসিয়ে দিন — "
                 "প্রতিটা ঘর সবসময় এডিটেবল, ক্লিক করেই লিখতে পারবেন। খালি রাখলে ডিফল্ট মান কাজ করবে।",
            font=Theme.FONT_BODY, text_color=Theme.TEXT_MUTED, anchor="w", justify="left", wraplength=1150
        ).pack(anchor="w", padx=18, pady=(0, 16))

        # ---------- Class / Exam সিলেকশন + Save/Update ----------
        row1 = ctk.CTkFrame(top, fg_color=Theme.PAGE_BG, corner_radius=Theme.RADIUS_SM)
        row1.pack(fill="x", padx=16, pady=(0, 12), ipady=10)

        ctk.CTkLabel(row1, text="Class", font=Theme.FONT_LABEL, text_color=Theme.PRIMARY).pack(side="left", padx=(16, 8))
        self.examset_class_combo = ctk.CTkComboBox(
            row1, values=CLASS_ORDER, width=140, height=40, state="readonly",
            corner_radius=Theme.RADIUS_SM, font=("Segoe UI", 13, "bold"),
            button_color=Theme.PRIMARY, button_hover_color=Theme.PRIMARY_HOVER,
            command=lambda choice: self.on_examset_class_change()
        )
        self.examset_class_combo.set("Nine")
        self.examset_class_combo.pack(side="left", padx=(0, 24))

        ctk.CTkLabel(row1, text="Exam Name", font=Theme.FONT_LABEL, text_color=Theme.PRIMARY).pack(side="left", padx=(0, 8))
        self.examset_exam_combo = ctk.CTkComboBox(
            row1, values=[], width=260, height=40, state="readonly",
            corner_radius=Theme.RADIUS_SM, font=("Segoe UI", 13, "bold"),
            button_color=Theme.PRIMARY, button_hover_color=Theme.PRIMARY_HOVER,
            command=lambda choice: self.load_examset_subjects()
        )
        self.examset_exam_combo.pack(side="left", padx=(0, 24))

        ctk.CTkButton(
            row1, text="💾  Save", width=120, height=40, corner_radius=Theme.RADIUS_SM,
            fg_color=Theme.SUCCESS, hover_color=Theme.SUCCESS_HOVER, font=("Segoe UI", 14, "bold"),
            command=self.examset_save_all
        ).pack(side="left", padx=(0, 12))

        ctk.CTkButton(
            row1, text="🔄  Update", width=120, height=40, corner_radius=Theme.RADIUS_SM,
            fg_color=Theme.PRIMARY, hover_color=Theme.PRIMARY_HOVER, font=("Segoe UI", 14, "bold"),
            command=self.load_examset_subjects
        ).pack(side="left")

        # ---------- বাল্ক অটো-আপডেট ----------
        row2 = ctk.CTkFrame(top, fg_color="transparent")
        row2.pack(fill="x", padx=16, pady=(0, 16))

        ctk.CTkLabel(
            row2, text="⚡ Bulk Auto-Update:", font=Theme.FONT_LABEL, text_color=Theme.PRIMARY
        ).pack(side="left", padx=(0, 10))
        ctk.CTkLabel(row2, text="Pass %:", font=Theme.FONT_BODY).pack(side="left", padx=(0, 5))
        self.examset_pct_entry = ctk.CTkEntry(row2, width=70, corner_radius=Theme.RADIUS_SM, height=36)
        self.examset_pct_entry.insert(0, "33")
        self.examset_pct_entry.pack(side="left", padx=(0, 10))
        ctk.CTkButton(
            row2, text="⚡ Apply to ALL Subjects", width=210, height=36,
            corner_radius=Theme.RADIUS_SM, fg_color=Theme.WARNING, hover_color=Theme.WARNING_HOVER,
            font=("Segoe UI", 12, "bold"), command=self.apply_pass_percent_all
        ).pack(side="left")
        ctk.CTkLabel(
            row2, text="(Total-এর উপর ভিত্তি করে সব Pass Mark অটো ক্যালকুলেট হবে)",
            font=("Segoe UI", 11), text_color=Theme.TEXT_MUTED
        ).pack(side="left", padx=(10, 0))

        # ---------- টেবিল কার্ড ----------
        table_card = ctk.CTkFrame(
            parent, corner_radius=Theme.RADIUS, fg_color=Theme.CARD,
            border_width=1, border_color=Theme.CARD_BORDER
        )
        table_card.pack(fill="both", expand=True, padx=12, pady=(0, 16))

        # হেডার বার (স্থির, স্ক্রল হয় না) — দুই স্তরের হেডার: গ্রুপ লেবেল + কলাম লেবেল
        header_wrap = ctk.CTkFrame(table_card, fg_color="transparent")
        header_wrap.pack(fill="x", padx=10, pady=(10, 0))

        group_bar = ctk.CTkFrame(header_wrap, fg_color="transparent", height=28)
        group_bar.pack(fill="x")
        group_bar.pack_propagate(False)
        GROUPS = [
            (["sl", "subject_name"], "Subject", Theme.PRIMARY_DARK),
            (["cq", "mcq", "pra", "total"], "Marks (Full)", Theme.PRIMARY),
            (["cq_pass", "mcq_pass", "pra_pass", "total_pass"], "Pass Marks", Theme.SUCCESS),
            (["combined_sub", "reset"], "Setup", Theme.PURPLE),
        ]
        col_index_of = {key: i for i, (key, *_r) in enumerate(self.EXAMSET_COLS)}
        for keys, glabel, gcolor in GROUPS:
            span = len(keys)
            start = col_index_of[keys[0]]
            chip = ctk.CTkLabel(
                group_bar, text=glabel, font=("Segoe UI", 10, "bold"), text_color="white",
                fg_color=gcolor, corner_radius=8, height=22
            )
            chip.grid(row=0, column=start, columnspan=span, sticky="ew", padx=3, pady=2)

        header_bar = ctk.CTkFrame(header_wrap, fg_color=Theme.HEADER_ROW, corner_radius=Theme.RADIUS_SM, height=54)
        header_bar.pack(fill="x", pady=(4, 0))
        header_bar.pack_propagate(False)
        for idx, (key, label, width, align) in enumerate(self.EXAMSET_COLS):
            header_bar.grid_columnconfigure(idx, minsize=width)
            group_bar.grid_columnconfigure(idx, minsize=width)
            ctk.CTkLabel(
                header_bar, text=label, font=("Segoe UI", 12, "bold"), text_color="white",
                justify="center", anchor="center"
            ).grid(row=0, column=idx, sticky="nsew", padx=2, pady=4)

        # স্ক্রলযোগ্য রো-এরিয়া
        self.examset_scroll = ctk.CTkScrollableFrame(
            table_card, fg_color="transparent", corner_radius=0
        )
        self.examset_scroll.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        for idx, (key, label, width, align) in enumerate(self.EXAMSET_COLS):
            self.examset_scroll.grid_columnconfigure(idx, minsize=width)

        self.on_examset_class_change()

    def on_examset_class_change(self):
        student_class = self.examset_class_combo.get()
        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(
            "SELECT id, exam_name, session FROM exams WHERE student_class=? ORDER BY id DESC",
            (student_class,)
        )
        rows = cur.fetchall()
        conn.close()

        self._examset_exam_lookup = {f"{name} ({session})" if session else name: eid for eid, name, session in rows}
        labels = list(self._examset_exam_lookup.keys())
        self.examset_exam_combo.configure(values=labels)
        if labels:
            self.examset_exam_combo.set(labels[0])
        else:
            self.examset_exam_combo.set("")
        self.load_examset_subjects()

    def _examset_entry(self, parent, initial_text, width, tint=None):
        entry = ctk.CTkEntry(
            parent, width=width - 14, height=36, corner_radius=Theme.RADIUS_SM,
            font=("Segoe UI", 13, "bold"), justify="center",
            fg_color=tint or ("#FFFFFF", "#1E2536"),
            border_width=1, border_color=Theme.CARD_BORDER,
            text_color=Theme.PRIMARY_DARK
        )
        if initial_text:
            entry.insert(0, str(initial_text))
        entry.bind("<Return>", lambda e: self.examset_save_all())
        entry.bind("<KP_Enter>", lambda e: self.examset_save_all())
        return entry

    def load_examset_subjects(self):
        for child in self.examset_scroll.winfo_children():
            child.destroy()
        self._examset_row_widgets = {}
        self._examset_row_frames = {}

        student_class = self.examset_class_combo.get()
        exam_label = self.examset_exam_combo.get()
        exam_id = self._examset_exam_lookup.get(exam_label)

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(
            "SELECT id, subject_name, full_marks, pass_marks, is_optional, "
            "cq_marks, mcq_marks, cq_pass_marks, mcq_pass_marks, combine_group, "
            "pra_marks, pra_pass_marks "
            "FROM subjects WHERE student_class=? ORDER BY id",
            (student_class,)
        )
        rows = cur.fetchall()

        col_widths = {key: width for key, _, width, _ in self.EXAMSET_COLS}
        MARKS_TINT = ("#EAF2FF", "#1C2A42")
        PASS_TINT = ("#EAFBF3", "#16302A")
        COMBINE_TINT = ("#F5EEFF", "#2A2140")
        overridden_count = 0

        for index, r in enumerate(rows, start=1):
            subj_id, sname = r[0], r[1]
            (def_full, def_pass, def_cq, def_mcq, def_cq_pass, def_mcq_pass,
             def_combined, def_pra, def_pra_pass) = r[2], r[3], r[5], r[6], r[7], r[8], r[9], r[10], r[11]

            override = None
            if exam_id:
                cur.execute(
                    "SELECT full_marks, pass_marks, cq_marks, mcq_marks, cq_pass_marks, mcq_pass_marks, "
                    "pra_marks, pra_pass_marks "
                    "FROM exam_subject_settings WHERE exam_id=? AND subject_id=?",
                    (exam_id, subj_id)
                )
                override = cur.fetchone()
            ov = override if override else (None, None, None, None, None, None, None, None)
            if override:
                overridden_count += 1

            eff_cq = ov[2] if ov[2] is not None else def_cq
            eff_mcq = ov[3] if ov[3] is not None else def_mcq
            eff_pra = ov[6] if ov[6] is not None else def_pra
            eff_cq_pass = ov[4] if ov[4] is not None else def_cq_pass
            eff_mcq_pass = ov[5] if ov[5] is not None else def_mcq_pass
            eff_pra_pass = ov[7] if ov[7] is not None else def_pra_pass
            eff_total = ov[0] if ov[0] is not None else def_full
            eff_total_pass = ov[1] if ov[1] is not None else def_pass

            row_bg = "#FFF6DC" if override else (Theme.ROW_EVEN[0] if index % 2 == 0 else Theme.ROW_ODD[0])
            row_frame = ctk.CTkFrame(
                self.examset_scroll, fg_color=row_bg, corner_radius=10,
                border_width=1, border_color=("#F0D998" if override else Theme.CARD_BORDER[0])
            )
            row_frame.grid(row=index - 1, column=0, columnspan=len(self.EXAMSET_COLS), sticky="ew", pady=4, padx=2)
            for idx, (key, _, width, _) in enumerate(self.EXAMSET_COLS):
                row_frame.grid_columnconfigure(idx, minsize=width)
            self._examset_row_frames[subj_id] = row_frame

            widgets = {}

            badge_color = Theme.WARNING if override else Theme.NEUTRAL
            ctk.CTkLabel(
                row_frame, text=str(index), font=("Segoe UI", 12, "bold"), text_color="white",
                fg_color=badge_color, corner_radius=14, width=28, height=28
            ).grid(row=0, column=0, padx=(6, 2), pady=8)

            name_prefix = "🟡 " if override else ""
            ctk.CTkLabel(row_frame, text=f"{name_prefix}{sname}", font=("Segoe UI", 13, "bold"), anchor="w",
                         width=col_widths["subject_name"] - 14, text_color=Theme.PRIMARY_DARK
                         ).grid(row=0, column=1, sticky="w", padx=8, pady=8)

            def add_entry(col_idx, key, value, tint):
                e = self._examset_entry(row_frame, fmt_num(value) if value else "", col_widths[key], tint=tint)
                e.grid(row=0, column=col_idx, padx=3, pady=6)
                widgets[key] = e

            add_entry(2, "cq", eff_cq, MARKS_TINT)
            add_entry(3, "mcq", eff_mcq, MARKS_TINT)
            add_entry(4, "pra", eff_pra, MARKS_TINT)
            add_entry(5, "cq_pass", eff_cq_pass, PASS_TINT)
            add_entry(6, "mcq_pass", eff_mcq_pass, PASS_TINT)
            add_entry(7, "pra_pass", eff_pra_pass, PASS_TINT)
            add_entry(8, "total", eff_total, MARKS_TINT)
            add_entry(9, "total_pass", eff_total_pass, PASS_TINT)

            combined_entry = self._examset_entry(
                row_frame, def_combined or "", col_widths["combined_sub"], tint=COMBINE_TINT
            )
            combined_entry.grid(row=0, column=10, padx=3, pady=6)
            widgets["combined_sub"] = combined_entry

            ctk.CTkButton(
                row_frame, text="↺", width=36, height=36, corner_radius=18,
                fg_color="transparent", hover_color=Theme.DANGER, text_color=Theme.DANGER,
                border_width=1, border_color=Theme.DANGER, font=("Segoe UI", 14, "bold"),
                command=lambda sid=subj_id: self.examset_reset_subject(sid)
            ).grid(row=0, column=11, padx=(3, 6), pady=6)

            self._examset_row_widgets[subj_id] = widgets

        conn.close()

        if hasattr(self, "examset_summary_label"):
            if rows:
                self.examset_summary_label.configure(
                    text=f"📊 {len(rows)} Subjects  •  🟡 {overridden_count} Overridden"
                )
            else:
                self.examset_summary_label.configure(text="")

        if not rows:
            ctk.CTkLabel(
                self.examset_scroll, text="এই ক্লাসে কোনো সাবজেক্ট পাওয়া যায়নি — আগে Subjects ট্যাব থেকে সাবজেক্ট যোগ করুন।",
                font=Theme.FONT_BODY, text_color=Theme.TEXT_MUTED
            ).grid(row=0, column=0, columnspan=len(self.EXAMSET_COLS), pady=30)

    def examset_reset_subject(self, subject_id):
        exam_label = self.examset_exam_combo.get()
        exam_id = self._examset_exam_lookup.get(exam_label)
        if not exam_id:
            messagebox.showwarning("No Exam", "আগে একটা Exam সিলেক্ট করুন।")
            return
        confirm = messagebox.askyesno("Confirm Reset", "এই Subject-এর Exam Override মুছে ডিফল্ট মানে ফেরত নিতে চান?")
        if not confirm:
            return
        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute("DELETE FROM exam_subject_settings WHERE exam_id=? AND subject_id=?", (exam_id, subject_id))
        conn.commit()
        conn.close()
        self.load_examset_subjects()

    def examset_save_all(self):
        """সব রো একসাথে সেভ করে — 'Save' বাটনে বা যেকোনো ঘরে Enter চাপলে কল হয়।"""
        exam_label = self.examset_exam_combo.get()
        exam_id = self._examset_exam_lookup.get(exam_label)
        if not exam_id:
            messagebox.showwarning("No Exam", "আগে একটা Exam সিলেক্ট বা তৈরি করুন (Marks Entry ট্যাব থেকে ➕ New Exam)।")
            return

        field_map = {
            "cq": "cq_marks", "mcq": "mcq_marks", "pra": "pra_marks",
            "cq_pass": "cq_pass_marks", "mcq_pass": "mcq_pass_marks", "pra_pass": "pra_pass_marks",
            "total": "full_marks", "total_pass": "pass_marks",
        }

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()

        for subject_id, widgets in self._examset_row_widgets.items():
            values = {}
            bad_field = None
            for key, db_col in field_map.items():
                text = widgets[key].get().strip()
                if text == "":
                    values[db_col] = None
                    continue
                try:
                    values[db_col] = float(text)
                except ValueError:
                    bad_field = key
                    break
            if bad_field:
                messagebox.showwarning(
                    "Invalid Input",
                    f"Subject ID {subject_id}-এর '{bad_field}' ঘরে শুধু সংখ্যা দেওয়া যাবে (খালি রাখলে ডিফল্ট মান ব্যবহার হবে)।"
                )
                conn.close()
                return

            cur.execute(
                "SELECT id FROM exam_subject_settings WHERE exam_id=? AND subject_id=?",
                (exam_id, subject_id)
            )
            existing = cur.fetchone()
            if all(v is None for v in values.values()):
                if existing:
                    cur.execute("DELETE FROM exam_subject_settings WHERE id=?", (existing[0],))
            elif existing:
                set_clause = ", ".join(f"{col}=?" for col in values)
                cur.execute(
                    f"UPDATE exam_subject_settings SET {set_clause} WHERE id=?",
                    (*values.values(), existing[0])
                )
            else:
                cols = ", ".join(values.keys())
                placeholders = ", ".join("?" for _ in values)
                cur.execute(
                    f"INSERT INTO exam_subject_settings (exam_id, subject_id, {cols}) VALUES (?, ?, {placeholders})",
                    (exam_id, subject_id, *values.values())
                )

            combined_text = widgets["combined_sub"].get().strip() or None
            cur.execute("UPDATE subjects SET combine_group=? WHERE id=?", (combined_text, subject_id))

        conn.commit()
        conn.close()
        self.load_examset_subjects()
        messagebox.showinfo("Saved", "✅ Exam Setting সেভ হয়ে গেছে।")

    def apply_pass_percent_all(self):
        exam_label = self.examset_exam_combo.get()
        exam_id = self._examset_exam_lookup.get(exam_label)
        if not exam_id:
            messagebox.showwarning("No Exam", "আগে একটা Exam সিলেক্ট বা তৈরি করুন (Marks Entry ট্যাব থেকে ➕ New Exam)।")
            return

        pct_text = self.examset_pct_entry.get().strip()
        try:
            pct = float(pct_text)
        except ValueError:
            messagebox.showwarning("Invalid Input", "সঠিক Pass % দিন (যেমন 33)।")
            return
        if pct <= 0 or pct > 100:
            messagebox.showwarning("Invalid Input", "Pass % অবশ্যই ০ থেকে ১০০ এর মধ্যে হতে হবে।")
            return

        student_class = self.examset_class_combo.get()
        confirm = messagebox.askyesno(
            "Confirm Bulk Update",
            f"'{student_class}' ক্লাসের '{exam_label}' পরীক্ষার সব সাবজেক্টের Pass Mark / CQ Pass / MCQ Pass / Pra. Pass "
            f"{pct:g}% হারে (Total অনুযায়ী) অটো ক্যালকুলেট হয়ে Override হিসেবে বসে যাবে।\n\nআগের কোনো Override Pass Mark "
            "থাকলে তা প্রতিস্থাপিত হবে (CQ/MCQ/Pra. Marks Override অপরিবর্তিত থাকবে)। এগিয়ে যেতে চান?"
        )
        if not confirm:
            return

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(
            "SELECT id, subject_name, full_marks, pass_marks, is_optional, "
            "cq_marks, mcq_marks, cq_pass_marks, mcq_pass_marks, combine_group, "
            "pra_marks, pra_pass_marks "
            "FROM subjects WHERE student_class=? ORDER BY id",
            (student_class,)
        )
        rows = cur.fetchall()

        updated = 0
        for r in rows:
            subj_id = r[0]
            def_full, def_cq, def_mcq, def_pra = r[2], r[5], r[6], r[10]

            cur.execute(
                "SELECT full_marks, cq_marks, mcq_marks, pra_marks "
                "FROM exam_subject_settings WHERE exam_id=? AND subject_id=?",
                (exam_id, subj_id)
            )
            ov = cur.fetchone() or (None, None, None, None)
            eff_full = ov[0] if ov[0] is not None else def_full
            eff_cq = ov[1] if ov[1] is not None else def_cq
            eff_mcq = ov[2] if ov[2] is not None else def_mcq
            eff_pra = ov[3] if ov[3] is not None else def_pra

            new_pass = round((eff_full or 0) * pct / 100.0, 2)
            new_cq_pass = round(eff_cq * pct / 100.0, 2) if eff_cq else None
            new_mcq_pass = round(eff_mcq * pct / 100.0, 2) if eff_mcq else None
            new_pra_pass = round(eff_pra * pct / 100.0, 2) if eff_pra else None

            cur.execute(
                "SELECT id FROM exam_subject_settings WHERE exam_id=? AND subject_id=?",
                (exam_id, subj_id)
            )
            existing = cur.fetchone()
            if existing:
                cur.execute(
                    "UPDATE exam_subject_settings SET pass_marks=?, cq_pass_marks=?, mcq_pass_marks=?, "
                    "pra_pass_marks=? WHERE id=?",
                    (new_pass, new_cq_pass, new_mcq_pass, new_pra_pass, existing[0])
                )
            else:
                cur.execute(
                    "INSERT INTO exam_subject_settings "
                    "(exam_id, subject_id, pass_marks, cq_pass_marks, mcq_pass_marks, pra_pass_marks) "
                    "VALUES (?, ?, ?, ?, ?, ?)",
                    (exam_id, subj_id, new_pass, new_cq_pass, new_mcq_pass, new_pra_pass)
                )
            updated += 1

        conn.commit()
        conn.close()

        self.load_examset_subjects()
        messagebox.showinfo("Done", f"✅ {updated}টি সাবজেক্টের Pass Mark {pct:g}% হারে অটো আপডেট হয়ে গেছে।")

    # ================= TAB 2 : MARKS ENTRY ===================
    def build_marks_tab(self, parent):
        top = ctk.CTkFrame(
            parent, corner_radius=Theme.RADIUS, fg_color=Theme.CARD,
            border_width=1, border_color=Theme.CARD_BORDER
        )
        top.pack(fill="x", padx=10, pady=(15, 10))

        row1 = ctk.CTkFrame(top, fg_color="transparent")
        row1.pack(fill="x", padx=12, pady=(14, 8))

        ctk.CTkLabel(row1, text="Class:", font=Theme.FONT_LABEL, text_color=Theme.PRIMARY).pack(side="left", padx=(0, 5))
        self.marks_class_combo = ctk.CTkComboBox(
            row1, values=CLASS_ORDER, width=130, state="readonly", corner_radius=Theme.RADIUS_SM, height=34,
            button_color=Theme.PRIMARY, button_hover_color=Theme.PRIMARY_HOVER,
            command=lambda choice: self.on_marks_class_change()
        )
        self.marks_class_combo.set("One")
        self.marks_class_combo.pack(side="left", padx=(0, 20))

        ctk.CTkLabel(row1, text="Exam:", font=Theme.FONT_LABEL, text_color=Theme.PRIMARY).pack(side="left", padx=(0, 5))
        self.marks_exam_combo = ctk.CTkComboBox(
            row1, values=[], width=200, state="readonly", corner_radius=Theme.RADIUS_SM, height=34,
            button_color=Theme.PRIMARY, button_hover_color=Theme.PRIMARY_HOVER,
            command=lambda choice: self.refresh_marks_subject_options()
        )
        self.marks_exam_combo.pack(side="left", padx=(0, 10))

        ctk.CTkButton(
            row1, text="➕ New Exam", width=120, height=34, corner_radius=Theme.RADIUS_SM,
            fg_color=Theme.PURPLE, hover_color=Theme.PURPLE_HOVER, font=("Segoe UI", 12, "bold"),
            command=self.open_new_exam_dialog
        ).pack(side="left", padx=(0, 10))

        ctk.CTkButton(
            row1, text="✏ Rename Exam", width=130, height=34, corner_radius=Theme.RADIUS_SM,
            fg_color=Theme.WARNING, hover_color=Theme.WARNING_HOVER, font=("Segoe UI", 12, "bold"),
            command=self.open_edit_exam_dialog
        ).pack(side="left", padx=(0, 20))

        row2 = ctk.CTkFrame(top, fg_color="transparent")
        row2.pack(fill="x", padx=12, pady=(0, 14))

        ctk.CTkLabel(row2, text="Subject:", font=Theme.FONT_LABEL, text_color=Theme.PRIMARY).pack(side="left", padx=(0, 5))
        self.marks_subject_combo = ctk.CTkComboBox(
            row2, values=[], width=180, state="readonly", corner_radius=Theme.RADIUS_SM, height=34,
            button_color=Theme.PRIMARY, button_hover_color=Theme.PRIMARY_HOVER
        )
        self.marks_subject_combo.pack(side="left", padx=(0, 20))

        ctk.CTkButton(
            row2, text="🔄 Load Students", width=150, height=34, corner_radius=Theme.RADIUS_SM,
            fg_color=Theme.ACCENT, hover_color=Theme.ACCENT_HOVER, font=("Segoe UI", 12, "bold"),
            command=self.load_marks_entry_grid
        ).pack(side="left", padx=(0, 10))

        self.marks_save_btn = ctk.CTkButton(
            row2, text="💾 Save All Marks", width=170, height=34, corner_radius=Theme.RADIUS_SM,
            fg_color=Theme.SUCCESS, hover_color=Theme.SUCCESS_HOVER, font=("Segoe UI", 12, "bold"),
            command=self.save_all_marks
        )
        self.marks_save_btn.pack(side="left", padx=(0, 10))

        ctk.CTkButton(
            row2, text="📄 Excel Template (Class-wise)", width=220, height=34, corner_radius=Theme.RADIUS_SM,
            fg_color=Theme.WARNING, hover_color=Theme.WARNING_HOVER, font=("Segoe UI", 12, "bold"),
            command=self.download_marks_template
        ).pack(side="left", padx=(0, 10))

        ctk.CTkButton(
            row2, text="📤 Upload Marks (Excel)", width=190, height=34, corner_radius=Theme.RADIUS_SM,
            fg_color=Theme.PURPLE, hover_color=Theme.PURPLE_HOVER, font=("Segoe UI", 12, "bold"),
            command=self.upload_marks_excel
        ).pack(side="left")

        self.marks_scroll = ctk.CTkScrollableFrame(
            parent, label_text="", corner_radius=Theme.RADIUS, fg_color=Theme.CARD,
            border_width=1, border_color=Theme.CARD_BORDER
        )
        self.marks_scroll.pack(fill="both", expand=True, padx=10, pady=(0, 15))

        self.marks_entry_widgets = {}
        self.marks_current_subjects = []

        self.refresh_marks_class_options()

    def refresh_marks_class_options(self):
        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute("SELECT DISTINCT student_class FROM subjects")
        classes = [r[0] for r in cur.fetchall()]
        conn.close()
        classes.sort(key=class_sort_key)
        values = classes if classes else CLASS_ORDER
        self.marks_class_combo.configure(values=values)
        if self.marks_class_combo.get() not in values and values:
            self.marks_class_combo.set(values[0])
        self.on_marks_class_change()

    def on_marks_class_change(self):
        self.refresh_exam_dropdown(self.marks_class_combo, self.marks_exam_combo)
        self.refresh_marks_subject_options()

    def refresh_marks_subject_options(self):
        student_class = self.marks_class_combo.get()
        exam_label = self.marks_exam_combo.get()
        exam_id = self._exam_lookup.get(exam_label) if hasattr(self, "_exam_lookup") else None

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(
            "SELECT id, subject_name, full_marks, pass_marks, is_optional, "
            "cq_marks, mcq_marks, cq_pass_marks, mcq_pass_marks, combine_group "
            "FROM subjects WHERE student_class=? ORDER BY id",
            (student_class,)
        )
        rows = cur.fetchall()

        self._marks_subject_lookup = {}
        labels = []
        for r in rows:
            sid, sname, is_optional = r[0], r[1], r[4]
            full_marks, _, cq_marks, mcq_marks, _, _, _ = get_exam_subject_settings(cur, exam_id, r)
            label = f"{sname} (Optional)" if is_optional else sname
            self._marks_subject_lookup[label] = (sid, sname, full_marks, is_optional, cq_marks, mcq_marks)
            labels.append(label)
        conn.close()

        self.marks_subject_combo.configure(values=labels)
        if labels:
            self.marks_subject_combo.set(labels[0])
        else:
            self.marks_subject_combo.set("")

    def refresh_exam_dropdown(self, class_combo, exam_combo):
        student_class = class_combo.get()
        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(
            "SELECT id, exam_name, session FROM exams WHERE student_class=? ORDER BY id DESC",
            (student_class,)
        )
        rows = cur.fetchall()
        conn.close()

        self._exam_lookup = {f"{name} ({session})" if session else name: eid for eid, name, session in rows}
        labels = list(self._exam_lookup.keys())
        exam_combo.configure(values=labels)
        if labels:
            exam_combo.set(labels[0])
        else:
            exam_combo.set("")

    def open_new_exam_dialog(self):
        dialog = ctk.CTkToplevel(self)
        dialog.title("নতুন Exam যোগ করুন")
        dialog.geometry("380x440")
        dialog.configure(fg_color=Theme.PAGE_BG)
        dialog.grab_set()

        ctk.CTkLabel(dialog, text="➕  নতুন Exam", font=Theme.FONT_SECTION, text_color=Theme.PRIMARY).pack(pady=(22, 10))

        ctk.CTkLabel(dialog, text="Exam Name (যেমন: Half Yearly)", font=("Segoe UI", 13)).pack(pady=(10, 5))
        exam_name_entry = ctk.CTkEntry(dialog, width=270, height=36, corner_radius=Theme.RADIUS_SM)
        exam_name_entry.pack()

        ctk.CTkLabel(dialog, text="Class", font=("Segoe UI", 13)).pack(pady=(15, 5))
        exam_class_combo = ctk.CTkComboBox(dialog, values=CLASS_ORDER, width=270, height=36, state="readonly", corner_radius=Theme.RADIUS_SM, button_color=Theme.PRIMARY, button_hover_color=Theme.PRIMARY_HOVER)
        exam_class_combo.set(self.marks_class_combo.get())
        exam_class_combo.pack()

        ctk.CTkLabel(dialog, text="Session / Year", font=("Segoe UI", 13)).pack(pady=(15, 5))
        exam_session_entry = ctk.CTkEntry(dialog, width=270, height=36, corner_radius=Theme.RADIUS_SM)
        exam_session_entry.insert(0, str(datetime.now().year))
        exam_session_entry.pack()

        def save_exam():
            name = exam_name_entry.get().strip()
            cls = exam_class_combo.get().strip()
            session = exam_session_entry.get().strip()

            if not name:
                messagebox.showwarning("Missing Info", "Exam Name দিতে হবে।", parent=dialog)
                return

            conn = sqlite3.connect(DB_NAME)
            cur = conn.cursor()
            cur.execute(
                "INSERT INTO exams (exam_name, student_class, session) VALUES (?, ?, ?)",
                (name, cls, session)
            )
            conn.commit()
            conn.close()

            dialog.destroy()
            self.marks_class_combo.set(cls)
            self.refresh_exam_dropdown(self.marks_class_combo, self.marks_exam_combo)
            self.refresh_results_class_options()

        ctk.CTkButton(dialog, text="💾 Save Exam", width=180, height=38, corner_radius=Theme.RADIUS_SM, fg_color=Theme.SUCCESS, hover_color=Theme.SUCCESS_HOVER, font=("Segoe UI", 13, "bold"), command=save_exam).pack(pady=28)

    def open_edit_exam_dialog(self):
        exam_label = self.marks_exam_combo.get()
        exam_id = self._exam_lookup.get(exam_label) if hasattr(self, "_exam_lookup") else None

        if not exam_id:
            messagebox.showwarning("No Exam", "আগে একটা Exam সিলেক্ট করুন।")
            return

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute("SELECT exam_name, student_class, session FROM exams WHERE id=?", (exam_id,))
        row = cur.fetchone()
        conn.close()

        if row is None:
            return

        current_name, current_class, current_session = row

        dialog = ctk.CTkToplevel(self)
        dialog.title("Exam Name পরিবর্তন করুন")
        dialog.geometry("380x440")
        dialog.configure(fg_color=Theme.PAGE_BG)
        dialog.grab_set()

        ctk.CTkLabel(dialog, text="✏  Exam Edit করুন", font=Theme.FONT_SECTION, text_color=Theme.WARNING).pack(pady=(22, 10))

        ctk.CTkLabel(dialog, text="Exam Name (যেমন: Half Yearly)", font=("Segoe UI", 13)).pack(pady=(10, 5))
        exam_name_entry = ctk.CTkEntry(dialog, width=270, height=36, corner_radius=Theme.RADIUS_SM)
        exam_name_entry.insert(0, current_name)
        exam_name_entry.pack()

        ctk.CTkLabel(dialog, text="Class", font=("Segoe UI", 13)).pack(pady=(15, 5))
        exam_class_combo = ctk.CTkComboBox(dialog, values=CLASS_ORDER, width=270, height=36, state="readonly", corner_radius=Theme.RADIUS_SM, button_color=Theme.PRIMARY, button_hover_color=Theme.PRIMARY_HOVER)
        exam_class_combo.set(current_class)
        exam_class_combo.pack()

        ctk.CTkLabel(dialog, text="Session / Year", font=("Segoe UI", 13)).pack(pady=(15, 5))
        exam_session_entry = ctk.CTkEntry(dialog, width=270, height=36, corner_radius=Theme.RADIUS_SM)
        exam_session_entry.insert(0, current_session or "")
        exam_session_entry.pack()

        def update_exam():
            name = exam_name_entry.get().strip()
            cls = exam_class_combo.get().strip()
            session = exam_session_entry.get().strip()

            if not name:
                messagebox.showwarning("Missing Info", "Exam Name দিতে হবে।", parent=dialog)
                return

            conn = sqlite3.connect(DB_NAME)
            cur = conn.cursor()
            cur.execute(
                "UPDATE exams SET exam_name=?, student_class=?, session=? WHERE id=?",
                (name, cls, session, exam_id)
            )
            conn.commit()
            conn.close()

            dialog.destroy()
            self.marks_class_combo.set(cls)
            self.refresh_exam_dropdown(self.marks_class_combo, self.marks_exam_combo)
            new_label = f"{name} ({session})" if session else name
            if new_label in self._exam_lookup:
                self.marks_exam_combo.set(new_label)
            self.refresh_results_class_options()
            messagebox.showinfo("Updated", "✅ Exam Name আপডেট হয়েছে।")

        ctk.CTkButton(dialog, text="💾 Update Exam", width=180, height=38, corner_radius=Theme.RADIUS_SM, fg_color=Theme.WARNING, hover_color=Theme.WARNING_HOVER, font=("Segoe UI", 13, "bold"), command=update_exam).pack(pady=28)

    def load_marks_entry_grid(self):
        for widget in self.marks_scroll.winfo_children():
            widget.destroy()
        self.marks_entry_widgets = {}

        student_class = self.marks_class_combo.get()
        exam_label = self.marks_exam_combo.get()
        exam_id = self._exam_lookup.get(exam_label)

        if not exam_id:
            ctk.CTkLabel(self.marks_scroll, text="⚠️  আগে একটা Exam সিলেক্ট বা তৈরি করুন।", font=("Segoe UI", 14, "bold"), text_color=Theme.TEXT_MUTED).pack(pady=40)
            return

        subject_label = self.marks_subject_combo.get()
        subject_info = getattr(self, "_marks_subject_lookup", {}).get(subject_label)

        if not subject_info:
            ctk.CTkLabel(self.marks_scroll, text="📭  এই Class-এর জন্য কোনো Subject যোগ করা হয়নি।", font=("Segoe UI", 14, "bold"), text_color=Theme.TEXT_MUTED).pack(pady=40)
            return

        subjects = [subject_info]
        self.marks_current_subjects = subjects

        # subject_info = (sid, sname, full_marks, is_optional, cq_marks, mcq_marks)
        sid, sname, full_marks, is_optional, cq_marks, mcq_marks = subject_info
        use_split = bool(cq_marks and cq_marks > 0)
        use_mcq = bool(use_split and mcq_marks and mcq_marks > 0)

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(
            "SELECT id, roll, name FROM students WHERE student_class=? ORDER BY CAST(roll AS INTEGER) ASC",
            (student_class,)
        )
        students = cur.fetchall()

        if not students:
            conn.close()
            ctk.CTkLabel(self.marks_scroll, text="👥  এই Class-এ কোনো Student নেই।", font=("Segoe UI", 14, "bold"), text_color=Theme.TEXT_MUTED).pack(pady=40)
            return

        cur.execute(
            "SELECT student_id, subject_id, cq_obtained, mcq_obtained, marks_obtained FROM marks WHERE exam_id=?",
            (exam_id,)
        )
        existing = {(r[0], r[1]): (r[2], r[3], r[4]) for r in cur.fetchall()}
        conn.close()

        header_row = ctk.CTkFrame(self.marks_scroll, fg_color=Theme.HEADER_ROW, corner_radius=Theme.RADIUS_SM)
        header_row.pack(fill="x", pady=(0, 6))

        ctk.CTkLabel(header_row, text="Roll", width=60, font=("Segoe UI", 13, "bold"), text_color="white").grid(row=0, column=0, padx=5, pady=8)
        ctk.CTkLabel(header_row, text="Name", width=200, font=("Segoe UI", 13, "bold"), text_color="white").grid(row=0, column=1, padx=5, pady=8)

        subj_title = f"{sname} (Optional)" if is_optional else sname

        if use_split:
            cq_label = f"{subj_title}\nCQ (Full: {int(cq_marks)})"
            ctk.CTkLabel(
                header_row, text=cq_label, width=170,
                font=("Segoe UI", 13, "bold"), text_color="white"
            ).grid(row=0, column=2, padx=5, pady=8)
            if use_mcq:
                mcq_label = f"{subj_title}\nMCQ (Full: {int(mcq_marks)})"
                ctk.CTkLabel(
                    header_row, text=mcq_label, width=170,
                    font=("Segoe UI", 13, "bold"), text_color="white"
                ).grid(row=0, column=3, padx=5, pady=8)
        else:
            label_text = f"{subj_title}\n(Full Marks: {int(full_marks)})"
            ctk.CTkLabel(
                header_row, text=label_text, width=180,
                font=("Segoe UI", 13, "bold"), text_color="white"
            ).grid(row=0, column=2, padx=5, pady=8)

        for r, (student_id, roll, name) in enumerate(students):
            row_frame = ctk.CTkFrame(self.marks_scroll, fg_color=Theme.ROW_EVEN[0] if r % 2 == 0 else Theme.ROW_ODD[0], corner_radius=6)
            row_frame.pack(fill="x", pady=1)

            ctk.CTkLabel(row_frame, text=roll or "-", width=60).grid(row=0, column=0, padx=5, pady=6)
            ctk.CTkLabel(row_frame, text=name, width=200, anchor="w", justify="left").grid(row=0, column=1, padx=5, pady=6, sticky="w")

            existing_cq, existing_mcq, existing_total = existing.get((student_id, sid), (None, None, None))

            if use_split:
                cq_entry = ctk.CTkEntry(row_frame, width=170, placeholder_text=f"CQ /{int(cq_marks)}")
                if existing_cq is not None:
                    cq_entry.insert(0, str(existing_cq))
                elif existing_total is not None and existing_mcq is None and not use_mcq:
                    # পুরনো ডেটা যেখানে শুধু marks_obtained সেভ ছিল, CQ ঘরে দেখাও
                    cq_entry.insert(0, str(existing_total))
                cq_entry.grid(row=0, column=2, padx=5, pady=6)

                mcq_entry = None
                if use_mcq:
                    mcq_entry = ctk.CTkEntry(row_frame, width=170, placeholder_text=f"MCQ /{int(mcq_marks)}")
                    if existing_mcq is not None:
                        mcq_entry.insert(0, str(existing_mcq))
                    mcq_entry.grid(row=0, column=3, padx=5, pady=6)

                self.marks_entry_widgets[(student_id, sid)] = {
                    "cq": cq_entry, "mcq": mcq_entry, "split": True
                }
            else:
                entry = ctk.CTkEntry(row_frame, width=180, placeholder_text=f"/{int(full_marks)}")
                if existing_total is not None:
                    entry.insert(0, str(existing_total))
                entry.grid(row=0, column=2, padx=5, pady=6)
                self.marks_entry_widgets[(student_id, sid)] = {
                    "cq": entry, "mcq": None, "split": False
                }

    def save_all_marks(self):
        exam_label = self.marks_exam_combo.get()
        exam_id = self._exam_lookup.get(exam_label) if hasattr(self, "_exam_lookup") else None

        if not exam_id:
            messagebox.showwarning("No Exam", "আগে একটা Exam সিলেক্ট করুন।")
            return

        if not self.marks_entry_widgets:
            messagebox.showwarning("No Data", "প্রথমে 'Load Students' বাটনে ক্লিক করুন।")
            return

        # subjects: (sid, sname, full_marks, is_optional, cq_marks, mcq_marks)
        subj_map = {s[0]: s for s in self.marks_current_subjects}

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()

        saved_count = 0
        error_msgs = []

        for (student_id, subject_id), widgets in self.marks_entry_widgets.items():
            _, sname, full_marks, is_optional, cq_marks, mcq_marks = subj_map.get(
                subject_id, (subject_id, "", 100, 0, 0, 0)
            )

            if widgets["split"]:
                cq_value = widgets["cq"].get().strip()
                has_mcq_field = widgets["mcq"] is not None
                mcq_value = widgets["mcq"].get().strip() if has_mcq_field else ""

                if cq_value == "" and mcq_value == "":
                    continue

                try:
                    cq_obtained = float(cq_value) if cq_value != "" else 0.0
                    # যে সাবজেক্টে MCQ ঘরই নেই (has_mcq_field False), সেখানে mcq_obtained
                    # সবসময় None থাকবে (0 নয়) — যাতে মার্কশিটে "-" দেখায়, "0" নয়
                    if has_mcq_field:
                        mcq_obtained = float(mcq_value) if mcq_value != "" else 0.0
                    else:
                        mcq_obtained = None
                except ValueError:
                    error_msgs.append(f"{sname}: অবৈধ মান")
                    continue

                if cq_obtained < 0 or cq_obtained > cq_marks:
                    error_msgs.append(f"{sname}: CQ {cq_obtained} > Full CQ ({cq_marks}) — এড়িয়ে যাওয়া হয়েছে")
                    continue
                if has_mcq_field and (mcq_obtained < 0 or mcq_obtained > mcq_marks):
                    error_msgs.append(f"{sname}: MCQ {mcq_obtained} > Full MCQ ({mcq_marks}) — এড়িয়ে যাওয়া হয়েছে")
                    continue

                total_obtained = cq_obtained + (mcq_obtained or 0.0)
                cur.execute(
                    "INSERT INTO marks (exam_id, student_id, subject_id, marks_obtained, cq_obtained, mcq_obtained) "
                    "VALUES (?, ?, ?, ?, ?, ?) "
                    "ON CONFLICT(exam_id, student_id, subject_id) "
                    "DO UPDATE SET marks_obtained=excluded.marks_obtained, "
                    "cq_obtained=excluded.cq_obtained, mcq_obtained=excluded.mcq_obtained",
                    (exam_id, student_id, subject_id, total_obtained, cq_obtained, mcq_obtained)
                )
                saved_count += 1
            else:
                value = widgets["cq"].get().strip()
                if value == "":
                    continue

                try:
                    marks = float(value)
                except ValueError:
                    error_msgs.append(f"অবৈধ মান: {value}")
                    continue

                if marks < 0 or marks > full_marks:
                    error_msgs.append(f"{marks} > Full Marks ({full_marks}) — এড়িয়ে যাওয়া হয়েছে")
                    continue

                cur.execute(
                    "INSERT INTO marks (exam_id, student_id, subject_id, marks_obtained, cq_obtained, mcq_obtained) "
                    "VALUES (?, ?, ?, ?, NULL, NULL) "
                    "ON CONFLICT(exam_id, student_id, subject_id) "
                    "DO UPDATE SET marks_obtained=excluded.marks_obtained, cq_obtained=NULL, mcq_obtained=NULL",
                    (exam_id, student_id, subject_id, marks)
                )
                saved_count += 1

        conn.commit()
        conn.close()

        msg = f"✅ {saved_count} টা marks সেভ হয়েছে।"
        if error_msgs:
            msg += "\n\n⚠ কিছু সমস্যা:\n" + "\n".join(error_msgs[:8])
        messagebox.showinfo("Saved", msg)

    # ================= CLASS-WISE EXCEL TEMPLATE + UPLOAD =================
    def download_marks_template(self):
        try:
            self._download_marks_template_impl()
        except Exception:
            messagebox.showerror(
                "Template তৈরি করতে সমস্যা হয়েছে",
                "Excel Template তৈরি করার সময় একটা সমস্যা হয়েছে:\n\n" + traceback.format_exc()
            )

    def _download_marks_template_impl(self):
        """সিলেক্ট করা Class ও Exam-এর সব Subject-সহ একটা Excel টেমপ্লেট তৈরি করে,
        যাতে সব ছাত্রের সব বিষয়ের মার্কস একবারে Excel-এ পূরণ করা যায়।"""
        student_class = self.marks_class_combo.get()
        exam_label = self.marks_exam_combo.get()
        exam_id = self._exam_lookup.get(exam_label) if hasattr(self, "_exam_lookup") else None

        if not exam_id:
            messagebox.showwarning("No Exam", "আগে একটা Exam সিলেক্ট করুন।")
            return

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(
            "SELECT id, subject_name, full_marks, is_optional, cq_marks, mcq_marks "
            "FROM subjects WHERE student_class=? ORDER BY id",
            (student_class,)
        )
        subjects = cur.fetchall()

        if not subjects:
            conn.close()
            messagebox.showwarning("No Subjects", "এই Class-এর জন্য কোনো Subject যোগ করা হয়নি।")
            return

        cur.execute(
            "SELECT id, roll, name FROM students WHERE student_class=? ORDER BY CAST(roll AS INTEGER) ASC",
            (student_class,)
        )
        students = cur.fetchall()

        if not students:
            conn.close()
            messagebox.showwarning("No Students", "এই Class-এ কোনো Student নেই।")
            return

        cur.execute(
            "SELECT student_id, subject_id, cq_obtained, mcq_obtained, marks_obtained FROM marks WHERE exam_id=?",
            (exam_id,)
        )
        existing = {(r[0], r[1]): (r[2], r[3], r[4]) for r in cur.fetchall()}
        conn.close()

        # ---- প্রতিটা সাবজেক্টের জন্য কলাম প্ল্যান (CQ/MCQ split নাকি একক Total) ----
        col_plan = []
        for sid, sname, full_marks, is_optional, cq_marks, mcq_marks in subjects:
            use_split = bool(cq_marks and cq_marks > 0)
            use_mcq = bool(use_split and mcq_marks and mcq_marks > 0)
            title = f"{sname} (Optional)" if is_optional else sname
            if use_split:
                col_plan.append({"sid": sid, "kind": "CQ", "full": cq_marks, "label": f"{title}\nCQ /{int(cq_marks)}"})
                if use_mcq:
                    col_plan.append({"sid": sid, "kind": "MCQ", "full": mcq_marks, "label": f"{title}\nMCQ /{int(mcq_marks)}"})
            else:
                col_plan.append({"sid": sid, "kind": "TOTAL", "full": full_marks, "label": f"{title}\n/{int(full_marks)}"})

        total_cols = 2 + len(col_plan)

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Marks Template"

        ws.merge_cells(start_row=1, start_column=2, end_row=1, end_column=total_cols)
        c1 = ws.cell(row=1, column=2, value=sh.get_setting("institute_name"))
        c1.font = Font(bold=True, size=14, color="1B4F72")
        c1.alignment = CENTER
        stamp_logo(ws, header_row=1)

        ws.merge_cells(start_row=2, start_column=2, end_row=2, end_column=total_cols)
        c2 = ws.cell(row=2, column=2, value=f"Marks Entry Template — Class: {student_class} | Exam: {exam_label}")
        c2.font = Font(bold=True, size=11, color="2C3E50")
        c2.alignment = CENTER

        header_row_idx = 4
        ws.cell(row=header_row_idx, column=1, value="Roll")
        ws.cell(row=header_row_idx, column=2, value="Name")
        for i, plan in enumerate(col_plan, start=3):
            cell = ws.cell(row=header_row_idx, column=i, value=plan["label"])
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        style_header_row(ws, header_row_idx, total_cols)
        ws.row_dimensions[header_row_idx].height = 32

        # ---- লুকানো "কী" রো: আপলোডের সময় কলাম চেনার জন্য (এটা এডিট/ডিলিট করবেন না) ----
        meta_row_idx = header_row_idx + 1
        ws.cell(row=meta_row_idx, column=1, value="ROLL")
        ws.cell(row=meta_row_idx, column=2, value="NAME")
        for i, plan in enumerate(col_plan, start=3):
            ws.cell(row=meta_row_idx, column=i, value=f"SUBJ:{plan['sid']}:{plan['kind']}")
        ws.row_dimensions[meta_row_idx].hidden = True

        data_start = meta_row_idx + 1
        r = data_start
        for student_id, roll, name in students:
            ws.cell(row=r, column=1, value=roll)
            ws.cell(row=r, column=2, value=name)
            for i, plan in enumerate(col_plan, start=3):
                existing_cq, existing_mcq, existing_total = existing.get((student_id, plan["sid"]), (None, None, None))
                if plan["kind"] == "CQ":
                    val = existing_cq if existing_cq is not None else (existing_total if existing_mcq is None else None)
                elif plan["kind"] == "MCQ":
                    val = existing_mcq
                else:
                    val = existing_total
                ws.cell(row=r, column=i, value=fmt_num(val) if val is not None else None)
            r += 1

        last_row = r - 1
        for row in ws.iter_rows(min_row=header_row_idx, max_row=last_row, max_col=total_cols):
            for cell in row:
                if cell.row == meta_row_idx:
                    continue
                cell.border = THIN_BORDER
                if cell.row >= data_start:
                    cell.alignment = CENTER if cell.column != 2 else Alignment(horizontal="left", vertical="center")

        ws.freeze_panes = ws.cell(row=data_start, column=3)
        autofit_columns(ws)
        ws.column_dimensions["B"].width = max(ws.column_dimensions["B"].width or 0, 22)

        file_path = filedialog.asksaveasfilename(
            title="Save Marks Template",
            defaultextension=".xlsx",
            initialfile=f"MarksTemplate_{student_class}_{exam_label}.xlsx".replace(" ", "_"),
            filetypes=[("Excel Files", "*.xlsx")]
        )
        if not file_path:
            return

        wb.save(file_path)
        messagebox.showinfo(
            "Template তৈরি হয়েছে",
            f"✅ Class {student_class}-এর সব বিষয়সহ Marks Template তৈরি হয়েছে:\n{file_path}\n\n"
            "এখন Excel-এ মার্কস পূরণ করে '📤 Upload Marks (Excel)' বাটন দিয়ে আপলোড করুন।\n"
            "⚠ Roll, Name বা লুকানো Key কলাম পরিবর্তন করবেন না।"
        )
        open_file_in_default_app(file_path)

    def upload_marks_excel(self):
        try:
            self._upload_marks_excel_impl()
        except Exception:
            messagebox.showerror(
                "Upload করতে সমস্যা হয়েছে",
                "Excel থেকে মার্কস আপলোড করার সময় একটা সমস্যা হয়েছে:\n\n" + traceback.format_exc()
            )

    def _upload_marks_excel_impl(self):
        """download_marks_template থেকে বানানো ও পূরণ করা Excel ফাইল থেকে ক্লাসের সব ছাত্রের
        সব বিষয়ের মার্কস একসাথে ডাটাবেজে সেভ করে।"""
        student_class = self.marks_class_combo.get()
        exam_label = self.marks_exam_combo.get()
        exam_id = self._exam_lookup.get(exam_label) if hasattr(self, "_exam_lookup") else None

        if not exam_id:
            messagebox.showwarning("No Exam", "আগে একটা Exam সিলেক্ট করুন।")
            return

        file_path = filedialog.askopenfilename(
            title="Select Filled Marks Excel",
            filetypes=[("Excel Files", "*.xlsx *.xls")]
        )
        if not file_path:
            return

        try:
            wb = openpyxl.load_workbook(file_path, data_only=True)
            ws = wb.active
        except Exception as e:
            messagebox.showerror("Error", f"Excel ফাইল খুলতে সমস্যা হয়েছে:\n{e}")
            return

        # ---- লুকানো Key রো খুঁজে বের করা ----
        meta_row_idx = None
        for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 15)):
            vals = [c.value for c in row]
            if len(vals) >= 2 and vals[0] == "ROLL" and vals[1] == "NAME":
                meta_row_idx = row[0].row
                break

        if meta_row_idx is None:
            messagebox.showerror(
                "Invalid Template",
                "এই Excel ফাইলটা এই অ্যাপ থেকে ডাউনলোড করা Template বলে মনে হচ্ছে না।\n"
                "আগে '📄 Excel Template (Class-wise)' বাটন থেকে টেমপ্লেট ডাউনলোড করে, "
                "তাতেই মার্কস পূরণ করে আপলোড করুন।"
            )
            return

        col_map = {}
        for c in range(1, ws.max_column + 1):
            key = ws.cell(row=meta_row_idx, column=c).value
            if key == "ROLL":
                col_map[c] = ("roll", None, None)
            elif key == "NAME":
                col_map[c] = ("name", None, None)
            elif isinstance(key, str) and key.startswith("SUBJ:"):
                parts = key.split(":")
                if len(parts) == 3:
                    try:
                        col_map[c] = ("subject", int(parts[1]), parts[2])
                    except ValueError:
                        pass

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(
            "SELECT id, subject_name, full_marks, cq_marks, mcq_marks FROM subjects WHERE student_class=?",
            (student_class,)
        )
        subj_info = {r[0]: {"name": r[1], "full": r[2] or 0, "cq": r[3] or 0, "mcq": r[4] or 0} for r in cur.fetchall()}

        cur.execute("SELECT id, roll FROM students WHERE student_class=?", (student_class,))
        roll_to_id = {norm_roll(r[1]): r[0] for r in cur.fetchall()}

        data_start = meta_row_idx + 1
        updates = []
        error_msgs = []
        skipped_rolls = []

        for row in ws.iter_rows(min_row=data_start, max_row=ws.max_row):
            roll_val = None
            per_subject_vals = {}

            for cell in row:
                mapping = col_map.get(cell.column)
                if mapping is None:
                    continue
                kind0, sid, kind = mapping
                if kind0 == "roll":
                    roll_val = cell.value
                elif kind0 == "subject":
                    per_subject_vals.setdefault(sid, {})[kind] = cell.value

            if roll_val is None or str(roll_val).strip() == "":
                continue

            roll_key = norm_roll(roll_val)
            student_id = roll_to_id.get(roll_key)
            if student_id is None:
                skipped_rolls.append(roll_key)
                continue

            for sid, vals in per_subject_vals.items():
                info = subj_info.get(sid)
                if info is None:
                    continue

                if "TOTAL" in vals:
                    raw = vals.get("TOTAL")
                    if raw is None or str(raw).strip() == "":
                        continue
                    try:
                        total = float(raw)
                    except (TypeError, ValueError):
                        error_msgs.append(f"Roll {roll_key} — {info['name']}: অবৈধ মান '{raw}'")
                        continue
                    if total < 0 or total > info["full"]:
                        error_msgs.append(f"Roll {roll_key} — {info['name']}: {fmt_num(total)} > Full Marks ({fmt_num(info['full'])})")
                        continue
                    updates.append((student_id, sid, total, None, None))
                else:
                    cq_raw = vals.get("CQ")
                    has_mcq_col = "MCQ" in vals
                    mcq_raw = vals.get("MCQ")
                    if (cq_raw is None or str(cq_raw).strip() == "") and (mcq_raw is None or str(mcq_raw).strip() == ""):
                        continue
                    try:
                        cq_val = float(cq_raw) if cq_raw not in (None, "") else 0.0
                        # এই সাবজেক্টে MCQ কলামই না থাকলে mcq_val সবসময় None (0 নয়) —
                        # যাতে মার্কশিটে "-" দেখায়, "0" নয়
                        if has_mcq_col:
                            mcq_val = float(mcq_raw) if mcq_raw not in (None, "") else 0.0
                        else:
                            mcq_val = None
                    except (TypeError, ValueError):
                        error_msgs.append(f"Roll {roll_key} — {info['name']}: অবৈধ মান")
                        continue

                    if cq_val < 0 or cq_val > info["cq"]:
                        error_msgs.append(f"Roll {roll_key} — {info['name']}: CQ {fmt_num(cq_val)} > Full CQ ({fmt_num(info['cq'])})")
                        continue
                    if has_mcq_col and mcq_raw not in (None, "") and (mcq_val < 0 or mcq_val > info["mcq"]):
                        error_msgs.append(f"Roll {roll_key} — {info['name']}: MCQ {fmt_num(mcq_val)} > Full MCQ ({fmt_num(info['mcq'])})")
                        continue

                    updates.append((student_id, sid, cq_val + (mcq_val or 0.0), cq_val, mcq_val))

        if not updates:
            conn.close()
            msg = "Excel থেকে সেভ করার মতো কোনো বৈধ মার্কস পাওয়া যায়নি।"
            if skipped_rolls:
                msg += f"\n\n⚠ এই Roll গুলো Class-এ পাওয়া যায়নি: {', '.join(skipped_rolls[:15])}"
            messagebox.showwarning("No Data", msg)
            return

        for student_id, subject_id, total, cq, mcq in updates:
            cur.execute(
                "INSERT INTO marks (exam_id, student_id, subject_id, marks_obtained, cq_obtained, mcq_obtained) "
                "VALUES (?, ?, ?, ?, ?, ?) "
                "ON CONFLICT(exam_id, student_id, subject_id) "
                "DO UPDATE SET marks_obtained=excluded.marks_obtained, "
                "cq_obtained=excluded.cq_obtained, mcq_obtained=excluded.mcq_obtained",
                (exam_id, student_id, subject_id, total, cq, mcq)
            )

        conn.commit()
        conn.close()

        summary = f"✅ {len(updates)} টা মার্কস এন্ট্রি সেভ হয়েছে (Class: {student_class}, Exam: {exam_label})।"
        if skipped_rolls:
            summary += f"\n⚠ {len(skipped_rolls)} টা Roll মিলেনি: {', '.join(skipped_rolls[:10])}"
        if error_msgs:
            summary += "\n\n" + "\n".join(error_msgs[:12])
            if len(error_msgs) > 12:
                summary += f"\n...আরও {len(error_msgs) - 12} টা সমস্যা।"

        messagebox.showinfo("Upload সম্পন্ন", summary)

        if self.marks_entry_widgets:
            self.load_marks_entry_grid()


    # ================= TAB 3 : RESULT / MERIT / FAIL LIST =================
    def build_results_tab(self, parent):
        top = ctk.CTkFrame(
            parent, corner_radius=Theme.RADIUS, fg_color=Theme.CARD,
            border_width=1, border_color=Theme.CARD_BORDER
        )
        top.pack(fill="x", padx=10, pady=(15, 10))

        row1 = ctk.CTkFrame(top, fg_color="transparent")
        row1.pack(fill="x", padx=12, pady=(14, 8))

        ctk.CTkLabel(row1, text="Class:", font=Theme.FONT_LABEL, text_color=Theme.PRIMARY).pack(side="left", padx=(0, 5))
        self.res_class_combo = ctk.CTkComboBox(
            row1, values=CLASS_ORDER, width=130, state="readonly", corner_radius=Theme.RADIUS_SM, height=34,
            button_color=Theme.PRIMARY, button_hover_color=Theme.PRIMARY_HOVER,
            command=lambda choice: self.refresh_exam_dropdown(self.res_class_combo, self.res_exam_combo)
        )
        self.res_class_combo.set("One")
        self.res_class_combo.pack(side="left", padx=(0, 20))

        ctk.CTkLabel(row1, text="Exam:", font=Theme.FONT_LABEL, text_color=Theme.PRIMARY).pack(side="left", padx=(0, 5))
        self.res_exam_combo = ctk.CTkComboBox(row1, values=[], width=200, state="readonly", corner_radius=Theme.RADIUS_SM, height=34, button_color=Theme.PRIMARY, button_hover_color=Theme.PRIMARY_HOVER)
        self.res_exam_combo.pack(side="left", padx=(0, 20))

        self.view_var = ctk.StringVar(value="Tabulation Sheet")
        self.view_switch = ctk.CTkSegmentedButton(
            row1, values=["Tabulation Sheet", "🏆 Merit List", "❌ Fail List", "❌ Fail List (GPA & Position)"],
            variable=self.view_var, command=lambda v: self.generate_results(),
            selected_color=Theme.PRIMARY, selected_hover_color=Theme.PRIMARY_HOVER,
            font=("Segoe UI", 12, "bold"), height=34
        )
        self.view_switch.pack(side="left", padx=(0, 20))

        row2 = ctk.CTkFrame(top, fg_color="transparent")
        row2.pack(fill="x", padx=12, pady=(0, 14))

        ctk.CTkButton(
            row2, text="📊 Generate Result", width=160, height=36, corner_radius=Theme.RADIUS_SM,
            fg_color=Theme.PRIMARY, hover_color=Theme.PRIMARY_HOVER, font=("Segoe UI", 13, "bold"),
            command=self.generate_results
        ).pack(side="left", padx=(0, 10))

        ctk.CTkButton(
            row2, text="📥 Excel View", width=130, height=36, corner_radius=Theme.RADIUS_SM,
            fg_color=Theme.SUCCESS, hover_color=Theme.SUCCESS_HOVER, font=("Segoe UI", 13, "bold"),
            command=self.export_current_view
        ).pack(side="left", padx=(0, 10))

        ctk.CTkButton(
            row2, text="📄 PDF Report", width=140, height=36, corner_radius=Theme.RADIUS_SM,
            fg_color=Theme.DANGER, hover_color=Theme.DANGER_HOVER, font=("Segoe UI", 13, "bold"),
            command=self.export_pdf_report
        ).pack(side="left", padx=(0, 10))

        ctk.CTkButton(
            row2, text="📝 Mark Sheet", width=130, height=36, corner_radius=Theme.RADIUS_SM,
            fg_color=Theme.ACCENT, hover_color=Theme.ACCENT_HOVER, font=("Segoe UI", 13, "bold"),
            command=self.export_individual_marksheet
        ).pack(side="left", padx=(0, 10))

        ctk.CTkButton(
            row2, text="🎓 All Mark Sheets (PDF)", width=190, height=36, corner_radius=Theme.RADIUS_SM,
            fg_color=Theme.PURPLE, hover_color=Theme.PURPLE_HOVER, font=("Segoe UI", 13, "bold"),
            command=self.export_all_marksheets_pdf
        ).pack(side="left")

        self.ai_comment_var = ctk.BooleanVar(value=False)
        ctk.CTkCheckBox(
            row2, text="🤖 AI বাংলা কমেন্ট (মার্কশিটে)", variable=self.ai_comment_var,
            font=("Segoe UI", 12, "bold"), fg_color=Theme.PRIMARY, hover_color=Theme.PRIMARY_HOVER
        ).pack(side="left", padx=(16, 0))

        table_frame = ctk.CTkFrame(
            parent, corner_radius=Theme.RADIUS, fg_color=Theme.CARD,
            border_width=1, border_color=Theme.CARD_BORDER
        )
        table_frame.pack(fill="both", expand=True, padx=10, pady=(0, 15))

        self.res_tree_container = table_frame
        self.res_tree = None
        self.res_last_data = []  
        self.res_last_subjects = []
        self.res_last_subject_meta = {}

        self.refresh_results_class_options()

    def refresh_results_class_options(self):
        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute("SELECT DISTINCT student_class FROM subjects")
        classes = [r[0] for r in cur.fetchall()]
        conn.close()
        classes.sort(key=class_sort_key)
        values = classes if classes else CLASS_ORDER
        self.res_class_combo.configure(values=values)
        if self.res_class_combo.get() not in values and values:
            self.res_class_combo.set(values[0])
        self.refresh_exam_dropdown(self.res_class_combo, self.res_exam_combo)

    def get_marksheet_comment(self, record, subjects, student_class="", exam_label=""):
        """মার্কশিটে বসানোর কমেন্ট রিটার্ন করে। 'AI বাংলা কমেন্ট' চেকবক্স অন থাকলে ও API Key
        সেট থাকলে AI দিয়ে জেনারেট করে; ব্যর্থ হলে বা অফ থাকলে চিরাচরিত comment_for_result() ব্যবহার হয়।"""
        if getattr(self, "ai_comment_var", None) and self.ai_comment_var.get():
            try:
                institute_name = sh.get_setting("institute_name") or ""
                return ai.generate_bangla_comment(record, subjects, student_class, exam_label, institute_name)
            except Exception:
                pass
        return comment_for_result(record["grade"], record["status"])

    def compute_results(self):
        student_class = self.res_class_combo.get()
        exam_label = self.res_exam_combo.get()
        exam_id = self._exam_lookup.get(exam_label) if hasattr(self, "_exam_lookup") else None

        if not exam_id:
            return [], [], {}

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()

        cur.execute(
            "SELECT id, subject_name, full_marks, pass_marks, is_optional, "
            "cq_marks, mcq_marks, cq_pass_marks, mcq_pass_marks, combine_group "
            "FROM subjects WHERE student_class=? ORDER BY id",
            (student_class,)
        )
        full_rows = cur.fetchall()

        # এই Exam-এর জন্য কোনো Subject Override (Exam Setting) থাকলে সেটা প্রয়োগ করা হচ্ছে;
        # না থাকলে Subject-এর ডিফল্ট (Class-wise) মান ব্যবহার হবে।
        effective_rows = []
        for r in full_rows:
            eff_full, eff_pass, eff_cq, eff_mcq, eff_cq_pass, eff_mcq_pass, _ = get_exam_subject_settings(cur, exam_id, r)
            effective_rows.append((r[0], r[1], eff_full, eff_pass, r[4], eff_cq, eff_mcq, eff_cq_pass, eff_mcq_pass, r[9]))
        full_rows = effective_rows

        # Display/exports-এর জন্য পুরনো ৫-কলাম আকৃতি অপরিবর্তিত রাখা হলো
        subjects = [(r[0], r[1], r[2], r[3], r[4]) for r in full_rows]
        subject_meta = {
            r[0]: {
                "name": r[1], "full_marks": r[2], "pass_marks": r[3], "is_optional": r[4],
                "cq_marks": r[5], "mcq_marks": r[6], "cq_pass": r[7], "mcq_pass": r[8],
                "combine_group": r[9]
            }
            for r in full_rows
        }

        # Main (কম্পালসারি) সাবজেক্টগুলোকে Combine Group অনুযায়ী গ্রুপ করা হচ্ছে
        main_groups = {}
        fourth_subject_ids = []
        for r in full_rows:
            subj_id, is_optional, combine_group = r[0], r[4], r[9]
            if is_optional:
                fourth_subject_ids.append(subj_id)
            else:
                key = combine_group if combine_group else f"single_{subj_id}"
                main_groups.setdefault(key, []).append(subj_id)

        cur.execute(
            "SELECT id, roll, name FROM students WHERE student_class=? ORDER BY CAST(roll AS INTEGER) ASC",
            (student_class,)
        )
        students = cur.fetchall()

        cur.execute(
            "SELECT student_id, subject_id, cq_obtained, mcq_obtained, marks_obtained FROM marks WHERE exam_id=?",
            (exam_id,)
        )
        marks_detail = {(r[0], r[1]): (r[2], r[3], r[4]) for r in cur.fetchall()}
        marks_map = {k: v[2] for k, v in marks_detail.items()}
        conn.close()

        result_rows = []
        for student_id, roll, name in students:
            per_subject = [marks_map.get((student_id, s[0])) for s in subjects]
            # প্রতিটা সাবজেক্টের CQ/MCQ/Total আলাদা রাখা হলো (marksheet-এ CQ-MCQ-Total কলাম দেখাতে)
            per_subject_detail = {
                s[0]: marks_detail.get((student_id, s[0]), (None, None, None)) for s in subjects
            }
            failed_subjects_list = []

            total_obtained_all = 0.0
            total_full_all = 0.0

            # ---- Main groups: প্রতিটি Combined/Single সাবজেক্টের GPA বের করা ----
            group_points = []
            main_pass = True

            for group_key, member_ids in main_groups.items():
                group_obtained = 0.0
                group_full = 0.0
                group_pass = True

                for subj_id in member_ids:
                    meta = subject_meta[subj_id]
                    cq_ob, mcq_ob, total_ob = marks_detail.get((student_id, subj_id), (None, None, None))
                    paper_total, paper_pass = evaluate_paper(
                        meta["cq_marks"], meta["mcq_marks"], meta["cq_pass"], meta["mcq_pass"],
                        meta["pass_marks"], cq_ob, mcq_ob, total_ob
                    )
                    group_obtained += paper_total
                    group_full += meta["full_marks"]
                    if not paper_pass:
                        group_pass = False
                        detail = f"{meta['name']} ({paper_total:g})" if (cq_ob is not None or total_ob is not None) else f"{meta['name']} (Absent)"
                        failed_subjects_list.append(detail)

                total_obtained_all += group_obtained
                total_full_all += group_full

                grade, point = get_grade(group_obtained, group_full)
                if not group_pass:
                    grade, point = "F", 0.00
                    main_pass = False
                group_points.append(point)

            main_gpa = round(sum(group_points) / len(group_points), 2) if group_points else 0.00
            if not main_pass:
                main_gpa = 0.00

            # ---- ৪র্থ বিষয় (Optional/Additional) ----
            # মার্কস সবসময় Total-এ যোগ হবে, কিন্তু GPA বোনাস শুধু Class Nine/Ten এর জন্য প্রযোজ্য
            fourth_subject_point_sum = 0.0
            for subj_id in fourth_subject_ids:
                meta = subject_meta[subj_id]
                cq_ob, mcq_ob, total_ob = marks_detail.get((student_id, subj_id), (None, None, None))
                paper_total, paper_pass = evaluate_paper(
                    meta["cq_marks"], meta["mcq_marks"], meta["cq_pass"], meta["mcq_pass"],
                    meta["pass_marks"], cq_ob, mcq_ob, total_ob
                )
                total_obtained_all += paper_total
                total_full_all += meta["full_marks"]
                if paper_pass:
                    _, point = get_grade(paper_total, meta["full_marks"])
                    fourth_subject_point_sum += point

            apply_bonus = student_class in FOURTH_SUBJECT_BONUS_CLASSES

            if not main_pass:
                final_gpa = 0.00
                bonus_gpa = 0.00
            elif apply_bonus:
                final_gpa = calculate_final_gpa(main_gpa, fourth_subject_point_sum, len(group_points))
                bonus_gpa = round(max(0.0, fourth_subject_point_sum - 2.00), 2)
            else:
                final_gpa = round(main_gpa, 2)
                bonus_gpa = 0.00

            overall_grade = gpa_to_grade(final_gpa) if main_pass else "F"
            status = "Pass" if main_pass else "Fail"

            result_rows.append({
                "student_id": student_id,
                "roll": roll,
                "name": name,
                "per_subject": per_subject,
                "per_subject_detail": per_subject_detail,
                "total_obtained": total_obtained_all,
                "total_full": total_full_all,
                "gpa": final_gpa,
                "main_gpa": round(main_gpa, 2) if main_pass else 0.00,
                "bonus_gpa": round(bonus_gpa, 2),
                "grade": overall_grade,
                "status": status,
                "failed_count": len(failed_subjects_list),
                "failed_details": ", ".join(failed_subjects_list) if failed_subjects_list else "None"
            })

        passed = [r for r in result_rows if r["status"] == "Pass"]
        passed.sort(key=lambda r: (-r["gpa"], -r["total_obtained"]))
        for idx, r in enumerate(passed, start=1):
            r["position"] = idx

        for r in result_rows:
            if r["status"] != "Pass":
                r["position"] = "-"

        # ---- Fail List Position: আগে যার কম বিষয়ে ফেইল, তারপর যার মোট নম্বর বেশি, সে আগে ----
        failed = [r for r in result_rows if r["status"] == "Fail"]
        failed.sort(key=lambda r: (r["failed_count"], -r["total_obtained"]))
        for idx, r in enumerate(failed, start=1):
            r["fail_position"] = idx

        for r in result_rows:
            if r["status"] != "Fail":
                r["fail_position"] = "-"

        return subjects, result_rows, subject_meta

    def generate_results(self):
        subjects, result_rows, subject_meta = self.compute_results()

        if not subjects:
            messagebox.showwarning("No Subjects", "এই Class-এর জন্য কোনো Subject পাওয়া যায়নি বা Exam সিলেক্ট করা হয়নি।")
            return
        if not result_rows:
            messagebox.showwarning("No Students", "এই Class-এ কোনো Student পাওয়া যায়নি।")
            return

        self.res_last_subjects = subjects
        self.res_last_data = result_rows
        self.res_last_subject_meta = subject_meta
        current_view = self.view_var.get()

        if self.res_tree is not None:
            self.res_tree.destroy()

        if current_view == "🏆 Merit List":
            columns = ["roll", "name", "total", "gpa", "grade", "position"]
            self.res_tree = ttk.Treeview(self.res_tree_container, columns=columns, show="headings", height=15, style="Modern.Treeview")
            headers = {"position": "Position", "roll": "Roll No.", "name": "Student Name", "total": "Total Mark", "gpa": "GPA", "grade": "Grade"}
            widths = {"roll": 80, "name": 220, "total": 110, "gpa": 90, "grade": 90, "position": 90}
            display_rows = [r for r in result_rows if r["status"] == "Pass"]
            display_rows.sort(key=lambda r: int(r["position"]))

        elif current_view == "❌ Fail List":
            columns = ["student_id", "roll", "name", "failed_count", "failed_details"]
            self.res_tree = ttk.Treeview(self.res_tree_container, columns=columns, show="headings", height=15, style="Modern.Treeview")
            headers = {"student_id": "Student ID", "roll": "Roll No.", "name": "Student Name", "failed_count": "No. of Failed Subjects", "failed_details": "Failed Subjects (Marks)"}
            widths = {"student_id": 110, "roll": 80, "name": 220, "failed_count": 160, "failed_details": 400}
            display_rows = [r for r in result_rows if r["status"] == "Fail"]

        elif current_view == "❌ Fail List (GPA & Position)":
            columns = ["roll", "name", "total", "failed_count", "gpa", "grade", "position"]
            self.res_tree = ttk.Treeview(self.res_tree_container, columns=columns, show="headings", height=15, style="Modern.Treeview")
            headers = {"roll": "Roll", "name": "Student Name", "total": "Total Mark", "failed_count": "Fail List", "gpa": "GPA", "grade": "Grade", "position": "Position"}
            widths = {"roll": 80, "name": 220, "total": 100, "failed_count": 90, "gpa": 80, "grade": 80, "position": 90}
            display_rows = [r for r in result_rows if r["status"] == "Fail"]
            display_rows.sort(key=lambda r: r["fail_position"])

        else:
            columns = ["sl", "roll", "name"] + [f"subj_{s[0]}" for s in subjects] + ["total", "gpa", "grade", "result", "position"]
            self.res_tree = ttk.Treeview(self.res_tree_container, columns=columns, show="headings", height=15, style="Modern.Treeview")
            headers = {"sl": "SL", "roll": "Roll", "name": "Student Name", "total": "Total", "gpa": "GPA", "grade": "Grade", "result": "Status", "position": "Position"}
            widths = {"sl": 50, "roll": 60, "name": 180, "total": 80, "gpa": 70, "grade": 70, "result": 80, "position": 80}
            for subj_id, subj_name, _, _, is_opt in subjects:
                headers[f"subj_{subj_id}"] = f"{subj_name} (Opt)" if is_opt else subj_name
                widths[f"subj_{subj_id}"] = 90
            display_rows = result_rows

        for col in columns:
            self.res_tree.heading(col, text=headers.get(col, col))
            anchor = "w" if col in ["name", "failed_details"] else "center"
            self.res_tree.column(col, width=widths.get(col, 90), anchor=anchor)

        self.res_tree.tag_configure("evenrow", background=Theme.ROW_EVEN[0])
        self.res_tree.tag_configure("oddrow", background=Theme.ROW_ODD[0])
        self.res_tree.tag_configure("failrow", background="#FBDADB")
        self.res_tree.pack(fill="both", expand=True, padx=10, pady=10)

        for idx, r in enumerate(display_rows, start=1):
            if current_view == "🏆 Merit List":
                values = [r["roll"], r["name"], fmt_num(r["total_obtained"]), f"{r['gpa']:.2f}", r["grade"], r["position"]]
                tag = "evenrow" if idx % 2 == 0 else "oddrow"
            elif current_view == "❌ Fail List":
                values = [r["student_id"], r["roll"], r["name"], r["failed_count"], r["failed_details"]]
                tag = "evenrow" if idx % 2 == 0 else "oddrow"
            elif current_view == "❌ Fail List (GPA & Position)":
                values = [r["roll"], r["name"], fmt_num(r["total_obtained"]), r["failed_count"], f"{r['gpa']:.2f}", r["grade"], r["fail_position"]]
                tag = "evenrow" if idx % 2 == 0 else "oddrow"
            else:
                values = [idx, r["roll"], r["name"]] + [fmt_num(m) for m in r["per_subject"]] + [fmt_num(r["total_obtained"]), r["gpa"], r["grade"], r["status"], r["position"]]
                tag = "failrow" if r["status"] == "Fail" else ("evenrow" if idx % 2 == 0 else "oddrow")

            self.res_tree.insert("", "end", iid=str(r["student_id"]), values=values, tags=(tag,))

    def _ensure_generated(self):
        if not self.res_last_data:
            self.generate_results()
        return bool(self.res_last_data)

    # ================= EXCEL EXPORT METHOD =================
    def export_current_view(self):
        if not self._ensure_generated():
            return

        current_view = self.view_var.get()
        student_class = self.res_class_combo.get()
        exam_label = self.res_exam_combo.get()

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = current_view.replace("🏆 ", "").replace("❌ ", "")

        # প্রাতিষ্ঠানিক ওয়ান পেজ হেডার ডিজাইন
        ws.merge_cells("B1:G1")
        ws["B1"] = sh.get_setting("institute_name")
        ws["B1"].font = Font(bold=True, size=15, color="1B4F72")
        ws["B1"].alignment = CENTER
        stamp_logo(ws, header_row=1)

        ws.merge_cells("B2:G2")
        ws["B2"] = f"{exam_label} — Class: {student_class} ({current_view})"
        ws["B2"].font = Font(bold=True, size=11, color="2C3E50")
        ws["B2"].alignment = CENTER

        if current_view == "🏆 Merit List":
            header = ["Roll", "Student Name", "Total Mark", "GPA", "Grade", "Position"]
            display_rows = [r for r in self.res_last_data if r["status"] == "Pass"]
            display_rows.sort(key=lambda r: int(r["position"]))
        elif current_view == "❌ Fail List":
            header = ["Student ID", "Roll No.", "Name", "No. of Failed Subjects", "Failed Subjects"]
            display_rows = [r for r in self.res_last_data if r["status"] == "Fail"]
        elif current_view == "❌ Fail List (GPA & Position)":
            header = ["Roll", "Student Name", "Total Mark", "Fail List", "GPA", "Grade", "Position"]
            display_rows = [r for r in self.res_last_data if r["status"] == "Fail"]
            display_rows.sort(key=lambda r: r["fail_position"])
        else:
            header = ["SL", "Roll", "Name"] + [s[1] for s in self.res_last_subjects] + ["Total", "GPA", "Grade", "Result", "Position"]
            display_rows = self.res_last_data

        ws.append([])
        ws.append(header)
        style_header_row(ws, 4, len(header))

        for idx, r in enumerate(display_rows, start=1):
            if current_view == "🏆 Merit List":
                row_data = [r["roll"], r["name"], fmt_num(r["total_obtained"]), f"{r['gpa']:.2f}", r["grade"], r["position"]]
            elif current_view == "❌ Fail List":
                row_data = [r["student_id"], r["roll"], r["name"], r["failed_count"], r["failed_details"]]
            elif current_view == "❌ Fail List (GPA & Position)":
                row_data = [r["roll"], r["name"], fmt_num(r["total_obtained"]), r["failed_count"], f"{r['gpa']:.2f}", r["grade"], r["fail_position"]]
            else:
                row_data = [idx, r["roll"], r["name"]] + [fmt_num(m) for m in r["per_subject"]] + [fmt_num(r["total_obtained"]), r["gpa"], r["grade"], r["status"], r["position"]]
            ws.append(row_data)

        # চমৎকার বর্ডার ও এলাইনমেন্ট
        for row in ws.iter_rows(min_row=4, max_row=ws.max_row, max_col=len(header)):
            for cell in row:
                cell.border = THIN_BORDER
                cell.alignment = CENTER if cell.column != 3 else Alignment(horizontal="left", vertical="center")

        autofit_columns(ws)

        clean_filename = current_view.replace("🏆 ", "").replace("❌ ", "").replace(" ", "")
        file_path = filedialog.asksaveasfilename(
            title=f"Save {current_view}",
            defaultextension=".xlsx",
            initialfile=f"{clean_filename}_{student_class}_{exam_label}.xlsx",
            filetypes=[("Excel Files", "*.xlsx")]
        )
        if not file_path:
            return

        wb.save(file_path)
        messagebox.showinfo("Exported", f"✅ এক্সেল ফাইল এক্সপোর্ট হয়েছে:\n{file_path}")
        open_file_in_default_app(file_path)

    # ================= PDF EXPORT METHOD (Hathazari Madrasah Layout) =================
    def export_pdf_report(self):
        if not self._ensure_generated():
            return

        current_view = self.view_var.get()
        student_class = self.res_class_combo.get()
        exam_label = self.res_exam_combo.get()

        clean_view_name = current_view.replace("🏆 ", "").replace("❌ ", "")
        file_path = filedialog.asksaveasfilename(
            title=f"Save {current_view} PDF",
            defaultextension=".pdf",
            initialfile=f"{clean_view_name.replace(' ', '')}_{student_class}_{exam_label.replace(' ', '')}.pdf",
            filetypes=[("PDF Files", "*.pdf")]
        )
        if not file_path:
            return

        # PDF ডকুমেন্ট সেটআপ — Merit/Fail List: A4 Portrait, Tabulation Sheet: A4 Landscape
        if current_view == "Tabulation Sheet":
            page_size = landscape(A4)
        else:
            page_size = A4
        doc = SimpleDocTemplate(file_path, pagesize=page_size, rightMargin=25, leftMargin=25, topMargin=25, bottomMargin=35)
        avail_width = page_size[0] - doc.leftMargin - doc.rightMargin
        styles = getSampleStyleSheet()
        
        # কাস্টম ফন্ট স্টাইল ডিজাইন (আপনার পিডিএফ এর সাথে মিল রেখে)
        title_style = ParagraphStyle(
            'TitleStyle', parent=styles['Heading1'], fontName='Helvetica-Bold',
            fontSize=16, leading=20, alignment=1, textColor=colors.HexColor('#1B4F72')
        )
        subtitle_style = ParagraphStyle(
            'SubTitleStyle', parent=styles['Normal'], fontName='Helvetica-Bold',
            fontSize=11, leading=14, alignment=1, textColor=colors.HexColor('#2C3E50')
        )
        table_cell_style = ParagraphStyle(
            'TableCell', parent=styles['Normal'], fontName='Helvetica', fontSize=10, leading=12, alignment=1
        )
        table_cell_left = ParagraphStyle(
            'TableCellLeft', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=10, leading=12, alignment=0
        )
        table_header_style = ParagraphStyle(
            'TableHeader', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=11, leading=13, alignment=1, textColor=colors.white
        )

        elements = []

        # স্কুল হেডার ব্লক (Settings থেকে ডাইনামিকভাবে আসছে) — লোগো বামপাশে, পাশে নাম/ঠিকানা
        institute_name = sh.get_setting("institute_name")
        institute_address = sh.get_setting("institute_address")
        web_address = sh.get_setting("web_address")
        logo_path = sh.get_setting("logo_path")

        header_text_style = ParagraphStyle(
            'HeaderTextStyle', parent=subtitle_style, alignment=1  # ঠিকানা/এক্সাম লাইনগুলো সেন্টারে
        )

        text_block = [Paragraph(institute_name, title_style)]
        if institute_address:
            text_block.append(Paragraph(institute_address, header_text_style))
        if web_address:
            text_block.append(Paragraph(web_address, header_text_style))
        text_block.append(Paragraph(f"{exam_label} — Class: {student_class} ({clean_view_name})", header_text_style))

        has_logo = bool(logo_path and os.path.exists(logo_path))

        if has_logo:
            try:
                from reportlab.platypus import Image as RLImage
                logo_size = 55
                logo_img = RLImage(logo_path, width=logo_size, height=logo_size)

                header_table = Table(
                    [[logo_img, text_block]],
                    colWidths=[logo_size + 15, avail_width - (logo_size + 15)]
                )
                header_table.setStyle(TableStyle([
                    ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                    ('ALIGN', (0, 0), (0, 0), 'LEFT'),
                    ('ALIGN', (1, 0), (1, 0), 'CENTER'),
                    ('LEFTPADDING', (0, 0), (0, 0), 0),
                    ('RIGHTPADDING', (0, 0), (0, 0), 0),
                    ('TOPPADDING', (0, 0), (-1, -1), 0),
                    ('BOTTOMPADDING', (0, 0), (-1, -1), 0),
                ]))
                elements.append(header_table)
            except Exception:
                # লোগো লোড করতে সমস্যা হলে শুধু টেক্সট দেখানো হবে
                elements.extend(text_block)
        else:
            elements.extend(text_block)

        elements.append(Spacer(1, 15))

        # ভিউ ফিল্টার কলাম ডেটা প্রিপারেশন
        if current_view == "🏆 Merit List":
            headers = ["Roll", "Student Name", "Total Mark", "GPA", "Grade", "Position"]
            col_widths = [55, 190, 85, 65, 65, 70]
            # A4 প্রস্থ অনুযায়ী অটো-স্কেল
            scale = avail_width / sum(col_widths)
            col_widths = [w * scale for w in col_widths]
            display_rows = [r for r in self.res_last_data if r["status"] == "Pass"]
            display_rows.sort(key=lambda r: int(r["position"]))
        elif current_view == "❌ Fail List":
            headers = ["Student ID", "Roll", "Student Name", "Failed Counts", "Failed Subjects (Marks)"]
            col_widths = [70, 45, 140, 75, 200]
            scale = avail_width / sum(col_widths)
            col_widths = [w * scale for w in col_widths]
            display_rows = [r for r in self.res_last_data if r["status"] == "Fail"]
        elif current_view == "❌ Fail List (GPA & Position)":
            headers = ["Roll", "Student Name", "Total Mark", "Fail List", "GPA", "Grade", "Position"]
            col_widths = [50, 180, 80, 60, 55, 55, 65]
            scale = avail_width / sum(col_widths)
            col_widths = [w * scale for w in col_widths]
            display_rows = [r for r in self.res_last_data if r["status"] == "Fail"]
            display_rows.sort(key=lambda r: r["fail_position"])
        else:
            headers = ["SL", "Roll", "Student Name"] + [s[1] for s in self.res_last_subjects] + ["Total", "GPA", "Grade", "Result", "Position"]
            # Landscape A4 প্রস্থ অনুযায়ী কলাম অটো-ফিট
            col_widths = [28, 38, 120] + [55] * len(self.res_last_subjects) + [48, 40, 42, 48, 48]
            scale = avail_width / sum(col_widths)
            col_widths = [w * scale for w in col_widths]
            display_rows = self.res_last_data

        # টেবিল ডাটা অ্যারে তৈরিকরণ
        data_table = [[Paragraph(h, table_header_style) for h in headers]]

        for idx, r in enumerate(display_rows, start=1):
            if current_view == "🏆 Merit List":
                row = [
                    Paragraph(str(r["roll"]), table_cell_style),
                    Paragraph(r["name"], table_cell_left),
                    Paragraph(str(fmt_num(r["total_obtained"])), table_cell_style),
                    Paragraph(f"{r['gpa']:.2f}", table_cell_style),
                    Paragraph(r["grade"], table_cell_style),
                    Paragraph(str(r["position"]), table_cell_style),
                ]
            elif current_view == "❌ Fail List":
                row = [
                    Paragraph(str(r["student_id"]), table_cell_style),
                    Paragraph(str(r["roll"]), table_cell_style),
                    Paragraph(r["name"], table_cell_left),
                    Paragraph(str(r["failed_count"]), table_cell_style),
                    Paragraph(r["failed_details"], table_cell_left),
                ]
            elif current_view == "❌ Fail List (GPA & Position)":
                row = [
                    Paragraph(str(r["roll"]), table_cell_style),
                    Paragraph(r["name"], table_cell_left),
                    Paragraph(str(fmt_num(r["total_obtained"])), table_cell_style),
                    Paragraph(str(r["failed_count"]), table_cell_style),
                    Paragraph(f"{r['gpa']:.2f}", table_cell_style),
                    Paragraph(r["grade"], table_cell_style),
                    Paragraph(str(r["fail_position"]), table_cell_style),
                ]
            else:
                row = [
                    Paragraph(str(idx), table_cell_style),
                    Paragraph(str(r["roll"]), table_cell_style),
                    Paragraph(r["name"], table_cell_left),
                ] + [Paragraph(str(fmt_num(m)) if m is not None else "-", table_cell_style) for m in r["per_subject"]] + [
                    Paragraph(str(fmt_num(r["total_obtained"])), table_cell_style),
                    Paragraph(f"{r['gpa']:.2f}", table_cell_style),
                    Paragraph(r["grade"], table_cell_style),
                    Paragraph(str(r["status"]), table_cell_style),
                    Paragraph(str(r["position"]), table_cell_style),
                ]
            data_table.append(row)

        # টেবিল স্ট্রাকচার স্টাইলিং
        t = Table(data_table, colWidths=col_widths, repeatRows=1)
        t_style = [
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#2C3E50')),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
            ('GRID', (0, 0), (-1, -1), 0.6, colors.black),
            ('BOX', (0, 0), (-1, -1), 1.2, colors.HexColor('#2C3E50')),
            ('TOPPADDING', (0, 0), (-1, -1), 6),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
        ]
        
        # ডাটা রোতে অল্টারনেটিভ ব্যাকগ্রাউন্ড কালার অ্যাড
        for i in range(1, len(data_table)):
            if i % 2 == 0:
                t_style.append(('BACKGROUND', (0, i), (-1, i), colors.HexColor('#F4F6F7')))
        
        t.setStyle(TableStyle(t_style))
        elements.append(t)
        
        # মোট স্টুডেন্ট কাউন্ট লেবেল
        elements.append(Spacer(1, 15))
        total_style = ParagraphStyle('TotalStyle', fontName='Helvetica-Bold', fontSize=10)
        elements.append(Paragraph(f"Total Students: {len(display_rows)}", total_style))
        
        # সিগনেচার প্যানেল (আপনার পিডিএফ এর হুবহু ডিজাইন)
        signature_path = sh.get_setting("signature_path")

        if signature_path and os.path.exists(signature_path):
            try:
                from reportlab.platypus import Image as RLImage
                elements.append(Spacer(1, 25))
                sig_img = RLImage(signature_path, width=90, height=40)
                sig_img.hAlign = "RIGHT"
                elements.append(sig_img)
                elements.append(Spacer(1, 4))
            except Exception:
                elements.append(Spacer(1, 45))
        else:
            elements.append(Spacer(1, 45))

        sig_data = [
            [Paragraph("____________________________<br/><b>Class Teacher Signature</b>", table_cell_left),
             Paragraph("____________________________<br/><b>Super/Principal Signature</b>", ParagraphStyle('Right', parent=styles['Normal'], alignment=2))]
        ]
        sig_table = Table(sig_data, colWidths=[avail_width / 2, avail_width / 2])
        elements.append(sig_table)

        # পিডিএফ বিল্ড ও ওপেন
        doc.build(elements)
        messagebox.showinfo("Success", f"🏆 সফলভাবে ওয়ান-পেজ ডিজাইনে PDF এক্সপোর্ট হয়েছে:\n{file_path}")
        open_file_in_default_app(file_path)

    # ================= MARK SHEET EXPORT METHOD =================
    def export_individual_marksheet(self):
        if self.res_tree is None:
            messagebox.showwarning("Not Ready", "আগে 'Generate Result' বাটনে ক্লিক করুন।")
            return

        selected = self.res_tree.selection()
        if not selected:
            messagebox.showwarning("No Selection", "টেবিল থেকে যেকোনো একটা Student সিলেক্ট করুন।")
            return

        student_id = int(selected[0])
        record = next((r for r in self.res_last_data if r["student_id"] == student_id), None)
        if record is None:
            return

        student_class = self.res_class_combo.get()
        exam_label = self.res_exam_combo.get()
        subjects = self.res_last_subjects

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Mark Sheet"

        show_cq_mcq = student_class in FOURTH_SUBJECT_BONUS_CLASSES
        subject_meta = self.res_last_subject_meta or {}
        per_detail = record.get("per_subject_detail", {})

        ws.merge_cells("B1:E1")
        ws["B1"] = sh.get_setting("institute_name")
        ws["B1"].font = Font(bold=True, size=13, color="1B4F72")
        ws["B1"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        stamp_logo(ws, header_row=1, size=42)

        # ---------- ভেরিফিকেশন QR কোড (ডানপাশে) ----------
        qr_temp_path = None
        if HAS_QRCODE:
            qr_payload = build_qr_payload(sh.get_setting("institute_name") or "", student_class, exam_label, record)
            qr_temp_path = generate_marksheet_qr(qr_payload)
            if qr_temp_path:
                try:
                    qr_img = XLImage(qr_temp_path)
                    qr_img.width = 60
                    qr_img.height = 60
                    ws.add_image(qr_img, "G1")
                except Exception:
                    pass

        ws.merge_cells("B2:E2")
        ws["B2"] = "INDIVIDUAL MARK SHEET"
        ws["B2"].font = Font(bold=True, size=11, color="2C3E50")
        ws["B2"].alignment = CENTER

        ws["A4"] = "Student Name:"
        ws["B4"] = record["name"]
        ws["A5"] = "Roll No:"
        ws["B5"] = record["roll"]
        ws["A6"] = "Class:"
        ws["B6"] = student_class
        ws["A7"] = "Examination:"
        ws["B7"] = exam_label

        for r_idx in [4, 5, 6, 7]:
            ws[f"A{r_idx}"].font = Font(bold=True)

        header_row_idx = 9
        if show_cq_mcq:
            header = ["Subject Name", "Full Marks", "CQ", "MCQ", "Total Marks", "Letter Grade", "Grade Point"]
        else:
            header = ["Subject Name", "Full Marks", "Marks Obtained", "Letter Grade"]
        for c, text in enumerate(header, start=1):
            ws.cell(row=header_row_idx, column=c, value=text)
        style_header_row(ws, header_row_idx, len(header))

        r_idx = header_row_idx + 1
        for (subj_id, subj_name, full_marks, pass_marks, is_optional), obtained in zip(subjects, record["per_subject"]):
            grade, point = get_grade(obtained, full_marks) if obtained is not None else ("-", 0)
            display_name = f"{subj_name} (Optional / 4th Subject)" if is_optional else subj_name
            ws.cell(row=r_idx, column=1, value=display_name)
            ws.cell(row=r_idx, column=2, value=fmt_num(full_marks))
            if show_cq_mcq:
                cq_ob, mcq_ob, total_ob = per_detail.get(subj_id, (None, None, None))
                subj_mcq_full = subject_meta.get(subj_id, {}).get("mcq_marks") or 0
                if not subj_mcq_full:
                    mcq_ob = None
                ws.cell(row=r_idx, column=3, value=fmt_num(cq_ob) if cq_ob is not None else "-")
                ws.cell(row=r_idx, column=4, value=fmt_num(mcq_ob) if mcq_ob is not None else "-")
                ws.cell(row=r_idx, column=5, value=fmt_num(obtained) if obtained is not None else "-")
                ws.cell(row=r_idx, column=6, value=grade)
                ws.cell(row=r_idx, column=7, value=f"{point:.2f}")
            else:
                ws.cell(row=r_idx, column=3, value=fmt_num(obtained) if obtained is not None else "-")
                ws.cell(row=r_idx, column=4, value=grade)
            r_idx += 1

        for row in ws.iter_rows(min_row=header_row_idx, max_row=r_idx - 1, max_col=len(header)):
            for cell in row:
                cell.border = THIN_BORDER
                cell.alignment = CENTER if cell.column != 1 else Alignment(horizontal="left", vertical="center")

        r_idx += 1
        summary_labels = [
            ("Total Obtained Marks:", fmt_num(record["total_obtained"])),
            ("GPA without 4th Subject:", f"{record.get('main_gpa', 0):.2f}"),
            ("GPA with 4th Subject:", f"{record['gpa']:.2f}"),
            ("Overall Grade:", record["grade"]),
            ("Result Status:", record["status"]),
            ("Merit Position:", record["position"])
        ]

        for label, val in summary_labels:
            ws.cell(row=r_idx, column=1, value=label).font = Font(bold=True)
            ws.cell(row=r_idx, column=2, value=val)
            r_idx += 1

        # ---------- Comment ----------
        r_idx += 1
        ws.cell(row=r_idx, column=1, value="Comment:").font = Font(bold=True)
        comment_cell = ws.cell(row=r_idx, column=2, value=self.get_marksheet_comment(record, subjects, student_class, exam_label))
        comment_cell.font = Font(bold=True, color="1B4F72")

        autofit_columns(ws)

        file_path = filedialog.asksaveasfilename(
            title="Save Mark Sheet",
            defaultextension=".xlsx",
            initialfile=f"MarkSheet_{record['name']}_{record['roll']}.xlsx",
            filetypes=[("Excel Files", "*.xlsx")]
        )
        if not file_path:
            if qr_temp_path:
                try:
                    os.remove(qr_temp_path)
                except Exception:
                    pass
            return

        wb.save(file_path)
        if qr_temp_path:
            try:
                os.remove(qr_temp_path)
            except Exception:
                pass
        qr_note = "" if HAS_QRCODE else "\n\n⚠️ QR কোড যোগ করতে চাইলে টার্মিনালে চালান: pip install qrcode[pil]"
        messagebox.showinfo("Exported", f"✅ Mark Sheet সেভ হয়েছে:\n{file_path}{qr_note}")
        open_file_in_default_app(file_path)

    # ================= ALL STUDENTS MARK SHEET (PROFESSIONAL BD-STYLE PDF) =================
    def export_all_marksheets_pdf(self):
        """প্রতিটা Student-এর জন্য আলাদা পেজে একটা প্রফেশনাল Bangladesh-style Mark Sheet
        তৈরি করে একটাই PDF ফাইলে সেভ করে (লেটারহেড, রেজাল্ট সামারি, সিগনেচার প্যানেল সহ)।"""
        if not self._ensure_generated():
            return

        student_class = self.res_class_combo.get()
        exam_label = self.res_exam_combo.get()
        subjects = self.res_last_subjects

        if not self.res_last_data:
            messagebox.showwarning("No Students", "এই Class-এ কোনো Student পাওয়া যায়নি।")
            return

        file_path = filedialog.asksaveasfilename(
            title="Save All Students Mark Sheet (PDF)",
            defaultextension=".pdf",
            initialfile=f"AllMarkSheets_{student_class}_{exam_label.replace(' ', '')}.pdf",
            filetypes=[("PDF Files", "*.pdf")]
        )
        if not file_path:
            return

        institute_name = sh.get_setting("institute_name") or ""
        institute_address = sh.get_setting("institute_address") or ""
        web_address = sh.get_setting("web_address") or ""
        logo_path = sh.get_setting("logo_path")
        signature_path = sh.get_setting("signature_path")
        has_logo = bool(logo_path and os.path.exists(logo_path))
        has_signature = bool(signature_path and os.path.exists(signature_path))

        page_size = A4
        doc = SimpleDocTemplate(
            file_path, pagesize=page_size,
            rightMargin=26, leftMargin=26, topMargin=24, bottomMargin=24
        )
        avail_width = page_size[0] - doc.leftMargin - doc.rightMargin
        styles = getSampleStyleSheet()

        def build_styles(scale=1.0):
            """scale < 1.0 হলে ছোট ফন্ট/স্পেসিং সহ কম্প্যাক্ট স্টাইল তৈরি করে, যাতে বেশি
            বিষয়ওয়ালা ক্লাসেও (যেমন Nine/Ten, CQ-MCQ-Total + ৪র্থ বিষয় বক্স + কমেন্ট সহ)
            পুরো মার্কশিট স্বয়ংক্রিয়ভাবে ঠিক এক পৃষ্ঠা A4-তে বসে যায়।"""
            def sz(v):
                return round(v * scale, 1)
            return {
                'title': ParagraphStyle('MSTitle', parent=styles['Heading1'], fontName='Helvetica-Bold',
                                         fontSize=sz(20), leading=sz(24), alignment=1, textColor=colors.HexColor('#1B4F72')),
                'addr': ParagraphStyle('MSAddr', parent=styles['Normal'], fontName='Helvetica',
                                        fontSize=sz(12), leading=sz(15), alignment=1, textColor=colors.HexColor('#2C3E50')),
                'badge': ParagraphStyle('MSBadge', parent=styles['Normal'], fontName='Helvetica-Bold',
                                         fontSize=sz(12), leading=sz(15), alignment=1, textColor=colors.white),
                'badge_exam': ParagraphStyle('MSBadgeExam', parent=styles['Normal'], fontName='Helvetica-Bold',
                                              fontSize=sz(11), leading=sz(14), alignment=1, textColor=colors.white),
                'info_label': ParagraphStyle('MSInfoLabel', parent=styles['Normal'], fontName='Helvetica-Bold',
                                              fontSize=sz(12), leading=sz(15)),
                'info_val': ParagraphStyle('MSInfoVal', parent=styles['Normal'], fontName='Helvetica-Bold',
                                            fontSize=sz(12), leading=sz(15), textColor=colors.HexColor('#1B4F72')),
                'th': ParagraphStyle('MSTH', parent=styles['Normal'], fontName='Helvetica-Bold',
                                      fontSize=sz(11.5), leading=sz(14.5), alignment=1, textColor=colors.white),
                'td': ParagraphStyle('MSTD', parent=styles['Normal'], fontName='Helvetica',
                                      fontSize=sz(11), leading=sz(13.5), alignment=1),
                'td_left': ParagraphStyle('MSTDLeft', parent=styles['Normal'], fontName='Helvetica-Bold',
                                           fontSize=sz(11), leading=sz(13.5), alignment=0),
                'summary_label': ParagraphStyle('MSSumLabel', parent=styles['Normal'], fontName='Helvetica-Bold',
                                                 fontSize=sz(9.5), leading=sz(12), alignment=1, textColor=colors.white),
                'summary_val': ParagraphStyle('MSSumVal', parent=styles['Normal'], fontName='Helvetica-Bold',
                                               fontSize=sz(14), leading=sz(17), alignment=1, textColor=colors.HexColor('#1B4F72')),
                'note': ParagraphStyle('MSNote', parent=styles['Normal'], fontName='Helvetica-Oblique',
                                        fontSize=sz(7.5), leading=sz(10), textColor=colors.HexColor('#5B6472')),
                'sig_right': ParagraphStyle('MSRight', parent=styles['Normal'], fontName='Helvetica',
                                             fontSize=sz(9), alignment=2),
                'addl_title': ParagraphStyle('MSAddlTitle', parent=styles['Normal'], fontName='Helvetica-Bold',
                                              fontSize=sz(9), leading=sz(12), textColor=colors.HexColor('#1B4F72')),
                'comment_label': ParagraphStyle('MSCommentLabel', parent=styles['Normal'], fontName='Helvetica-Bold',
                                                 fontSize=sz(10.5), leading=sz(14), textColor=colors.HexColor('#1B4F72')),
                'pad_table': max(2, round(6 * scale)),
                'pad_summary': max(2, round(7 * scale)),
                'pad_badge': max(2, round(7 * scale)),
                'pad_info': max(2, round(5 * scale)),
                'sp_tiny': max(2, round(4 * scale)),
                'sp_sm': max(2, round(6 * scale)),
                'sp_md': max(3, round(10 * scale)),
                'sp_lg': max(4, round(14 * scale)),
                'sp_xl': max(6, round(26 * scale)),
                'logo_size': round(58 * scale),
                'sig_h': round(38 * scale),
                'sig_w': round(90 * scale),
            }

        normal_styles = build_styles(1.0)
        compact_styles = build_styles(0.92)
        extra_compact_styles = build_styles(0.82)

        subject_meta = self.res_last_subject_meta or {}
        show_cq_mcq_layout = student_class in FOURTH_SUBJECT_BONUS_CLASSES
        qr_temp_files = []

        def pick_styles(subj_count, has_fourth):
            """সাবজেক্ট সংখ্যা ও লেআউট অনুযায়ী কোন স্টাইল-স্কেল ব্যবহার হবে তা ঠিক করে,
            যাতে প্রতিটা Student-এর মার্কশিট স্বয়ংক্রিয়ভাবে ঠিক এক A4 পৃষ্ঠায় বসে যায়।"""
            if not show_cq_mcq_layout:
                return normal_styles
            if subj_count > 12 or (subj_count > 10 and has_fourth):
                return extra_compact_styles
            if subj_count > 8 or has_fourth:
                return compact_styles
            return normal_styles

        def border_frame(canvas, doc_):
            canvas.saveState()
            w, h = page_size
            canvas.setStrokeColor(colors.HexColor('#1B4F72'))
            canvas.setLineWidth(1.6)
            canvas.rect(14, 14, w - 28, h - 28)
            canvas.setLineWidth(0.5)
            canvas.rect(18, 18, w - 36, h - 36)
            canvas.restoreState()

        # রোল নাম্বার অনুযায়ী ক্রমানুসারে সাজানো
        rows_sorted = sorted(self.res_last_data, key=lambda r: norm_roll(r["roll"]).zfill(6))
        total_students = len(rows_sorted)
        doc_elements = []

        for i, record in enumerate(rows_sorted):
            has_fourth = any(s[4] for s in subjects)
            st = pick_styles(len(subjects), has_fourth)
            title_style, addr_style, badge_style = st['title'], st['addr'], st['badge']
            badge_exam_style = st['badge_exam']
            info_label_style, info_val_style = st['info_label'], st['info_val']
            th_style, td_style, td_left = st['th'], st['td'], st['td_left']
            summary_label_style, summary_val_style = st['summary_label'], st['summary_val']
            note_style, sig_right_style = st['note'], st['sig_right']
            addl_title_style, comment_label_style = st['addl_title'], st['comment_label']

            student_elements = []
            elements = student_elements  # নিচের কোড অপরিবর্তিত রেখে সব এলিমেন্ট এই লিস্টেই যোগ হবে

            # ---------- লেটারহেড (লোগো + প্রতিষ্ঠানের নাম/ঠিকানা) ----------
            text_block = [Paragraph(institute_name, title_style)]
            if institute_address:
                text_block.append(Paragraph(institute_address, addr_style))
            if web_address:
                text_block.append(Paragraph(web_address, addr_style))

            # ---------- ভেরিফিকেশন QR কোড (প্রতি স্টুডেন্টের জন্য আলাদা) ----------
            qr_cell = ""
            qr_size = max(38, round(st['logo_size'] * 0.86))
            qr_payload = build_qr_payload(institute_name, student_class, exam_label, record)
            qr_path = generate_marksheet_qr(qr_payload)
            if qr_path:
                qr_temp_files.append(qr_path)
                try:
                    qr_cell = RLImage(qr_path, width=qr_size, height=qr_size)
                except Exception:
                    qr_cell = ""

            logo_size = st['logo_size']
            logo_cell = ""
            if has_logo:
                try:
                    logo_cell = RLImage(logo_path, width=logo_size, height=logo_size)
                except Exception:
                    logo_cell = ""

            if logo_cell or qr_cell:
                left_w = logo_size + 15 if logo_cell else 0
                right_w = qr_size + 6 if qr_cell else 0
                mid_w = avail_width - left_w - right_w
                header_row = [logo_cell if logo_cell else "", text_block, qr_cell if qr_cell else ""]
                header_widths = [left_w if logo_cell else 0.001,
                                  mid_w,
                                  right_w if qr_cell else 0.001]
                header_table = Table([header_row], colWidths=header_widths)
                header_table.setStyle(TableStyle([
                    ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                    ('ALIGN', (0, 0), (0, 0), 'LEFT'),
                    ('ALIGN', (1, 0), (1, 0), 'CENTER'),
                    ('ALIGN', (2, 0), (2, 0), 'RIGHT'),
                    ('LEFTPADDING', (0, 0), (0, 0), 0),
                    ('RIGHTPADDING', (2, 0), (2, 0), 0),
                    ('TOPPADDING', (0, 0), (-1, -1), 0),
                    ('BOTTOMPADDING', (0, 0), (-1, -1), 0),
                ]))
                elements.append(header_table)
            else:
                elements.extend(text_block)

            elements.append(Spacer(1, st['sp_sm']))

            # ---------- টাইটেল ব্যাজ (Exam name আলাদা লাইনে) ----------
            badge = Table(
                [[Paragraph("ACADEMIC TRANSCRIPT / MARK SHEET", badge_style)],
                 [Paragraph(exam_label, badge_exam_style)]],
                colWidths=[avail_width]
            )
            badge.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, -1), colors.HexColor('#1B4F72')),
                ('TOPPADDING', (0, 0), (0, 0), st['pad_badge']),
                ('BOTTOMPADDING', (0, 0), (0, 0), max(1, round(st['pad_badge'] * 0.3))),
                ('TOPPADDING', (0, 1), (0, 1), 0),
                ('BOTTOMPADDING', (0, 1), (0, 1), st['pad_badge']),
            ]))
            elements.append(badge)
            elements.append(Spacer(1, st['sp_md']))

            # ---------- Student Info ----------
            info_data = [
                [Paragraph("Student Name", info_label_style), Paragraph(record["name"], info_val_style),
                 Paragraph("Class", info_label_style), Paragraph(str(student_class), info_val_style)],
                [Paragraph("Roll No.", info_label_style), Paragraph(str(record["roll"]), info_val_style),
                 Paragraph("Examination", info_label_style), Paragraph(str(exam_label), info_val_style)],
            ]
            info_table = Table(
                info_data,
                colWidths=[avail_width * 0.16, avail_width * 0.34, avail_width * 0.16, avail_width * 0.34]
            )
            info_table.setStyle(TableStyle([
                ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
                ('TOPPADDING', (0, 0), (-1, -1), st['pad_info']),
                ('BOTTOMPADDING', (0, 0), (-1, -1), st['pad_info']),
                ('LINEBELOW', (0, 0), (-1, -1), 0.4, colors.HexColor('#D5DBE3')),
            ]))
            elements.append(info_table)
            elements.append(Spacer(1, st['sp_lg']))

            # ---------- বিষয়ভিত্তিক নম্বরের টেবিল ----------
            per_detail = record.get("per_subject_detail", {})

            if show_cq_mcq_layout:
                # Class Nine/Ten: CQ-MCQ-Total কলাম সহ, একই Combine Group-এর পত্রগুলোর
                # Total Marks/Grade Point/Letter Grade একসাথে মার্জ করে দেখানো হয় (আপনার নমুনা ছবির মতো)
                sub_headers = ["SL", "Subject Name", "Full Marks", "CQ", "MCQ", "Total Marks", "Grade Point", "Letter Grade"]
                sub_widths_ratio = [0.045, 0.255, 0.09, 0.09, 0.09, 0.15, 0.14, 0.14]
                sub_col_widths = [avail_width * r for r in sub_widths_ratio]

                # কম্পালসারি (৪র্থ বাদে) বিষয়গুলোকে Combine Group অনুযায়ী গ্রুপ করা
                group_order = []
                group_members = {}
                for subj_id, subj_name, full_marks, pass_marks, is_optional in subjects:
                    if is_optional:
                        continue
                    meta = subject_meta.get(subj_id, {})
                    key = meta.get("combine_group") or f"single_{subj_id}"
                    if key not in group_members:
                        group_members[key] = []
                        group_order.append(key)
                    group_members[key].append((subj_id, subj_name, full_marks, pass_marks, is_optional))

                sub_table_data = [[Paragraph(h, th_style) for h in sub_headers]]
                span_commands = []
                sl = 1
                row_num = 1
                for key in group_order:
                    members = group_members[key]
                    group_obtained = 0.0
                    group_full = 0.0
                    rows_for_group = []
                    for subj_id, subj_name, full_marks, pass_marks, is_optional in members:
                        cq_ob, mcq_ob, total_ob = per_detail.get(subj_id, (None, None, None))
                        # যে বিষয়ে MCQ ফুল মার্কসই নেই, সেখানে mcq_ob কে সবসময় None ধরা হচ্ছে
                        # (পুরনো ডেটাতে ভুলবশত 0 সেভ থাকলেও PDF-এ "-" দেখাবে, "0" নয়)
                        subj_mcq_full = subject_meta.get(subj_id, {}).get("mcq_marks") or 0
                        if not subj_mcq_full:
                            mcq_ob = None
                        obtained = total_ob
                        group_obtained += float(obtained or 0)
                        group_full += float(full_marks or 0)
                        rows_for_group.append((subj_name, full_marks, cq_ob, mcq_ob, obtained))

                    grade, point = get_grade(group_obtained, group_full) if group_full else ("-", 0.0)
                    start_row = row_num
                    for idx_m, (subj_name, full_marks, cq_ob, mcq_ob, obtained) in enumerate(rows_for_group):
                        row = [
                            Paragraph(str(sl), td_style),
                            Paragraph(subj_name, td_left),
                            Paragraph(str(fmt_num(full_marks)), td_style),
                            Paragraph(str(fmt_num(cq_ob)) if cq_ob is not None else "-", td_style),
                            Paragraph(str(fmt_num(mcq_ob)) if mcq_ob is not None else "-", td_style),
                        ]
                        if idx_m == 0:
                            row += [
                                Paragraph(str(fmt_num(group_obtained)), td_style),
                                Paragraph(f"{point:.2f}", td_style),
                                Paragraph(grade, td_style),
                            ]
                        else:
                            row += ["", "", ""]
                        sub_table_data.append(row)
                        sl += 1
                        row_num += 1
                    end_row = row_num - 1
                    if end_row > start_row:
                        for col in (5, 6, 7):
                            span_commands.append(('SPAN', (col, start_row), (col, end_row)))

                sub_table = Table(sub_table_data, colWidths=sub_col_widths, repeatRows=1)
                sub_style = [
                    ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1B4F72')),
                    ('GRID', (0, 0), (-1, -1), 0.6, colors.HexColor('#B9C2CE')),
                    ('BOX', (0, 0), (-1, -1), 1, colors.HexColor('#1B4F72')),
                    ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                    ('TOPPADDING', (0, 0), (-1, -1), st['pad_table']),
                    ('BOTTOMPADDING', (0, 0), (-1, -1), st['pad_table']),
                ] + span_commands
                for r_i in range(1, len(sub_table_data)):
                    if r_i % 2 == 0:
                        sub_style.append(('BACKGROUND', (0, r_i), (-1, r_i), colors.HexColor('#F1F5F9')))
                sub_table.setStyle(TableStyle(sub_style))
                elements.append(sub_table)
                elements.append(Spacer(1, st['sp_sm']))

                # ---------- ৪র্থ বিষয় — আলাদা মার্জিন বক্সে (Additional Subject) ----------
                fourth_members = [s for s in subjects if s[4]]
                if fourth_members:
                    elements.append(Paragraph("Additional Subject (4th Subject) — GP above 2.00 is added as bonus", addl_title_style))
                    elements.append(Spacer(1, st['sp_tiny'] * 0.5))
                    addl_data = [[Paragraph(h, th_style) for h in sub_headers]]
                    sl4 = 1
                    for subj_id, subj_name, full_marks, pass_marks, is_optional in fourth_members:
                        cq_ob, mcq_ob, total_ob = per_detail.get(subj_id, (None, None, None))
                        subj_mcq_full = subject_meta.get(subj_id, {}).get("mcq_marks") or 0
                        if not subj_mcq_full:
                            mcq_ob = None
                        grade, point = get_grade(total_ob, full_marks) if total_ob is not None else ("-", 0.0)
                        addl_data.append([
                            Paragraph(str(sl4), td_style),
                            Paragraph(subj_name, td_left),
                            Paragraph(str(fmt_num(full_marks)), td_style),
                            Paragraph(str(fmt_num(cq_ob)) if cq_ob is not None else "-", td_style),
                            Paragraph(str(fmt_num(mcq_ob)) if mcq_ob is not None else "-", td_style),
                            Paragraph(str(fmt_num(total_ob)) if total_ob is not None else "-", td_style),
                            Paragraph(f"{point:.2f}", td_style),
                            Paragraph(grade, td_style),
                        ])
                        sl4 += 1
                    addl_table = Table(addl_data, colWidths=sub_col_widths)
                    addl_table.setStyle(TableStyle([
                        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#17A2B8')),
                        ('GRID', (0, 0), (-1, -1), 0.6, colors.HexColor('#B9C2CE')),
                        ('BOX', (0, 0), (-1, -1), 1.4, colors.HexColor('#17A2B8')),
                        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                        ('TOPPADDING', (0, 0), (-1, -1), st['pad_info']),
                        ('BOTTOMPADDING', (0, 0), (-1, -1), st['pad_info']),
                    ]))
                    elements.append(addl_table)
                    elements.append(Paragraph(
                        f"GPA without 4th Subject: <b>{record.get('main_gpa', 0):.2f}</b> &nbsp;&nbsp; "
                        f"4th Subject Bonus Point (above 2.00): <b>{record.get('bonus_gpa', 0):.2f}</b> &nbsp;&nbsp; "
                        f"GPA with 4th Subject: <b>{record.get('gpa', 0):.2f}</b>",
                        note_style
                    ))
                elements.append(Spacer(1, st['sp_md']))

            else:
                # অন্যান্য ক্লাসের জন্য পূর্বের সহজ লেআউট অপরিবর্তিত রাখা হলো
                sub_headers = ["SL", "Subject Name", "Full Marks", "Marks Obtained", "Grade", "Grade Point"]
                sub_widths_ratio = [0.06, 0.38, 0.16, 0.18, 0.11, 0.11]
                sub_col_widths = [avail_width * r for r in sub_widths_ratio]

                sub_table_data = [[Paragraph(h, th_style) for h in sub_headers]]
                for sl, ((subj_id, subj_name, full_marks, pass_marks, is_optional), obtained) in enumerate(
                        zip(subjects, record["per_subject"]), start=1):
                    if obtained is not None:
                        grade, point = get_grade(obtained, full_marks)
                    else:
                        grade, point = "-", 0.0
                    display_name = f"{subj_name} (Optional)" if is_optional else subj_name
                    sub_table_data.append([
                        Paragraph(str(sl), td_style),
                        Paragraph(display_name, td_left),
                        Paragraph(str(fmt_num(full_marks)), td_style),
                        Paragraph(str(fmt_num(obtained)) if obtained is not None else "-", td_style),
                        Paragraph(grade, td_style),
                        Paragraph(f"{point:.2f}", td_style),
                    ])

                sub_table = Table(sub_table_data, colWidths=sub_col_widths, repeatRows=1)
                sub_style = [
                    ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1B4F72')),
                    ('GRID', (0, 0), (-1, -1), 0.6, colors.HexColor('#B9C2CE')),
                    ('BOX', (0, 0), (-1, -1), 1, colors.HexColor('#1B4F72')),
                    ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                    ('TOPPADDING', (0, 0), (-1, -1), st['pad_table']),
                    ('BOTTOMPADDING', (0, 0), (-1, -1), st['pad_table']),
                ]
                for r_i in range(1, len(sub_table_data)):
                    if r_i % 2 == 0:
                        sub_style.append(('BACKGROUND', (0, r_i), (-1, r_i), colors.HexColor('#F1F5F9')))
                sub_table.setStyle(TableStyle(sub_style))
                elements.append(sub_table)
                elements.append(Spacer(1, st['sp_lg']))

            # ---------- ফলাফলের সামারি ----------
            summary_headers = ["Total Marks", "GPA", "Grade", "Result", "Merit Position"]
            summary_values = [
                str(fmt_num(record["total_obtained"])),
                f"{record['gpa']:.2f}",
                record["grade"],
                record["status"],
                str(record["position"]),
            ]
            summary_table = Table(
                [[Paragraph(h, summary_label_style) for h in summary_headers],
                 [Paragraph(v, summary_val_style) for v in summary_values]],
                colWidths=[avail_width / 5] * 5
            )
            result_color = colors.HexColor('#22A06B') if record["status"] == "Pass" else colors.HexColor('#E5484D')
            summary_table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#2F3B57')),
                ('BACKGROUND', (0, 1), (-1, 1), colors.HexColor('#EEF2F7')),
                ('TEXTCOLOR', (3, 1), (3, 1), result_color),
                ('GRID', (0, 0), (-1, -1), 0.6, colors.HexColor('#B9C2CE')),
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                ('TOPPADDING', (0, 0), (-1, -1), st['pad_summary']),
                ('BOTTOMPADDING', (0, 0), (-1, -1), st['pad_summary']),
            ]))
            elements.append(summary_table)
            elements.append(Spacer(1, st['sp_sm']))

            # ---------- কমেন্ট / রিমার্কস বক্স ----------
            comment_text = self.get_marksheet_comment(record, subjects, student_class, exam_label)
            comment_table = Table(
                [[Paragraph(f"Comment: <b>{comment_text}</b>", comment_label_style)]],
                colWidths=[avail_width]
            )
            comment_table.setStyle(TableStyle([
                ('BOX', (0, 0), (-1, -1), 1, colors.HexColor('#1B4F72')),
                ('TOPPADDING', (0, 0), (-1, -1), st['pad_info']),
                ('BOTTOMPADDING', (0, 0), (-1, -1), st['pad_info']),
                ('LEFTPADDING', (0, 0), (-1, -1), 10),
            ]))
            elements.append(comment_table)
            elements.append(Spacer(1, st['sp_md']))

            # ---------- গ্রেডিং স্কেল নোট ----------
            scale_text = " &nbsp;&nbsp; ".join(
                f"{grade}({point:.2f})&ge;{minp}%" for minp, grade, point in GRADE_TABLE
            )
            elements.append(Paragraph(f"<b>Grading Scale:</b> {scale_text}", note_style))

            # ---------- সিগনেচার প্যানেল ----------
            sig_cell = ""
            if has_signature:
                try:
                    sig_cell = RLImage(signature_path, width=st['sig_w'], height=st['sig_h'])
                except Exception:
                    sig_cell = ""

            sig_data = [
                ["", sig_cell],
                [Paragraph("____________________________<br/><b>Class Teacher</b>", td_left),
                 Paragraph("____________________________<br/><b>Head Examiner / Principal</b>", sig_right_style)],
            ]
            sig_table = Table(sig_data, colWidths=[avail_width / 2, avail_width / 2])
            sig_table.setStyle(TableStyle([
                ('ALIGN', (1, 0), (1, 0), 'RIGHT'),
                ('TOPPADDING', (0, 0), (-1, 0), 10),
                ('BOTTOMPADDING', (0, 0), (-1, 0), 2),
            ]))

            # ---------- খালি জায়গা না রেখে সিগনেচার পুরো A4 পৃষ্ঠার নিচের দিকে ঠেলে দেওয়া ----------
            def _flow_height(flo):
                try:
                    return flo.wrap(avail_width, 100000)[1]
                except Exception:
                    return 0

            used_height = sum(_flow_height(f) for f in student_elements)
            sig_height = _flow_height(sig_table)
            frame_height = page_size[1] - doc.topMargin - doc.bottomMargin - 12  # ফ্রেম প্যাডিং বাদ দিয়ে
            bottom_reserve = 8  # পৃষ্ঠার একদম কিনারে না ঠেকিয়ে সামান্য মার্জিন রাখা হলো
            remaining = frame_height - used_height - sig_height - bottom_reserve
            push_spacer_h = max(st['sp_lg'], remaining)
            elements.append(Spacer(1, push_spacer_h))
            elements.append(sig_table)

            # প্রতিটা Student-এর পুরো মার্কশিট একটা ব্লক হিসেবে রাখা হচ্ছে, যাতে
            # সেটা ভেঙে দুই পৃষ্ঠায় না গিয়ে স্বয়ংক্রিয়ভাবে এক A4 পৃষ্ঠাতেই বসে (কোনো খালি স্থান ছাড়াই)
            doc_elements.append(KeepTogether(student_elements))

            if i < total_students - 1:
                doc_elements.append(PageBreak())

        doc.build(doc_elements, onFirstPage=border_frame, onLaterPages=border_frame)

        for qr_file in qr_temp_files:
            try:
                os.remove(qr_file)
            except Exception:
                pass

        qr_note = "" if HAS_QRCODE else "\n\n⚠️ QR কোড যোগ করতে চাইলে টার্মিনালে চালান: pip install qrcode[pil]"
        messagebox.showinfo("Exported", f"✅ {total_students} জন Student-এর Mark Sheet PDF সেভ হয়েছে:\n{file_path}{qr_note}")
        open_file_in_default_app(file_path)

    # ================= TAB 5 : 🤖 AI ASSISTANT =================
    def build_ai_tab(self, parent):
        """Result সম্পর্কিত AI (Claude) ফিচারসমূহ:
        🥇 Result Summary, 🥈 Subject Analysis, 🥉 Study Recommendation,
        🏅 Progress Analysis, 🎖️ Chat Assistant — এবং API Key সেটআপ।"""
        self.ai_chat_history = []
        self._ai_student_lookup = {}

        # ---------- API Key কার্ড ----------
        key_card = ctk.CTkFrame(
            parent, corner_radius=Theme.RADIUS, fg_color=Theme.CARD,
            border_width=1, border_color=Theme.CARD_BORDER
        )
        key_card.pack(fill="x", padx=10, pady=(15, 10))

        # ---- Provider সিলেক্টর ----
        prov_row = ctk.CTkFrame(key_card, fg_color="transparent")
        prov_row.pack(fill="x", padx=12, pady=(12, 0))

        ctk.CTkLabel(prov_row, text="🤖 AI Provider:", font=Theme.FONT_LABEL, text_color=Theme.PRIMARY).pack(side="left", padx=(0, 8))

        self._ai_provider_display = {
            "Claude (Anthropic)": "anthropic",
            "OpenAI (GPT)": "openai",
            "Gemini (Google, ফ্রি)": "gemini",
        }
        self._ai_provider_display_rev = {v: k for k, v in self._ai_provider_display.items()}

        self.ai_provider_combo = ctk.CTkComboBox(
            prov_row, values=list(self._ai_provider_display.keys()), width=250, state="readonly",
            corner_radius=Theme.RADIUS_SM, height=32,
            button_color=Theme.PRIMARY, button_hover_color=Theme.PRIMARY_HOVER,
            command=self.on_ai_provider_change
        )
        self.ai_provider_combo.set(self._ai_provider_display_rev.get(ai.get_provider(), "Claude (Anthropic)"))
        self.ai_provider_combo.pack(side="left")

        key_row = ctk.CTkFrame(key_card, fg_color="transparent")
        key_row.pack(fill="x", padx=12, pady=12)

        self.ai_key_label = ctk.CTkLabel(key_row, text="🔑 Anthropic API Key:", font=Theme.FONT_LABEL, text_color=Theme.PRIMARY)
        self.ai_key_label.pack(side="left", padx=(0, 8))
        self.ai_key_entry = ctk.CTkEntry(
            key_row, width=340, show="•", corner_radius=Theme.RADIUS_SM, height=34,
            placeholder_text="sk-ant-..."
        )
        self.ai_key_entry.pack(side="left", padx=(0, 10))

        ctk.CTkButton(
            key_row, text="💾 Save Key", width=110, height=34, corner_radius=Theme.RADIUS_SM,
            fg_color=Theme.SUCCESS, hover_color=Theme.SUCCESS_HOVER, font=("Segoe UI", 12, "bold"),
            command=self.save_ai_key
        ).pack(side="left", padx=(0, 10))

        self.ai_status_label = ctk.CTkLabel(
            key_row,
            text=("✅ Key সেট আছে" if ai.is_configured() else "⚠ Key সেট নেই"),
            font=("Segoe UI", 12, "bold"),
            text_color=(Theme.SUCCESS if ai.is_configured() else Theme.DANGER)
        )
        self.ai_status_label.pack(side="left")

        # প্রথমবার তৈরির সময় label/placeholder/key/status-কে বর্তমানে সেভ করা Provider-এর
        # সাথে সিঙ্ক করে নেওয়া হচ্ছে (যাতে আগে থেকে Gemini/OpenAI সিলেক্ট করা থাকলেও
        # লেবেলে ভুলভাবে "Anthropic API Key" না দেখায়)।
        self.on_ai_provider_change()

        # ---------- Student সিলেক্টর ----------
        sel_card = ctk.CTkFrame(
            parent, corner_radius=Theme.RADIUS, fg_color=Theme.CARD,
            border_width=1, border_color=Theme.CARD_BORDER
        )
        sel_card.pack(fill="x", padx=10, pady=(0, 10))

        ctk.CTkLabel(
            sel_card,
            text="👉 প্রথমে 'Result / Merit List' ট্যাবে গিয়ে Class + Exam সিলেক্ট করে 📊 Generate Result করুন, তারপর নিচে 🔄 Load Students চাপুন।",
            font=("Segoe UI", 12), text_color=Theme.TEXT_MUTED, anchor="w",
            wraplength=1000, justify="left"
        ).pack(anchor="w", padx=12, pady=(12, 8))

        row_b = ctk.CTkFrame(sel_card, fg_color="transparent")
        row_b.pack(fill="x", padx=12, pady=(0, 12))

        ctk.CTkButton(
            row_b, text="🔄 Load Students", width=150, height=34, corner_radius=Theme.RADIUS_SM,
            fg_color=Theme.PRIMARY, hover_color=Theme.PRIMARY_HOVER, font=("Segoe UI", 12, "bold"),
            command=self.load_ai_students
        ).pack(side="left", padx=(0, 12))

        self.ai_student_combo = ctk.CTkComboBox(
            row_b, values=[], width=340, state="readonly", corner_radius=Theme.RADIUS_SM, height=34,
            button_color=Theme.PRIMARY, button_hover_color=Theme.PRIMARY_HOVER
        )
        self.ai_student_combo.pack(side="left")

        # ---------- ফিচার বাটনসমূহ ----------
        btn_card = ctk.CTkFrame(
            parent, corner_radius=Theme.RADIUS, fg_color=Theme.CARD,
            border_width=1, border_color=Theme.CARD_BORDER
        )
        btn_card.pack(fill="x", padx=10, pady=(0, 10))
        btn_row = ctk.CTkFrame(btn_card, fg_color="transparent")
        btn_row.pack(fill="x", padx=12, pady=12)

        ctk.CTkButton(
            btn_row, text="🥇 AI Result Summary", width=190, height=36, corner_radius=Theme.RADIUS_SM,
            fg_color=Theme.PRIMARY, hover_color=Theme.PRIMARY_HOVER, font=("Segoe UI", 12, "bold"),
            command=lambda: self.run_ai_feature("summary")
        ).pack(side="left", padx=(0, 8))

        ctk.CTkButton(
            btn_row, text="🥈 AI Subject Analysis", width=190, height=36, corner_radius=Theme.RADIUS_SM,
            fg_color=Theme.ACCENT, hover_color=Theme.ACCENT_HOVER, font=("Segoe UI", 12, "bold"),
            command=lambda: self.run_ai_feature("subject")
        ).pack(side="left", padx=(0, 8))

        ctk.CTkButton(
            btn_row, text="🥉 AI Study Recommendation", width=215, height=36, corner_radius=Theme.RADIUS_SM,
            fg_color=Theme.WARNING, hover_color=Theme.WARNING_HOVER, font=("Segoe UI", 12, "bold"),
            command=lambda: self.run_ai_feature("study")
        ).pack(side="left", padx=(0, 8))

        ctk.CTkButton(
            btn_row, text="🏅 AI Progress Analysis", width=195, height=36, corner_radius=Theme.RADIUS_SM,
            fg_color=Theme.PURPLE, hover_color=Theme.PURPLE_HOVER, font=("Segoe UI", 12, "bold"),
            command=lambda: self.run_ai_feature("progress")
        ).pack(side="left")

        # ---------- আউটপুট বক্স ----------
        out_card = ctk.CTkFrame(
            parent, corner_radius=Theme.RADIUS, fg_color=Theme.CARD,
            border_width=1, border_color=Theme.CARD_BORDER
        )
        out_card.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        ctk.CTkLabel(out_card, text="📋 ফলাফল", font=Theme.FONT_SECTION, text_color=Theme.PRIMARY, anchor="w").pack(anchor="w", padx=12, pady=(10, 4))

        self.ai_output_box = ctk.CTkTextbox(out_card, height=200, corner_radius=Theme.RADIUS_SM, font=("Segoe UI", 12), wrap="word")
        self.ai_output_box.pack(fill="both", expand=True, padx=12, pady=(0, 12))
        self.ai_output_box.insert("1.0", "এখানে AI-এর উত্তর দেখানো হবে। উপরের বাটনগুলো ব্যবহার করুন।")
        self.ai_output_box.configure(state="disabled")

        # ---------- 🎖️ AI Chat Assistant ----------
        chat_card = ctk.CTkFrame(
            parent, corner_radius=Theme.RADIUS, fg_color=Theme.CARD,
            border_width=1, border_color=Theme.CARD_BORDER
        )
        chat_card.pack(fill="both", expand=True, padx=10, pady=(0, 15))

        ctk.CTkLabel(chat_card, text="🎖️ AI Chat Assistant", font=Theme.FONT_SECTION, text_color=Theme.PRIMARY, anchor="w").pack(anchor="w", padx=12, pady=(10, 4))

        self.ai_chat_box = ctk.CTkTextbox(chat_card, height=150, corner_radius=Theme.RADIUS_SM, font=("Segoe UI", 12), wrap="word")
        self.ai_chat_box.pack(fill="both", expand=True, padx=12, pady=(0, 8))
        self.ai_chat_box.configure(state="disabled")

        chat_input_row = ctk.CTkFrame(chat_card, fg_color="transparent")
        chat_input_row.pack(fill="x", padx=12, pady=(0, 12))

        self.ai_chat_entry = ctk.CTkEntry(
            chat_input_row, placeholder_text="প্রশ্ন লিখুন... (যেমন: এই শিক্ষার্থীকে কীভাবে সাহায্য করবো?)",
            corner_radius=Theme.RADIUS_SM, height=36
        )
        self.ai_chat_entry.pack(side="left", fill="x", expand=True, padx=(0, 10))
        self.ai_chat_entry.bind("<Return>", lambda e: self.send_ai_chat())

        ctk.CTkButton(
            chat_input_row, text="➤ Send", width=90, height=36, corner_radius=Theme.RADIUS_SM,
            fg_color=Theme.SUCCESS, hover_color=Theme.SUCCESS_HOVER, font=("Segoe UI", 12, "bold"),
            command=self.send_ai_chat
        ).pack(side="left")

        ctk.CTkButton(
            chat_input_row, text="🗑 Clear", width=90, height=36, corner_radius=Theme.RADIUS_SM,
            fg_color=Theme.NEUTRAL, hover_color=Theme.NEUTRAL_HOVER, font=("Segoe UI", 12, "bold"),
            command=self.clear_ai_chat
        ).pack(side="left", padx=(10, 0))

    # ---------- Provider পরিবর্তন ----------
    def on_ai_provider_change(self, selected_display=None):
        provider = self._ai_provider_display.get(self.ai_provider_combo.get(), "anthropic")
        ai.save_provider(provider)

        label_map = {
            "openai": "🔑 OpenAI API Key:",
            "gemini": "🔑 Gemini API Key (ফ্রি):",
        }
        placeholder_map = {
            "openai": "sk-...",
            "gemini": "AIza...",
        }
        self.ai_key_label.configure(text=label_map.get(provider, "🔑 Anthropic API Key:"))
        self.ai_key_entry.configure(placeholder_text=placeholder_map.get(provider, "sk-ant-..."))

        self.ai_key_entry.delete(0, "end")
        existing_key = ai.get_api_key(provider)
        if existing_key:
            self.ai_key_entry.insert(0, existing_key)

        configured = ai.is_configured(provider)
        self.ai_status_label.configure(
            text=("✅ Key সেট আছে" if configured else "⚠ Key সেট নেই"),
            text_color=(Theme.SUCCESS if configured else Theme.DANGER)
        )

    # ---------- API Key সেভ ----------
    def save_ai_key(self):
        provider = self._ai_provider_display.get(self.ai_provider_combo.get(), "anthropic")
        key = self.ai_key_entry.get().strip()
        if not key:
            label_map = {"openai": "OpenAI", "gemini": "Gemini"}
            label = label_map.get(provider, "Anthropic")
            messagebox.showwarning("Key ফাঁকা", f"একটা বৈধ {label} API Key লিখুন।")
            return
        try:
            ok = ai.save_api_key(key, provider)
        except ai.AIError as e:
            messagebox.showerror("Key সমস্যা", str(e))
            return
        if ok:
            self.ai_status_label.configure(text="✅ Key সেট আছে", text_color=Theme.SUCCESS)
            messagebox.showinfo("সেভ হয়েছে", "API Key সেভ হয়েছে। এখন AI ফিচারগুলো ব্যবহার করতে পারবেন।")
        else:
            messagebox.showerror("ব্যর্থ", "API Key সেভ করা যায়নি।")

    # ---------- Student লোড ----------
    def load_ai_students(self):
        if not self.res_last_data:
            messagebox.showwarning("তথ্য নেই", "আগে 'Result / Merit List' ট্যাবে গিয়ে 📊 Generate Result করুন।")
            return
        self._ai_student_lookup = {
            f"{r['roll']} - {r['name']}": r["student_id"] for r in self.res_last_data
        }
        labels = list(self._ai_student_lookup.keys())
        self.ai_student_combo.configure(values=labels)
        if labels:
            self.ai_student_combo.set(labels[0])
        messagebox.showinfo("লোড সম্পন্ন", f"{len(labels)} জন Student লোড হয়েছে।")

    def get_selected_ai_record(self):
        label = self.ai_student_combo.get()
        if not label or not self._ai_student_lookup:
            return None
        student_id = self._ai_student_lookup.get(label)
        return next((r for r in self.res_last_data if r["student_id"] == student_id), None)

    # ---------- আউটপুট বক্স আপডেট ----------
    def _set_ai_output(self, text):
        self.ai_output_box.configure(state="normal")
        self.ai_output_box.delete("1.0", "end")
        self.ai_output_box.insert("1.0", text)
        self.ai_output_box.configure(state="disabled")

    # ---------- 🥇🥈🥉🏅 ফিচার রান (ব্যাকগ্রাউন্ড থ্রেডে, UI ফ্রিজ হবে না) ----------
    def run_ai_feature(self, kind):
        record = self.get_selected_ai_record()
        if record is None:
            messagebox.showwarning("Student নেই", "প্রথমে 🔄 Load Students চেপে একজন Student সিলেক্ট করুন।")
            return

        student_class = self.res_class_combo.get()
        exam_label = self.res_exam_combo.get()
        subjects = self.res_last_subjects
        institute_name = sh.get_setting("institute_name") or ""

        self._set_ai_output("⏳ AI থেকে উত্তর তৈরি হচ্ছে, একটু অপেক্ষা করুন...")

        def worker():
            try:
                if kind == "summary":
                    text = ai.result_summary(record, subjects, student_class, exam_label, institute_name)
                elif kind == "subject":
                    text = ai.subject_analysis(record, subjects, student_class, exam_label, institute_name)
                elif kind == "study":
                    text = ai.study_recommendation(record, subjects, student_class, exam_label, institute_name)
                elif kind == "progress":
                    history = ai.build_progress_history(DB_NAME, record["student_id"], student_class, get_grade)
                    text = ai.progress_analysis(record["name"], record["roll"], history, student_class)
                else:
                    text = ""
            except ai.AIError as e:
                text = f"⚠ {e}"
            except Exception as e:
                text = f"⚠ একটা সমস্যা হয়েছে: {e}"
            self.after(0, lambda: self._set_ai_output(text))

        threading.Thread(target=worker, daemon=True).start()

    # ---------- 🎖️ Chat Assistant ----------
    def send_ai_chat(self):
        msg = self.ai_chat_entry.get().strip()
        if not msg:
            return
        self.ai_chat_entry.delete(0, "end")

        self.ai_chat_box.configure(state="normal")
        self.ai_chat_box.insert("end", f"🧑 আপনি: {msg}\n\n")
        self.ai_chat_box.see("end")
        self.ai_chat_box.configure(state="disabled")

        self.ai_chat_history.append({"role": "user", "content": msg})

        record = self.get_selected_ai_record()
        context = ""
        if record is not None:
            context = ai.record_brief(
                record, self.res_last_subjects, self.res_class_combo.get(),
                self.res_exam_combo.get(), sh.get_setting("institute_name") or ""
            )

        history_snapshot = list(self.ai_chat_history)

        def worker():
            try:
                reply = ai.chat_reply(history_snapshot, context=context)
            except ai.AIError as e:
                reply = f"⚠ {e}"
            except Exception as e:
                reply = f"⚠ একটা সমস্যা হয়েছে: {e}"

            def update():
                self.ai_chat_history.append({"role": "assistant", "content": reply})
                self.ai_chat_box.configure(state="normal")
                self.ai_chat_box.insert("end", f"🤖 AI: {reply}\n\n")
                self.ai_chat_box.see("end")
                self.ai_chat_box.configure(state="disabled")
            self.after(0, update)

        threading.Thread(target=worker, daemon=True).start()

    def clear_ai_chat(self):
        self.ai_chat_history = []
        self.ai_chat_box.configure(state="normal")
        self.ai_chat_box.delete("1.0", "end")
        self.ai_chat_box.configure(state="disabled")