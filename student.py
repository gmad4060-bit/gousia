import customtkinter as ctk
from tkinter import ttk, messagebox, filedialog
import sqlite3
import openpyxl
import os
import shutil
import io
import uuid
import datetime

import settings_helper as sh

from reportlab.lib.pagesizes import A4, portrait
from reportlab.lib.units import mm, inch
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY, TA_LEFT
from reportlab.platypus import (
    SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak, Image as RLImage, HRFlowable
)
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas as pdf_canvas

try:
    from PIL import Image, ImageTk
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False

# QR Code তৈরির জন্য (Smart Feature: QR Code on Student Profile)
try:
    import qrcode
    QRCODE_AVAILABLE = True
except ImportError:
    QRCODE_AVAILABLE = False

# Barcode তৈরির জন্য (Smart Feature: Barcode ID Card)
try:
    import barcode
    from barcode.writer import ImageWriter
    BARCODE_AVAILABLE = True
except ImportError:
    BARCODE_AVAILABLE = False


DB_NAME = "school.db"

# Student ছবি এখানে কপি হয়ে জমা থাকবে
PHOTO_DIR = "student_photos"
os.makedirs(PHOTO_DIR, exist_ok=True)

# ================= Modern UI Theme (Colors & Fonts) =================
# একটা আধুনিক Indigo/Slate ভিত্তিক থিম — পুরো পেজে সব জায়গায় সামঞ্জস্যপূর্ণ কালার/ফন্ট ব্যবহারের জন্য
COLORS = {
    "header_bg": "#312E81",      # গাঢ় ইন্ডিগো - টপ হেডার
    "header_sub": "#C7D2FE",     # হালকা ইন্ডিগো - হেডারের সাব-টেক্সট
    "surface": "#FFFFFF",        # কার্ডের ব্যাকগ্রাউন্ড
    "surface_alt": "#F8FAFC",    # জেব্রা স্ট্রাইপ / হালকা ব্যাকগ্রাউন্ড
    "border": "#E2E8F0",         # কার্ড বর্ডার
    "text_dark": "#1E293B",      # প্রধান টেক্সট
    "text_muted": "#64748B",     # মিউটেড/হেল্পার টেক্সট
    "primary": "#4F46E5",        # ইন্ডিগো - প্রধান অ্যাকশন (Save)
    "primary_hover": "#4338CA",
    "success": "#16A34A",        # সবুজ - Update
    "success_hover": "#15803D",
    "slate": "#64748B",          # ধূসর - সেকেন্ডারি/Cancel
    "slate_hover": "#475569",
    "danger": "#DC2626",         # লাল - Delete/Clear
    "danger_hover": "#B91C1C",
    "teal": "#0D9488",           # টিল - Import/Export
    "teal_hover": "#0F766E",
    "blue": "#2563EB",           # নীল - PDF/Reports
    "blue_hover": "#1D4ED8",
    "amber": "#B45309",          # অ্যাম্বার - Smart Features/ID Card
    "amber_hover": "#92400E",
    "violet": "#7C3AED",         # ভায়োলেট - QR Code
    "violet_hover": "#6D28D9",
}
FONT = "Segoe UI"  # Windows-এ ক্লিন, আধুনিক লুক দেয়; না থাকলে সিস্টেম fallback হবে

# Class ড্রপডাউন সঠিক সিরিয়ালে দেখানোর জন্য কাস্টম অর্ডার
CLASS_ORDER = [
    "One", "Two", "Three", "Four", "Five",
    "Six", "Seven", "Eight", "Nine", "Ten"
]

# সংখ্যায় লেখা Class (1, 2, 3...) কে শব্দে (One, Two, Three...) রূপান্তরের ম্যাপ
CLASS_NUMBER_TO_WORD = {
    "1": "One", "2": "Two", "3": "Three", "4": "Four", "5": "Five",
    "6": "Six", "7": "Seven", "8": "Eight", "9": "Nine", "10": "Ten",
}


def normalize_class_value(value):
    """'1','2'...'10' এই ধরনের সংখ্যাকে 'One','Two'...'Ten' শব্দে রূপান্তর করে।
    অন্য যেকোনো মান (যেমন আগে থেকেই 'One', বা 'Play', 'Nursery') অপরিবর্তিত থাকে।"""
    if value is None:
        return value
    text = str(value).strip()
    return CLASS_NUMBER_TO_WORD.get(text, text)


def init_db():
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("""
        CREATE TABLE IF NOT EXISTS students (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_id TEXT,
            name TEXT NOT NULL,
            roll TEXT,
            student_class TEXT,
            session TEXT,
            group_name TEXT,
            phone TEXT
        )
    """)

    # আগে থেকে ডাটাবেসে থাকা সংখ্যা-ভিত্তিক Class (1,2,3...) গুলোকে
    # এক-বারের জন্য শব্দে (One, Two, Three...) রূপান্তর করে দেওয়া হচ্ছে
    for number, word in CLASS_NUMBER_TO_WORD.items():
        cur.execute(
            "UPDATE students SET student_class = ? WHERE TRIM(student_class) = ?",
            (word, number)
        )

    # পুরনো ডাটাবেসে photo_path / admission / guardian কলাম না থাকলে নতুন করে যোগ করা হচ্ছে
    # (এভাবে আগের ডাটা/ফরম্যাট নষ্ট না করেই নতুন ফিচার যোগ করা যায়)
    cur.execute("PRAGMA table_info(students)")
    existing_columns = [row[1] for row in cur.fetchall()]

    new_columns = [
        ("photo_path", "TEXT"),
        ("admission_number", "TEXT"),
        ("guardian_name", "TEXT"),
        ("guardian_relation", "TEXT"),
        ("guardian_phone", "TEXT"),
        ("guardian_nid", "TEXT"),
        ("guardian_address", "TEXT"),
        ("father_name", "TEXT"),
        ("mother_name", "TEXT"),
        ("date_of_birth", "TEXT"),
        ("gender", "TEXT"),
    ]
    for col_name, col_type in new_columns:
        if col_name not in existing_columns:
            cur.execute(f"ALTER TABLE students ADD COLUMN {col_name} {col_type}")

    # ---- Attendance টেবিল (Smart Feature: Daily Attendance) ----
    cur.execute("""
        CREATE TABLE IF NOT EXISTS attendance (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_id INTEGER NOT NULL,
            att_date TEXT NOT NULL,
            status TEXT NOT NULL,
            UNIQUE(student_id, att_date)
        )
    """)

    # ---- Transfer Certificate টেবিল ----
    cur.execute("""
        CREATE TABLE IF NOT EXISTS transfer_certificates (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_id INTEGER NOT NULL,
            tc_number TEXT,
            issue_date TEXT,
            reason TEXT,
            conduct TEXT,
            remarks TEXT,
            created_at TEXT
        )
    """)

    # ---- Promotion History টেবিল ----
    cur.execute("""
        CREATE TABLE IF NOT EXISTS promotion_history (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_id INTEGER NOT NULL,
            from_class TEXT,
            from_session TEXT,
            to_class TEXT,
            to_session TEXT,
            promotion_date TEXT,
            result TEXT,
            remarks TEXT
        )
    """)

    conn.commit()
    conn.close()


# Excel header এ যেসব শব্দ থাকলে সেটাকে কোন কলাম হিসেবে ধরা হবে
HEADER_MAP = {
    "student_id": ["student id", "studentid", "id no", "student_id"],
    "name": ["name", "student name"],
    "roll": ["roll", "class roll"],
    "student_class": ["class"],
    "session": ["session", "year", "academic year"],
    "group_name": ["group", "section"],
    "phone": ["phone", "mobile", "contact"],
}


# PDF এ Bengali নাম/অক্ষর ঠিকমতো দেখানোর জন্য একটা Unicode-সাপোর্টেড ফন্ট খোঁজা হয়
# (Reportlab এর built-in ফন্টে Bengali থাকে না, তাই TTF ফন্ট রেজিস্টার করা জরুরি)
_PDF_FONT_NAME = None


def get_pdf_font():
    """সিস্টেমে পাওয়া প্রথম Bengali-compatible TTF ফন্ট রেজিস্টার করে তার নাম রিটার্ন করে।
    কিছু না পেলে Helvetica এ fallback করে (তখন Bengali অক্ষর ঠিকমতো নাও দেখাতে পারে)।"""
    global _PDF_FONT_NAME
    if _PDF_FONT_NAME is not None:
        return _PDF_FONT_NAME

    script_dir = os.path.dirname(os.path.abspath(__file__))
    candidates = [
        os.path.join(script_dir, "NotoSansBengali-Regular.ttf"),
        os.path.join(script_dir, "Kalpurush.ttf"),
        "/usr/share/fonts/truetype/noto/NotoSansBengali-Regular.ttf",
        "/usr/share/fonts/truetype/fonts-beng-extra/MuktiNarrow.ttf",
        "/usr/share/fonts/truetype/lohit-bengali/Lohit-Bengali.ttf",
        "C:\\Windows\\Fonts\\vrinda.ttf",
        "C:\\Windows\\Fonts\\shonar.ttf",
        "C:\\Windows\\Fonts\\Nirmala.ttf",
        "/Library/Fonts/NotoSansBengali-Regular.ttf",
    ]

    for path in candidates:
        if os.path.exists(path):
            try:
                pdfmetrics.registerFont(TTFont("SchoolUnicodeFont", path))
                _PDF_FONT_NAME = "SchoolUnicodeFont"
                return _PDF_FONT_NAME
            except Exception:
                continue

    _PDF_FONT_NAME = "Helvetica"
    return _PDF_FONT_NAME


def build_qr_text(student_id, name, student_class, roll, session):
    """Student এর মূল তথ্য দিয়ে QR কোডে বসানোর জন্য একটা সংক্ষিপ্ত টেক্সট বানায়।"""
    parts = [
        f"Student ID: {student_id or ''}",
        f"Name: {name or ''}",
        f"Class: {student_class or ''}",
        f"Roll: {roll or ''}",
        f"Session: {session or ''}",
    ]
    return "\n".join(parts)


def generate_qr_image(data, box_size=6):
    """দেওয়া টেক্সট থেকে QR কোড ছবি (PIL Image) বানিয়ে রিটার্ন করে। লাইব্রেরি না থাকলে None।"""
    if not QRCODE_AVAILABLE:
        return None
    try:
        qr = qrcode.QRCode(
            version=1,
            error_correction=qrcode.constants.ERROR_CORRECT_M,
            box_size=box_size,
            border=2,
        )
        qr.add_data(data)
        qr.make(fit=True)
        img = qr.make_image(fill_color="black", back_color="white")
        return img.convert("RGB")
    except Exception:
        return None


def generate_barcode_image(data, module_height=12):
    """দেওয়া টেক্সট/আইডি থেকে Code128 Barcode ছবি (PIL Image) বানিয়ে রিটার্ন করে। লাইব্রেরি না থাকলে None।"""
    if not BARCODE_AVAILABLE:
        return None
    clean_data = str(data).strip()
    if not clean_data:
        return None
    try:
        code_class = barcode.get_barcode_class("code128")
        writer = ImageWriter()
        code_obj = code_class(clean_data, writer=writer)
        buffer = io.BytesIO()
        code_obj.write(
            buffer,
            options={"write_text": False, "module_height": module_height, "quiet_zone": 2},
        )
        buffer.seek(0)
        return Image.open(buffer).convert("RGB")
    except Exception:
        return None


def detect_columns(header_row):
    """header_row থেকে প্রতিটা field এর column index বের করে dict আকারে ফেরত দেয়।

    দুই ধাপে (pass) কাজ করে যাতে "Class Roll" এর মতো কলাম ভুলবশত
    "Class" ফিল্ডের সাথে মিলে না যায় (যেহেতু "class" শব্দটা "class roll"
    এর ভেতরেও সাবস্ট্রিং হিসেবে আছে):
      ধাপ ১: শুধু হুবহু (exact) মিল খোঁজা হয়
      ধাপ ২: যেসব ফিল্ড ধাপ ১ এ পাওয়া যায়নি, শুধু তাদের জন্য substring মিল
              খোঁজা হয় (আগে থেকে অন্য ফিল্ডে ব্যবহৃত কলাম বাদ দিয়ে)
    """
    result = {}

    normalized = []
    for cell in header_row:
        text = str(cell).strip().lower() if cell is not None else ""
        normalized.append(text)

    used_indices = set()

    # ধাপ ১: হুবহু মিল
    for field, keywords in HEADER_MAP.items():
        found_index = None
        for idx, text in enumerate(normalized):
            if idx in used_indices:
                continue
            if text in keywords:
                found_index = idx
                break
        if found_index is not None:
            used_indices.add(found_index)
        result[field] = found_index

    # ধাপ ২: substring মিল (শুধু এখনো না-পাওয়া ফিল্ডগুলোর জন্য)
    for field, keywords in HEADER_MAP.items():
        if result[field] is not None:
            continue
        found_index = None
        for idx, text in enumerate(normalized):
            if idx in used_indices:
                continue
            if any(keyword in text for keyword in keywords):
                found_index = idx
                break
        if found_index is not None:
            used_indices.add(found_index)
        result[field] = found_index

    return result


class StudentsPage(ctk.CTkScrollableFrame):

    def __init__(self, parent):
        super().__init__(parent, fg_color="transparent")

        init_db()

        self.editing_id = None  # None = Add mode, otherwise Update mode for this DB row id

        # ================= Header =================

        header = ctk.CTkFrame(self, fg_color=COLORS["header_bg"], corner_radius=16)
        header.pack(fill="x", padx=20, pady=(15, 15))

        title_box = ctk.CTkFrame(header, fg_color="transparent")
        title_box.pack(side="left", padx=25, pady=16)

        ctk.CTkLabel(
            title_box,
            text="🎓 Students Management",
            font=(FONT, 25, "bold"),
            text_color="white"
        ).pack(anchor="w")

        ctk.CTkLabel(
            title_box,
            text="Profiles, photos, QR/Barcode ID Card ও রিপোর্ট — সব একজায়গায়",
            font=(FONT, 12),
            text_color=COLORS["header_sub"]
        ).pack(anchor="w", pady=(3, 0))

        self.total_label = ctk.CTkLabel(
            header,
            text="Total: 0",
            font=(FONT, 15, "bold"),
            text_color="white",
            fg_color=COLORS["primary"],
            corner_radius=20,
            width=120,
            height=38
        )
        self.total_label.pack(side="right", padx=25)

        # ================= Form Card =================

        form_card = ctk.CTkFrame(
            self, fg_color=COLORS["surface"], corner_radius=14,
            border_width=1, border_color=COLORS["border"]
        )
        form_card.pack(fill="x", padx=20, pady=(0, 14))

        ctk.CTkLabel(
            form_card,
            text="📝  Add / Edit Student",
            font=(FONT, 16, "bold"),
            text_color=COLORS["text_dark"]
        ).pack(anchor="w", padx=20, pady=(16, 4))

        form = ctk.CTkFrame(form_card, fg_color="transparent")
        form.pack(fill="x", padx=20, pady=(0, 18))

        entry_style = dict(
            height=36, corner_radius=8,
            border_color=COLORS["border"], border_width=1,
            fg_color=COLORS["surface_alt"], text_color=COLORS["text_dark"],
            font=(FONT, 13)
        )

        self.sid_entry = ctk.CTkEntry(form, placeholder_text="Student ID", width=130, **entry_style)
        self.sid_entry.grid(row=0, column=0, padx=8, pady=15)

        self.name_entry = ctk.CTkEntry(form, placeholder_text="Name", width=200, **entry_style)
        self.name_entry.grid(row=0, column=1, padx=8, pady=15)

        self.roll_entry = ctk.CTkEntry(form, placeholder_text="Roll", width=90, **entry_style)
        self.roll_entry.grid(row=0, column=2, padx=8, pady=15)

        self.class_entry = ctk.CTkEntry(form, placeholder_text="Class", width=100, **entry_style)
        self.class_entry.grid(row=0, column=3, padx=8, pady=15)

        self.session_entry = ctk.CTkEntry(form, placeholder_text="Session", width=100, **entry_style)
        self.session_entry.grid(row=0, column=4, padx=8, pady=15)

        self.group_entry = ctk.CTkEntry(form, placeholder_text="Group", width=110, **entry_style)
        self.group_entry.grid(row=0, column=5, padx=8, pady=15)

        self.phone_entry = ctk.CTkEntry(form, placeholder_text="Phone (optional)", width=140, **entry_style)
        self.phone_entry.grid(row=0, column=6, padx=8, pady=15)

        # ---- Student Photo (Smart Feature: Photo Upload) ----
        self.selected_photo_path = None   # নতুন করে বাছাই করা ছবির আসল ফাইল পাথ (কপি হওয়ার আগে)
        self.current_photo_path = None    # Edit মোডে থাকা student এর ইতিমধ্যে সেভ থাকা ছবির পাথ

        photo_box = ctk.CTkFrame(form, fg_color="transparent")
        photo_box.grid(row=0, column=7, padx=8, pady=8)

        self.photo_preview_label = ctk.CTkLabel(
            photo_box, text="No\nPhoto", width=60, height=60,
            fg_color=COLORS["surface_alt"], text_color=COLORS["text_muted"],
            corner_radius=8, font=(FONT, 11)
        )
        self.photo_preview_label.pack()

        ctk.CTkButton(
            photo_box, text="📷 Photo", command=self.choose_photo,
            width=90, height=26, corner_radius=8, font=(FONT, 12),
            fg_color=COLORS["slate"], hover_color=COLORS["slate_hover"]
        ).pack(pady=(6, 0))

        # দ্বিতীয় সারিতে বাটনগুলো
        btn_row = ctk.CTkFrame(form, fg_color="transparent")
        btn_row.grid(row=1, column=0, columnspan=8, pady=(4, 0))

        self.save_btn = ctk.CTkButton(
            btn_row,
            text="➕  Add Student",
            command=self.save_student,
            width=160, height=38, corner_radius=8,
            font=(FONT, 13, "bold"),
            fg_color=COLORS["primary"], hover_color=COLORS["primary_hover"]
        )
        self.save_btn.pack(side="left", padx=8)

        self.cancel_btn = ctk.CTkButton(
            btn_row,
            text="✖  Cancel Edit",
            command=self.cancel_edit,
            width=130, height=38, corner_radius=8,
            font=(FONT, 13, "bold"),
            fg_color=COLORS["slate"],
            hover_color=COLORS["slate_hover"]
        )
        # cancel বাটন Edit মোডে না গেলে দেখানো হবে না

        ctk.CTkButton(
            btn_row,
            text="🗑  Delete Selected",
            command=self.delete_student,
            width=160, height=38, corner_radius=8,
            font=(FONT, 13, "bold"),
            fg_color=COLORS["danger"],
            hover_color=COLORS["danger_hover"]
        ).pack(side="left", padx=8)

        # ================= Toolbar Card: Import / Reports / Class Filter =================

        toolbar_card = ctk.CTkFrame(
            self, fg_color=COLORS["surface"], corner_radius=14,
            border_width=1, border_color=COLORS["border"]
        )
        toolbar_card.pack(fill="x", padx=20, pady=(0, 12))

        ctk.CTkLabel(
            toolbar_card,
            text="📊  Data & Reports",
            font=(FONT, 14, "bold"),
            text_color=COLORS["text_dark"]
        ).pack(anchor="w", padx=18, pady=(12, 2))

        toolbar = ctk.CTkFrame(toolbar_card, fg_color="transparent")
        toolbar.pack(fill="x", padx=18, pady=(2, 16))

        tool_btn_style = dict(height=36, corner_radius=8, font=(FONT, 13))

        ctk.CTkButton(
            toolbar,
            text="📥 Import from Excel",
            command=self.import_from_excel,
            width=170,
            fg_color=COLORS["teal"],
            hover_color=COLORS["teal_hover"],
            **tool_btn_style
        ).pack(side="left", padx=(0, 10))

        ctk.CTkButton(
            toolbar,
            text="📤 Export to Excel",
            command=self.export_to_excel,
            width=160,
            fg_color=COLORS["teal"],
            hover_color=COLORS["teal_hover"],
            **tool_btn_style
        ).pack(side="left", padx=(0, 10))

        ctk.CTkButton(
            toolbar,
            text="🖨 Class-wise PDF (A4)",
            command=self.export_classwise_pdf,
            width=180,
            fg_color=COLORS["blue"],
            hover_color=COLORS["blue_hover"],
            **tool_btn_style
        ).pack(side="left", padx=(0, 10))

        ctk.CTkButton(
            toolbar,
            text="🧹 Clear All Students",
            command=self.clear_all_students,
            width=170,
            fg_color=COLORS["danger"],
            hover_color=COLORS["danger_hover"],
            **tool_btn_style
        ).pack(side="left", padx=(0, 20))

        ctk.CTkLabel(
            toolbar,
            text="Class:",
            font=(FONT, 13, "bold"),
            text_color=COLORS["text_dark"]
        ).pack(side="left", padx=(0, 6))

        self.class_filter = ctk.CTkComboBox(
            toolbar,
            values=["All"],
            width=150, height=36, corner_radius=8,
            font=(FONT, 13),
            button_color=COLORS["primary"],
            button_hover_color=COLORS["primary_hover"],
            border_color=COLORS["border"],
            command=self.on_class_filter_change,
            state="readonly"
        )
        self.class_filter.set("All")
        self.class_filter.pack(side="left", padx=(0, 15))

        ctk.CTkLabel(
            toolbar,
            text="Excel header: Student ID, Name, Class Roll, Class, Session, Group",
            font=(FONT, 11),
            text_color=COLORS["text_muted"]
        ).pack(side="left", padx=10)

        # ================= Toolbar 2 Card: Smart Features =================

        toolbar2_card = ctk.CTkFrame(
            self, fg_color=COLORS["surface"], corner_radius=14,
            border_width=1, border_color=COLORS["border"]
        )
        toolbar2_card.pack(fill="x", padx=20, pady=(0, 14))

        ctk.CTkLabel(
            toolbar2_card,
            text="🧩  Smart Features",
            font=(FONT, 14, "bold"),
            text_color=COLORS["text_dark"]
        ).pack(anchor="w", padx=18, pady=(12, 2))

        toolbar2 = ctk.CTkFrame(toolbar2_card, fg_color="transparent")
        toolbar2.pack(fill="x", padx=18, pady=(2, 16))

        ctk.CTkLabel(
            toolbar2,
            text="🔎",
            font=(FONT, 15),
            text_color=COLORS["text_dark"]
        ).pack(side="left", padx=(0, 4))

        self.search_var = ctk.StringVar()
        self.search_entry = ctk.CTkEntry(
            toolbar2,
            placeholder_text="Name / Roll / Student ID / Phone দিয়ে খুঁজুন...",
            width=290, height=36, corner_radius=8,
            border_color=COLORS["border"], border_width=1,
            fg_color=COLORS["surface_alt"], text_color=COLORS["text_dark"],
            font=(FONT, 13),
            textvariable=self.search_var
        )
        self.search_entry.pack(side="left", padx=(0, 20))
        self.search_var.trace_add("write", lambda *args: self.load_students())

        ctk.CTkButton(
            toolbar2,
            text="🔳 QR Code (Selected)",
            command=self.show_qr_for_selected,
            width=170,
            fg_color=COLORS["violet"],
            hover_color=COLORS["violet_hover"],
            **tool_btn_style
        ).pack(side="left", padx=(0, 10))

        ctk.CTkButton(
            toolbar2,
            text="🪪 Print ID Card (Selected)",
            command=self.print_id_card_selected,
            width=190,
            fg_color=COLORS["amber"],
            hover_color=COLORS["amber_hover"],
            **tool_btn_style
        ).pack(side="left", padx=(0, 10))

        ctk.CTkButton(
            toolbar2,
            text="🖨 Batch ID Cards (Filtered List)",
            command=self.print_id_cards_batch,
            width=220,
            fg_color=COLORS["amber"],
            hover_color=COLORS["amber_hover"],
            **tool_btn_style
        ).pack(side="left", padx=(0, 10))

        ctk.CTkButton(
            toolbar2,
            text="🗂 Student Details (Guardian / Attendance / TC / Promotion)",
            command=self.open_student_details,
            width=340,
            fg_color=COLORS["teal"],
            hover_color=COLORS["teal_hover"],
            **tool_btn_style
        ).pack(side="left", padx=(0, 10))

        # ================= Table Card =================

        table_card = ctk.CTkFrame(
            self, fg_color=COLORS["surface"], corner_radius=14,
            border_width=1, border_color=COLORS["border"]
        )
        table_card.pack(fill="both", expand=True, padx=20, pady=(0, 20))

        ctk.CTkLabel(
            table_card,
            text="📋  Student Records",
            font=(FONT, 14, "bold"),
            text_color=COLORS["text_dark"]
        ).pack(anchor="w", padx=18, pady=(14, 6))

        table_frame = ctk.CTkFrame(table_card, fg_color="transparent")
        table_frame.pack(fill="both", expand=True, padx=18, pady=(0, 18))

        style = ttk.Style()
        style.theme_use("default")
        style.configure(
            "Treeview",
            background=COLORS["surface"],
            foreground=COLORS["text_dark"],
            rowheight=34,
            fieldbackground=COLORS["surface"],
            font=(FONT, 12),
            borderwidth=0
        )
        style.configure(
            "Treeview.Heading",
            font=(FONT, 13, "bold"),
            background=COLORS["header_bg"],
            foreground="white",
            relief="flat",
            padding=(6, 8)
        )
        style.map(
            "Treeview.Heading",
            background=[("active", COLORS["primary"])]
        )
        style.map(
            "Treeview",
            background=[("selected", COLORS["primary"])],
            foreground=[("selected", "white")]
        )
        style.configure(
            "Vertical.TScrollbar",
            background=COLORS["surface_alt"],
            troughcolor=COLORS["surface"],
            arrowcolor=COLORS["text_muted"],
            bordercolor=COLORS["surface"],
            relief="flat"
        )
        style.map(
            "Vertical.TScrollbar",
            background=[("active", COLORS["primary"])]
        )

        # লক্ষ্য করুন: এখানে raw database "id" নেই — বদলে SL (serial) ও Student ID (Excel থেকে আসা) আছে
        columns = ("sl", "student_id", "name", "roll", "class", "session", "group", "phone")

        self.tree = ttk.Treeview(
            table_frame,
            columns=columns,
            show="headings",
            height=15
        )

        # ---- Vertical Scrollbar ----
        # আগে scrollbar ছিল না, ফলে কোনো Class এ ১৫ জনের বেশি Student থাকলে
        # বাকিদের দেখা/স্ক্রল করা যেত না। এখন scrollbar যোগ করা হলো যাতে
        # Class-wise ফিল্টার/সার্চ করলে সেই Class এর সবাইকে স্ক্রল করে দেখা যায়।
        tree_scrollbar = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=tree_scrollbar.set)

        headings = {
            "sl": "SL",
            "student_id": "Student ID",
            "name": "Name",
            "roll": "Roll",
            "class": "Class",
            "session": "Session",
            "group": "Group",
            "phone": "Phone",
        }
        widths = {
            "sl": 55,
            "student_id": 110,
            "name": 240,
            "roll": 70,
            "class": 90,
            "session": 90,
            "group": 100,
            "phone": 130,
        }

        for col in columns:
            self.tree.heading(col, text=headings[col])
            anchor = "w" if col == "name" else "center"
            self.tree.column(col, width=widths[col], anchor=anchor)

        # zebra striping - প্রফেশনাল লুকের জন্য
        self.tree.tag_configure("evenrow", background=COLORS["surface_alt"])
        self.tree.tag_configure("oddrow", background=COLORS["surface"])

        self.tree.pack(side="left", fill="both", expand=True, padx=(10, 0), pady=10)
        tree_scrollbar.pack(side="right", fill="y", padx=(0, 10), pady=10)

        self.tree.bind("<<TreeviewSelect>>", self.on_row_select)

        self.refresh_class_filter_options()
        self.load_students()

    # ================= Class Filter =================

    def refresh_class_filter_options(self):
        """ডাটাবেসে থাকা সব ইউনিক class দিয়ে dropdown আপডেট করে (সিরিয়াল ক্রমে)।"""
        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(
            "SELECT DISTINCT student_class FROM students "
            "WHERE student_class IS NOT NULL AND TRIM(student_class) != ''"
        )
        classes = [row[0] for row in cur.fetchall()]
        conn.close()

        def sort_key(cls):
            if cls in CLASS_ORDER:
                return (0, CLASS_ORDER.index(cls))
            return (1, cls)  # তালিকার বাইরের class গুলো শেষে, বর্ণানুক্রমে

        classes.sort(key=sort_key)

        options = ["All"] + classes
        current = self.class_filter.get()

        self.class_filter.configure(values=options)

        if current in options:
            self.class_filter.set(current)
        else:
            self.class_filter.set("All")

    def on_class_filter_change(self, choice=None):
        # Class ড্রপডাউন থেকে সিলেক্ট করার সময় Search বক্সে আগের কোনো টেক্সট থাকলে
        # সেটা বাদ দেওয়া হচ্ছে — নাহলে Class + পুরনো Search টেক্সট একসাথে মিলিয়ে
        # ফিল্টার হয়ে যেত এবং সেই Class এর সব Student দেখা যেত না।
        if hasattr(self, "search_var"):
            self.search_var.set("")
        self.load_students()

    # ================= DB Operations =================

    def load_students(self):
        for row in self.tree.get_children():
            self.tree.delete(row)

        selected_class = self.class_filter.get()
        search_text = self.search_var.get().strip() if hasattr(self, "search_var") else ""

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()

        # ---- Auto Search / Live Filter (Smart Feature) ----
        conditions = []
        params = []

        if selected_class and selected_class != "All":
            conditions.append("student_class = ?")
            params.append(selected_class)

        if search_text:
            like_val = f"%{search_text}%"
            conditions.append(
                "(name LIKE ? OR roll LIKE ? OR student_id LIKE ? OR phone LIKE ? OR group_name LIKE ?)"
            )
            params.extend([like_val, like_val, like_val, like_val, like_val])

        base_query = (
            "SELECT id, student_id, name, roll, student_class, session, group_name, phone "
            "FROM students"
        )
        if conditions:
            base_query += " WHERE " + " AND ".join(conditions)
        base_query += " ORDER BY CAST(roll AS INTEGER) ASC"

        cur.execute(base_query, params)
        rows = cur.fetchall()
        conn.close()

        for index, row in enumerate(rows, start=1):
            db_id = row[0]
            display_values = (index,) + row[1:]  # db_id বাদ দিয়ে SL বসানো হলো
            tag = "evenrow" if index % 2 == 0 else "oddrow"
            # iid হিসেবে আসল db_id ব্যবহার করা হচ্ছে - এডিট/ডিলিট এর সময় এটা লাগবে
            self.tree.insert("", "end", iid=str(db_id), values=display_values, tags=(tag,))

        self.total_label.configure(text=f"Total: {len(rows)}")

    def save_student(self):
        student_id = self.sid_entry.get().strip()
        name = self.name_entry.get().strip()
        roll = self.roll_entry.get().strip()
        student_class = normalize_class_value(self.class_entry.get().strip())
        session = self.session_entry.get().strip()
        group_name = self.group_entry.get().strip()
        phone = self.phone_entry.get().strip()

        if not name:
            messagebox.showwarning("Missing Info", "Name অবশ্যই দিতে হবে।")
            return

        # ---- Photo সেভ করা (Smart Feature: Student Photo Upload) ----
        # নতুন ছবি বাছাই করা থাকলে সেটা PHOTO_DIR এ কপি করা হয়, নাহলে আগের ছবিই থেকে যায়
        photo_path = self.current_photo_path
        if self.selected_photo_path:
            try:
                ext = os.path.splitext(self.selected_photo_path)[1] or ".png"
                new_filename = f"{uuid.uuid4().hex}{ext}"
                dest_path = os.path.join(PHOTO_DIR, new_filename)
                shutil.copyfile(self.selected_photo_path, dest_path)
                photo_path = dest_path
            except Exception as e:
                messagebox.showwarning("Photo Warning", f"ছবি সেভ করতে সমস্যা হয়েছে, ছবি ছাড়াই সেভ হচ্ছে:\n{e}")
                photo_path = self.current_photo_path

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()

        if self.editing_id is None:
            cur.execute(
                "INSERT INTO students "
                "(student_id, name, roll, student_class, session, group_name, phone, photo_path) "
                "VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                (student_id, name, roll, student_class, session, group_name, phone, photo_path)
            )
        else:
            cur.execute(
                "UPDATE students "
                "SET student_id=?, name=?, roll=?, student_class=?, session=?, group_name=?, phone=?, photo_path=? "
                "WHERE id=?",
                (student_id, name, roll, student_class, session, group_name, phone, photo_path, self.editing_id)
            )

        conn.commit()
        conn.close()

        self.clear_form()
        self.refresh_class_filter_options()
        self.load_students()

        if self.editing_id is not None:
            messagebox.showinfo("Updated", "Student তথ্য সফলভাবে আপডেট হয়েছে।")

        self.exit_edit_mode()

    def delete_student(self):
        selected = self.tree.selection()

        if not selected:
            messagebox.showwarning("No Selection", "Delete করার জন্য একটা Student সিলেক্ট করুন।")
            return

        db_id = int(selected[0])  # iid হিসেবে db_id রাখা হয়েছিল

        confirm = messagebox.askyesno("Confirm Delete", "আপনি কি নিশ্চিত এই Student ডিলিট করতে চান?")
        if not confirm:
            return

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute("DELETE FROM students WHERE id = ?", (db_id,))
        conn.commit()
        conn.close()

        if self.editing_id == db_id:
            self.exit_edit_mode()
            self.clear_form()

        self.refresh_class_filter_options()
        self.load_students()

    def clear_all_students(self):
        confirm = messagebox.askyesno(
            "Clear All Students",
            "⚠ আপনি কি নিশ্চিত সব Student ডাটা মুছে ফেলতে চান?\nএই কাজ Undo করা যাবে না।"
        )
        if not confirm:
            return

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute("DELETE FROM students")
        cur.execute("DELETE FROM sqlite_sequence WHERE name='students'")  # ID কাউন্টার রিসেট
        conn.commit()
        conn.close()

        self.clear_form()
        self.exit_edit_mode()
        self.refresh_class_filter_options()
        self.load_students()

        messagebox.showinfo("Done", "সব Student ডাটা মুছে ফেলা হয়েছে।")

    # ================= Class-wise PDF Export (A4, Portrait) =================

    def export_classwise_pdf(self):
        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(
            "SELECT student_id, name, roll, student_class, session, group_name, phone "
            "FROM students"
        )
        all_rows = cur.fetchall()
        conn.close()

        if not all_rows:
            messagebox.showwarning("No Data", "কোনো Student ডাটা পাওয়া যায়নি।")
            return

        # Class অনুযায়ী গ্রুপ করা হচ্ছে
        grouped = {}
        for row in all_rows:
            cls = (row[3] or "").strip() or "Unspecified"
            grouped.setdefault(cls, []).append(row)

        # টুলবারে যদি নির্দিষ্ট একটা Class সিলেক্ট করা থাকে, শুধু সেই Class ই এক্সপোর্ট হবে
        selected_class = self.class_filter.get()
        if selected_class and selected_class != "All":
            if selected_class not in grouped:
                messagebox.showwarning("No Data", f"'{selected_class}' Class এ কোনো Student পাওয়া যায়নি।")
                return
            grouped = {selected_class: grouped[selected_class]}

        def class_sort_key(cls):
            if cls in CLASS_ORDER:
                return (0, CLASS_ORDER.index(cls))
            return (1, cls)

        ordered_classes = sorted(grouped.keys(), key=class_sort_key)

        def roll_sort_key(row):
            roll = row[2]
            try:
                return (0, int(roll))
            except (TypeError, ValueError):
                return (1, str(roll or ""))

        for cls in ordered_classes:
            grouped[cls].sort(key=roll_sort_key)

        default_name = (
            "students_classwise.pdf" if selected_class == "All"
            else f"students_class_{selected_class}.pdf"
        )
        file_path = filedialog.asksaveasfilename(
            title="Save PDF As",
            defaultextension=".pdf",
            initialfile=default_name,
            filetypes=[("PDF Files", "*.pdf")]
        )
        if not file_path:
            return

        try:
            self._build_classwise_pdf(file_path, ordered_classes, grouped)
        except Exception as e:
            messagebox.showerror("Error", f"PDF তৈরি করতে সমস্যা হয়েছে:\n{e}")
            return

        messagebox.showinfo("Success", f"✅ PDF সফলভাবে তৈরি হয়েছে:\n{file_path}")

    def _build_classwise_pdf(self, file_path, ordered_classes, grouped):
        font_name = get_pdf_font()
        institute_name = sh.get_setting("institute_name") or "School / Institute Name"
        logo_path = sh.get_setting("logo_path") or ""
        if not (logo_path and os.path.exists(logo_path) and PIL_AVAILABLE):
            logo_path = None

        styles = getSampleStyleSheet()
        institute_style = ParagraphStyle(
            "InstituteName", parent=styles["Title"], fontName=font_name, fontSize=19,
            alignment=TA_CENTER, textColor=colors.HexColor(COLORS["header_bg"]), spaceAfter=2
        )
        subtitle_style = ParagraphStyle(
            "ReportSubtitle", parent=styles["Normal"], fontName=font_name, fontSize=11.5,
            alignment=TA_CENTER, textColor=colors.HexColor(COLORS["text_muted"])
        )
        class_heading_style = ParagraphStyle(
            "ClassHeading", parent=styles["Heading2"], fontName=font_name, fontSize=12.5,
            textColor=colors.white, alignment=TA_LEFT, spaceAfter=0,
        )
        cell_style = ParagraphStyle("CellText", parent=styles["Normal"], fontName=font_name, fontSize=9, leading=11)
        total_style = ParagraphStyle(
            "TotalText", parent=styles["Normal"], fontName=font_name, fontSize=10,
            textColor=colors.HexColor(COLORS["text_dark"])
        )

        # A4, Portrait orientation — এটাই ডিফল্ট, কিন্তু explicit করে দেওয়া হলো
        doc = SimpleDocTemplate(
            file_path,
            pagesize=portrait(A4),
            topMargin=15 * mm,
            bottomMargin=18 * mm,
            leftMargin=12 * mm,
            rightMargin=12 * mm,
        )

        story = []

        # ================= Header: মাদরাসার লোগো + নাম + ডিজাইন =================
        if logo_path:
            header_table = Table(
                [[RLImage(logo_path, width=20 * mm, height=20 * mm),
                  [Paragraph(institute_name, institute_style),
                   Paragraph("Student List (Class-wise)", subtitle_style)]]],
                colWidths=[24 * mm, 154 * mm]
            )
            header_table.setStyle(TableStyle([
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("ALIGN", (0, 0), (0, 0), "CENTER"),
            ]))
            story.append(header_table)
        else:
            story.append(Paragraph(institute_name, institute_style))
            story.append(Paragraph("Student List (Class-wise)", subtitle_style))

        story.append(Spacer(1, 6))
        story.append(HRFlowable(
            width="100%", thickness=1.4, color=colors.HexColor(COLORS["primary"]), spaceAfter=16
        ))

        headers = ["SL", "Student ID", "Name", "Roll", "Session", "Group", "Phone"]
        col_widths = [10 * mm, 24 * mm, 46 * mm, 15 * mm, 22 * mm, 22 * mm, 30 * mm]

        for i, cls in enumerate(ordered_classes):
            badge = Table([[Paragraph(f"Class: {cls}", class_heading_style)]], colWidths=[169 * mm])
            badge.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor(COLORS["header_bg"])),
                ("ROUNDEDCORNERS", [4, 4, 4, 4]),
                ("LEFTPADDING", (0, 0), (-1, -1), 10),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
            ]))
            story.append(badge)
            story.append(Spacer(1, 6))

            table_data = [headers]
            for idx, row in enumerate(grouped[cls], start=1):
                student_id, name, roll, student_class, session, group_name, phone = row
                table_data.append([
                    str(idx),
                    student_id or "",
                    Paragraph(name or "", cell_style),
                    roll or "",
                    session or "",
                    group_name or "",
                    phone or "",
                ])

            table = Table(table_data, colWidths=col_widths, repeatRows=1)
            table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(COLORS["primary"])),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, -1), font_name),
                ("FONTSIZE", (0, 0), (-1, -1), 9),
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("ALIGN", (2, 1), (2, -1), "LEFT"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor(COLORS["border"])),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor(COLORS["surface_alt"])]),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ]))

            story.append(table)
            story.append(Spacer(1, 6))
            story.append(Paragraph(f"Total in {cls}: <b>{len(grouped[cls])}</b>", total_style))

            if i != len(ordered_classes) - 1:
                story.append(PageBreak())

        # ================= Footer: প্রতিটা পেজে প্রতিষ্ঠানের নাম, তারিখ ও পেজ নম্বর =================
        generated_on = datetime.date.today().strftime("%d %B %Y")

        def _footer(canvas_obj, doc_obj):
            canvas_obj.saveState()
            page_w, page_h = doc_obj.pagesize
            canvas_obj.setStrokeColor(colors.HexColor(COLORS["border"]))
            canvas_obj.setLineWidth(0.5)
            canvas_obj.line(12 * mm, 14 * mm, page_w - 12 * mm, 14 * mm)
            canvas_obj.setFont(font_name, 8)
            canvas_obj.setFillColor(colors.HexColor(COLORS["text_muted"]))
            canvas_obj.drawCentredString(
                page_w / 2, 10 * mm,
                f"{institute_name}  |  Generated on {generated_on}  |  Page {doc_obj.page}"
            )
            canvas_obj.restoreState()

        doc.build(story, onFirstPage=_footer, onLaterPages=_footer)

    # ================= Excel Import =================

    def import_from_excel(self):
        file_path = filedialog.askopenfilename(
            title="Select Excel File",
            filetypes=[("Excel Files", "*.xlsx *.xls")]
        )

        if not file_path:
            return

        try:
            wb = openpyxl.load_workbook(file_path, data_only=True)
            sheet = wb.active
        except Exception as e:
            messagebox.showerror("Error", f"ফাইল পড়তে সমস্যা হয়েছে:\n{e}")
            return

        rows_iter = sheet.iter_rows(values_only=True)

        try:
            header_row = next(rows_iter)
        except StopIteration:
            messagebox.showerror("Error", "Excel ফাইলে কোনো ডাটা পাওয়া যায়নি।")
            return

        col_map = detect_columns(header_row)

        if col_map["name"] is None:
            messagebox.showerror(
                "Column Not Found",
                "'Name' কলাম খুঁজে পাওয়া যায়নি। Excel এর প্রথম row অবশ্যই header হতে হবে "
                "এবং তাতে 'Name' নামের একটা কলাম থাকতে হবে।"
            )
            return

        def get_val(row, field):
            idx = col_map[field]
            if idx is None or idx >= len(row):
                return ""
            val = row[idx]
            return str(val).strip() if val is not None else ""

        inserted_count = 0
        skipped_count = 0

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()

        for row in rows_iter:
            if row is None or all(cell is None for cell in row):
                continue

            name = get_val(row, "name")

            if not name:
                skipped_count += 1
                continue

            student_id = get_val(row, "student_id")
            roll = get_val(row, "roll")
            student_class = normalize_class_value(get_val(row, "student_class"))
            session = get_val(row, "session")
            group_name = get_val(row, "group_name")
            phone = get_val(row, "phone")

            cur.execute(
                "INSERT INTO students "
                "(student_id, name, roll, student_class, session, group_name, phone) "
                "VALUES (?, ?, ?, ?, ?, ?, ?)",
                (student_id, name, roll, student_class, session, group_name, phone)
            )
            inserted_count += 1

        conn.commit()
        conn.close()

        self.refresh_class_filter_options()
        self.load_students()

        missing_cols = [f for f, idx in col_map.items() if idx is None and f != "phone"]
        missing_note = ""
        if missing_cols:
            missing_note = "\n\nনোট: এই কলামগুলো পাওয়া যায়নি এবং খালি রাখা হয়েছে: " + ", ".join(missing_cols)

        messagebox.showinfo(
            "Import Complete",
            f"✅ {inserted_count} জন Student সফলভাবে import হয়েছে।\n"
            f"⚠ {skipped_count} টা row স্কিপ করা হয়েছে (Name খালি ছিল)।"
            f"{missing_note}"
        )

    # ================= Edit Mode Handling =================

    def on_row_select(self, event):
        selected = self.tree.selection()
        if not selected:
            return

        db_id = int(selected[0])

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(
            "SELECT student_id, name, roll, student_class, session, group_name, phone, photo_path "
            "FROM students WHERE id = ?",
            (db_id,)
        )
        row = cur.fetchone()
        conn.close()

        if row is None:
            return

        self.editing_id = db_id

        self.clear_form(keep_editing_id=True)

        self.sid_entry.insert(0, row[0] or "")
        self.name_entry.insert(0, row[1] or "")
        self.roll_entry.insert(0, row[2] or "")
        self.class_entry.insert(0, row[3] or "")
        self.session_entry.insert(0, row[4] or "")
        self.group_entry.insert(0, row[5] or "")
        self.phone_entry.insert(0, row[6] or "")

        self.current_photo_path = row[7] or None
        self.selected_photo_path = None
        self._set_photo_preview(self.current_photo_path)

        self.enter_edit_mode()

    def enter_edit_mode(self):
        self.save_btn.configure(text="💾  Update Student", fg_color=COLORS["success"], hover_color=COLORS["success_hover"])
        self.cancel_btn.pack(side="left", padx=8)

    def exit_edit_mode(self):
        self.editing_id = None
        self.save_btn.configure(text="➕  Add Student", fg_color=COLORS["primary"], hover_color=COLORS["primary_hover"])
        self.cancel_btn.pack_forget()
        self.tree.selection_remove(self.tree.selection())

    def cancel_edit(self):
        self.clear_form()
        self.exit_edit_mode()

    def clear_form(self, keep_editing_id=False):
        self.sid_entry.delete(0, "end")
        self.name_entry.delete(0, "end")
        self.roll_entry.delete(0, "end")
        self.class_entry.delete(0, "end")
        self.session_entry.delete(0, "end")
        self.group_entry.delete(0, "end")
        self.phone_entry.delete(0, "end")

        self.selected_photo_path = None
        self.current_photo_path = None
        self._set_photo_preview(None)

        if not keep_editing_id:
            self.editing_id = None

    # ================= Student Photo (Smart Feature) =================

    def choose_photo(self):
        file_path = filedialog.askopenfilename(
            title="Student ছবি বাছাই করুন",
            filetypes=[("Image Files", "*.jpg *.jpeg *.png *.bmp *.webp")]
        )
        if not file_path:
            return

        self.selected_photo_path = file_path
        self._set_photo_preview(file_path)

    def _set_photo_preview(self, path):
        """ছবির প্রিভিউ ফর্মের ছোট প্রিভিউ বক্সে দেখায়। ছবি না থাকলে/লোড করা না গেলে 'No Photo' দেখায়।"""
        if not path or not os.path.exists(path) or not PIL_AVAILABLE:
            self.photo_preview_label.configure(image=None, text="No\nPhoto")
            self.photo_preview_label.image = None
            return

        try:
            img = Image.open(path)
            img.thumbnail((60, 60))
            ctk_img = ctk.CTkImage(light_image=img, dark_image=img, size=img.size)
            self.photo_preview_label.configure(image=ctk_img, text="")
            self.photo_preview_label.image = ctk_img  # রেফারেন্স ধরে রাখা, নাহলে গার্বেজ কালেক্ট হয়ে যাবে
        except Exception:
            self.photo_preview_label.configure(image=None, text="No\nPhoto")
            self.photo_preview_label.image = None

    # ================= QR Code (Smart Feature) =================

    def show_qr_for_selected(self):
        if not QRCODE_AVAILABLE:
            messagebox.showwarning(
                "Library Missing",
                "QR Code দেখানোর জন্য 'qrcode' লাইব্রেরি ইনস্টল করা নেই।\n\n"
                "টার্মিনালে চালান: pip install qrcode[pil]"
            )
            return

        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("No Selection", "QR Code দেখার জন্য একজন Student সিলেক্ট করুন।")
            return

        db_id = int(selected[0])
        row = self._fetch_student_full(db_id)
        if row is None:
            return

        student_id, name, roll, student_class, session, group_name, phone, photo_path = row

        qr_text = build_qr_text(student_id, name, student_class, roll, session)
        qr_img = generate_qr_image(qr_text, box_size=8)
        if qr_img is None:
            messagebox.showerror("Error", "QR Code তৈরি করা যায়নি।")
            return

        popup = ctk.CTkToplevel(self)
        popup.title(f"QR Code - {name}")
        popup.geometry("300x360")
        popup.resizable(False, False)

        ctk_img = ctk.CTkImage(light_image=qr_img, dark_image=qr_img, size=(220, 220))
        img_label = ctk.CTkLabel(popup, text="", image=ctk_img)
        img_label.image = ctk_img
        img_label.pack(pady=(20, 10))

        ctk.CTkLabel(popup, text=name, font=("Arial", 16, "bold")).pack()
        ctk.CTkLabel(
            popup,
            text=f"Class: {student_class or '-'}   Roll: {roll or '-'}",
            font=("Arial", 13)
        ).pack(pady=(2, 10))

        def save_qr():
            save_path = filedialog.asksaveasfilename(
                title="QR Code Save করুন",
                defaultextension=".png",
                initialfile=f"qr_{name}.png",
                filetypes=[("PNG Image", "*.png")]
            )
            if save_path:
                qr_img.save(save_path)
                messagebox.showinfo("Saved", f"QR Code সেভ হয়েছে:\n{save_path}")

        ctk.CTkButton(popup, text="💾 Save QR Image", command=save_qr, width=160).pack(pady=(0, 10))

    def _fetch_student_full(self, db_id):
        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(
            "SELECT student_id, name, roll, student_class, session, group_name, phone, photo_path "
            "FROM students WHERE id = ?",
            (db_id,)
        )
        row = cur.fetchone()
        conn.close()
        return row

    # ================= Student Details Popup (Guardian / Attendance / TC / Promotion) =================

    def open_student_details(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("No Selection", "Details দেখার জন্য একজন Student সিলেক্ট করুন।")
            return

        db_id = int(selected[0])
        StudentDetailsWindow(self, db_id, on_change=self._on_details_changed)

    def _on_details_changed(self):
        """Details পপআপ থেকে Promotion/অন্য কোনো তথ্য বদলালে মূল টেবিল রিফ্রেশ করে।"""
        self.refresh_class_filter_options()
        self.load_students()

    # ================= ID Card Printing (Smart Feature: QR + Barcode + Photo) =================

    def print_id_card_selected(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("No Selection", "ID Card প্রিন্ট করার জন্য একজন Student সিলেক্ট করুন।")
            return

        db_id = int(selected[0])
        row = self._fetch_student_full(db_id)
        if row is None:
            return

        file_path = filedialog.asksaveasfilename(
            title="ID Card PDF Save করুন",
            defaultextension=".pdf",
            initialfile=f"id_card_{row[1] or 'student'}.pdf",
            filetypes=[("PDF Files", "*.pdf")]
        )
        if not file_path:
            return

        try:
            self._build_id_cards_pdf(file_path, [row])
        except Exception as e:
            messagebox.showerror("Error", f"ID Card তৈরি করতে সমস্যা হয়েছে:\n{e}")
            return

        messagebox.showinfo("Success", f"✅ ID Card তৈরি হয়েছে:\n{file_path}")

    def print_id_cards_batch(self):
        """বর্তমানে টেবিলে যেসব Student দেখানো হচ্ছে (Class filter/Search অনুযায়ী), তাদের সবার জন্য
        একটা A4 শীটে একাধিক ID Card বসিয়ে PDF তৈরি করে।"""
        visible_ids = self.tree.get_children()
        if not visible_ids:
            messagebox.showwarning("No Data", "প্রিন্ট করার মতো কোনো Student পাওয়া যায়নি।")
            return

        rows = [self._fetch_student_full(int(iid)) for iid in visible_ids]
        rows = [r for r in rows if r is not None]

        file_path = filedialog.asksaveasfilename(
            title="Batch ID Cards PDF Save করুন",
            defaultextension=".pdf",
            initialfile="id_cards_batch.pdf",
            filetypes=[("PDF Files", "*.pdf")]
        )
        if not file_path:
            return

        try:
            self._build_id_cards_pdf(file_path, rows)
        except Exception as e:
            messagebox.showerror("Error", f"ID Card তৈরি করতে সমস্যা হয়েছে:\n{e}")
            return

        messagebox.showinfo("Success", f"✅ {len(rows)} টা ID Card সহ PDF তৈরি হয়েছে:\n{file_path}")

    def _build_id_cards_pdf(self, file_path, rows):
        """rows: প্রতিটা student এর (student_id, name, roll, student_class, session, group_name, phone, photo_path)
        একটা A4 (Portrait) পেজে ২ কলাম x ৪ সারি = ৮টা কার্ড বসিয়ে PDF বানানো হয়।"""
        font_name = get_pdf_font()

        # প্রতিষ্ঠানের নাম ও লোগো Settings থেকে একবার লোড করে নেওয়া হচ্ছে
        # (সব কার্ডেই একই লোগো/নাম বসবে)
        institute_name = sh.get_setting("institute_name") or ""
        logo_path = sh.get_setting("logo_path") or ""
        if not (logo_path and os.path.exists(logo_path)):
            logo_path = None

        card_w, card_h = 85 * mm, 54 * mm
        cols, rows_per_page = 2, 4
        margin_x, margin_y = 12 * mm, 12 * mm
        gap_x, gap_y = 8 * mm, 6 * mm

        doc_w, doc_h = portrait(A4)

        styles = getSampleStyleSheet()
        name_style = ParagraphStyle(
            "IDName", parent=styles["Normal"], fontName=font_name, fontSize=12, leading=14
        )
        info_style = ParagraphStyle(
            "IDInfo", parent=styles["Normal"], fontName=font_name, fontSize=9, leading=12
        )

        c = pdf_canvas.Canvas(file_path, pagesize=portrait(A4))

        for index, row in enumerate(rows):
            student_id, name, roll, student_class, session, group_name, phone, photo_path = row

            pos_in_page = index % (cols * rows_per_page)
            if index > 0 and pos_in_page == 0:
                c.showPage()

            col = pos_in_page % cols
            row_i = pos_in_page // cols

            x = margin_x + col * (card_w + gap_x)
            y = doc_h - margin_y - card_h - row_i * (card_h + gap_y)

            self._draw_single_id_card(
                c, x, y, card_w, card_h, font_name,
                student_id, name, roll, student_class, session, group_name, phone, photo_path,
                institute_name, logo_path
            )

        c.save()

    def _draw_single_id_card(self, c, x, y, w, h, font_name,
                              student_id, name, roll, student_class, session, group_name, phone, photo_path,
                              institute_name="", logo_path=None):
        # কার্ডের বর্ডার ও হেডার
        c.setStrokeColor(colors.HexColor("#2c3e50"))
        c.setLineWidth(1)
        c.roundRect(x, y, w, h, 4, stroke=1, fill=0)

        # লোগো ও প্রতিষ্ঠানের নাম বসানোর জন্য হেডার একটু বড় রাখা হয়েছে
        header_h = 14 * mm
        c.setFillColor(colors.HexColor("#2c3e50"))
        c.roundRect(x, y + h - header_h, w, header_h, 4, stroke=0, fill=1)
        c.rect(x, y + h - header_h, w, header_h / 2, stroke=0, fill=1)  # নিচের কোণা চৌকো রাখতে

        # ---- প্রতিষ্ঠানের Logo (হেডারের বাম পাশে, সাদা বৃত্তাকার ব্যাকগ্রাউন্ডে) ----
        logo_size = header_h - 4 * mm
        logo_x = x + 2.5 * mm
        logo_y = y + h - header_h + 2 * mm

        text_left = x + 4 * mm  # লোগো না থাকলে টেক্সট এখান থেকে শুরু হবে

        if logo_path and PIL_AVAILABLE:
            try:
                c.setFillColor(colors.white)
                c.circle(logo_x + logo_size / 2, logo_y + logo_size / 2, logo_size / 2 + 0.6 * mm, stroke=0, fill=1)
                c.drawImage(
                    logo_path, logo_x, logo_y, width=logo_size, height=logo_size,
                    preserveAspectRatio=True, anchor='c', mask='auto'
                )
                text_left = logo_x + logo_size + 2.5 * mm
            except Exception:
                pass

        # ---- প্রতিষ্ঠানের নাম (উপরে) ও "STUDENT ID CARD" (নিচে ছোট করে) ----
        text_right = x + w - 3 * mm
        c.setFillColor(colors.white)

        name_font_size = 9.5
        c.setFont(font_name, name_font_size)
        display_institute_name = (institute_name or "").strip().upper()
        # হেডারের ভেতর জায়গামতো বসার জন্য দরকার হলে ফন্ট ছোট করা হচ্ছে
        max_name_width = text_right - text_left
        while name_font_size > 6.5 and c.stringWidth(display_institute_name, font_name, name_font_size) > max_name_width:
            name_font_size -= 0.5
            c.setFont(font_name, name_font_size)

        if display_institute_name:
            c.drawCentredString(
                (text_left + text_right) / 2, y + h - 5.3 * mm, display_institute_name
            )

        c.setFont(font_name, 7)
        c.drawCentredString((text_left + text_right) / 2, y + h - header_h + 3 * mm, "STUDENT ID CARD")

        # ---- ছবি (বাম পাশে) ----
        photo_w, photo_h = 20 * mm, 24 * mm
        photo_x = x + 4 * mm
        photo_y = y + h - header_h - photo_h - 3 * mm

        c.setStrokeColor(colors.HexColor("#95a5a6"))
        c.rect(photo_x, photo_y, photo_w, photo_h, stroke=1, fill=0)

        if photo_path and os.path.exists(photo_path) and PIL_AVAILABLE:
            try:
                c.drawImage(
                    photo_path, photo_x, photo_y, width=photo_w, height=photo_h,
                    preserveAspectRatio=True, anchor='c', mask='auto'
                )
            except Exception:
                pass

        # ---- টেক্সট তথ্য (মাঝে) ----
        text_x = photo_x + photo_w + 4 * mm
        text_y = y + h - header_h - 5 * mm
        line_gap = 4.6 * mm

        c.setFillColor(colors.black)
        c.setFont(font_name, 10)
        c.drawString(text_x, text_y, (name or "")[:26])

        c.setFont(font_name, 8)
        details = [
            f"Class: {student_class or '-'}    Roll: {roll or '-'}",
            f"Student ID: {student_id or '-'}",
            f"Session: {session or '-'}",
            f"Group: {group_name or '-'}",
        ]
        for i, line in enumerate(details, start=1):
            c.drawString(text_x, text_y - i * line_gap, line)

        # ---- QR কোড (উপরে ডান পাশে) ----
        qr_size = 16 * mm
        qr_x = x + w - qr_size - 4 * mm
        qr_y = y + h - header_h - qr_size - 3 * mm

        if QRCODE_AVAILABLE:
            qr_text = build_qr_text(student_id, name, student_class, roll, session)
            qr_img = generate_qr_image(qr_text, box_size=6)
            if qr_img is not None:
                c.drawImage(
                    ImageReader(qr_img), qr_x, qr_y, width=qr_size, height=qr_size,
                    preserveAspectRatio=True, mask='auto'
                )

        # ---- ব্যারকোড (নিচে, পুরো প্রস্থ জুড়ে) ----
        barcode_h = 8 * mm
        barcode_x = x + 4 * mm
        barcode_y = y + 3 * mm
        barcode_w = w - 8 * mm

        if BARCODE_AVAILABLE:
            barcode_data = student_id or str(roll or "")
            if barcode_data:
                bar_img = generate_barcode_image(barcode_data, module_height=8)
                if bar_img is not None:
                    c.drawImage(
                        ImageReader(bar_img), barcode_x, barcode_y, width=barcode_w, height=barcode_h,
                        preserveAspectRatio=True, mask='auto'
                    )

    # ================= Export to Excel (Smart Feature) =================

    def export_to_excel(self):
        """বর্তমানে টেবিলে যা দেখানো হচ্ছে (Class filter/Search সহ) সেটাই Excel এ export করে।
        Import ফিচারের সাথে মিলিয়ে header রাখা হয়েছে, ফলে পরে চাইলে আবার import করা যাবে।"""
        visible_ids = self.tree.get_children()
        if not visible_ids:
            messagebox.showwarning("No Data", "Export করার মতো কোনো Student পাওয়া যায়নি।")
            return

        file_path = filedialog.asksaveasfilename(
            title="Excel ফাইল Save করুন",
            defaultextension=".xlsx",
            initialfile="students_export.xlsx",
            filetypes=[("Excel Files", "*.xlsx")]
        )
        if not file_path:
            return

        wb = openpyxl.Workbook()
        sheet = wb.active
        sheet.title = "Students"

        headers = ["Student ID", "Name", "Class Roll", "Class", "Session", "Group", "Phone"]
        sheet.append(headers)

        for iid in visible_ids:
            values = self.tree.item(iid, "values")
            # values = (sl, student_id, name, roll, class, session, group, phone)
            _, student_id, name, roll, student_class, session, group_name, phone = values
            sheet.append([student_id, name, roll, student_class, session, group_name, phone])

        try:
            wb.save(file_path)
        except Exception as e:
            messagebox.showerror("Error", f"Excel ফাইল Save করতে সমস্যা হয়েছে:\n{e}")
            return

        messagebox.showinfo("Success", f"✅ {len(visible_ids)} জন Student Excel এ Export হয়েছে:\n{file_path}")

# ================= Student Details Window (Guardian / Admission / Attendance / TC / Promotion) =================

class StudentDetailsWindow(ctk.CTkToplevel):
    """একজন নির্দিষ্ট Student এর জন্য Guardian তথ্য, Admission Number, দৈনিক Attendance,
    Transfer Certificate এবং Promotion History — এই সবকিছু একটা পপআপ উইন্ডোতে সামলানো হয়।"""

    def __init__(self, parent, db_id, on_change=None):
        super().__init__(parent)
        self.db_id = db_id
        self.on_change = on_change  # কল ব্যাক - কিছু বদলালে মূল টেবিল রিফ্রেশ করার জন্য

        self.student_row = self._fetch_student(db_id)
        if self.student_row is None:
            self.destroy()
            return

        name = self.student_row["name"]
        self.title(f"🗂 Student Details - {name}")
        self.geometry("800x640")
        self.minsize(720, 560)
        self.grab_set()  # মডাল বিহেভিয়ার - প্যারেন্ট উইন্ডো ততক্ষণ ব্লক থাকবে

        # ---- Header ----
        header = ctk.CTkFrame(self, fg_color=COLORS["header_bg"], corner_radius=0)
        header.pack(fill="x")
        ctk.CTkLabel(
            header, text=f"🎓 {name}", font=(FONT, 19, "bold"), text_color="white"
        ).pack(anchor="w", padx=20, pady=(14, 0))
        ctk.CTkLabel(
            header,
            text=f"Class: {self.student_row['student_class'] or '-'}   Roll: {self.student_row['roll'] or '-'}"
                 f"   Student ID: {self.student_row['student_id'] or '-'}",
            font=(FONT, 12), text_color=COLORS["header_sub"]
        ).pack(anchor="w", padx=20, pady=(2, 14))

        # ---- Tabs ----
        self.tabview = ctk.CTkTabview(
            self, fg_color=COLORS["surface"],
            segmented_button_selected_color=COLORS["primary"],
            segmented_button_selected_hover_color=COLORS["primary_hover"],
        )
        self.tabview.pack(fill="both", expand=True, padx=16, pady=16)

        self.tab_guardian = self.tabview.add("👨‍👩‍👦 Guardian ও Admission")
        self.tab_attendance = self.tabview.add("🗓 Attendance")
        self.tab_tc = self.tabview.add("📜 Transfer Certificate")
        self.tab_promotion = self.tabview.add("⬆ Promotion History")

        self._build_guardian_tab()
        self._build_attendance_tab()
        self._build_tc_tab()
        self._build_promotion_tab()

    # ---------- Shared DB helper ----------

    def _fetch_student(self, db_id):
        conn = sqlite3.connect(DB_NAME)
        conn.row_factory = sqlite3.Row
        cur = conn.cursor()
        cur.execute("SELECT * FROM students WHERE id = ?", (db_id,))
        row = cur.fetchone()
        conn.close()
        return row

    def _notify_change(self):
        if self.on_change:
            self.on_change()

    # ================= Tab 1: Guardian ও Admission =================

    def _build_guardian_tab(self):
        tab = self.tab_guardian
        entry_style = dict(
            height=36, corner_radius=8,
            border_color=COLORS["border"], border_width=1,
            fg_color=COLORS["surface_alt"], text_color=COLORS["text_dark"],
            font=(FONT, 13)
        )

        form = ctk.CTkFrame(tab, fg_color="transparent")
        form.pack(fill="x", padx=10, pady=10)

        ctk.CTkLabel(form, text="Admission Number", font=(FONT, 12, "bold"),
                     text_color=COLORS["text_dark"]).grid(row=0, column=0, sticky="w", padx=6, pady=(6, 2))
        self.admission_entry = ctk.CTkEntry(form, width=220, **entry_style)
        self.admission_entry.grid(row=1, column=0, sticky="w", padx=6, pady=(0, 14))

        ctk.CTkLabel(form, text="Guardian Name", font=(FONT, 12, "bold"),
                     text_color=COLORS["text_dark"]).grid(row=0, column=1, sticky="w", padx=6, pady=(6, 2))
        self.guardian_name_entry = ctk.CTkEntry(form, width=220, **entry_style)
        self.guardian_name_entry.grid(row=1, column=1, sticky="w", padx=6, pady=(0, 14))

        ctk.CTkLabel(form, text="Relation", font=(FONT, 12, "bold"),
                     text_color=COLORS["text_dark"]).grid(row=2, column=0, sticky="w", padx=6, pady=(6, 2))
        self.guardian_relation_combo = ctk.CTkComboBox(
            form, values=["Father", "Mother", "Guardian", "Other"], width=220, height=36,
            corner_radius=8, font=(FONT, 13),
            border_color=COLORS["border"], button_color=COLORS["primary"], button_hover_color=COLORS["primary_hover"]
        )
        self.guardian_relation_combo.grid(row=3, column=0, sticky="w", padx=6, pady=(0, 14))

        ctk.CTkLabel(form, text="Guardian Phone", font=(FONT, 12, "bold"),
                     text_color=COLORS["text_dark"]).grid(row=2, column=1, sticky="w", padx=6, pady=(6, 2))
        self.guardian_phone_entry = ctk.CTkEntry(form, width=220, **entry_style)
        self.guardian_phone_entry.grid(row=3, column=1, sticky="w", padx=6, pady=(0, 14))

        ctk.CTkLabel(form, text="Guardian NID/Birth Cert No", font=(FONT, 12, "bold"),
                     text_color=COLORS["text_dark"]).grid(row=4, column=0, sticky="w", padx=6, pady=(6, 2))
        self.guardian_nid_entry = ctk.CTkEntry(form, width=220, **entry_style)
        self.guardian_nid_entry.grid(row=5, column=0, sticky="w", padx=6, pady=(0, 14))

        ctk.CTkLabel(form, text="Guardian Address", font=(FONT, 12, "bold"),
                     text_color=COLORS["text_dark"]).grid(row=4, column=1, sticky="w", padx=6, pady=(6, 2))
        self.guardian_address_entry = ctk.CTkEntry(form, width=220, **entry_style)
        self.guardian_address_entry.grid(row=5, column=1, sticky="w", padx=6, pady=(0, 14))

        ctk.CTkLabel(form, text="Father Name", font=(FONT, 12, "bold"),
                     text_color=COLORS["text_dark"]).grid(row=6, column=0, sticky="w", padx=6, pady=(6, 2))
        self.father_name_entry = ctk.CTkEntry(form, width=220, **entry_style)
        self.father_name_entry.grid(row=7, column=0, sticky="w", padx=6, pady=(0, 14))

        ctk.CTkLabel(form, text="Mother Name", font=(FONT, 12, "bold"),
                     text_color=COLORS["text_dark"]).grid(row=6, column=1, sticky="w", padx=6, pady=(6, 2))
        self.mother_name_entry = ctk.CTkEntry(form, width=220, **entry_style)
        self.mother_name_entry.grid(row=7, column=1, sticky="w", padx=6, pady=(0, 14))

        ctk.CTkLabel(form, text="Date of Birth (DD Month YYYY)", font=(FONT, 12, "bold"),
                     text_color=COLORS["text_dark"]).grid(row=8, column=0, sticky="w", padx=6, pady=(6, 2))
        self.dob_entry = ctk.CTkEntry(form, width=220, placeholder_text="e.g. 11 February 2010", **entry_style)
        self.dob_entry.grid(row=9, column=0, sticky="w", padx=6, pady=(0, 14))

        ctk.CTkLabel(form, text="Gender", font=(FONT, 12, "bold"),
                     text_color=COLORS["text_dark"]).grid(row=8, column=1, sticky="w", padx=6, pady=(6, 2))
        self.gender_combo = ctk.CTkComboBox(
            form, values=["Male", "Female"], width=220, height=36,
            corner_radius=8, font=(FONT, 13),
            border_color=COLORS["border"], button_color=COLORS["primary"], button_hover_color=COLORS["primary_hover"]
        )
        self.gender_combo.grid(row=9, column=1, sticky="w", padx=6, pady=(0, 14))

        # বর্তমান তথ্য দিয়ে ফর্ম পূরণ করা হচ্ছে
        self.admission_entry.insert(0, self.student_row["admission_number"] or "")
        self.guardian_name_entry.insert(0, self.student_row["guardian_name"] or "")
        self.guardian_relation_combo.set(self.student_row["guardian_relation"] or "Father")
        self.guardian_phone_entry.insert(0, self.student_row["guardian_phone"] or "")
        self.guardian_nid_entry.insert(0, self.student_row["guardian_nid"] or "")
        self.guardian_address_entry.insert(0, self.student_row["guardian_address"] or "")
        self.father_name_entry.insert(0, self.student_row["father_name"] or "")
        self.mother_name_entry.insert(0, self.student_row["mother_name"] or "")
        self.dob_entry.insert(0, self.student_row["date_of_birth"] or "")
        self.gender_combo.set(self.student_row["gender"] or "Male")

        ctk.CTkButton(
            tab, text="💾 Save Guardian / Admission Info", command=self._save_guardian_info,
            width=280, height=38, corner_radius=8, font=(FONT, 13, "bold"),
            fg_color=COLORS["success"], hover_color=COLORS["success_hover"]
        ).pack(anchor="w", padx=16, pady=(4, 10))

    def _save_guardian_info(self):
        admission_number = self.admission_entry.get().strip()
        guardian_name = self.guardian_name_entry.get().strip()
        guardian_relation = self.guardian_relation_combo.get().strip()
        guardian_phone = self.guardian_phone_entry.get().strip()
        guardian_nid = self.guardian_nid_entry.get().strip()
        guardian_address = self.guardian_address_entry.get().strip()
        father_name = self.father_name_entry.get().strip()
        mother_name = self.mother_name_entry.get().strip()
        date_of_birth = self.dob_entry.get().strip()
        gender = self.gender_combo.get().strip()

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(
            "UPDATE students SET admission_number=?, guardian_name=?, guardian_relation=?, "
            "guardian_phone=?, guardian_nid=?, guardian_address=?, father_name=?, "
            "mother_name=?, date_of_birth=?, gender=? WHERE id=?",
            (admission_number, guardian_name, guardian_relation, guardian_phone,
             guardian_nid, guardian_address, father_name, mother_name, date_of_birth,
             gender, self.db_id)
        )
        conn.commit()
        conn.close()

        self.student_row = self._fetch_student(self.db_id)
        messagebox.showinfo("Saved", "Guardian ও Admission তথ্য সফলভাবে সেভ হয়েছে।", parent=self)
        self._notify_change()

    # ================= Tab 2: Attendance =================

    def _build_attendance_tab(self):
        tab = self.tab_attendance
        entry_style = dict(
            height=36, corner_radius=8,
            border_color=COLORS["border"], border_width=1,
            fg_color=COLORS["surface_alt"], text_color=COLORS["text_dark"],
            font=(FONT, 13)
        )

        form = ctk.CTkFrame(tab, fg_color="transparent")
        form.pack(fill="x", padx=10, pady=10)

        ctk.CTkLabel(form, text="তারিখ (YYYY-MM-DD)", font=(FONT, 12, "bold"),
                     text_color=COLORS["text_dark"]).grid(row=0, column=0, sticky="w", padx=6)
        self.att_date_entry = ctk.CTkEntry(form, width=160, placeholder_text="2026-07-11", **entry_style)
        self.att_date_entry.insert(0, datetime.date.today().isoformat())
        self.att_date_entry.grid(row=1, column=0, sticky="w", padx=6, pady=(2, 10))

        ctk.CTkLabel(form, text="Status", font=(FONT, 12, "bold"),
                     text_color=COLORS["text_dark"]).grid(row=0, column=1, sticky="w", padx=6)
        self.att_status_combo = ctk.CTkComboBox(
            form, values=["Present", "Absent", "Leave"], width=160, height=36,
            corner_radius=8, font=(FONT, 13), state="readonly",
            border_color=COLORS["border"], button_color=COLORS["primary"], button_hover_color=COLORS["primary_hover"]
        )
        self.att_status_combo.set("Present")
        self.att_status_combo.grid(row=1, column=1, sticky="w", padx=6, pady=(2, 10))

        ctk.CTkButton(
            form, text="💾 Mark Attendance", command=self._save_attendance,
            width=170, height=36, corner_radius=8, font=(FONT, 13, "bold"),
            fg_color=COLORS["success"], hover_color=COLORS["success_hover"]
        ).grid(row=1, column=2, sticky="w", padx=10, pady=(2, 10))

        ctk.CTkButton(
            form, text="🗑 Delete Selected", command=self._delete_attendance,
            width=150, height=36, corner_radius=8, font=(FONT, 13, "bold"),
            fg_color=COLORS["danger"], hover_color=COLORS["danger_hover"]
        ).grid(row=1, column=3, sticky="w", padx=10, pady=(2, 10))

        # ---- History Table ----
        table_frame = ctk.CTkFrame(tab, fg_color="transparent")
        table_frame.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        columns = ("date", "status")
        self.att_tree = ttk.Treeview(table_frame, columns=columns, show="headings", height=10)
        self.att_tree.heading("date", text="Date")
        self.att_tree.heading("status", text="Status")
        self.att_tree.column("date", width=160, anchor="center")
        self.att_tree.column("status", width=140, anchor="center")

        scrollbar = ttk.Scrollbar(table_frame, orient="vertical", command=self.att_tree.yview)
        self.att_tree.configure(yscrollcommand=scrollbar.set)
        self.att_tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # সারমর্ম (Total Present / Absent / Leave)
        self.att_summary_label = ctk.CTkLabel(tab, text="", font=(FONT, 12), text_color=COLORS["text_muted"])
        self.att_summary_label.pack(anchor="w", padx=16, pady=(0, 10))

        self._load_attendance()

    def _load_attendance(self):
        for row in self.att_tree.get_children():
            self.att_tree.delete(row)

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(
            "SELECT att_date, status FROM attendance WHERE student_id = ? ORDER BY att_date DESC",
            (self.db_id,)
        )
        rows = cur.fetchall()
        conn.close()

        present = sum(1 for r in rows if r[1] == "Present")
        absent = sum(1 for r in rows if r[1] == "Absent")
        leave = sum(1 for r in rows if r[1] == "Leave")

        for date_val, status in rows:
            self.att_tree.insert("", "end", iid=date_val, values=(date_val, status))

        self.att_summary_label.configure(
            text=f"মোট রেকর্ড: {len(rows)}   |   Present: {present}   |   Absent: {absent}   |   Leave: {leave}"
        )

    def _save_attendance(self):
        att_date = self.att_date_entry.get().strip()
        status = self.att_status_combo.get().strip()

        if not att_date:
            messagebox.showwarning("Missing Info", "তারিখ দিতে হবে (YYYY-MM-DD ফরম্যাটে)।", parent=self)
            return

        try:
            datetime.date.fromisoformat(att_date)
        except ValueError:
            messagebox.showwarning(
                "Invalid Date",
                "তারিখ ফরম্যাট সঠিক নয়। YYYY-MM-DD ব্যবহার করুন (যেমন 2026-07-11)।",
                parent=self
            )
            return

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO attendance (student_id, att_date, status) VALUES (?, ?, ?) "
            "ON CONFLICT(student_id, att_date) DO UPDATE SET status=excluded.status",
            (self.db_id, att_date, status)
        )
        conn.commit()
        conn.close()

        self._load_attendance()

    def _delete_attendance(self):
        selected = self.att_tree.selection()
        if not selected:
            messagebox.showwarning("No Selection", "Delete করার জন্য একটা Attendance রেকর্ড সিলেক্ট করুন।", parent=self)
            return

        att_date = selected[0]
        confirm = messagebox.askyesno(
            "Confirm Delete", f"{att_date} তারিখের Attendance রেকর্ড ডিলিট করবেন?", parent=self
        )
        if not confirm:
            return

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute("DELETE FROM attendance WHERE student_id = ? AND att_date = ?", (self.db_id, att_date))
        conn.commit()
        conn.close()

        self._load_attendance()

    # ================= Tab 3: Transfer Certificate =================

    def _build_tc_tab(self):
        tab = self.tab_tc
        entry_style = dict(
            height=36, corner_radius=8,
            border_color=COLORS["border"], border_width=1,
            fg_color=COLORS["surface_alt"], text_color=COLORS["text_dark"],
            font=(FONT, 13)
        )

        form = ctk.CTkFrame(tab, fg_color="transparent")
        form.pack(fill="x", padx=10, pady=10)

        ctk.CTkLabel(form, text="TC Number", font=(FONT, 12, "bold"),
                     text_color=COLORS["text_dark"]).grid(row=0, column=0, sticky="w", padx=6, pady=(6, 2))
        self.tc_number_entry = ctk.CTkEntry(form, width=200, **entry_style)
        self.tc_number_entry.grid(row=1, column=0, sticky="w", padx=6, pady=(0, 14))

        ctk.CTkLabel(form, text="Issue Date (YYYY-MM-DD)", font=(FONT, 12, "bold"),
                     text_color=COLORS["text_dark"]).grid(row=0, column=1, sticky="w", padx=6, pady=(6, 2))
        self.tc_date_entry = ctk.CTkEntry(form, width=200, **entry_style)
        self.tc_date_entry.insert(0, datetime.date.today().isoformat())
        self.tc_date_entry.grid(row=1, column=1, sticky="w", padx=6, pady=(0, 14))

        ctk.CTkLabel(form, text="Conduct", font=(FONT, 12, "bold"),
                     text_color=COLORS["text_dark"]).grid(row=2, column=0, sticky="w", padx=6, pady=(6, 2))
        self.tc_conduct_combo = ctk.CTkComboBox(
            form, values=["Excellent", "Very Good", "Good", "Satisfactory"], width=200, height=36,
            corner_radius=8, font=(FONT, 13),
            border_color=COLORS["border"], button_color=COLORS["primary"], button_hover_color=COLORS["primary_hover"]
        )
        self.tc_conduct_combo.set("Good")
        self.tc_conduct_combo.grid(row=3, column=0, sticky="w", padx=6, pady=(0, 14))

        ctk.CTkLabel(form, text="Reason for Leaving", font=(FONT, 12, "bold"),
                     text_color=COLORS["text_dark"]).grid(row=2, column=1, sticky="w", padx=6, pady=(6, 2))
        self.tc_reason_entry = ctk.CTkEntry(form, width=200, placeholder_text="যেমন: পারিবারিক স্থানান্তর", **entry_style)
        self.tc_reason_entry.grid(row=3, column=1, sticky="w", padx=6, pady=(0, 14))

        ctk.CTkLabel(form, text="Remarks (ঐচ্ছিক)", font=(FONT, 12, "bold"),
                     text_color=COLORS["text_dark"]).grid(row=4, column=0, sticky="w", padx=6, pady=(6, 2))
        self.tc_remarks_entry = ctk.CTkEntry(form, width=420, **entry_style)
        self.tc_remarks_entry.grid(row=5, column=0, columnspan=2, sticky="w", padx=6, pady=(0, 14))

        ctk.CTkLabel(form, text="Top Margin (inch) — প্যাডের উপরে ফাঁকা জায়গা", font=(FONT, 12, "bold"),
                     text_color=COLORS["text_dark"]).grid(row=6, column=0, sticky="w", padx=6, pady=(6, 2))
        self.tc_top_margin_entry = ctk.CTkEntry(form, width=200, placeholder_text="যেমন: 2.3", **entry_style)
        try:
            saved_margin = sh.get_setting("tc_top_margin_inch")
        except Exception:
            saved_margin = None
        self.tc_top_margin_entry.insert(0, saved_margin or "2.3")
        self.tc_top_margin_entry.grid(row=7, column=0, sticky="w", padx=6, pady=(0, 14))

        # আগে থেকে সেভ থাকা TC রেকর্ড থাকলে সেটা দিয়ে ফর্ম পূরণ করা হচ্ছে
        existing = self._fetch_latest_tc()
        if existing:
            self.tc_number_entry.insert(0, existing["tc_number"] or "")
            self.tc_date_entry.delete(0, "end")
            self.tc_date_entry.insert(0, existing["issue_date"] or datetime.date.today().isoformat())
            self.tc_conduct_combo.set(existing["conduct"] or "Good")
            self.tc_reason_entry.insert(0, existing["reason"] or "")
            self.tc_remarks_entry.insert(0, existing["remarks"] or "")

        btn_row = ctk.CTkFrame(tab, fg_color="transparent")
        btn_row.pack(anchor="w", padx=16, pady=(4, 10))

        ctk.CTkButton(
            btn_row, text="💾 Save TC Record", command=self._save_tc,
            width=180, height=38, corner_radius=8, font=(FONT, 13, "bold"),
            fg_color=COLORS["success"], hover_color=COLORS["success_hover"]
        ).pack(side="left", padx=(0, 10))

        ctk.CTkButton(
            btn_row, text="🖨 Generate TC PDF", command=self._generate_tc_pdf,
            width=190, height=38, corner_radius=8, font=(FONT, 13, "bold"),
            fg_color=COLORS["blue"], hover_color=COLORS["blue_hover"]
        ).pack(side="left", padx=(0, 10))

    def _fetch_latest_tc(self):
        conn = sqlite3.connect(DB_NAME)
        conn.row_factory = sqlite3.Row
        cur = conn.cursor()
        cur.execute(
            "SELECT * FROM transfer_certificates WHERE student_id = ? ORDER BY id DESC LIMIT 1",
            (self.db_id,)
        )
        row = cur.fetchone()
        conn.close()
        return row

    def _save_tc(self):
        tc_number = self.tc_number_entry.get().strip()
        issue_date = self.tc_date_entry.get().strip()
        conduct = self.tc_conduct_combo.get().strip()
        reason = self.tc_reason_entry.get().strip()
        remarks = self.tc_remarks_entry.get().strip()

        if not tc_number:
            messagebox.showwarning("Missing Info", "TC Number দিতে হবে।", parent=self)
            return

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO transfer_certificates "
            "(student_id, tc_number, issue_date, reason, conduct, remarks, created_at) "
            "VALUES (?, ?, ?, ?, ?, ?, ?)",
            (self.db_id, tc_number, issue_date, reason, conduct, remarks, datetime.datetime.now().isoformat())
        )
        conn.commit()
        conn.close()

        messagebox.showinfo("Saved", "Transfer Certificate তথ্য সেভ হয়েছে।", parent=self)

    def _generate_tc_pdf(self):
        tc_number = self.tc_number_entry.get().strip()
        issue_date = self.tc_date_entry.get().strip()
        conduct = self.tc_conduct_combo.get().strip()
        reason = self.tc_reason_entry.get().strip()
        remarks = self.tc_remarks_entry.get().strip()
        top_margin_text = self.tc_top_margin_entry.get().strip()

        if not tc_number:
            messagebox.showwarning("Missing Info", "TC Number দিতে হবে।", parent=self)
            return

        try:
            top_margin_inch = float(top_margin_text) if top_margin_text else 2.3
            if top_margin_inch < 0:
                raise ValueError
        except ValueError:
            messagebox.showwarning(
                "ভুল মান", "Top Margin এ একটা সঠিক সংখ্যা দিন (যেমন: 2.3)।", parent=self
            )
            return

        # পরের বার এই ম্যাডরাসার সব TC-তে একই মার্জিন ডিফল্ট হিসেবে মনে রাখা হচ্ছে
        try:
            sh.set_setting("tc_top_margin_inch", str(top_margin_inch))
        except Exception:
            pass

        # PDF জেনারেট করার আগে সবসময় লেটেস্ট তথ্য সেভ করে রাখা হচ্ছে
        self._save_tc()

        file_path = filedialog.asksaveasfilename(
            title="Transfer Certificate PDF Save করুন",
            defaultextension=".pdf",
            initialfile=f"TC_{self.student_row['name']}.pdf",
            filetypes=[("PDF Files", "*.pdf")]
        )
        if not file_path:
            return

        try:
            self._build_tc_pdf(file_path, tc_number, issue_date, conduct, reason, remarks, top_margin_inch)
        except Exception as e:
            messagebox.showerror("Error", f"TC PDF তৈরি করতে সমস্যা হয়েছে:\n{e}", parent=self)
            return

        messagebox.showinfo("Success", f"✅ Transfer Certificate তৈরি হয়েছে:\n{file_path}", parent=self)

    def _build_tc_pdf(self, file_path, tc_number, issue_date, conduct, reason, remarks, top_margin_inch=2.3):
        font_name = get_pdf_font()
        institute_name = sh.get_setting("institute_name") or "this institution"

        s = self.student_row  # sqlite3.Row - কলাম নাম দিয়ে অ্যাক্সেস করা যায়

        # লিঙ্গ অনুযায়ী Mr./Ms., Son/Daughter, He/She ইত্যাদি ঠিক করা হচ্ছে
        gender = (s["gender"] or "").strip().lower()
        if gender == "male":
            honorific, child_of, he, his, him = "Mr.", "Son", "He", "his", "him"
        elif gender == "female":
            honorific, child_of, he, his, him = "Ms.", "Daughter", "She", "her", "her"
        else:
            honorific, child_of, he, his, him = "Mr./Ms.", "Son/Daughter", "He/She", "his/her", "him/her"

        # ================= Smart/সুন্দর Typography (Indigo/Slate থিম, app-এর সাথে মিলিয়ে) =================
        styles = getSampleStyleSheet()
        title_style = ParagraphStyle(
            "TCTitle", parent=styles["Heading1"], fontName=font_name, fontSize=22,
            alignment=TA_CENTER, textColor=colors.HexColor(COLORS["header_bg"]), spaceAfter=4
        )
        meta_style = ParagraphStyle(
            "TCMeta", parent=styles["Normal"], fontName=font_name, fontSize=10.5,
            textColor=colors.HexColor("#334155"), leading=14
        )
        body_style = ParagraphStyle(
            "TCBody", parent=styles["Normal"], fontName=font_name, fontSize=11.3, leading=21,
            spaceAfter=13, alignment=TA_JUSTIFY, textColor=colors.HexColor(COLORS["text_dark"])
        )
        label_style = ParagraphStyle(
            "TCLabel", parent=styles["Normal"], fontName=font_name, fontSize=10.5,
            alignment=TA_CENTER, textColor=colors.HexColor("#475569")
        )
        muted_italic_style = ParagraphStyle(
            "TCMuted", parent=styles["Normal"], fontName=font_name, fontSize=9.5,
            alignment=TA_CENTER, textColor=colors.HexColor(COLORS["text_muted"])
        )
        sign_label_style = ParagraphStyle(
            "TCSignLabel", parent=styles["Normal"], fontName=font_name, fontSize=10.3,
            alignment=TA_CENTER, textColor=colors.HexColor("#334155")
        )
        note_style = ParagraphStyle(
            "TCNote", parent=styles["Normal"], fontName=font_name, fontSize=10.6, leading=16,
            textColor=colors.HexColor("#334155")
        )

        def _note_box(label, text, accent_hex):
            """Reason/Remarks এর জন্য বাম পাশে রঙিন এক্সেন্ট বার সহ হাইলাইটেড বক্স"""
            tbl = Table([[Paragraph(f"<b>{label}:</b> {text}", note_style)]], colWidths=[166 * mm])
            tbl.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor(COLORS["surface_alt"])),
                ("LINEBEFORE", (0, 0), (0, -1), 2.6, colors.HexColor(accent_hex)),
                ("TOPPADDING", (0, 0), (-1, -1), 8),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
                ("LEFTPADDING", (0, 0), (-1, -1), 10),
                ("RIGHTPADDING", (0, 0), (-1, -1), 10),
            ]))
            return tbl

        # প্রতিষ্ঠানের প্যাডে (pre-printed letterhead) প্রিন্ট হবে, তাই লোগো/নাম আলাদাভাবে
        # বসানো হচ্ছে না। উপরে ইউজারের দেওয়া Top Margin ফাঁকা রাখা হয়েছে যাতে প্যাডের
        # হেডার (নাম, ঠিকানা, লোগো ইত্যাদি) এর সাথে কনটেন্ট ওভারল্যাপ না করে।
        doc = SimpleDocTemplate(
            file_path, pagesize=portrait(A4),
            topMargin=top_margin_inch * inch, bottomMargin=20 * mm, leftMargin=22 * mm, rightMargin=22 * mm,
        )

        def _tc_page_decoration(canvas_obj, doc_obj):
            """সার্টিফিকেটের কনটেন্টের চারপাশে একটা সূক্ষ্ম ডাবল-বর্ডার ফ্রেম আঁকা হচ্ছে
            (letterhead-এর হেডার অংশ এড়িয়ে, শুধু Top Margin এর নিচ থেকে)"""
            canvas_obj.saveState()
            page_w, page_h = doc_obj.pagesize
            x0 = doc_obj.leftMargin - 8 * mm
            y0 = doc_obj.bottomMargin - 8 * mm
            x1 = page_w - doc_obj.rightMargin + 8 * mm
            y1 = page_h - doc_obj.topMargin + 10 * mm
            canvas_obj.setStrokeColor(colors.HexColor(COLORS["primary"]))
            canvas_obj.setLineWidth(1.3)
            canvas_obj.roundRect(x0, y0, x1 - x0, y1 - y0, 8, stroke=1, fill=0)
            canvas_obj.setStrokeColor(colors.HexColor(COLORS["header_sub"]))
            canvas_obj.setLineWidth(0.6)
            canvas_obj.roundRect(x0 + 4, y0 + 4, x1 - x0 - 8, y1 - y0 - 8, 6, stroke=1, fill=0)
            canvas_obj.restoreState()

        story = []

        story.append(Paragraph("T R A N S F E R &nbsp; C E R T I F I C A T E", title_style))
        story.append(HRFlowable(
            width="55%", thickness=1.6, color=colors.HexColor(COLORS["primary"]),
            hAlign="CENTER", spaceBefore=2, spaceAfter=18
        ))

        meta_table = Table(
            [[Paragraph(f"<b>Certificate No.:</b> {tc_number}", meta_style),
              Paragraph(f"<b>Date:</b> {issue_date or '____ / ____ / ______'}", meta_style)]],
            colWidths=[90 * mm, 76 * mm]
        )
        meta_table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor(COLORS["surface_alt"])),
            ("BOX", (0, 0), (-1, -1), 0.6, colors.HexColor(COLORS["border"])),
            ("ROUNDEDCORNERS", [6, 6, 6, 6]),
            ("TOPPADDING", (0, 0), (-1, -1), 8),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
            ("LEFTPADDING", (0, 0), (-1, -1), 10),
            ("RIGHTPADDING", (0, 0), (-1, -1), 10),
            ("ALIGN", (1, 0), (1, 0), "RIGHT"),
        ]))
        story.append(meta_table)
        story.append(Spacer(1, 16))

        story.append(Paragraph(
            f"This is to certify that {honorific} <b>{s['name'] or '________________________'}</b>, "
            f"{child_of} of <b>{s['father_name'] or '________________________'}</b>, "
            f"Mother: <b>{s['mother_name'] or '________________________'}</b>, "
            f"was a bona fide student of <b>{institute_name}</b>.",
            body_style
        ))

        story.append(Paragraph(
            f"{he} studied in Class <b>{s['student_class'] or '______'}</b>, "
            f"Roll No. <b>{s['roll'] or '______'}</b>, "
            f"Academic Session <b>{s['session'] or '______'}</b>, and according to the Madrasha records, "
            f"{his} Date of Birth is <b>{s['date_of_birth'] or '____ / ____ / ______'}</b>.",
            body_style
        ))

        story.append(Paragraph(
            f"At the request of {his} parent/guardian, this Transfer Certificate is hereby issued. "
            f"To the best of our knowledge, the student bears "
            f"{('a ' + conduct.lower()) if conduct else 'good'} moral character and no disciplinary "
            f"action is pending against {him}.",
            body_style
        ))

        story.append(Paragraph(
            f"The student has been transferred from this institution with effect from "
            f"<b>{issue_date or '____ / ____ / ______'}</b>.",
            body_style
        ))

        story.append(Paragraph(f"We wish {him} every success in future studies and a bright future.", body_style))

        story.append(_note_box(
            "Reason for Transfer",
            reason or "___________________________________________",
            COLORS["blue"]
        ))

        if remarks:
            story.append(Spacer(1, 8))
            story.append(_note_box("Remarks", remarks, COLORS["teal"]))

        story.append(Spacer(1, 40))

        cell1 = [
            HRFlowable(width=60 * mm, thickness=0.8, color=colors.HexColor("#94A3B8"), hAlign="CENTER"),
            Spacer(1, 4), Paragraph("Prepared by", sign_label_style)
        ]
        cell2 = [
            HRFlowable(width=60 * mm, thickness=0.8, color=colors.HexColor("#94A3B8"), hAlign="CENTER"),
            Spacer(1, 4), Paragraph("Checked by", sign_label_style)
        ]
        sign_table = Table([[cell1, cell2]], colWidths=[83 * mm, 83 * mm])
        sign_table.setStyle(TableStyle([("ALIGN", (0, 0), (-1, -1), "CENTER")]))
        story.append(sign_table)

        story.append(Spacer(1, 36))
        story.append(HRFlowable(
            width=70 * mm, thickness=1, color=colors.HexColor("#334155"),
            hAlign="CENTER", spaceAfter=4
        ))
        story.append(Paragraph("<b>Head Teacher / Principal</b>", label_style))
        story.append(Paragraph("(Signature &amp; Official Seal)", muted_italic_style))

        doc.build(story, onFirstPage=_tc_page_decoration, onLaterPages=_tc_page_decoration)

    # ================= Tab 4: Promotion History =================

    def _build_promotion_tab(self):
        tab = self.tab_promotion
        form = ctk.CTkFrame(tab, fg_color="transparent")
        form.pack(fill="x", padx=10, pady=10)

        current_class = self.student_row["student_class"] or ""
        current_session = self.student_row["session"] or ""

        ctk.CTkLabel(
            tab,
            text=f"বর্তমান Class: {current_class or '-'}   |   বর্তমান Session: {current_session or '-'}",
            font=(FONT, 12, "bold"), text_color=COLORS["text_dark"]
        ).pack(anchor="w", padx=16, pady=(0, 8))

        ctk.CTkLabel(form, text="নতুন Class", font=(FONT, 12, "bold"),
                     text_color=COLORS["text_dark"]).grid(row=0, column=0, sticky="w", padx=6, pady=(6, 2))
        self.promo_class_combo = ctk.CTkComboBox(
            form, values=CLASS_ORDER, width=180, height=36, corner_radius=8, font=(FONT, 13),
            border_color=COLORS["border"], button_color=COLORS["primary"], button_hover_color=COLORS["primary_hover"]
        )
        # সম্ভব হলে বর্তমান Class এর পরের Class টা ডিফল্ট হিসেবে সাজেস্ট করা হচ্ছে
        next_class = current_class
        if current_class in CLASS_ORDER:
            idx = CLASS_ORDER.index(current_class)
            if idx + 1 < len(CLASS_ORDER):
                next_class = CLASS_ORDER[idx + 1]
        self.promo_class_combo.set(next_class or CLASS_ORDER[0])
        self.promo_class_combo.grid(row=1, column=0, sticky="w", padx=6, pady=(0, 14))

        ctk.CTkLabel(form, text="নতুন Session", font=(FONT, 12, "bold"),
                     text_color=COLORS["text_dark"]).grid(row=0, column=1, sticky="w", padx=6, pady=(6, 2))
        self.promo_session_entry = ctk.CTkEntry(
            form, width=180, height=36, corner_radius=8,
            border_color=COLORS["border"], border_width=1,
            fg_color=COLORS["surface_alt"], text_color=COLORS["text_dark"], font=(FONT, 13)
        )
        self.promo_session_entry.grid(row=1, column=1, sticky="w", padx=6, pady=(0, 14))

        ctk.CTkLabel(form, text="Result", font=(FONT, 12, "bold"),
                     text_color=COLORS["text_dark"]).grid(row=0, column=2, sticky="w", padx=6, pady=(6, 2))
        self.promo_result_combo = ctk.CTkComboBox(
            form, values=["Passed", "Promoted", "Failed", "Conditional"], width=160, height=36,
            corner_radius=8, font=(FONT, 13),
            border_color=COLORS["border"], button_color=COLORS["primary"], button_hover_color=COLORS["primary_hover"]
        )
        self.promo_result_combo.set("Passed")
        self.promo_result_combo.grid(row=1, column=2, sticky="w", padx=6, pady=(0, 14))

        ctk.CTkButton(
            tab, text="⬆ Promote Student", command=self._promote_student,
            width=200, height=38, corner_radius=8, font=(FONT, 13, "bold"),
            fg_color=COLORS["success"], hover_color=COLORS["success_hover"]
        ).pack(anchor="w", padx=16, pady=(0, 12))

        # ---- History Table ----
        table_frame = ctk.CTkFrame(tab, fg_color="transparent")
        table_frame.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        columns = ("date", "from_class", "from_session", "to_class", "to_session", "result")
        self.promo_tree = ttk.Treeview(table_frame, columns=columns, show="headings", height=9)
        headings = {
            "date": "Date", "from_class": "From Class", "from_session": "From Session",
            "to_class": "To Class", "to_session": "To Session", "result": "Result",
        }
        widths = {"date": 100, "from_class": 90, "from_session": 90, "to_class": 90, "to_session": 90, "result": 100}
        for col in columns:
            self.promo_tree.heading(col, text=headings[col])
            self.promo_tree.column(col, width=widths[col], anchor="center")

        scrollbar = ttk.Scrollbar(table_frame, orient="vertical", command=self.promo_tree.yview)
        self.promo_tree.configure(yscrollcommand=scrollbar.set)
        self.promo_tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        self._load_promotion_history()

    def _load_promotion_history(self):
        for row in self.promo_tree.get_children():
            self.promo_tree.delete(row)

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(
            "SELECT promotion_date, from_class, from_session, to_class, to_session, result "
            "FROM promotion_history WHERE student_id = ? ORDER BY id DESC",
            (self.db_id,)
        )
        rows = cur.fetchall()
        conn.close()

        for row in rows:
            self.promo_tree.insert("", "end", values=row)

    def _promote_student(self):
        to_class = self.promo_class_combo.get().strip()
        to_session = self.promo_session_entry.get().strip()
        result = self.promo_result_combo.get().strip()

        if not to_class:
            messagebox.showwarning("Missing Info", "নতুন Class দিতে হবে।", parent=self)
            return
        if not to_session:
            messagebox.showwarning("Missing Info", "নতুন Session দিতে হবে।", parent=self)
            return

        from_class = self.student_row["student_class"] or ""
        from_session = self.student_row["session"] or ""

        confirm = messagebox.askyesno(
            "Confirm Promotion",
            f"{self.student_row['name']} কে '{from_class or '-'}' থেকে '{to_class}' Class এ Promote করবেন?",
            parent=self
        )
        if not confirm:
            return

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO promotion_history "
            "(student_id, from_class, from_session, to_class, to_session, promotion_date, result) "
            "VALUES (?, ?, ?, ?, ?, ?, ?)",
            (self.db_id, from_class, from_session, to_class, to_session,
             datetime.date.today().isoformat(), result)
        )
        cur.execute(
            "UPDATE students SET student_class = ?, session = ? WHERE id = ?",
            (to_class, to_session, self.db_id)
        )
        conn.commit()
        conn.close()

        self.student_row = self._fetch_student(self.db_id)
        self._load_promotion_history()
        messagebox.showinfo("Success", f"✅ Student সফলভাবে '{to_class}' Class এ Promote হয়েছে।", parent=self)
        self._notify_change()