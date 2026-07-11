"""
teacher.py
====================
Teacher তথ্য (Profile, Login Credential) ম্যানেজ করার জন্য মডিউল।
school.db তে 'teachers' টেবিল তৈরি করে এবং CRUD ফাংশন + Admin-এর
জন্য একটা TeachersPage (তালিকা + Add/Edit ফর্ম) সরবরাহ করে।
"""

import customtkinter as ctk
from tkinter import ttk, messagebox, filedialog
import sqlite3
import os
import shutil
import hashlib
import secrets
import datetime

try:
    from PIL import Image, ImageTk
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False

DB_NAME = "school.db"

PHOTO_DIR = "teacher_photos"
os.makedirs(PHOTO_DIR, exist_ok=True)

FONT = "Segoe UI"

COLORS = {
    "header_bg": "#1B2340",
    "header_sub": "#C7D2FE",
    "surface": "#FFFFFF",
    "surface_alt": "#F8FAFC",
    "border": "#E2E8F0",
    "text_dark": "#1E293B",
    "text_muted": "#64748B",
    "primary": "#4F46E5",
    "primary_hover": "#4338CA",
    "success": "#16A34A",
    "success_hover": "#15803D",
    "slate": "#64748B",
    "slate_hover": "#475569",
    "danger": "#DC2626",
    "danger_hover": "#B91C1C",
    "teal": "#0D9488",
    "teal_hover": "#0F766E",
}


# =====================================================================
# Database
# =====================================================================

def init_teacher_db():
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS teachers (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            teacher_code TEXT,
            name TEXT NOT NULL,
            phone TEXT,
            email TEXT,
            designation TEXT,
            subject TEXT,
            qualification TEXT,
            experience TEXT,
            address TEXT,
            join_date TEXT,
            gender TEXT,
            dob TEXT,
            photo_path TEXT,
            username TEXT UNIQUE,
            password_hash TEXT,
            is_active INTEGER DEFAULT 1
        )
        """
    )
    conn.commit()
    conn.close()


def _hash_password(password, salt=None):
    """sha256(salt + password) — লোকাল ডেস্কটপ অ্যাপের জন্য যথেষ্ট, তবে
    ইন্টারনেট-ফেসিং সিস্টেমের মতো শক্তিশালী নয়।"""
    if salt is None:
        salt = secrets.token_hex(8)
    digest = hashlib.sha256((salt + password).encode("utf-8")).hexdigest()
    return f"{salt}${digest}"


def _verify_password(password, stored):
    if not stored or "$" not in stored:
        return False
    salt, _digest = stored.split("$", 1)
    return _hash_password(password, salt) == stored


def generate_teacher_code():
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("SELECT COUNT(*) FROM teachers")
    count = cur.fetchone()[0]
    conn.close()
    return f"TCH-{count + 1:04d}"


def username_exists(username, exclude_id=None):
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    if exclude_id:
        cur.execute("SELECT id FROM teachers WHERE username = ? AND id != ?", (username, exclude_id))
    else:
        cur.execute("SELECT id FROM teachers WHERE username = ?", (username,))
    row = cur.fetchone()
    conn.close()
    return row is not None


def add_teacher(data, password):
    """data: dict of column->value (username সহ, password_hash ছাড়া). password: plain text।"""
    init_teacher_db()
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    password_hash = _hash_password(password)
    cur.execute(
        """
        INSERT INTO teachers
        (teacher_code, name, phone, email, designation, subject, qualification,
         experience, address, join_date, gender, dob, photo_path, username, password_hash)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (
            data.get("teacher_code"), data.get("name"), data.get("phone"), data.get("email"),
            data.get("designation"), data.get("subject"), data.get("qualification"),
            data.get("experience"), data.get("address"), data.get("join_date"),
            data.get("gender"), data.get("dob"), data.get("photo_path"),
            data.get("username"), password_hash,
        ),
    )
    conn.commit()
    new_id = cur.lastrowid
    conn.close()
    return new_id


def update_teacher(teacher_id, data):
    init_teacher_db()
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute(
        """
        UPDATE teachers SET
            name = ?, phone = ?, email = ?, designation = ?, subject = ?,
            qualification = ?, experience = ?, address = ?, join_date = ?,
            gender = ?, dob = ?, photo_path = ?, username = ?
        WHERE id = ?
        """,
        (
            data.get("name"), data.get("phone"), data.get("email"), data.get("designation"),
            data.get("subject"), data.get("qualification"), data.get("experience"),
            data.get("address"), data.get("join_date"), data.get("gender"), data.get("dob"),
            data.get("photo_path"), data.get("username"), teacher_id,
        ),
    )
    conn.commit()
    conn.close()


def set_teacher_password(teacher_id, new_password):
    init_teacher_db()
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute(
        "UPDATE teachers SET password_hash = ? WHERE id = ?",
        (_hash_password(new_password), teacher_id),
    )
    conn.commit()
    conn.close()


def delete_teacher(teacher_id):
    init_teacher_db()
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("DELETE FROM teachers WHERE id = ?", (teacher_id,))
    conn.commit()
    conn.close()


def get_all_teachers(search=None):
    init_teacher_db()
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    if search:
        like = f"%{search}%"
        cur.execute(
            """
            SELECT id, teacher_code, name, phone, designation, subject, username
            FROM teachers
            WHERE name LIKE ? OR teacher_code LIKE ? OR phone LIKE ? OR username LIKE ?
            ORDER BY id DESC
            """,
            (like, like, like, like),
        )
    else:
        cur.execute(
            "SELECT id, teacher_code, name, phone, designation, subject, username "
            "FROM teachers ORDER BY id DESC"
        )
    rows = cur.fetchall()
    conn.close()
    return rows


def get_teacher(teacher_id):
    init_teacher_db()
    conn = sqlite3.connect(DB_NAME)
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    cur.execute("SELECT * FROM teachers WHERE id = ?", (teacher_id,))
    row = cur.fetchone()
    conn.close()
    return dict(row) if row else None


def verify_teacher_login(username, password):
    """username/password সঠিক হলে teacher-এর dict রিটার্ন করে, নাহলে None।"""
    init_teacher_db()
    conn = sqlite3.connect(DB_NAME)
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    cur.execute("SELECT * FROM teachers WHERE username = ?", (username.strip(),))
    row = cur.fetchone()
    conn.close()
    if not row:
        return None
    teacher = dict(row)
    if teacher.get("is_active", 1) == 0:
        return None
    if _verify_password(password, teacher.get("password_hash", "")):
        return teacher
    return None


def save_teacher_photo(source_path, teacher_code):
    if not source_path or not os.path.exists(source_path):
        return None
    os.makedirs(PHOTO_DIR, exist_ok=True)
    ext = os.path.splitext(source_path)[1] or ".png"
    dest_path = os.path.join(PHOTO_DIR, f"{teacher_code}{ext}")
    try:
        if PIL_AVAILABLE:
            img = Image.open(source_path)
            if img.mode in ("RGBA", "LA"):
                img = img.convert("RGBA")
            else:
                img = img.convert("RGB")
            img.save(dest_path)
        else:
            shutil.copyfile(source_path, dest_path)
    except Exception:
        shutil.copyfile(source_path, dest_path)
    return dest_path


# =====================================================================
# Admin-side: Teachers management page
# =====================================================================

class TeachersPage(ctk.CTkFrame):
    """Admin Dashboard-এর 'Teachers' মেনু থেকে দেখানো হয় — Teacher তালিকা,
    Add/Edit ফর্ম এবং Login Credential তৈরি করার সুবিধা।"""

    def __init__(self, parent):
        super().__init__(parent, fg_color="transparent")
        init_teacher_db()

        self.selected_id = None
        self.photo_path_var = ""

        self._build_ui()
        self.load_teachers()

    # ---------------- UI Build ----------------

    def _build_ui(self):
        ctk.CTkLabel(
            self, text="👨‍🏫 Teacher Management", font=(FONT, 26, "bold"),
            text_color=COLORS["text_dark"]
        ).pack(anchor="w", padx=10, pady=(5, 15))

        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=10)
        body.grid_columnconfigure(0, weight=3)
        body.grid_columnconfigure(1, weight=2)
        body.grid_rowconfigure(0, weight=1)

        # -------- Left: list --------
        list_frame = ctk.CTkFrame(body, corner_radius=14, fg_color=COLORS["surface"],
                                   border_width=1, border_color=COLORS["border"])
        list_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 10))

        top_row = ctk.CTkFrame(list_frame, fg_color="transparent")
        top_row.pack(fill="x", padx=15, pady=(15, 10))

        self.search_entry = ctk.CTkEntry(top_row, placeholder_text="🔍 Search by name / code / phone / username",
                                          height=36)
        self.search_entry.pack(side="left", fill="x", expand=True, padx=(0, 10))
        self.search_entry.bind("<KeyRelease>", lambda e: self.load_teachers())

        ctk.CTkButton(top_row, text="+ New Teacher", width=130, height=36,
                       fg_color=COLORS["primary"], hover_color=COLORS["primary_hover"],
                       command=self.clear_form).pack(side="left")

        columns = ("id", "code", "name", "phone", "designation", "subject", "username")
        self.tree = ttk.Treeview(list_frame, columns=columns, show="headings", height=18)
        headings = ["ID", "Code", "Name", "Phone", "Designation", "Subject", "Username"]
        widths = [0, 90, 160, 110, 120, 120, 110]
        for col, head, w in zip(columns, headings, widths):
            self.tree.heading(col, text=head)
            self.tree.column(col, width=w, anchor="w", stretch=(col != "id"))
        self.tree.column("id", width=0, stretch=False)
        self.tree["displaycolumns"] = columns[1:]
        self.tree.pack(fill="both", expand=True, padx=15, pady=(0, 15))
        self.tree.bind("<<TreeviewSelect>>", self.on_select)

        # -------- Right: form --------
        form_frame = ctk.CTkFrame(body, corner_radius=14, fg_color=COLORS["surface"],
                                   border_width=1, border_color=COLORS["border"])
        form_frame.grid(row=0, column=1, sticky="nsew")

        form_scroll = ctk.CTkScrollableFrame(form_frame, fg_color="transparent")
        form_scroll.pack(fill="both", expand=True, padx=15, pady=15)

        self.photo_holder = ctk.CTkFrame(form_scroll, width=100, height=100, corner_radius=50,
                                          fg_color=COLORS["surface_alt"])
        self.photo_holder.pack(pady=(0, 10))
        self.photo_holder.pack_propagate(False)
        self.photo_label = ctk.CTkLabel(self.photo_holder, text="👤", font=("Segoe UI Emoji", 30))
        self.photo_label.place(relx=0.5, rely=0.5, anchor="center")

        ctk.CTkButton(form_scroll, text="📷 Upload Photo", height=30, width=140,
                       fg_color=COLORS["teal"], hover_color=COLORS["teal_hover"],
                       command=self.upload_photo).pack(pady=(0, 10))

        self.fields = {}

        def add_field(label, key, show=None):
            ctk.CTkLabel(form_scroll, text=label, font=(FONT, 12, "bold"),
                         text_color=COLORS["text_muted"], anchor="w").pack(fill="x", pady=(6, 2))
            entry = ctk.CTkEntry(form_scroll, height=34, show=show)
            entry.pack(fill="x")
            self.fields[key] = entry

        add_field("Full Name *", "name")
        add_field("Phone", "phone")
        add_field("Email", "email")

        ctk.CTkLabel(form_scroll, text="Designation", font=(FONT, 12, "bold"),
                     text_color=COLORS["text_muted"], anchor="w").pack(fill="x", pady=(6, 2))
        self.designation_combo = ctk.CTkComboBox(
            form_scroll, height=34,
            values=["Assistant Teacher", "Senior Teacher", "Head Teacher", "Subject Teacher", "Class Teacher"]
        )
        self.designation_combo.pack(fill="x")

        add_field("Subject(s)", "subject")
        add_field("Qualification", "qualification")
        add_field("Experience (years)", "experience")
        add_field("Address", "address")
        add_field("Join Date (YYYY-MM-DD)", "join_date")

        ctk.CTkLabel(form_scroll, text="Gender", font=(FONT, 12, "bold"),
                     text_color=COLORS["text_muted"], anchor="w").pack(fill="x", pady=(6, 2))
        self.gender_combo = ctk.CTkComboBox(form_scroll, height=34, values=["Male", "Female", "Other"])
        self.gender_combo.pack(fill="x")

        add_field("Date of Birth (YYYY-MM-DD)", "dob")

        ctk.CTkLabel(form_scroll, text="── Login Credential ──", font=(FONT, 13, "bold"),
                     text_color=COLORS["header_bg"]).pack(fill="x", pady=(15, 5))

        add_field("Username *", "username")
        add_field("Password (leave blank to keep unchanged)", "password", show="•")

        ctk.CTkButton(form_scroll, text="🎲 Generate Username && Password", height=32,
                       fg_color=COLORS["slate"], hover_color=COLORS["slate_hover"],
                       command=self.auto_generate_credentials).pack(fill="x", pady=(6, 15))

        btn_row = ctk.CTkFrame(form_scroll, fg_color="transparent")
        btn_row.pack(fill="x", pady=(5, 5))

        self.save_btn = ctk.CTkButton(btn_row, text="💾 Save New", height=38,
                                       fg_color=COLORS["primary"], hover_color=COLORS["primary_hover"],
                                       command=self.save_teacher)
        self.save_btn.pack(side="left", fill="x", expand=True, padx=(0, 5))

        ctk.CTkButton(btn_row, text="🗑 Delete", height=38, width=90,
                      fg_color=COLORS["danger"], hover_color=COLORS["danger_hover"],
                      command=self.delete_selected).pack(side="left", padx=(5, 0))

        ctk.CTkButton(form_scroll, text="✖ Clear Form", height=32,
                      fg_color="transparent", border_width=1, border_color=COLORS["border"],
                      text_color=COLORS["text_muted"],
                      command=self.clear_form).pack(fill="x", pady=(10, 0))

    # ---------------- Data actions ----------------

    def load_teachers(self):
        search = self.search_entry.get().strip() if hasattr(self, "search_entry") else None
        for row in self.tree.get_children():
            self.tree.delete(row)
        for row in get_all_teachers(search or None):
            self.tree.insert("", "end", iid=str(row[0]), values=row)

    def on_select(self, event=None):
        selection = self.tree.selection()
        if not selection:
            return
        teacher_id = int(selection[0])
        teacher = get_teacher(teacher_id)
        if not teacher:
            return

        self.selected_id = teacher_id
        self.photo_path_var = teacher.get("photo_path") or ""

        self.fields["name"].delete(0, "end")
        self.fields["name"].insert(0, teacher.get("name") or "")
        self.fields["phone"].delete(0, "end")
        self.fields["phone"].insert(0, teacher.get("phone") or "")
        self.fields["email"].delete(0, "end")
        self.fields["email"].insert(0, teacher.get("email") or "")
        self.designation_combo.set(teacher.get("designation") or "")
        self.fields["subject"].delete(0, "end")
        self.fields["subject"].insert(0, teacher.get("subject") or "")
        self.fields["qualification"].delete(0, "end")
        self.fields["qualification"].insert(0, teacher.get("qualification") or "")
        self.fields["experience"].delete(0, "end")
        self.fields["experience"].insert(0, teacher.get("experience") or "")
        self.fields["address"].delete(0, "end")
        self.fields["address"].insert(0, teacher.get("address") or "")
        self.fields["join_date"].delete(0, "end")
        self.fields["join_date"].insert(0, teacher.get("join_date") or "")
        self.gender_combo.set(teacher.get("gender") or "")
        self.fields["dob"].delete(0, "end")
        self.fields["dob"].insert(0, teacher.get("dob") or "")
        self.fields["username"].delete(0, "end")
        self.fields["username"].insert(0, teacher.get("username") or "")
        self.fields["password"].delete(0, "end")

        self._refresh_photo_preview()
        self.save_btn.configure(text="💾 Update")

    def _refresh_photo_preview(self):
        if self.photo_path_var and os.path.exists(self.photo_path_var) and PIL_AVAILABLE:
            try:
                img = Image.open(self.photo_path_var)
                ctk_img = ctk.CTkImage(light_image=img, size=(100, 100))
                self.photo_label.configure(image=ctk_img, text="")
                self.photo_label.image = ctk_img
                return
            except Exception:
                pass
        self.photo_label.configure(image=None, text="👤")

    def upload_photo(self):
        path = filedialog.askopenfilename(
            title="Select Teacher Photo",
            filetypes=[("Image files", "*.png *.jpg *.jpeg *.webp")]
        )
        if path:
            self.photo_path_var = path
            self._refresh_photo_preview()

    def auto_generate_credentials(self):
        name = self.fields["name"].get().strip()
        base = "".join(ch for ch in name.lower().replace(" ", ".") if ch.isalnum() or ch == ".") or "teacher"
        username = base
        i = 1
        while username_exists(username, exclude_id=self.selected_id):
            i += 1
            username = f"{base}{i}"
        password = secrets.token_hex(4)  # 8-character random password

        self.fields["username"].delete(0, "end")
        self.fields["username"].insert(0, username)
        self.fields["password"].delete(0, "end")
        self.fields["password"].insert(0, password)

        messagebox.showinfo(
            "Credentials Generated",
            f"Username: {username}\nPassword: {password}\n\n"
            "সেভ করার পর এই তথ্য শিক্ষককে জানিয়ে দিন — এটা আর দেখানো হবে না।",
            parent=self
        )

    def _collect_form(self):
        name = self.fields["name"].get().strip()
        username = self.fields["username"].get().strip()
        if not name:
            messagebox.showwarning("Missing Info", "Teacher-এর নাম দিতে হবে।", parent=self)
            return None
        if not username:
            messagebox.showwarning("Missing Info", "Login Username দিতে হবে (Generate বাটন ব্যবহার করতে পারেন)।",
                                    parent=self)
            return None
        if username_exists(username, exclude_id=self.selected_id):
            messagebox.showwarning("Duplicate Username", "এই Username আগে থেকেই ব্যবহৃত হচ্ছে।", parent=self)
            return None

        return {
            "name": name,
            "phone": self.fields["phone"].get().strip(),
            "email": self.fields["email"].get().strip(),
            "designation": self.designation_combo.get().strip(),
            "subject": self.fields["subject"].get().strip(),
            "qualification": self.fields["qualification"].get().strip(),
            "experience": self.fields["experience"].get().strip(),
            "address": self.fields["address"].get().strip(),
            "join_date": self.fields["join_date"].get().strip(),
            "gender": self.gender_combo.get().strip(),
            "dob": self.fields["dob"].get().strip(),
            "username": username,
        }

    def save_teacher(self):
        data = self._collect_form()
        if data is None:
            return
        password = self.fields["password"].get().strip()

        if self.selected_id is None:
            # ---- New teacher ----
            if not password:
                messagebox.showwarning("Missing Password", "নতুন Teacher-এর জন্য Password দিতে হবে।", parent=self)
                return
            teacher_code = generate_teacher_code()
            photo_path = None
            if self.photo_path_var:
                photo_path = save_teacher_photo(self.photo_path_var, teacher_code)
            data["teacher_code"] = teacher_code
            data["photo_path"] = photo_path
            add_teacher(data, password)
            messagebox.showinfo("Saved", f"নতুন Teacher যোগ হয়েছে।\nUsername: {data['username']}", parent=self)
        else:
            # ---- Update existing ----
            existing = get_teacher(self.selected_id)
            photo_path = existing.get("photo_path") if existing else None
            if self.photo_path_var and self.photo_path_var != photo_path:
                photo_path = save_teacher_photo(self.photo_path_var, existing.get("teacher_code") or "teacher")
            data["photo_path"] = photo_path
            update_teacher(self.selected_id, data)
            if password:
                set_teacher_password(self.selected_id, password)
            messagebox.showinfo("Updated", "Teacher-এর তথ্য আপডেট হয়েছে।", parent=self)

        self.clear_form()
        self.load_teachers()

    def delete_selected(self):
        if self.selected_id is None:
            messagebox.showwarning("No Selection", "ডিলিট করার জন্য একজন Teacher সিলেক্ট করুন।", parent=self)
            return
        confirm = messagebox.askyesno("Confirm Delete", "এই Teacher-কে ডিলিট করবেন? এই কাজ ফিরিয়ে নেওয়া যাবে না।",
                                       parent=self)
        if not confirm:
            return
        delete_teacher(self.selected_id)
        self.clear_form()
        self.load_teachers()

    def clear_form(self):
        self.selected_id = None
        self.photo_path_var = ""
        for key in ("name", "phone", "email", "subject", "qualification", "experience",
                    "address", "join_date", "dob", "username", "password"):
            self.fields[key].delete(0, "end")
        self.designation_combo.set("")
        self.gender_combo.set("")
        self._refresh_photo_preview()
        self.save_btn.configure(text="💾 Save New")
        if self.tree.selection():
            self.tree.selection_remove(self.tree.selection())
