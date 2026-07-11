"""
routine.py
====================
Class Routine / Subject Assignment মডিউল।

একজন Teacher যে বিভিন্ন Class-এ বিভিন্ন Subject পড়ান, এমনকি একই Class-এ
সপ্তাহের ভিন্ন ভিন্ন দিনে ভিন্ন Subject পড়ান — এই বাস্তবতা মাথায় রেখে
এখানে প্রতিটা (Teacher + Class + Subject + Day + Time) একটা আলাদা সারি
(row) হিসেবে রাখা হয়। ফলে যত জটিল রুটিনই হোক না কেন, স্বাভাবিকভাবে সাপোর্ট হয়।
"""

import customtkinter as ctk
from tkinter import ttk, messagebox
import sqlite3
import datetime

import teacher as th

DB_NAME = "school.db"
FONT = "Segoe UI"

# বাংলাদেশের স্কুল সপ্তাহ (শনিবার - বৃহস্পতিবার); শুক্রবার সাধারণত ছুটি
DAYS_OF_WEEK = ["Saturday", "Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday"]

CLASS_ORDER = ["One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine", "Ten"]

COLORS = {
    "primary": "#4F46E5",
    "primary_hover": "#4338CA",
    "danger": "#DC2626",
    "danger_hover": "#B91C1C",
    "slate": "#64748B",
    "slate_hover": "#475569",
    "surface": "#FFFFFF",
    "surface_alt": "#F8FAFC",
    "border": "#E2E8F0",
    "text_dark": "#1E293B",
    "text_muted": "#64748B",
}


# =====================================================================
# Database
# =====================================================================

def init_routine_db():
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS class_routine (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            teacher_id INTEGER NOT NULL,
            student_class TEXT NOT NULL,
            subject TEXT NOT NULL,
            day_of_week TEXT NOT NULL,
            start_time TEXT NOT NULL,
            end_time TEXT NOT NULL,
            room TEXT
        )
        """
    )
    conn.commit()
    conn.close()


def _to_minutes(hhmm):
    """'09:30' -> 570 মিনিট। ভুল ফরম্যাট হলে None।"""
    try:
        t = datetime.datetime.strptime(hhmm.strip(), "%H:%M")
        return t.hour * 60 + t.minute
    except Exception:
        return None


def _overlaps(s1, e1, s2, e2):
    return s1 < e2 and s2 < e1


def check_conflicts(teacher_id, student_class, day_of_week, start_time, end_time, exclude_id=None):
    """একই Teacher বা একই Class-এর জন্য একই দিনে সময়ের ওভারল্যাপ আছে কিনা চেক করে।
    কনফ্লিক্ট থাকলে একটা বার্তা (str) রিটার্ন করে, না থাকলে None।"""
    new_s, new_e = _to_minutes(start_time), _to_minutes(end_time)
    if new_s is None or new_e is None:
        return "সময় সঠিক ফরম্যাটে দিন (HH:MM), যেমন 09:00"
    if new_s >= new_e:
        return "শুরুর সময় অবশ্যই শেষের সময়ের আগে হতে হবে।"

    init_routine_db()
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute(
        "SELECT id, teacher_id, student_class, subject, start_time, end_time FROM class_routine "
        "WHERE day_of_week = ? AND (teacher_id = ? OR student_class = ?)",
        (day_of_week, teacher_id, student_class),
    )
    rows = cur.fetchall()
    conn.close()

    for row_id, t_id, cls, subject, s, e in rows:
        if exclude_id is not None and row_id == exclude_id:
            continue
        s_min, e_min = _to_minutes(s), _to_minutes(e)
        if s_min is None or e_min is None:
            continue
        if not _overlaps(new_s, new_e, s_min, e_min):
            continue
        if t_id == teacher_id:
            return f"⚠ এই Teacher একই সময়ে ({s}-{e}) ইতিমধ্যে Class {cls} ({subject}) নিচ্ছেন।"
        if cls == student_class:
            return f"⚠ Class {student_class}-এ একই সময়ে ({s}-{e}) ইতিমধ্যে অন্য একটা ক্লাস ({subject}) নির্ধারিত আছে।"
    return None


def add_routine_entry(teacher_id, student_class, subject, day_of_week, start_time, end_time, room):
    init_routine_db()
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute(
        """
        INSERT INTO class_routine (teacher_id, student_class, subject, day_of_week, start_time, end_time, room)
        VALUES (?, ?, ?, ?, ?, ?, ?)
        """,
        (teacher_id, student_class, subject, day_of_week, start_time, end_time, room),
    )
    conn.commit()
    new_id = cur.lastrowid
    conn.close()
    return new_id


def update_routine_entry(entry_id, teacher_id, student_class, subject, day_of_week, start_time, end_time, room):
    init_routine_db()
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute(
        """
        UPDATE class_routine SET teacher_id=?, student_class=?, subject=?, day_of_week=?,
            start_time=?, end_time=?, room=?
        WHERE id = ?
        """,
        (teacher_id, student_class, subject, day_of_week, start_time, end_time, room, entry_id),
    )
    conn.commit()
    conn.close()


def delete_routine_entry(entry_id):
    init_routine_db()
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("DELETE FROM class_routine WHERE id = ?", (entry_id,))
    conn.commit()
    conn.close()


def _sorted_by_day_time(rows, day_idx=0, time_idx=1):
    def key(row):
        day = row[day_idx]
        day_pos = DAYS_OF_WEEK.index(day) if day in DAYS_OF_WEEK else 99
        return (day_pos, row[time_idx])
    return sorted(rows, key=key)


def get_all_routine(teacher_filter=None, class_filter=None):
    init_routine_db()
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    query = (
        "SELECT r.id, r.day_of_week, r.start_time, r.end_time, r.student_class, r.subject, "
        "t.name, r.room, r.teacher_id "
        "FROM class_routine r LEFT JOIN teachers t ON r.teacher_id = t.id WHERE 1=1"
    )
    params = []
    if teacher_filter:
        query += " AND r.teacher_id = ?"
        params.append(teacher_filter)
    if class_filter and class_filter != "All":
        query += " AND r.student_class = ?"
        params.append(class_filter)
    cur.execute(query, params)
    rows = cur.fetchall()
    conn.close()
    return _sorted_by_day_time(rows, day_idx=1, time_idx=2)


def get_routine_entry(entry_id):
    init_routine_db()
    conn = sqlite3.connect(DB_NAME)
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()
    cur.execute("SELECT * FROM class_routine WHERE id = ?", (entry_id,))
    row = cur.fetchone()
    conn.close()
    return dict(row) if row else None


def get_routine_for_teacher(teacher_id, day_of_week=None):
    init_routine_db()
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    if day_of_week:
        cur.execute(
            "SELECT id, day_of_week, start_time, end_time, student_class, subject, room "
            "FROM class_routine WHERE teacher_id = ? AND day_of_week = ?",
            (teacher_id, day_of_week),
        )
    else:
        cur.execute(
            "SELECT id, day_of_week, start_time, end_time, student_class, subject, room "
            "FROM class_routine WHERE teacher_id = ?",
            (teacher_id,),
        )
    rows = cur.fetchall()
    conn.close()
    return _sorted_by_day_time(rows, day_idx=1, time_idx=2)


def get_distinct_subjects_for_teacher(teacher_id):
    init_routine_db()
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("SELECT DISTINCT subject FROM class_routine WHERE teacher_id = ?", (teacher_id,))
    subjects = [row[0] for row in cur.fetchall()]
    conn.close()
    return subjects


def get_distinct_classes_for_teacher(teacher_id):
    init_routine_db()
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("SELECT DISTINCT student_class FROM class_routine WHERE teacher_id = ?", (teacher_id,))
    classes = [row[0] for row in cur.fetchall()]
    conn.close()
    return classes


# =====================================================================
# Admin-side: Routine assignment page
# =====================================================================

class RoutinePage(ctk.CTkFrame):
    """Admin Dashboard-এ Teacher-Class-Subject-Day-Time অ্যাসাইন করার পেজ।"""

    def __init__(self, parent):
        super().__init__(parent, fg_color="transparent")
        init_routine_db()
        self.selected_id = None
        self._teacher_map = {}  # "name (code)" -> id

        self._build_ui()
        self.refresh_teacher_options()
        self.load_routine()

    def _build_ui(self):
        ctk.CTkLabel(self, text="🗓 Class Routine / Subject Assignment", font=(FONT, 26, "bold"),
                     text_color=COLORS["text_dark"]).pack(anchor="w", padx=10, pady=(5, 15))

        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=10)
        body.grid_columnconfigure(0, weight=3)
        body.grid_columnconfigure(1, weight=2)
        body.grid_rowconfigure(0, weight=1)

        # -------- Left: list + filters --------
        list_frame = ctk.CTkFrame(body, corner_radius=14, fg_color=COLORS["surface"],
                                   border_width=1, border_color=COLORS["border"])
        list_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 10))

        filter_row = ctk.CTkFrame(list_frame, fg_color="transparent")
        filter_row.pack(fill="x", padx=15, pady=(15, 10))

        ctk.CTkLabel(filter_row, text="Filter by Class:", font=(FONT, 12, "bold")).pack(side="left", padx=(0, 6))
        self.class_filter_combo = ctk.CTkComboBox(filter_row, values=["All"] + CLASS_ORDER, width=140, height=32,
                                                    command=lambda c: self.load_routine())
        self.class_filter_combo.set("All")
        self.class_filter_combo.pack(side="left", padx=(0, 15))

        ctk.CTkButton(filter_row, text="+ New Entry", width=120, height=32,
                      fg_color=COLORS["primary"], hover_color=COLORS["primary_hover"],
                      command=self.clear_form).pack(side="right")

        columns = ("id", "day", "time", "class", "subject", "teacher", "room")
        self.tree = ttk.Treeview(list_frame, columns=columns, show="headings", height=20)
        headings = ["ID", "Day", "Time", "Class", "Subject", "Teacher", "Room"]
        widths = [0, 90, 110, 70, 110, 140, 70]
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

        form = ctk.CTkFrame(form_frame, fg_color="transparent")
        form.pack(fill="both", expand=True, padx=20, pady=20)

        def label(text):
            ctk.CTkLabel(form, text=text, font=(FONT, 12, "bold"),
                         text_color=COLORS["text_muted"], anchor="w").pack(fill="x", pady=(8, 2))

        label("Teacher *")
        self.teacher_combo = ctk.CTkComboBox(form, values=[], height=34)
        self.teacher_combo.pack(fill="x")

        label("Class *")
        self.class_combo = ctk.CTkComboBox(form, values=CLASS_ORDER, height=34)
        self.class_combo.pack(fill="x")

        label("Subject *")
        self.subject_entry = ctk.CTkEntry(form, height=34, placeholder_text="যেমন: Math, Science")
        self.subject_entry.pack(fill="x")

        label("Day *")
        self.day_combo = ctk.CTkComboBox(form, values=DAYS_OF_WEEK, height=34)
        self.day_combo.pack(fill="x")

        time_row = ctk.CTkFrame(form, fg_color="transparent")
        time_row.pack(fill="x", pady=(8, 0))
        time_col1 = ctk.CTkFrame(time_row, fg_color="transparent")
        time_col1.pack(side="left", fill="x", expand=True, padx=(0, 5))
        time_col2 = ctk.CTkFrame(time_row, fg_color="transparent")
        time_col2.pack(side="left", fill="x", expand=True, padx=(5, 0))

        ctk.CTkLabel(time_col1, text="Start Time (HH:MM) *", font=(FONT, 12, "bold"),
                     text_color=COLORS["text_muted"]).pack(anchor="w", pady=(0, 2))
        self.start_time_entry = ctk.CTkEntry(time_col1, height=34, placeholder_text="09:00")
        self.start_time_entry.pack(fill="x")

        ctk.CTkLabel(time_col2, text="End Time (HH:MM) *", font=(FONT, 12, "bold"),
                     text_color=COLORS["text_muted"]).pack(anchor="w", pady=(0, 2))
        self.end_time_entry = ctk.CTkEntry(time_col2, height=34, placeholder_text="09:45")
        self.end_time_entry.pack(fill="x")

        label("Room")
        self.room_entry = ctk.CTkEntry(form, height=34)
        self.room_entry.pack(fill="x")

        btn_row = ctk.CTkFrame(form, fg_color="transparent")
        btn_row.pack(fill="x", pady=(20, 5))

        self.save_btn = ctk.CTkButton(btn_row, text="💾 Save New", height=38,
                                       fg_color=COLORS["primary"], hover_color=COLORS["primary_hover"],
                                       command=self.save_entry)
        self.save_btn.pack(side="left", fill="x", expand=True, padx=(0, 5))

        ctk.CTkButton(btn_row, text="🗑 Delete", height=38, width=90,
                      fg_color=COLORS["danger"], hover_color=COLORS["danger_hover"],
                      command=self.delete_selected).pack(side="left", padx=(5, 0))

        ctk.CTkButton(form, text="✖ Clear Form", height=32, fg_color="transparent",
                      border_width=1, border_color=COLORS["border"], text_color=COLORS["text_muted"],
                      command=self.clear_form).pack(fill="x", pady=(10, 0))

    # ---------------- Data actions ----------------

    def refresh_teacher_options(self):
        teachers = th.get_all_teachers()
        self._teacher_map = {}
        display_values = []
        for row in teachers:
            tid, code, name = row[0], row[1], row[2]
            display = f"{name} ({code})"
            self._teacher_map[display] = tid
            display_values.append(display)
        self.teacher_combo.configure(values=display_values)

    def load_routine(self):
        class_filter = self.class_filter_combo.get() if hasattr(self, "class_filter_combo") else None
        for row in self.tree.get_children():
            self.tree.delete(row)
        for entry_id, day, start, end, cls, subject, teacher_name, room, _teacher_id in get_all_routine(
            class_filter=class_filter
        ):
            time_str = f"{start}-{end}"
            self.tree.insert("", "end", iid=str(entry_id),
                              values=(entry_id, day, time_str, cls, subject, teacher_name or "-", room or "-"))

    def on_select(self, event=None):
        selection = self.tree.selection()
        if not selection:
            return
        entry_id = int(selection[0])
        entry = get_routine_entry(entry_id)
        if not entry:
            return
        self.selected_id = entry_id

        teacher = th.get_teacher(entry["teacher_id"])
        if teacher:
            display = f"{teacher['name']} ({teacher['teacher_code']})"
            self.teacher_combo.set(display)

        self.class_combo.set(entry["student_class"])
        self.subject_entry.delete(0, "end")
        self.subject_entry.insert(0, entry["subject"])
        self.day_combo.set(entry["day_of_week"])
        self.start_time_entry.delete(0, "end")
        self.start_time_entry.insert(0, entry["start_time"])
        self.end_time_entry.delete(0, "end")
        self.end_time_entry.insert(0, entry["end_time"])
        self.room_entry.delete(0, "end")
        self.room_entry.insert(0, entry.get("room") or "")

        self.save_btn.configure(text="💾 Update")

    def _collect_form(self):
        teacher_display = self.teacher_combo.get().strip()
        teacher_id = self._teacher_map.get(teacher_display)
        student_class = self.class_combo.get().strip()
        subject = self.subject_entry.get().strip()
        day = self.day_combo.get().strip()
        start_time = self.start_time_entry.get().strip()
        end_time = self.end_time_entry.get().strip()
        room = self.room_entry.get().strip()

        if not teacher_id:
            messagebox.showwarning("Missing Info", "একজন Teacher বেছে নিন।", parent=self)
            return None
        if not student_class:
            messagebox.showwarning("Missing Info", "একটা Class বেছে নিন।", parent=self)
            return None
        if not subject:
            messagebox.showwarning("Missing Info", "Subject দিতে হবে।", parent=self)
            return None
        if not day:
            messagebox.showwarning("Missing Info", "Day বেছে নিন।", parent=self)
            return None
        if not start_time or not end_time:
            messagebox.showwarning("Missing Info", "Start/End Time দিতে হবে।", parent=self)
            return None

        return {
            "teacher_id": teacher_id, "student_class": student_class, "subject": subject,
            "day_of_week": day, "start_time": start_time, "end_time": end_time, "room": room,
        }

    def save_entry(self):
        data = self._collect_form()
        if data is None:
            return

        conflict = check_conflicts(
            data["teacher_id"], data["student_class"], data["day_of_week"],
            data["start_time"], data["end_time"], exclude_id=self.selected_id
        )
        if conflict:
            messagebox.showwarning("Conflict", conflict, parent=self)
            return

        if self.selected_id is None:
            add_routine_entry(**data)
            messagebox.showinfo("Saved", "নতুন রুটিন এন্ট্রি যোগ হয়েছে।", parent=self)
        else:
            update_routine_entry(self.selected_id, **data)
            messagebox.showinfo("Updated", "রুটিন এন্ট্রি আপডেট হয়েছে।", parent=self)

        self.clear_form()
        self.load_routine()

    def delete_selected(self):
        if self.selected_id is None:
            messagebox.showwarning("No Selection", "ডিলিট করার জন্য একটা এন্ট্রি সিলেক্ট করুন।", parent=self)
            return
        confirm = messagebox.askyesno("Confirm Delete", "এই রুটিন এন্ট্রি ডিলিট করবেন?", parent=self)
        if not confirm:
            return
        delete_routine_entry(self.selected_id)
        self.clear_form()
        self.load_routine()

    def clear_form(self):
        self.selected_id = None
        self.refresh_teacher_options()
        self.teacher_combo.set("")
        self.class_combo.set("")
        self.subject_entry.delete(0, "end")
        self.day_combo.set("")
        self.start_time_entry.delete(0, "end")
        self.end_time_entry.delete(0, "end")
        self.room_entry.delete(0, "end")
        self.save_btn.configure(text="💾 Save New")
        if self.tree.selection():
            self.tree.selection_remove(self.tree.selection())
