"""
teacher_dashboard.py
====================
শিক্ষকদের নিজস্ব Login ও Dashboard।
Admin Dashboard থেকে আলাদা — শুধু নিজের প্রোফাইল দেখা/এডিট করা এবং
ছাত্র-ছাত্রীর Attendance (Present/Absent) মার্ক করা যায়।
"""

import customtkinter as ctk
import tkinter as tk
from tkinter import messagebox
from PIL import Image
import sqlite3
import datetime
import os

import teacher as th
import routine as rt
import settings_helper as sh

DB_NAME = "school.db"

ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")

COLOR_TOPBAR = "#1B2340"
COLOR_TOPBAR_TXT = "#FFFFFF"
COLOR_SIDEBAR = "#1B2340"
COLOR_SIDEBAR_HOVER = "#323B66"
COLOR_SIDEBAR_TXT = "#E7E9F5"
COLOR_BG = "#F3F5FB"
COLOR_CARD_BG = "#FFFFFF"
COLOR_PRIMARY = "#4F46E5"

CARD_COLORS = ["#17B8A6", "#F0653C", "#2F8CE0", "#1B3B6F"]

CLASS_ORDER = ["One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine", "Ten"]


# =====================================================================
# Teacher Login Window
# =====================================================================

class TeacherLoginApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Teacher Login")
        self.geometry("420x420")
        self.configure(fg_color=COLOR_BG)
        self.resizable(False, False)

        card = ctk.CTkFrame(self, corner_radius=18, fg_color="#FFFFFF")
        card.pack(expand=True, fill="both", padx=30, pady=30)

        ctk.CTkLabel(card, text="👨‍🏫", font=("Segoe UI Emoji", 40)).pack(pady=(30, 5))
        ctk.CTkLabel(card, text="Teacher Login", font=("Segoe UI", 22, "bold"),
                     text_color="#1B2340").pack(pady=(0, 20))

        ctk.CTkLabel(card, text="Username", font=("Segoe UI", 13, "bold"),
                     text_color="#555B7A").pack(anchor="w", padx=40)
        self.username_entry = ctk.CTkEntry(card, height=38, width=280)
        self.username_entry.pack(pady=(4, 14), padx=40)

        ctk.CTkLabel(card, text="Password", font=("Segoe UI", 13, "bold"),
                     text_color="#555B7A").pack(anchor="w", padx=40)
        self.password_entry = ctk.CTkEntry(card, height=38, width=280, show="•")
        self.password_entry.pack(pady=(4, 6), padx=40)
        self.password_entry.bind("<Return>", lambda e: self.try_login())

        self.error_label = ctk.CTkLabel(card, text="", text_color="#DC2626", font=("Segoe UI", 12))
        self.error_label.pack(pady=(0, 6))

        ctk.CTkButton(card, text="Login", height=40, width=280, fg_color=COLOR_PRIMARY,
                      hover_color="#4338CA", command=self.try_login).pack(pady=(10, 8))

        ctk.CTkButton(card, text="← Back", height=32, width=280, fg_color="transparent",
                      border_width=1, border_color="#E2E8F0", text_color="#555B7A",
                      command=self.go_back).pack(pady=(0, 10))

    def try_login(self):
        username = self.username_entry.get().strip()
        password = self.password_entry.get().strip()
        if not username or not password:
            self.error_label.configure(text="Username ও Password দিতে হবে।")
            return

        teacher = th.verify_teacher_login(username, password)
        if not teacher:
            self.error_label.configure(text="ভুল Username অথবা Password।")
            return

        self.destroy()
        app = TeacherDashboard(teacher)
        app.mainloop()

    def go_back(self):
        self.destroy()
        import login
        app = login.LoginApp()
        app.mainloop()


# =====================================================================
# Sidebar button (simple version, same look as admin dashboard)
# =====================================================================

class SidebarButton(ctk.CTkFrame):
    def __init__(self, parent, icon, label, on_click, height=46):
        super().__init__(parent, fg_color=COLOR_SIDEBAR, corner_radius=12, height=height)
        self.pack_propagate(False)
        self._active = False
        self._on_click = on_click

        self.accent = ctk.CTkFrame(self, width=4, corner_radius=2, fg_color=COLOR_SIDEBAR)
        self.accent.place(x=2, rely=0.5, anchor="w", relheight=0.55)

        self.icon_lbl = ctk.CTkLabel(self, text=icon, font=("Segoe UI Emoji", 15),
                                      text_color=COLOR_SIDEBAR_TXT, width=34)
        self.icon_lbl.place(x=14, rely=0.5, anchor="w")

        self.text_lbl = ctk.CTkLabel(self, text=label, font=("Segoe UI", 14),
                                      text_color=COLOR_SIDEBAR_TXT, anchor="w")
        self.text_lbl.place(x=60, rely=0.5, anchor="w")

        for w in (self, self.icon_lbl, self.text_lbl):
            w.bind("<Enter>", lambda e: self._hover(True))
            w.bind("<Leave>", lambda e: self._hover(False))
            w.bind("<Button-1>", lambda e: self._on_click())
            try:
                w.configure(cursor="hand2")
            except Exception:
                pass

    def _hover(self, enter):
        if self._active:
            return
        self.configure(fg_color=COLOR_SIDEBAR_HOVER if enter else COLOR_SIDEBAR)

    def set_active(self, active):
        self._active = active
        if active:
            self.configure(fg_color=COLOR_PRIMARY)
            self.accent.configure(fg_color="#FFE9A8")
            self.text_lbl.configure(font=("Segoe UI", 14, "bold"), text_color="#FFFFFF")
        else:
            self.configure(fg_color=COLOR_SIDEBAR)
            self.accent.configure(fg_color=COLOR_SIDEBAR)
            self.text_lbl.configure(font=("Segoe UI", 14), text_color=COLOR_SIDEBAR_TXT)


# =====================================================================
# Teacher Dashboard main window
# =====================================================================

class TeacherDashboard(ctk.CTk):
    def __init__(self, teacher):
        super().__init__()
        self.teacher = teacher  # dict — logged-in teacher's row

        self.title(f"Teacher Panel - {teacher.get('name', '')}")
        self.geometry("1300x780")
        self.configure(fg_color=COLOR_BG)
        try:
            self.state("zoomed")
        except Exception:
            pass

        # -------- Top bar --------
        self.topbar = ctk.CTkFrame(self, height=64, fg_color=COLOR_TOPBAR, corner_radius=0)
        self.topbar.pack(fill="x")
        self.topbar.pack_propagate(False)

        institute_name = sh.get_setting("institute_name")
        ctk.CTkLabel(self.topbar, text=institute_name or "School Management System",
                     font=("Segoe UI", 20, "bold"), text_color=COLOR_TOPBAR_TXT).pack(side="left", padx=20)

        ctk.CTkLabel(self.topbar, text=f"👨‍🏫 {teacher.get('name', '')}", font=("Segoe UI", 14, "bold"),
                     text_color="#C7D2FE").pack(side="right", padx=20)

        ctk.CTkButton(self.topbar, text="Logout", width=95, height=34, corner_radius=17,
                      fg_color="#FF5C6C", hover_color="#E14856", text_color="#FFFFFF",
                      command=self.logout).pack(side="right", padx=5, pady=10)

        # -------- Main layout --------
        self.main = ctk.CTkFrame(self, fg_color=COLOR_BG, corner_radius=0)
        self.main.pack(fill="both", expand=True)

        self.sidebar = ctk.CTkFrame(self.main, width=220, corner_radius=0, fg_color=COLOR_SIDEBAR)
        self.sidebar.pack(side="left", fill="y")
        self.sidebar.pack_propagate(False)

        ctk.CTkLabel(self.sidebar, text="MENU", font=("Segoe UI", 18, "bold"),
                     text_color="#8890C7").pack(pady=(25, 15))

        self.menu_buttons = {}
        menus = [
            ("🏠", "Dashboard", self.show_home),
            ("👤", "My Profile", self.show_profile),
            ("🗓", "My Routine", self.show_my_routine),
            ("📍", "Attendance", self.show_attendance),
        ]
        for icon, label, command in menus:
            btn = SidebarButton(self.sidebar, icon, label, on_click=lambda l=label, c=command: self.handle_menu(l, c))
            btn.pack(pady=4, padx=15, fill="x")
            self.menu_buttons[label] = btn

        self.content = ctk.CTkFrame(self.main, fg_color=COLOR_BG)
        self.content.pack(side="left", fill="both", expand=True, padx=15, pady=15)

        self.pages = {}
        self.pages["home"] = self.build_home_page(self.content)
        self.pages["profile"] = self.build_profile_page(self.content)
        self.pages["my_routine"] = self.build_routine_page(self.content)
        self.pages["attendance"] = self.build_attendance_page(self.content)

        self.show_home()

    # ---------------- Navigation ----------------

    def handle_menu(self, label, command):
        for l, btn in self.menu_buttons.items():
            btn.set_active(l == label)
        command()

    def show_page(self, name):
        for page in self.pages.values():
            page.pack_forget()
        self.pages[name].pack(fill="both", expand=True)

    def show_home(self):
        self.refresh_home_stats()
        self.show_page("home")
        for l, btn in self.menu_buttons.items():
            btn.set_active(l == "Dashboard")

    def show_profile(self):
        self.show_page("profile")
        for l, btn in self.menu_buttons.items():
            btn.set_active(l == "My Profile")

    def show_my_routine(self):
        self.refresh_my_routine()
        self.show_page("my_routine")
        for l, btn in self.menu_buttons.items():
            btn.set_active(l == "My Routine")

    def show_attendance(self):
        self.load_attendance_classes()
        self.show_page("attendance")
        for l, btn in self.menu_buttons.items():
            btn.set_active(l == "Attendance")

    def logout(self):
        self.destroy()
        app = TeacherLoginApp()
        app.mainloop()

    # ---------------- Home page ----------------

    def build_home_page(self, parent):
        home = ctk.CTkScrollableFrame(parent, fg_color="transparent")

        ctk.CTkLabel(home, text=f"Welcome, {self.teacher.get('name', '')} 👋",
                     font=("Segoe UI", 28, "bold"), text_color="#1B2340").pack(anchor="w", padx=10, pady=(5, 5))
        ctk.CTkLabel(home, text=datetime.datetime.now().strftime("%A, %d %B %Y"),
                     font=("Segoe UI", 14), text_color="#64748B").pack(anchor="w", padx=10, pady=(0, 20))

        card_frame = ctk.CTkFrame(home, fg_color="transparent")
        card_frame.pack(fill="x", padx=10, pady=10)
        for i in range(4):
            card_frame.grid_columnconfigure(i, weight=1)

        self.stat_cards = {}
        cards = [
            ("classes_today", "🗓", "Classes Today", "0"),
            ("subjects", "📚", "Subjects Teaching", "0"),
            ("students", "🎓", "Total Students", "0"),
            ("notices", "📢", "Notices", "0"),
        ]
        for i, (key, icon, title, value) in enumerate(cards):
            color = CARD_COLORS[i % len(CARD_COLORS)]
            card = ctk.CTkFrame(card_frame, height=110, corner_radius=16, fg_color=color)
            card.grid(row=0, column=i, padx=10, pady=5, sticky="ew")
            card.grid_propagate(False)
            ctk.CTkLabel(card, text=icon, font=("Segoe UI Emoji", 24), text_color="#FFFFFF").pack(pady=(12, 0))
            ctk.CTkLabel(card, text=title, font=("Segoe UI", 13, "bold"), text_color="#EAF6F3").pack(pady=(2, 2))
            value_lbl = ctk.CTkLabel(card, text=value, font=("Segoe UI", 22, "bold"), text_color="#FFFFFF")
            value_lbl.pack()
            self.stat_cards[key] = value_lbl

        # -------- Today's Classes --------
        today_frame = ctk.CTkFrame(home, corner_radius=16, fg_color=COLOR_CARD_BG,
                                    border_width=1, border_color="#E4E7F5")
        today_frame.pack(fill="x", padx=10, pady=(20, 10))

        ctk.CTkLabel(today_frame, text="🗓  Today's Classes", font=("Segoe UI", 18, "bold"),
                     text_color="#1B2340").pack(anchor="w", padx=15, pady=(15, 10))

        self.today_classes_box = ctk.CTkFrame(today_frame, fg_color="transparent")
        self.today_classes_box.pack(fill="x", padx=15, pady=(0, 15))

        # -------- Notice board --------
        notice_frame = ctk.CTkFrame(home, corner_radius=16, fg_color=COLOR_CARD_BG,
                                     border_width=1, border_color="#E4E7F5")
        notice_frame.pack(fill="both", expand=True, padx=10, pady=20)

        ctk.CTkLabel(notice_frame, text="📢  Recent Notices", font=("Segoe UI", 18, "bold"),
                     text_color="#1B2340").pack(anchor="w", padx=15, pady=(15, 10))

        self.notice_box = ctk.CTkTextbox(notice_frame, height=260, corner_radius=10,
                                          fg_color="#F7F8FD", text_color="#2B2F45", font=("Segoe UI", 13))
        self.notice_box.pack(fill="both", expand=True, padx=15, pady=(0, 18))
        self.notice_box.configure(state="disabled")

        return home

    def refresh_home_stats(self):
        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute("SELECT COUNT(*) FROM students")
        total_students = cur.fetchone()[0]
        conn.close()

        notices = sh.get_notices()

        today_name = datetime.date.today().strftime("%A")
        todays_classes = rt.get_routine_for_teacher(self.teacher["id"], today_name)
        subjects = rt.get_distinct_subjects_for_teacher(self.teacher["id"])

        if hasattr(self, "stat_cards"):
            self.stat_cards["classes_today"].configure(text=str(len(todays_classes)))
            self.stat_cards["subjects"].configure(text=str(len(subjects)))
            self.stat_cards["students"].configure(text=str(total_students))
            self.stat_cards["notices"].configure(text=str(len(notices)))

        if hasattr(self, "today_classes_box"):
            for widget in self.today_classes_box.winfo_children():
                widget.destroy()
            if todays_classes:
                for _id, day, start, end, cls, subject, room in todays_classes:
                    row = ctk.CTkFrame(self.today_classes_box, fg_color="#F7F8FD", corner_radius=8, height=40)
                    row.pack(fill="x", pady=3)
                    row.pack_propagate(False)
                    ctk.CTkLabel(row, text=f"{start} - {end}", font=("Segoe UI", 12, "bold"),
                                 text_color="#4F46E5", width=110).pack(side="left", padx=(12, 5))
                    ctk.CTkLabel(row, text=f"Class {cls}", font=("Segoe UI", 12), text_color="#1E293B",
                                 width=90).pack(side="left", padx=5)
                    ctk.CTkLabel(row, text=subject, font=("Segoe UI", 12, "bold"),
                                 text_color="#1E293B").pack(side="left", padx=5, fill="x", expand=True)
                    ctk.CTkLabel(row, text=f"Room {room}" if room else "", font=("Segoe UI", 12),
                                 text_color="#94A3B8").pack(side="right", padx=12)
            else:
                ctk.CTkLabel(self.today_classes_box, text="আজকে কোনো ক্লাস নির্ধারিত নেই।",
                             font=("Segoe UI", 12), text_color="#94A3B8").pack(pady=10)

        if hasattr(self, "notice_box"):
            self.notice_box.configure(state="normal")
            self.notice_box.delete("1.0", "end")
            if notices:
                lines = [f"✔  {message}" for (_id, message, _created_at) in notices]
                content = "\n\n".join(lines)
            else:
                content = "কোনো নোটিশ যোগ করা হয়নি।"
            self.notice_box.insert("1.0", content)
            self.notice_box.configure(state="disabled")

    # ---------------- Profile page ----------------

    def build_profile_page(self, parent):
        page = ctk.CTkScrollableFrame(parent, fg_color="transparent")

        ctk.CTkLabel(page, text="👤 My Profile", font=("Segoe UI", 26, "bold"),
                     text_color="#1B2340").pack(anchor="w", padx=10, pady=(5, 20))

        card = ctk.CTkFrame(page, corner_radius=16, fg_color=COLOR_CARD_BG,
                             border_width=1, border_color="#E4E7F5")
        card.pack(fill="x", padx=10, pady=10)

        top = ctk.CTkFrame(card, fg_color="transparent")
        top.pack(fill="x", padx=25, pady=25)

        photo_holder = ctk.CTkFrame(top, width=100, height=100, corner_radius=50, fg_color="#EEF0FB")
        photo_holder.pack(side="left", padx=(0, 20))
        photo_holder.pack_propagate(False)

        photo_path = self.teacher.get("photo_path")
        if photo_path and os.path.exists(photo_path):
            try:
                img = Image.open(photo_path)
                ctk_img = ctk.CTkImage(light_image=img, size=(100, 100))
                lbl = ctk.CTkLabel(photo_holder, image=ctk_img, text="")
                lbl.image = ctk_img
                lbl.place(relx=0.5, rely=0.5, anchor="center")
            except Exception:
                ctk.CTkLabel(photo_holder, text="👤", font=("Segoe UI Emoji", 30)).place(relx=0.5, rely=0.5, anchor="center")
        else:
            ctk.CTkLabel(photo_holder, text="👤", font=("Segoe UI Emoji", 30)).place(relx=0.5, rely=0.5, anchor="center")

        info_box = ctk.CTkFrame(top, fg_color="transparent")
        info_box.pack(side="left", fill="both", expand=True)

        ctk.CTkLabel(info_box, text=self.teacher.get("name") or "", font=("Segoe UI", 20, "bold"),
                     text_color="#1B2340").pack(anchor="w")
        ctk.CTkLabel(info_box, text=f"Code: {self.teacher.get('teacher_code') or '-'}",
                     font=("Segoe UI", 13), text_color="#64748B").pack(anchor="w", pady=(4, 0))
        ctk.CTkLabel(info_box, text=f"Username: {self.teacher.get('username') or '-'}",
                     font=("Segoe UI", 13), text_color="#64748B").pack(anchor="w")

        details = [
            ("Phone", "phone"), ("Email", "email"), ("Designation", "designation"),
            ("Subject", "subject"), ("Qualification", "qualification"),
            ("Experience", "experience"), ("Address", "address"),
            ("Join Date", "join_date"), ("Gender", "gender"), ("Date of Birth", "dob"),
        ]
        detail_grid = ctk.CTkFrame(card, fg_color="transparent")
        detail_grid.pack(fill="x", padx=25, pady=(0, 15))
        for i, (label, key) in enumerate(details):
            row = ctk.CTkFrame(detail_grid, fg_color="#F7F8FD", corner_radius=8)
            row.grid(row=i // 2, column=i % 2, sticky="ew", padx=5, pady=5)
            detail_grid.grid_columnconfigure(i % 2, weight=1)
            ctk.CTkLabel(row, text=label, font=("Segoe UI", 11, "bold"),
                         text_color="#94A3B8").pack(anchor="w", padx=12, pady=(8, 0))
            ctk.CTkLabel(row, text=str(self.teacher.get(key) or "-"), font=("Segoe UI", 13),
                         text_color="#1E293B").pack(anchor="w", padx=12, pady=(0, 8))

        # -------- Change password --------
        pw_card = ctk.CTkFrame(page, corner_radius=16, fg_color=COLOR_CARD_BG,
                                border_width=1, border_color="#E4E7F5")
        pw_card.pack(fill="x", padx=10, pady=10)

        ctk.CTkLabel(pw_card, text="🔒 Change Password", font=("Segoe UI", 16, "bold"),
                     text_color="#1B2340").pack(anchor="w", padx=20, pady=(18, 10))

        pw_row = ctk.CTkFrame(pw_card, fg_color="transparent")
        pw_row.pack(fill="x", padx=20, pady=(0, 20))

        self.new_pw_entry = ctk.CTkEntry(pw_row, placeholder_text="New Password", show="•", height=36, width=220)
        self.new_pw_entry.pack(side="left", padx=(0, 10))
        self.confirm_pw_entry = ctk.CTkEntry(pw_row, placeholder_text="Confirm Password", show="•", height=36, width=220)
        self.confirm_pw_entry.pack(side="left", padx=(0, 10))

        ctk.CTkButton(pw_row, text="Update Password", height=36, fg_color=COLOR_PRIMARY,
                      hover_color="#4338CA", command=self.change_own_password).pack(side="left")

        return page

    def change_own_password(self):
        new_pw = self.new_pw_entry.get().strip()
        confirm_pw = self.confirm_pw_entry.get().strip()
        if not new_pw:
            messagebox.showwarning("Missing Info", "নতুন Password দিতে হবে।", parent=self)
            return
        if new_pw != confirm_pw:
            messagebox.showwarning("Mismatch", "দুটো Password এক নয়।", parent=self)
            return
        th.set_teacher_password(self.teacher["id"], new_pw)
        self.new_pw_entry.delete(0, "end")
        self.confirm_pw_entry.delete(0, "end")
        messagebox.showinfo("Updated", "Password সফলভাবে পরিবর্তন হয়েছে।", parent=self)

    # ---------------- My Routine page (full weekly schedule) ----------------

    def build_routine_page(self, parent):
        page = ctk.CTkScrollableFrame(parent, fg_color="transparent")

        ctk.CTkLabel(page, text="🗓 My Weekly Routine", font=("Segoe UI", 26, "bold"),
                     text_color="#1B2340").pack(anchor="w", padx=10, pady=(5, 20))

        self.routine_days_box = ctk.CTkFrame(page, fg_color="transparent")
        self.routine_days_box.pack(fill="both", expand=True, padx=10)

        return page

    def refresh_my_routine(self):
        for widget in self.routine_days_box.winfo_children():
            widget.destroy()

        all_entries = rt.get_routine_for_teacher(self.teacher["id"])
        by_day = {}
        for entry_id, day, start, end, cls, subject, room in all_entries:
            by_day.setdefault(day, []).append((start, end, cls, subject, room))

        if not all_entries:
            ctk.CTkLabel(self.routine_days_box, text="এখনো কোনো Class Routine অ্যাসাইন করা হয়নি।\n"
                                                       "Admin-কে জানিয়ে Routine সেট করিয়ে নিন।",
                         font=("Segoe UI", 13), text_color="#94A3B8", justify="center").pack(pady=40)
            return

        for day in [d for d in ["Saturday", "Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday"]
                    if d in by_day]:
            day_card = ctk.CTkFrame(self.routine_days_box, corner_radius=14, fg_color=COLOR_CARD_BG,
                                     border_width=1, border_color="#E4E7F5")
            day_card.pack(fill="x", pady=8)

            ctk.CTkLabel(day_card, text=day, font=("Segoe UI", 16, "bold"),
                         text_color=COLOR_PRIMARY).pack(anchor="w", padx=15, pady=(12, 8))

            for start, end, cls, subject, room in by_day[day]:
                row = ctk.CTkFrame(day_card, fg_color="#F7F8FD", corner_radius=8, height=40)
                row.pack(fill="x", padx=15, pady=3)
                row.pack_propagate(False)
                ctk.CTkLabel(row, text=f"{start} - {end}", font=("Segoe UI", 12, "bold"),
                             text_color="#4F46E5", width=110).pack(side="left", padx=(12, 5))
                ctk.CTkLabel(row, text=f"Class {cls}", font=("Segoe UI", 12), text_color="#1E293B",
                             width=90).pack(side="left", padx=5)
                ctk.CTkLabel(row, text=subject, font=("Segoe UI", 12, "bold"),
                             text_color="#1E293B").pack(side="left", padx=5, fill="x", expand=True)
                ctk.CTkLabel(row, text=f"Room {room}" if room else "", font=("Segoe UI", 12),
                             text_color="#94A3B8").pack(side="right", padx=12)

            ctk.CTkFrame(day_card, fg_color="transparent", height=8).pack()

    # ---------------- Attendance page (manual one-click) ----------------

    def build_attendance_page(self, parent):
        page = ctk.CTkFrame(parent, fg_color="transparent")

        header = ctk.CTkFrame(page, fg_color="transparent")
        header.pack(fill="x", padx=10, pady=(5, 15))

        ctk.CTkLabel(header, text="📍 Mark Attendance", font=("Segoe UI", 26, "bold"),
                     text_color="#1B2340").pack(side="left")

        self.att_date_label = ctk.CTkLabel(
            header, text=datetime.date.today().strftime("Date: %Y-%m-%d"),
            font=("Segoe UI", 14, "bold"), text_color="#64748B"
        )
        self.att_date_label.pack(side="right")

        filter_row = ctk.CTkFrame(page, fg_color="transparent")
        filter_row.pack(fill="x", padx=10, pady=(0, 10))

        ctk.CTkLabel(filter_row, text="Class:", font=("Segoe UI", 13, "bold"),
                     text_color="#1B2340").pack(side="left", padx=(0, 8))
        self.att_class_combo = ctk.CTkComboBox(filter_row, values=["All"], width=160, height=34,
                                                command=lambda choice: self.load_attendance_students())
        self.att_class_combo.pack(side="left", padx=(0, 15))

        ctk.CTkButton(filter_row, text="✅ Mark All Present", height=34, fg_color="#16A34A",
                      hover_color="#15803D", command=lambda: self.bulk_set_status("Present")).pack(side="left", padx=(0, 8))
        ctk.CTkButton(filter_row, text="❌ Mark All Absent", height=34, fg_color="#DC2626",
                      hover_color="#B91C1C", command=lambda: self.bulk_set_status("Absent")).pack(side="left")

        ctk.CTkButton(filter_row, text="💾 Save Attendance", height=34, fg_color=COLOR_PRIMARY,
                      hover_color="#4338CA", command=self.save_attendance_all).pack(side="right")

        list_card = ctk.CTkFrame(page, corner_radius=16, fg_color=COLOR_CARD_BG,
                                  border_width=1, border_color="#E4E7F5")
        list_card.pack(fill="both", expand=True, padx=10, pady=10)

        self.att_scroll = ctk.CTkScrollableFrame(list_card, fg_color="transparent")
        self.att_scroll.pack(fill="both", expand=True, padx=15, pady=15)

        self.attendance_rows = {}  # student_id -> {"status": "Present"/"Absent", "btn": widget, "row": frame}

        return page

    def load_attendance_classes(self):
        assigned_classes = rt.get_distinct_classes_for_teacher(self.teacher["id"])

        if assigned_classes:
            def sort_key(cls):
                if cls in CLASS_ORDER:
                    return (0, CLASS_ORDER.index(cls))
                return (1, cls)
            assigned_classes.sort(key=sort_key)
            options = ["All"] + assigned_classes
        else:
            # রুটিনে কোনো ক্লাস অ্যাসাইন করা না থাকলে, সব ক্লাস দেখানো হচ্ছে (fallback)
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
                return (1, cls)
            classes.sort(key=sort_key)
            options = ["All"] + classes

        self.att_class_combo.configure(values=options)
        if self.att_class_combo.get() not in options:
            self.att_class_combo.set(options[1] if len(options) > 1 else "All")
        self.load_attendance_students()

    def load_attendance_students(self, *_args):
        for widget in self.att_scroll.winfo_children():
            widget.destroy()
        self.attendance_rows = {}

        selected_class = self.att_class_combo.get()
        today = datetime.date.today().isoformat()

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        if selected_class and selected_class != "All":
            cur.execute(
                "SELECT id, name, roll, student_class FROM students WHERE student_class = ? "
                "ORDER BY CAST(roll AS INTEGER)", (selected_class,)
            )
        else:
            cur.execute("SELECT id, name, roll, student_class FROM students ORDER BY student_class, roll")
        students = cur.fetchall()

        existing_status = {}
        if students:
            cur.execute(
                f"SELECT student_id, status FROM attendance WHERE att_date = ? AND student_id IN "
                f"({','.join('?' * len(students))})",
                [today] + [s[0] for s in students]
            )
            existing_status = dict(cur.fetchall())
        conn.close()

        if not students:
            ctk.CTkLabel(self.att_scroll, text="এই Class-এ কোনো Student পাওয়া যায়নি।",
                         font=("Segoe UI", 13), text_color="#94A3B8").pack(pady=30)
            return

        for student_id, name, roll, student_class in students:
            row = ctk.CTkFrame(self.att_scroll, fg_color="#F7F8FD", corner_radius=10, height=50)
            row.pack(fill="x", pady=4)
            row.pack_propagate(False)

            ctk.CTkLabel(row, text=f"{roll or '-'}", font=("Segoe UI", 13, "bold"),
                         text_color="#4F46E5", width=50).pack(side="left", padx=(15, 5))
            ctk.CTkLabel(row, text=name, font=("Segoe UI", 13), text_color="#1E293B").pack(
                side="left", padx=(5, 10), fill="x", expand=True)
            ctk.CTkLabel(row, text=f"Class {student_class}", font=("Segoe UI", 12),
                         text_color="#94A3B8").pack(side="left", padx=(0, 10))

            status = existing_status.get(student_id, "Present")

            btn = ctk.CTkButton(
                row, text="", width=110, height=32, corner_radius=16,
                command=lambda sid=student_id: self.toggle_status(sid)
            )
            btn.pack(side="right", padx=15)

            self.attendance_rows[student_id] = {"status": status, "btn": btn}
            self._style_status_button(student_id)

    def _style_status_button(self, student_id):
        info = self.attendance_rows[student_id]
        btn = info["btn"]
        if info["status"] == "Present":
            btn.configure(text="✅ Present", fg_color="#16A34A", hover_color="#15803D")
        else:
            btn.configure(text="❌ Absent", fg_color="#DC2626", hover_color="#B91C1C")

    def toggle_status(self, student_id):
        info = self.attendance_rows[student_id]
        info["status"] = "Absent" if info["status"] == "Present" else "Present"
        self._style_status_button(student_id)

    def bulk_set_status(self, status):
        for student_id in self.attendance_rows:
            self.attendance_rows[student_id]["status"] = status
            self._style_status_button(student_id)

    def save_attendance_all(self):
        if not self.attendance_rows:
            return
        today = datetime.date.today().isoformat()
        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        for student_id, info in self.attendance_rows.items():
            cur.execute(
                "INSERT INTO attendance (student_id, att_date, status) VALUES (?, ?, ?) "
                "ON CONFLICT(student_id, att_date) DO UPDATE SET status=excluded.status",
                (student_id, today, info["status"])
            )
        conn.commit()
        conn.close()
        messagebox.showinfo("Saved", f"{len(self.attendance_rows)} জন Student-এর Attendance সেভ হয়েছে।", parent=self)


if __name__ == "__main__":
    app = TeacherLoginApp()
    app.mainloop()