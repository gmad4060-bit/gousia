import customtkinter as ctk
import tkinter as tk
from PIL import Image, ImageOps, ImageDraw, ImageFilter
from datetime import datetime
import os

from student import StudentsPage
from result import ResultsPage
from settings import SettingsPage
from teacher import TeachersPage
import settings_helper as sh

ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")

# ================= Color Palette =================
COLOR_TOPBAR        = "#4B4FE0"   # indigo/purple
COLOR_TOPBAR_TXT     = "#FFFFFF"
COLOR_MARQUEE_BG     = "#383DBF"   # slightly darker indigo strip below topbar
COLOR_MARQUEE_TXT    = "#FFE9A8"
COLOR_SIDEBAR        = "#1B2340"   # dark navy
COLOR_SIDEBAR_HOVER  = "#323B66"
COLOR_SIDEBAR_TXT    = "#E7E9F5"
COLOR_BG             = "#F3F5FB"   # light page background
COLOR_CARD_BG        = "#FFFFFF"

CARD_COLORS = [
    "#17B8A6",   # teal
    "#F0653C",   # orange/red
    "#2F8CE0",   # blue
    "#1B3B6F",   # dark navy blue
]


def _hex_lerp(c1, c2, t):
    """দুটি hex কালারের মধ্যে t (0..1) অনুপাতে মসৃণভাবে রঙ পরিবর্তনের জন্য ব্যবহৃত হয়।"""
    c1 = c1.lstrip("#")
    c2 = c2.lstrip("#")
    r1, g1, b1 = int(c1[0:2], 16), int(c1[2:4], 16), int(c1[4:6], 16)
    r2, g2, b2 = int(c2[0:2], 16), int(c2[2:4], 16), int(c2[4:6], 16)
    r = round(r1 + (r2 - r1) * t)
    g = round(g1 + (g2 - g1) * t)
    b = round(b1 + (b2 - b1) * t)
    return f"#{r:02x}{g:02x}{b:02x}"


# =====================================================================
# Reusable scrolling marquee bar (pure tkinter Canvas animation)
# =====================================================================
class MarqueeBar(ctk.CTkFrame):
    def __init__(self, parent, bg_color=COLOR_MARQUEE_BG, text_color=COLOR_MARQUEE_TXT,
                 height=32, speed=2, font=("Segoe UI", 13, "bold")):
        super().__init__(parent, fg_color=bg_color, height=height, corner_radius=0)
        self.pack_propagate(False)

        self._height = height
        self._speed = speed
        self._font = font
        self._text_color = text_color
        self._bg_color = bg_color
        self._text = ""
        self._text_id = None
        self._after_id = None

        self.canvas = tk.Canvas(self, bg=bg_color, highlightthickness=0)
        self.canvas.pack(fill="both", expand=True)
        self.canvas.bind("<Configure>", lambda e: self._restart())

    def set_text(self, text):
        self._text = text or ""
        self._restart()

    def _restart(self):
        if self._after_id:
            try:
                self.after_cancel(self._after_id)
            except Exception:
                pass
            self._after_id = None

        self.canvas.delete("all")
        self._text_id = None

        if not self._text:
            return

        # প্রথমবার টেক্সট বাম পাশ থেকেই দেখা যাবে (ডান দিক থেকে স্লাইড করে আসবে না)
        self._text_id = self.canvas.create_text(
            10, self._height // 2, text=self._text, anchor="w",
            fill=self._text_color, font=self._font
        )
        self._animate()

    def _animate(self):
        if self._text_id is None:
            return
        self.canvas.move(self._text_id, -self._speed, 0)
        bbox = self.canvas.bbox(self._text_id)
        if bbox and bbox[2] < 0:
            w = self.canvas.winfo_width() or 1200
            self.canvas.moveto(self._text_id, w, bbox[1])
        self._after_id = self.after(30, self._animate)


class SlideShow(ctk.CTkFrame):
    """সেটিংস থেকে আপলোড করা ১-৫টি ছবি Dashboard-এর মাঝখানে অটো-স্লাইড হয়ে দেখায়।"""

    def __init__(self, parent, height=440, interval=3500, target_size=None):
        super().__init__(parent, height=height, corner_radius=16, fg_color="#EDEFF9")
        self.pack_propagate(False)

        self._interval = interval
        # প্রস্থ এখন ফ্রেমের প্রকৃত সাইজ অনুযায়ী স্বয়ংক্রিয়ভাবে ঠিক হবে (বাম-ডান পুরো জায়গা জুড়ে)
        fixed_height = target_size[1] if target_size else (height - 8)
        self._target_size = target_size or (1200, fixed_height)
        self._paths = []
        self._ctk_images = []
        self._index = 0
        self._after_id = None
        self._dots = []
        self._resize_after_id = None

        self.image_label = ctk.CTkLabel(self, text="", fg_color="transparent")

        self.placeholder_label = ctk.CTkLabel(
            self,
            text="🖼   কোনো Slide ছবি যোগ করা হয়নি\nSettings থেকে ১-৫টি ছবি যোগ করুন",
            font=("Segoe UI", 15, "bold"), text_color="#8B92C9", justify="center"
        )
        self.placeholder_label.pack(expand=True)

        self.dots_frame = ctk.CTkFrame(self, fg_color="transparent")

        # ফ্রেমের সাইজ পরিবর্তন হলে (window resize / maximize) ছবি নতুন প্রস্থে রিসাইজ হবে
        self.bind("<Configure>", self._on_resize)

    def _on_resize(self, event):
        new_width = max(event.width, 100)
        new_height = max(event.height, 80)
        if (new_width, new_height) == self._target_size:
            return
        self._target_size = (new_width, new_height)

        if self._resize_after_id:
            try:
                self.after_cancel(self._resize_after_id)
            except Exception:
                pass
        # হালকা debounce, যাতে resize করার সময় বারবার ভারী কাজ না হয়
        self._resize_after_id = self.after(150, self._rebuild_images)

    def _rebuild_images(self):
        self._resize_after_id = None
        if self._paths:
            self._load_images()
            self._show_current()

    def set_images(self, paths):
        if self._after_id:
            try:
                self.after_cancel(self._after_id)
            except Exception:
                pass
            self._after_id = None

        self._paths = paths or []
        self._index = 0

        for dot in self._dots:
            dot.destroy()
        self._dots = []
        self.dots_frame.place_forget()

        if not self._paths:
            self._ctk_images = []
            self.image_label.pack_forget()
            self.placeholder_label.pack(expand=True)
            return

        self.placeholder_label.pack_forget()
        self.image_label.pack(fill="both", expand=True, padx=0, pady=0)

        self._load_images()

        if len(self._paths) > 1:
            for _ in self._paths:
                dot = ctk.CTkFrame(self.dots_frame, width=8, height=8, corner_radius=4,
                                    fg_color="#FFFFFF")
                dot.pack_propagate(False)
                dot.pack(side="left", padx=4)
                self._dots.append(dot)
            self.dots_frame.place(relx=0.5, rely=0.965, anchor="s")

        self._show_current()

        if len(self._paths) > 1:
            self._schedule_next()

    def _load_images(self):
        self._ctk_images = []
        radius = 20
        for path in self._paths:
            try:
                img = Image.open(path)

                # পুরো ছবিটা যাতে কাটা না পড়ে, তাই crop না করে অনুপাত ঠিক রেখে
                # ছবিটা target_size এর মধ্যে বসিয়ে বাকি জায়গা ব্যাকগ্রাউন্ড রঙ দিয়ে ভরা হচ্ছে
                img_copy = img.copy()
                img_copy.thumbnail(self._target_size, Image.LANCZOS)

                base = Image.new("RGB", self._target_size, "#EDEFF9")
                offset_x = (self._target_size[0] - img_copy.width) // 2
                offset_y = (self._target_size[1] - img_copy.height) // 2

                if img_copy.mode in ("RGBA", "LA"):
                    base.paste(img_copy, (offset_x, offset_y), img_copy.convert("RGBA"))
                else:
                    base.paste(img_copy.convert("RGB"), (offset_x, offset_y))

                base = base.convert("RGBA")

                # নিচের দিকে হালকা ডার্ক গ্র্যাডিয়েন্ট শেড — দেখতে আরও প্রিমিয়াম/স্মার্ট লাগবে
                w, h = self._target_size
                gradient_h = max(int(h * 0.22), 30)
                gradient = Image.new("RGBA", (w, gradient_h), (0, 0, 0, 0))
                for gy in range(gradient_h):
                    alpha = int(90 * (gy / gradient_h))
                    gradient.paste((0, 0, 0, alpha), (0, gy, w, gy + 1))
                base.alpha_composite(gradient, (0, h - gradient_h))

                # ছবির চার কোণা গোল করে ফ্রেমের corner_radius এর সাথে মিলিয়ে দেওয়া হচ্ছে,
                # এবং চারপাশ (left/right/top/bottom) হালকা ব্লার করে ব্যাকগ্রাউন্ডের সাথে
                # নরমভাবে মিশিয়ে দেওয়া হচ্ছে — দেখতে আরও স্মুথ ও প্রিমিয়াম লাগবে
                feather = 10
                mask = Image.new("L", self._target_size, 0)
                draw = ImageDraw.Draw(mask)
                draw.rounded_rectangle(
                    [feather, feather, w - 1 - feather, h - 1 - feather],
                    radius=radius, fill=255
                )
                mask = mask.filter(ImageFilter.GaussianBlur(radius=feather / 1.6))

                rounded = Image.new("RGBA", self._target_size, (0, 0, 0, 0))
                rounded.paste(base, (0, 0), mask)

                # ব্লার হওয়ার পর ছবির নিজের অংশও একটু নরম হয়ে যায়, তাই মূল ছবিটা
                # হালকা ব্লার করা ব্যাকগ্রাউন্ডের উপর বসিয়ে একটা soft-edge frame তৈরি করা হচ্ছে
                soft_bg = base.filter(ImageFilter.GaussianBlur(radius=14))
                final_img = Image.alpha_composite(soft_bg, rounded)

                ctk_img = ctk.CTkImage(light_image=final_img, size=self._target_size)
                self._ctk_images.append(ctk_img)
            except Exception:
                self._ctk_images.append(None)

    def _show_current(self):
        if not self._ctk_images:
            return
        img = self._ctk_images[self._index]
        if img is not None:
            self.image_label.configure(image=img, text="")
        for i, dot in enumerate(self._dots):
            if i == self._index:
                dot.configure(width=22, fg_color="#FFFFFF")
            else:
                dot.configure(width=8, fg_color="#B7BCE3")

    def _schedule_next(self):
        self._after_id = self.after(self._interval, self._advance)

    def _advance(self):
        if not self._paths:
            return
        self._index = (self._index + 1) % len(self._paths)
        self._show_current()
        self._schedule_next()


class SidebarMenuButton(ctk.CTkFrame):
    """মেনু আইটেম — hover এ মসৃণ কালার-ফেড অ্যানিমেশন, ক্লিকে হালকা ফ্ল্যাশ,
    এবং active হলে বাম পাশে accent bar + আইকন ব্যাজ হাইলাইট হয় — দেখতে অনেক
    বেশি স্মার্ট ও প্রিমিয়াম লাগে।"""

    def __init__(self, parent, icon, label, on_click, height=46):
        super().__init__(parent, fg_color=COLOR_SIDEBAR, corner_radius=12, height=height)
        self.pack_propagate(False)

        self.label_text = label
        self._on_click = on_click
        self._active = False
        self._anim_id = None
        self._current = COLOR_SIDEBAR

        self.accent = ctk.CTkFrame(self, width=4, corner_radius=2, fg_color=COLOR_SIDEBAR)
        self.accent.place(x=2, rely=0.5, anchor="w", relheight=0.55)

        self.icon_badge = ctk.CTkFrame(self, width=34, height=34, corner_radius=11,
                                        fg_color="#252D51")
        self.icon_badge.place(x=14, rely=0.5, anchor="w")
        self.icon_badge.pack_propagate(False)

        self.icon_lbl = ctk.CTkLabel(self.icon_badge, text=icon, font=("Segoe UI Emoji", 15),
                                      text_color=COLOR_SIDEBAR_TXT)
        self.icon_lbl.place(relx=0.5, rely=0.5, anchor="center")

        self.text_lbl = ctk.CTkLabel(self, text=label, font=("Segoe UI", 14),
                                      text_color=COLOR_SIDEBAR_TXT, anchor="w")
        self.text_lbl.place(x=60, rely=0.5, anchor="w")

        for w in (self, self.icon_badge, self.icon_lbl, self.text_lbl):
            w.bind("<Enter>", self._on_enter)
            w.bind("<Leave>", self._on_leave)
            w.bind("<Button-1>", self._on_press)
            try:
                w.configure(cursor="hand2")
            except Exception:
                pass

    def _animate_to(self, target_hex, steps=6, delay=14, on_done=None):
        if self._anim_id:
            try:
                self.after_cancel(self._anim_id)
            except Exception:
                pass
            self._anim_id = None

        start = self._current

        def step(i):
            t = i / steps
            color = _hex_lerp(start, target_hex, t)
            self.configure(fg_color=color)
            self._current = color
            if i < steps:
                self._anim_id = self.after(delay, lambda: step(i + 1))
            else:
                self._anim_id = None
                if on_done:
                    on_done()

        step(0)

    def _on_enter(self, event=None):
        if self._active:
            return
        self._animate_to(COLOR_SIDEBAR_HOVER)
        self.icon_badge.configure(fg_color="#33396A")

    def _on_leave(self, event=None):
        if self._active:
            return
        self._animate_to(COLOR_SIDEBAR)
        self.icon_badge.configure(fg_color="#252D51")

    def _on_press(self, event=None):
        # ক্লিক করার সাথে সাথেই একটা দ্রুত হালকা ফ্ল্যাশ — দেখতে রেসপন্সিভ ও স্মার্ট লাগে
        self._animate_to("#6367F2", steps=3, delay=12, on_done=self._run_click)

    def _run_click(self):
        if self._on_click:
            self._on_click()

    def set_active(self, is_active):
        self._active = is_active
        if is_active:
            self._animate_to("#4B4FE0", steps=8, delay=14)
            self.accent.configure(fg_color="#FFE9A8")
            self.icon_badge.configure(fg_color="#5B5FE9")
            self.text_lbl.configure(font=("Segoe UI", 14, "bold"), text_color="#FFFFFF")
            self.icon_lbl.configure(text_color="#FFFFFF")
        else:
            self._animate_to(COLOR_SIDEBAR, steps=8, delay=14)
            self.accent.configure(fg_color=COLOR_SIDEBAR)
            self.icon_badge.configure(fg_color="#252D51")
            self.text_lbl.configure(font=("Segoe UI", 14), text_color=COLOR_SIDEBAR_TXT)
            self.icon_lbl.configure(text_color=COLOR_SIDEBAR_TXT)


class Dashboard(ctk.CTk):

    def __init__(self):
        super().__init__()

        self.title("School Management System")
        self.geometry("1400x800")
        self.configure(fg_color=COLOR_BG)

        try:
            self.state("zoomed")
        except Exception:
            pass

        # ================= Top Bar =================

        self.topbar = ctk.CTkFrame(self, height=64, fg_color=COLOR_TOPBAR, corner_radius=0)
        self.topbar.pack(fill="x")
        self.topbar.pack_propagate(False)

        # ----- Logo (always create a holder; updated live via refresh_home) -----
        self.logo_holder = ctk.CTkFrame(self.topbar, width=48, height=48,
                                         corner_radius=24, fg_color="#FFFFFF")
        self.logo_holder.pack(side="left", padx=(20, 10), pady=8)
        self.logo_holder.pack_propagate(False)

        self.logo_label = ctk.CTkLabel(self.logo_holder, text="🏫",
                                        font=("Segoe UI Emoji", 20), text_color=COLOR_TOPBAR)
        self.logo_label.place(relx=0.5, rely=0.5, anchor="center")
        self.logo_image = None

        self.institute_label = ctk.CTkLabel(
            self.topbar,
            text="",
            font=("Segoe UI", 22, "bold"),
            text_color=COLOR_TOPBAR_TXT
        )
        self.institute_label.pack(side="left", padx=10)

        self.search = ctk.CTkEntry(
            self.topbar,
            width=260,
            height=36,
            corner_radius=18,
            placeholder_text="🔍  Search...",
            fg_color="#5B5FE9",
            border_width=0,
            text_color="#FFFFFF",
            placeholder_text_color="#D8D9FA"
        )
        self.search.pack(side="left", padx=30)

        now = datetime.now().strftime("%d-%m-%Y  %I:%M %p")

        ctk.CTkLabel(
            self.topbar,
            text=now,
            font=("Segoe UI", 13, "bold"),
            text_color="#E7E9FF"
        ).pack(side="right", padx=20)

        ctk.CTkButton(
            self.topbar, text="Logout", width=95, height=34, corner_radius=17,
            fg_color="#FF5C6C", hover_color="#E14856", text_color="#FFFFFF"
        ).pack(side="right", padx=5, pady=10)

        ctk.CTkButton(
            self.topbar, text="🏠 Home", width=95, height=34, corner_radius=17,
            fg_color="#5B5FE9", hover_color="#4347C9", text_color="#FFFFFF",
            command=lambda: self.show_home()
        ).pack(side="right", padx=5, pady=10)

        # ================= Marquee (scrolling notice ticker) =================

        self.marquee = MarqueeBar(self)
        self.marquee.pack(fill="x")

        # ================= Main Frame =================

        self.main = ctk.CTkFrame(self, fg_color=COLOR_BG, corner_radius=0)
        self.main.pack(fill="both", expand=True)

        # ================= Sidebar =================

        self.sidebar = ctk.CTkFrame(self.main, width=230, corner_radius=0, fg_color=COLOR_SIDEBAR)
        self.sidebar.pack(side="left", fill="y")
        self.sidebar.pack_propagate(False)

        ctk.CTkLabel(
            self.sidebar,
            text="MENU",
            font=("Segoe UI", 18, "bold"),
            text_color="#8890C7"
        ).pack(pady=(25, 15))

        self.menu_buttons = {}

        menus = [
            ("🏠", "Dashboard", self.show_home),
            ("🎓", "Students", self.show_students),
            ("👨‍🏫", "Teachers", self.show_teachers),
            ("📅", "Attendance", None),
            ("📊", "Results", self.show_results),
            ("💰", "Fees", None),
            ("📖", "Reports", None),
            ("⚙", "Settings", self.show_settings),
        ]

        for icon, label, command in menus:
            btn = SidebarMenuButton(
                self.sidebar, icon, label,
                on_click=(lambda c=command, b=label: self.handle_menu(c, b)) if command
                        else (lambda m=label: self.not_ready(m))
            )
            btn.pack(pady=4, padx=15, fill="x")
            self.menu_buttons[label] = btn

        # ================= Content Area (container for pages) =================

        self.content_container = ctk.CTkFrame(self.main, fg_color=COLOR_BG)
        self.content_container.pack(side="left", fill="both", expand=True, padx=15, pady=15)

        self.pages = {}

        self.home_page = self.build_home_page(self.content_container)
        self.pages["home"] = self.home_page

        self.students_page = StudentsPage(self.content_container)
        self.pages["students"] = self.students_page

        self.teachers_page = TeachersPage(self.content_container)
        self.pages["teachers"] = self.teachers_page

        self.results_page = ResultsPage(self.content_container)
        self.pages["results"] = self.results_page

        # settings page যেকোনো Save/Notice পরিবর্তনের পর refresh_home()
        # কল করার জন্য কলব্যাক পাঠানো হচ্ছে, যাতে Dashboard রিস্টার্ট ছাড়াই আপডেট হয়
        self.settings_page = SettingsPage(self.content_container, on_update=self.refresh_home)
        self.pages["settings"] = self.settings_page

        self.show_home()

        # প্রথমবার লোড হওয়ার সময় institute name/logo/notice সব রিফ্রেশ করা হচ্ছে
        self.refresh_home()

    # ================= Page Switching =================

    def handle_menu(self, command, label):
        self.highlight_menu(label)
        if command:
            command()

    def highlight_menu(self, active_label):
        for label, btn in self.menu_buttons.items():
            btn.set_active(label == active_label)

    def show_page(self, name):
        for page in self.pages.values():
            page.pack_forget()
        self.pages[name].pack(fill="both", expand=True)

    def show_home(self):
        self.show_page("home")
        self.highlight_menu("Dashboard")

    def show_students(self):
        self.show_page("students")
        self.highlight_menu("Students")

    def show_teachers(self):
        self.show_page("teachers")
        self.teachers_page.load_teachers()
        self.highlight_menu("Teachers")

    def show_results(self):
        self.show_page("results")
        self.highlight_menu("Results")

    def show_settings(self):
        self.show_page("settings")
        self.highlight_menu("Settings")

    def not_ready(self, menu_name):
        self.highlight_menu(menu_name)
        print(f"{menu_name} - এখনো তৈরি হয়নি")

    # ================= Live Refresh (called after Settings save/notice change) =================

    def refresh_home(self):
        """Settings থেকে institute name/address/logo/notice পরিবর্তন হলে
        Dashboard রিস্টার্ট ছাড়াই এই মেথড কল করে সব জায়গায় আপডেট দেখানো হয়।"""
        self.update_topbar_branding()
        self.update_marquee()
        self.update_slideshow()
        self.update_welcome_panel()
        self.update_notice_board()

    def update_topbar_branding(self):
        institute_name = sh.get_setting("institute_name")
        self.institute_label.configure(text=institute_name or "School Management System")

        logo_path = sh.get_setting("logo_path") or os.path.join("assets", "logo.png")
        if logo_path and os.path.exists(logo_path):
            try:
                img = Image.open(logo_path)
                self.logo_image = ctk.CTkImage(light_image=img, size=(40, 40))
                self.logo_label.configure(image=self.logo_image, text="")
            except Exception:
                pass

    def update_marquee(self):
        notices = sh.get_notices()
        texts = [message for (_id, message, _created_at) in notices]
        if texts:
            combined = "     ★     ".join(texts)
        else:
            combined = "Welcome to School Management System"
        self.marquee.set_text(f"📢   {combined}")

    def update_slideshow(self):
        if not hasattr(self, "slideshow"):
            return
        slides = sh.get_slides()
        paths = [path for (_id, path) in slides if path and os.path.exists(path)]
        self.slideshow.set_images(paths)

    def update_welcome_panel(self):
        if hasattr(self, "welcome_address_label"):
            address = sh.get_setting("institute_address")
            self.welcome_address_label.configure(
                text=address or "Python School Management System"
            )

    def update_notice_board(self):
        if not hasattr(self, "notice_box"):
            return

        notices = sh.get_notices()

        self.notice_box.configure(state="normal")
        self.notice_box.delete("1.0", "end")

        if notices:
            lines = [f"✔  {message}" for (_id, message, _created_at) in notices]
            content = "\n\n".join(lines)
        else:
            content = "কোনো নোটিশ যোগ করা হয়নি।\nSettings > Notice Board থেকে যোগ করুন।"

        self.notice_box.insert("1.0", content)
        self.notice_box.configure(state="disabled")

    # ================= Home Page Builder =================

    def build_home_page(self, parent):
        home = ctk.CTkScrollableFrame(parent, fg_color="transparent")

        ctk.CTkLabel(
            home,
            text="Dashboard",
            font=("Segoe UI", 30, "bold"),
            text_color="#1B2340"
        ).pack(pady=(5, 20), anchor="w", padx=10)

        # ================= Statistics Cards =================

        card_frame = ctk.CTkFrame(home, fg_color="transparent")
        card_frame.pack(pady=10, padx=10, fill="x")

        for i in range(4):
            card_frame.grid_columnconfigure(i, weight=1)

        cards = [
            ("🏫", "Institute ID", "15424"),
            ("📆", "Academic Year", "2026"),
            ("🎓", "Students", "450"),
            ("👨‍🏫", "Teachers", "32")
        ]

        for i, (icon, title, value) in enumerate(cards):
            color = CARD_COLORS[i % len(CARD_COLORS)]
            card = ctk.CTkFrame(card_frame, height=110, corner_radius=16, fg_color=color)
            card.grid(row=0, column=i, padx=10, pady=5, sticky="ew")
            card.grid_propagate(False)

            ctk.CTkLabel(card, text=icon, font=("Segoe UI Emoji", 24),
                         text_color="#FFFFFF").pack(pady=(12, 0))
            ctk.CTkLabel(card, text=title, font=("Segoe UI", 14, "bold"),
                         text_color="#EAF6F3").pack(pady=(2, 2))
            ctk.CTkLabel(card, text=value, font=("Segoe UI", 26, "bold"),
                         text_color="#FFFFFF").pack()

        # ================= Dashboard মাঝখানের Slideshow (Settings থেকে আপলোডকৃত ছবি) =================

        self.slideshow = SlideShow(home, height=440)
        self.slideshow.pack(fill="x", padx=0, pady=(10, 22))

        # ================= Welcome Panel =================

        welcome = ctk.CTkFrame(home, fg_color="#1B2340", corner_radius=16)
        welcome.pack(fill="x", padx=10, pady=20)

        ctk.CTkLabel(
            welcome,
            text="Welcome Administrator 👋",
            font=("Segoe UI", 26, "bold"),
            text_color="#FFFFFF"
        ).pack(pady=(22, 8))

        self.welcome_address_label = ctk.CTkLabel(
            welcome,
            text="",
            font=("Segoe UI", 16),
            text_color="#B9C0E8"
        )
        self.welcome_address_label.pack(pady=(0, 22))

        # ================= Bottom Section =================

        bottom_frame = ctk.CTkFrame(home, fg_color="transparent")
        bottom_frame.pack(fill="both", expand=True, padx=10, pady=10)
        bottom_frame.grid_columnconfigure(0, weight=3)
        bottom_frame.grid_columnconfigure(1, weight=1)

        # ================= Notice Board (live, from Settings) =================

        notice_frame = ctk.CTkFrame(bottom_frame, corner_radius=16, fg_color=COLOR_CARD_BG,
                                     border_width=1, border_color="#E4E7F5")
        notice_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 10))

        notice_header = ctk.CTkFrame(notice_frame, fg_color="transparent")
        notice_header.pack(fill="x", padx=15, pady=(18, 10))

        ctk.CTkLabel(
            notice_header,
            text="📢  Office Notice",
            font=("Segoe UI", 20, "bold"),
            text_color="#1B2340"
        ).pack(side="left")

        ctk.CTkButton(
            notice_header, text="⚙ Manage", width=100, height=28, corner_radius=14,
            fg_color="#EEF0FB", hover_color="#DDE1F7", text_color="#4B4FE0",
            command=self.show_settings
        ).pack(side="right")

        self.notice_box = ctk.CTkTextbox(
            notice_frame, height=260, corner_radius=10,
            fg_color="#F7F8FD", text_color="#2B2F45",
            font=("Segoe UI", 13)
        )
        self.notice_box.pack(fill="both", expand=True, padx=15, pady=(0, 18))
        self.notice_box.configure(state="disabled")

        # ================= Admin Profile =================

        profile = ctk.CTkFrame(bottom_frame, corner_radius=16, fg_color=COLOR_CARD_BG,
                                border_width=1, border_color="#E4E7F5")
        profile.grid(row=0, column=1, sticky="nsew")

        admin_path = os.path.join("assets", "admin.png")

        if os.path.exists(admin_path):
            self.admin_image = ctk.CTkImage(
                light_image=Image.open(admin_path),
                size=(110, 110)
            )
            photo_holder = ctk.CTkFrame(profile, width=118, height=118, corner_radius=59, fg_color="#EEF0FB")
            photo_holder.pack(pady=(25, 12))
            photo_holder.pack_propagate(False)
            ctk.CTkLabel(photo_holder, image=self.admin_image, text="").place(relx=0.5, rely=0.5, anchor="center")

        ctk.CTkLabel(profile, text="Administrator", font=("Segoe UI", 20, "bold"),
                     text_color="#1B2340").pack()
        ctk.CTkLabel(profile, text="Role : Admin", font=("Segoe UI", 14),
                     text_color="#555B7A").pack(pady=(10, 2))
        ctk.CTkLabel(profile, text="Phone : 017XXXXXXXX", font=("Segoe UI", 14),
                     text_color="#555B7A").pack(pady=2)

        status_badge = ctk.CTkFrame(profile, corner_radius=12, fg_color="#E4FBEE", height=32)
        status_badge.pack(pady=18)
        ctk.CTkLabel(status_badge, text="🟢  Online", font=("Segoe UI", 13, "bold"),
                     text_color="#1D9A57").pack(padx=16, pady=4)

        return home


if __name__ == "__main__":
    app = Dashboard()
    app.mainloop()