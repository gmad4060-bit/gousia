import customtkinter as ctk
from tkinter import messagebox, filedialog
import os

from PIL import Image

import settings_helper as sh


class SettingsPage(ctk.CTkFrame):
    """
    প্রতিষ্ঠানের তথ্য সেট/আপডেট করার পেজ:
      - Institute Name
      - Institute Address
      - Web Address
      - Logo Update
      - Signature Update
    """

    def __init__(self, parent, on_update=None):
        super().__init__(parent, fg_color="transparent")

        # on_update: settings সেভ/নোটিশ পরিবর্তনের পর Dashboard কে জানাতে
        # ব্যবহৃত কলব্যাক (Dashboard.refresh_home)। এটা থাকলে Dashboard
        # রিস্টার্ট ছাড়াই সাথে সাথে আপডেট হয়ে যাবে।
        self.on_update = on_update

        self.selected_logo_path = None
        self.selected_signature_path = None

        ctk.CTkLabel(
            self,
            text="⚙ Settings",
            font=("Arial", 26, "bold")
        ).pack(pady=(10, 20), anchor="w", padx=20)

        # স্ক্রল করা যায় এমন কন্টেইনার (ছোট স্ক্রিনেও সব ফিল্ড দেখা যাবে)
        scroll = ctk.CTkScrollableFrame(self, fg_color="transparent")
        scroll.pack(fill="both", expand=True, padx=20, pady=(0, 20))

        # ================= Institute Info Card =================

        info_card = ctk.CTkFrame(scroll, corner_radius=12)
        info_card.pack(fill="x", pady=(0, 20))

        ctk.CTkLabel(
            info_card,
            text="Institute Information",
            font=("Arial", 20, "bold")
        ).pack(anchor="w", padx=20, pady=(18, 10))

        # Institute Name
        ctk.CTkLabel(info_card, text="Institute Name", font=("Arial", 14)).pack(
            anchor="w", padx=20, pady=(5, 0)
        )
        self.name_entry = ctk.CTkEntry(
            info_card, placeholder_text="e.g. ABC High School", height=38
        )
        self.name_entry.pack(fill="x", padx=20, pady=(2, 12))

        # Institute Address
        ctk.CTkLabel(info_card, text="Institute Address", font=("Arial", 14)).pack(
            anchor="w", padx=20, pady=(5, 0)
        )
        self.address_box = ctk.CTkTextbox(info_card, height=70)
        self.address_box.pack(fill="x", padx=20, pady=(2, 12))

        # Web Address
        ctk.CTkLabel(info_card, text="Web Address", font=("Arial", 14)).pack(
            anchor="w", padx=20, pady=(5, 0)
        )
        self.web_entry = ctk.CTkEntry(
            info_card, placeholder_text="e.g. www.example.edu.bd", height=38
        )
        self.web_entry.pack(fill="x", padx=20, pady=(2, 18))

        # ================= Logo & Signature Card =================

        media_card = ctk.CTkFrame(scroll, corner_radius=12)
        media_card.pack(fill="x", pady=(0, 20))

        ctk.CTkLabel(
            media_card,
            text="Logo & Signature",
            font=("Arial", 20, "bold")
        ).pack(anchor="w", padx=20, pady=(18, 10))

        media_row = ctk.CTkFrame(media_card, fg_color="transparent")
        media_row.pack(fill="x", padx=20, pady=(0, 18))
        media_row.grid_columnconfigure(0, weight=1)
        media_row.grid_columnconfigure(1, weight=1)

        # ----- Logo Block -----
        logo_block = ctk.CTkFrame(media_row, corner_radius=10)
        logo_block.grid(row=0, column=0, sticky="nsew", padx=(0, 10))

        ctk.CTkLabel(logo_block, text="Institute Logo", font=("Arial", 15, "bold")).pack(
            pady=(15, 8)
        )

        self.logo_preview_label = ctk.CTkLabel(
            logo_block, text="No Logo", width=140, height=140,
            fg_color=("gray85", "gray20"), corner_radius=8
        )
        self.logo_preview_label.pack(pady=5)

        ctk.CTkButton(
            logo_block, text="📁 Choose Logo", command=self.choose_logo, width=160
        ).pack(pady=(10, 15))

        # ----- Signature Block -----
        sig_block = ctk.CTkFrame(media_row, corner_radius=10)
        sig_block.grid(row=0, column=1, sticky="nsew", padx=(10, 0))

        ctk.CTkLabel(sig_block, text="Signature", font=("Arial", 15, "bold")).pack(
            pady=(15, 8)
        )

        self.sig_preview_label = ctk.CTkLabel(
            sig_block, text="No Signature", width=140, height=140,
            fg_color=("gray85", "gray20"), corner_radius=8
        )
        self.sig_preview_label.pack(pady=5)

        ctk.CTkButton(
            sig_block, text="📁 Choose Signature", command=self.choose_signature, width=160
        ).pack(pady=(10, 15))

        # ================= Notice Board Card =================

        notice_card = ctk.CTkFrame(scroll, corner_radius=12)
        notice_card.pack(fill="x", pady=(0, 20))

        ctk.CTkLabel(
            notice_card,
            text="📢 Notice Board",
            font=("Arial", 20, "bold")
        ).pack(anchor="w", padx=20, pady=(18, 10))

        add_row = ctk.CTkFrame(notice_card, fg_color="transparent")
        add_row.pack(fill="x", padx=20, pady=(0, 12))

        self.notice_entry = ctk.CTkEntry(
            add_row, placeholder_text="নতুন নোটিশ লিখুন...", height=38
        )
        self.notice_entry.pack(side="left", fill="x", expand=True, padx=(0, 10))
        self.notice_entry.bind("<Return>", lambda e: self.add_notice())

        ctk.CTkButton(
            add_row, text="➕ যোগ করুন", width=130, height=38,
            command=self.add_notice
        ).pack(side="left")

        self.notice_list_frame = ctk.CTkFrame(notice_card, fg_color="transparent")
        self.notice_list_frame.pack(fill="x", padx=20, pady=(0, 18))

        self.refresh_notice_list()

        # ================= Slide Images Card (Dashboard middle slideshow) =================

        slide_card = ctk.CTkFrame(scroll, corner_radius=12)
        slide_card.pack(fill="x", pady=(0, 20))

        slide_header = ctk.CTkFrame(slide_card, fg_color="transparent")
        slide_header.pack(fill="x", padx=20, pady=(18, 10))

        ctk.CTkLabel(
            slide_header,
            text="🖼 Dashboard Slide Images",
            font=("Arial", 20, "bold")
        ).pack(side="left")

        self.slide_count_label = ctk.CTkLabel(
            slide_header, text="", font=("Arial", 13), text_color="gray"
        )
        self.slide_count_label.pack(side="left", padx=12)

        self.add_slide_btn = ctk.CTkButton(
            slide_header, text="📁 Add Slide Image", command=self.choose_slide_image
        )
        self.add_slide_btn.pack(side="right")

        ctk.CTkLabel(
            slide_card,
            text="Dashboard-এর মাঝখানে অটো-স্লাইড হওয়া ছবি (সর্বোচ্চ ৫টি)",
            font=("Arial", 13), text_color="gray"
        ).pack(anchor="w", padx=20, pady=(0, 10))

        self.slide_grid_frame = ctk.CTkFrame(slide_card, fg_color="transparent")
        self.slide_grid_frame.pack(fill="x", padx=20, pady=(0, 18))

        self.refresh_slide_list()

        # ================= Save Button =================

        save_row = ctk.CTkFrame(scroll, fg_color="transparent")
        save_row.pack(fill="x", pady=(0, 10))

        self.save_btn = ctk.CTkButton(
            save_row,
            text="💾 Save Settings",
            command=self.save_settings,
            height=44,
            width=200,
            font=("Arial", 15, "bold"),
            fg_color="#27ae60",
            hover_color="#1e8449",
        )
        self.save_btn.pack(anchor="w")

        # শেষে বর্তমানে সেভ করা ডাটা ফর্মে লোড করা হচ্ছে
        self.load_settings()

    # ================= Load existing settings =================

    def load_settings(self):
        data = sh.get_all_settings()

        self.name_entry.delete(0, "end")
        self.name_entry.insert(0, data.get("institute_name", ""))

        self.address_box.delete("1.0", "end")
        self.address_box.insert("1.0", data.get("institute_address", ""))

        self.web_entry.delete(0, "end")
        self.web_entry.insert(0, data.get("web_address", ""))

        logo_path = data.get("logo_path", "")
        if logo_path and os.path.exists(logo_path):
            self.show_preview(self.logo_preview_label, logo_path)

        sig_path = data.get("signature_path", "")
        if sig_path and os.path.exists(sig_path):
            self.show_preview(self.sig_preview_label, sig_path)

    # ================= Preview helper =================

    def show_preview(self, label_widget, image_path):
        try:
            img = Image.open(image_path)
            img.thumbnail((140, 140))
            ctk_img = ctk.CTkImage(light_image=img, dark_image=img, size=img.size)
            label_widget.configure(image=ctk_img, text="")
            label_widget.image = ctk_img  # রেফারেন্স ধরে রাখা হচ্ছে যাতে গার্বেজ কালেক্ট না হয়
        except Exception:
            label_widget.configure(text="Preview Error", image=None)

    # ================= Notice Board =================

    def refresh_notice_list(self):
        for widget in self.notice_list_frame.winfo_children():
            widget.destroy()

        notices = sh.get_notices()

        if not notices:
            ctk.CTkLabel(
                self.notice_list_frame,
                text="কোনো নোটিশ যোগ করা হয়নি।",
                font=("Arial", 13),
                text_color="gray"
            ).pack(anchor="w", pady=6)
            return

        for notice_id, message, created_at in notices:
            row = ctk.CTkFrame(self.notice_list_frame, corner_radius=8,
                                fg_color=("gray90", "gray20"))
            row.pack(fill="x", pady=4)

            ctk.CTkLabel(
                row, text=message, font=("Arial", 13),
                anchor="w", justify="left", wraplength=650
            ).pack(side="left", fill="x", expand=True, padx=12, pady=10)

            ctk.CTkButton(
                row, text="✖", width=32, height=28, corner_radius=14,
                fg_color="#e74c3c", hover_color="#c0392b",
                command=lambda nid=notice_id: self.delete_notice(nid)
            ).pack(side="right", padx=10)

    def add_notice(self):
        message = self.notice_entry.get().strip()
        if not message:
            return

        sh.add_notice(message)
        self.notice_entry.delete(0, "end")
        self.refresh_notice_list()

        if self.on_update:
            self.on_update()

    def delete_notice(self, notice_id):
        sh.delete_notice(notice_id)
        self.refresh_notice_list()

        if self.on_update:
            self.on_update()

    # ================= Slide Images (Dashboard middle slideshow) =================

    def refresh_slide_list(self):
        for widget in self.slide_grid_frame.winfo_children():
            widget.destroy()

        slides = sh.get_slides()
        self.slide_count_label.configure(text=f"({len(slides)}/5 আপলোড করা হয়েছে)")

        if len(slides) >= 5:
            self.add_slide_btn.configure(state="disabled", text="সর্বোচ্চ ৫টি হয়ে গেছে")
        else:
            self.add_slide_btn.configure(state="normal", text="📁 Add Slide Image")

        if not slides:
            ctk.CTkLabel(
                self.slide_grid_frame,
                text="কোনো Slide ছবি যোগ করা হয়নি।",
                font=("Arial", 13), text_color="gray"
            ).grid(row=0, column=0, sticky="w", pady=6)
            return

        for i, (slide_id, path) in enumerate(slides):
            col = ctk.CTkFrame(self.slide_grid_frame, corner_radius=10,
                                fg_color=("gray92", "gray20"))
            col.grid(row=0, column=i, padx=8, pady=5)

            try:
                img = Image.open(path)
                img.thumbnail((130, 90))
                ctk_img = ctk.CTkImage(light_image=img, dark_image=img, size=img.size)
                thumb = ctk.CTkLabel(col, image=ctk_img, text="")
                thumb.image = ctk_img
                thumb.pack(padx=10, pady=(10, 6))
            except Exception:
                ctk.CTkLabel(
                    col, text="Preview\nError", width=130, height=90
                ).pack(padx=10, pady=(10, 6))

            ctk.CTkButton(
                col, text="✖ Remove", width=110, height=26,
                fg_color="#e74c3c", hover_color="#c0392b",
                command=lambda sid=slide_id: self.delete_slide(sid)
            ).pack(pady=(0, 10))

    def choose_slide_image(self):
        file_path = filedialog.askopenfilename(
            title="Select Slide Image",
            filetypes=[("Image Files", "*.png *.jpg *.jpeg *.bmp *.gif")]
        )
        if not file_path:
            return

        added = sh.add_slide(file_path)
        if not added:
            messagebox.showwarning(
                "সীমা শেষ", "সর্বোচ্চ ৫টি Slide ছবি যোগ করা যাবে। নতুন একটা যোগ করতে আগে একটা Remove করুন।"
            )
            return

        self.refresh_slide_list()
        if self.on_update:
            self.on_update()

    def delete_slide(self, slide_id):
        sh.delete_slide(slide_id)
        self.refresh_slide_list()
        if self.on_update:
            self.on_update()

    # ================= Choose Logo / Signature =================

    def choose_logo(self):
        file_path = filedialog.askopenfilename(
            title="Select Institute Logo",
            filetypes=[("Image Files", "*.png *.jpg *.jpeg *.bmp *.gif")]
        )
        if not file_path:
            return

        self.selected_logo_path = file_path
        self.show_preview(self.logo_preview_label, file_path)

    def choose_signature(self):
        file_path = filedialog.askopenfilename(
            title="Select Signature Image",
            filetypes=[("Image Files", "*.png *.jpg *.jpeg *.bmp *.gif")]
        )
        if not file_path:
            return

        self.selected_signature_path = file_path
        self.show_preview(self.sig_preview_label, file_path)

    # ================= Save =================

    def save_settings(self):
        name = self.name_entry.get().strip()
        address = self.address_box.get("1.0", "end").strip()
        web = self.web_entry.get().strip()

        if not name:
            messagebox.showwarning("Required", "Institute Name খালি রাখা যাবে না।")
            return

        sh.set_settings({
            "institute_name": name,
            "institute_address": address,
            "web_address": web,
        })

        # নতুন লোগো/সিগনেচার সিলেক্ট করা থাকলে assets/ ফোল্ডারে সেভ করা হচ্ছে
        if self.selected_logo_path:
            sh.save_image_asset(self.selected_logo_path, kind="logo")
            self.selected_logo_path = None

        if self.selected_signature_path:
            sh.save_image_asset(self.selected_signature_path, kind="signature")
            self.selected_signature_path = None

        if self.on_update:
            self.on_update()

        messagebox.showinfo(
            "Saved",
            "✅ Settings সফলভাবে সেভ হয়েছে এবং Dashboard-এ সাথে সাথে আপডেট হয়েছে।"
        )