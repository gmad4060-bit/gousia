"""
settings_helper.py
====================
প্রতিষ্ঠানের তথ্য (Institute Name, Address, Web Address, Logo, Signature)
সংরক্ষণ ও রিড করার জন্য কমন হেল্পার মডিউল।

এই মডিউলটা school.db এর মধ্যে একটা 'settings' টেবিল তৈরি করে এবং
key-value আকারে ডাটা রাখে। dashboard.py, student.py, result.py --
যেকোনো ফাইল থেকে এই ফাংশনগুলো ব্যবহার করে প্রতিষ্ঠানের তথ্য পড়া/লেখা যাবে।
"""

import sqlite3
import os
import shutil
import time

DB_NAME = "school.db"

# অ্যাসেট (লোগো/সিগনেচার) রাখার ফোল্ডার
ASSETS_DIR = "assets"
LOGO_FILENAME = "logo.png"
SIGNATURE_FILENAME = "signature.png"

# Dashboard-এর মাঝখানের Slideshow-এর ছবি রাখার ফোল্ডার (সর্বোচ্চ ৫টি)
SLIDES_DIR = os.path.join(ASSETS_DIR, "slides")
MAX_SLIDES = 5

# ডিফল্ট মান (এখনো কিছু সেট না করা থাকলে এগুলো দেখাবে)
DEFAULT_SETTINGS = {
    "institute_name": "GOUSIA MONIRIA AHAMADIA ALIM MADRASAH",
    "institute_address": "Vill:-West Dhalai, Post:-Katirhat, Hathazari, Chattogram.",
    "web_address": "",
    "logo_path": "",
    "signature_path": "",
}

# নোটিশ বোর্ডে প্রথমবার কিছু না থাকলে এই ডিফল্ট নোটিশগুলো দেখানো হবে
DEFAULT_NOTICES = [
    "Monthly Exam starts from 10 August.",
    "Monthly Fees Collection is Running.",
    "Student Attendance is Mandatory.",
    "Teachers Meeting: Friday 3:00 PM",
    "Result Publish: 25 August",
]


def init_settings_db():
    """settings টেবিল না থাকলে তৈরি করে।"""
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS settings (
            key TEXT PRIMARY KEY,
            value TEXT
        )
        """
    )
    conn.commit()
    conn.close()


def get_setting(key, default=None):
    """একটা নির্দিষ্ট সেটিং এর মান রিটার্ন করে। খালি/না-থাকলে ডিফল্ট মান দেয়।"""
    init_settings_db()
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("SELECT value FROM settings WHERE key = ?", (key,))
    row = cur.fetchone()
    conn.close()

    if row and row[0]:
        return row[0]

    if default is not None:
        return default

    return DEFAULT_SETTINGS.get(key, "")


def get_all_settings():
    """সব সেটিং একসাথে dict আকারে রিটার্ন করে।"""
    return {key: get_setting(key) for key in DEFAULT_SETTINGS}


def set_setting(key, value):
    """একটা সেটিং সেভ/আপডেট করে।"""
    init_settings_db()
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute(
        """
        INSERT INTO settings (key, value) VALUES (?, ?)
        ON CONFLICT(key) DO UPDATE SET value = excluded.value
        """,
        (key, value),
    )
    conn.commit()
    conn.close()


def set_settings(data: dict):
    """একাধিক সেটিং একসাথে সেভ করে। data = {key: value, ...}"""
    for key, value in data.items():
        set_setting(key, value)


def save_image_asset(source_path, kind="logo"):
    """
    ব্যবহারকারীর সিলেক্ট করা ছবি (Logo/Signature) assets/ ফোল্ডারে কপি করে
    এবং সেই পাথটা রিটার্ন করে। kind = 'logo' অথবা 'signature'
    """
    if not source_path or not os.path.exists(source_path):
        return None

    os.makedirs(ASSETS_DIR, exist_ok=True)

    filename = LOGO_FILENAME if kind == "logo" else SIGNATURE_FILENAME
    dest_path = os.path.join(ASSETS_DIR, filename)

    try:
        from PIL import Image
        img = Image.open(source_path)
        if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
            img = img.convert("RGBA")
        else:
            img = img.convert("RGB")
        img.save(dest_path)
    except Exception:
        # PIL দিয়ে না হলে সরাসরি ফাইল কপি করে ফেলব (fallback)
        ext = os.path.splitext(source_path)[1] or ".png"
        dest_path = os.path.join(ASSETS_DIR, f"{kind}{ext}")
        shutil.copyfile(source_path, dest_path)

    key = "logo_path" if kind == "logo" else "signature_path"
    set_setting(key, dest_path)
    return dest_path


# =====================================================================
# Notice Board — dashboard-এর নোটিশ বোর্ড এখান থেকে ডাটা পড়ে/লেখে
# =====================================================================

def init_notices_db():
    """notices টেবিল না থাকলে তৈরি করে এবং প্রথমবার হলে ডিফল্ট নোটিশ যোগ করে।"""
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS notices (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            message TEXT NOT NULL,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
        """
    )
    cur.execute("SELECT COUNT(*) FROM notices")
    count = cur.fetchone()[0]
    if count == 0:
        for msg in DEFAULT_NOTICES:
            cur.execute("INSERT INTO notices (message) VALUES (?)", (msg,))
    conn.commit()
    conn.close()


def get_notices():
    """সব নোটিশ (নতুন থেকে পুরনো) [(id, message, created_at), ...] আকারে রিটার্ন করে।"""
    init_notices_db()
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("SELECT id, message, created_at FROM notices ORDER BY id DESC")
    rows = cur.fetchall()
    conn.close()
    return rows


def add_notice(message):
    """নতুন একটা নোটিশ যোগ করে।"""
    if not message or not message.strip():
        return
    init_notices_db()
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("INSERT INTO notices (message) VALUES (?)", (message.strip(),))
    conn.commit()
    conn.close()


def delete_notice(notice_id):
    """নির্দিষ্ট id এর নোটিশ ডিলিট করে।"""
    init_notices_db()
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("DELETE FROM notices WHERE id = ?", (notice_id,))
    conn.commit()
    conn.close()


# =====================================================================
# Dashboard Slideshow — মাঝখানের স্লাইডের ছবি (সর্বোচ্চ ৫টি) এখান থেকে পড়া/লেখা হয়
# =====================================================================

def init_slides_db():
    """slides টেবিল না থাকলে তৈরি করে।"""
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS slides (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            path TEXT NOT NULL,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
        """
    )
    conn.commit()
    conn.close()


def get_slides():
    """সব স্লাইড ছবি (পুরনো থেকে নতুন ক্রমে) [(id, path), ...] আকারে রিটার্ন করে।"""
    init_slides_db()
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("SELECT id, path FROM slides ORDER BY id ASC")
    rows = cur.fetchall()
    conn.close()
    return rows


def add_slide(source_path):
    """
    নতুন একটা Slide ছবি assets/slides/ ফোল্ডারে কপি করে যোগ করে।
    সর্বোচ্চ MAX_SLIDES (৫) টা পর্যন্ত রাখা যাবে।
    সফল হলে True, আগে থেকেই ৫টা থাকলে False রিটার্ন করে।
    """
    if not source_path or not os.path.exists(source_path):
        return False

    init_slides_db()

    if len(get_slides()) >= MAX_SLIDES:
        return False

    os.makedirs(SLIDES_DIR, exist_ok=True)

    ext = os.path.splitext(source_path)[1] or ".png"
    unique_name = f"slide_{int(time.time() * 1000)}{ext}"
    dest_path = os.path.join(SLIDES_DIR, unique_name)

    try:
        from PIL import Image
        img = Image.open(source_path)
        if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
            img = img.convert("RGBA")
        else:
            img = img.convert("RGB")
        img.save(dest_path)
    except Exception:
        shutil.copyfile(source_path, dest_path)

    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("INSERT INTO slides (path) VALUES (?)", (dest_path,))
    conn.commit()
    conn.close()
    return True


def delete_slide(slide_id):
    """নির্দিষ্ট id এর Slide ছবি ডাটাবেজ ও ডিস্ক থেকে ডিলিট করে।"""
    init_slides_db()
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("SELECT path FROM slides WHERE id = ?", (slide_id,))
    row = cur.fetchone()

    cur.execute("DELETE FROM slides WHERE id = ?", (slide_id,))
    conn.commit()
    conn.close()

    if row:
        path = row[0]
        if path and os.path.exists(path):
            try:
                os.remove(path)
            except Exception:
                pass