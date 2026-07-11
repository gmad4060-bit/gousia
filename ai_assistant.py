# -*- coding: utf-8 -*-
"""
ai_assistant.py
================
Result Management App-এর জন্য AI (Claude) ভিত্তিক ফিচারসমূহ:

    🥇 AI Result Summary        -> result_summary()
    🥈 AI Subject Analysis      -> subject_analysis()
    🥉 AI Study Recommendation  -> study_recommendation()
    🏅 AI Progress Analysis     -> progress_analysis()
    🎖️ AI Chat Assistant        -> chat_reply()
    🤖 মার্কশিটের অটো বাংলা কমেন্ট -> generate_bangla_comment()

এখন তিনটা AI Provider সাপোর্ট করে -- Anthropic (Claude), OpenAI (GPT), ও Google Gemini (ফ্রি)।
AI Assistant ট্যাবে গিয়ে যেকোনো একটা প্রোভাইডার বেছে নিয়ে সেই প্রোভাইডারের API Key
সেভ করলেই হবে। প্রোভাইডার পরিবর্তন করলে সেভ করা key অনুযায়ী পরের সব AI রিকোয়েস্ট
সেই প্রোভাইডারে যাবে।

বিঃদ্রঃ Anthropic ও OpenAI দুটোই এখন Paid (কোনো স্থায়ী ফ্রি টায়ার নেই)। ফ্রি ব্যবহারের
জন্য Google Gemini প্রোভাইডার সিলেক্ট করুন -- কোনো ক্রেডিট কার্ড ছাড়াই
https://aistudio.google.com/apikey থেকে একটা ফ্রি API Key পাওয়া যায়।

ব্যবহারের আগে করণীয়
-------------------
1) টার্মিনালে ইনস্টল করুন (যেটা ব্যবহার করবেন সেটা, অথবা সবগুলো):
       pip install anthropic
       pip install openai      (OpenAI ও Gemini দুটোর জন্যই এই একই লাইব্রেরি লাগে)
2) অ্যাপের ভেতর থেকেই AI Assistant ট্যাবে গিয়ে Provider সিলেক্ট করে সংশ্লিষ্ট
   API Key সেভ করুন (অথবা ANTHROPIC_API_KEY / OPENAI_API_KEY / GEMINI_API_KEY
   এনভায়রনমেন্ট ভ্যারিয়েবল সেট করুন)।

এই মডিউলটা settings_helper (sh) কে ব্যবহার করে API Key সেভ/লোড করার চেষ্টা করে;
সেটা সম্ভব না হলে (পুরোনো settings_helper-এ set_setting না থাকলে) নিজে থেকেই
ai_settings.json নামে একটা ছোট লোকাল ফাইলে key সেভ করে রাখে -- তাই কোনো অবস্থাতেই
অ্যাপ ভেঙে পড়ে না।
"""

import os
import json
import re
import sqlite3

try:
    import anthropic
    HAS_ANTHROPIC = True
except ImportError:
    HAS_ANTHROPIC = False

try:
    import openai
    HAS_OPENAI = True
except ImportError:
    HAS_OPENAI = False

try:
    import settings_helper as sh
    HAS_SETTINGS_HELPER = True
except ImportError:
    HAS_SETTINGS_HELPER = False

MODEL_ANTHROPIC = "claude-sonnet-5"
MODEL_OPENAI = "gpt-4o-mini"
MODEL_GEMINI = "gemini-flash-latest"  # Google-র auto-updating alias -- মডেল deprecated হলে নিজে থেকেই নতুনটাতে সরে যায়
GEMINI_BASE_URL = "https://generativelanguage.googleapis.com/v1beta/openai/"
DEFAULT_PROVIDER = "anthropic"  # "anthropic" / "openai" / "gemini"
_LOCAL_KEY_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ai_settings.json")

# ================= নিজে থেকেই (Auto) API Key ব্যবহারের জন্য =================
# এখানে নিজের API Key(গুলো) সরাসরি বসিয়ে দিলে UI-তে আর কাউকে key লিখতে হবে না --
# অ্যাপ চালু হওয়ার সাথে সাথেই AI ফিচারগুলো কাজ করবে (Auto-configured)।
# UI থেকে কেউ যদি নিজে একটা key সেভ করে, সেটাকেই বেশি প্রাধান্য দেওয়া হবে -- এটা শুধু
# ফলব্যাক (কোনো key সেভ করা না থাকলে এখান থেকে ব্যবহার হবে)।
#
# ⚠️ সতর্কতা: এই ফাইলটা (ai_assistant.py) যদি অন্য কারও সাথে শেয়ার/কপি করেন
# (যেমন অন্য প্রতিষ্ঠানের কম্পিউটারে), তাহলে এখানে বসানো key-ও তাদের কাছে চলে যাবে --
# তারা চাইলে key-টা দেখে নিয়ে নিজের কাজেও ব্যবহার করতে পারবে, যেটা আপনার বিল/কোটায়
# গিয়ে পড়বে। শুধু নিজের/প্রতিষ্ঠানের একক ব্যবহারের কম্পিউটারে এভাবে key বসানো নিরাপদ।
DEFAULT_KEYS = {
    "anthropic_api_key": "",   # sk-ant-... এখানে বসান
    "openai_api_key": "",      # sk-... এখানে বসান
    "gemini_api_key": "",      # AIza... এখানে বসান (ফ্রি)
}


class AIError(Exception):
    """AI ফিচার ব্যবহার করতে না পারলে (Key নেই / লাইব্রেরি নেই / নেটওয়ার্ক সমস্যা) এই এরর ওঠে।
    মেসেজ বাংলায় থাকে, তাই সরাসরি messagebox-এ দেখানো যায়।"""
    pass


# Copy-paste করার সময় প্রায়ই এই অদৃশ্য/বিশেষ ক্যারেক্টারগুলো key-র সাথে চলে আসে
# (zero-width space, non-breaking space, স্মার্ট quote ইত্যাদি) -- এগুলো থাকলে
# openai লাইব্রেরি HTTP header বানানোর সময় একটা দুর্বোধ্য UnicodeEncodeError দেয়।
_INVISIBLE_CHARS_RE = re.compile(
    "[\u200b\u200c\u200d\u200e\u200f\ufeff\xa0\u2018\u2019\u201c\u201d]"
)


def _sanitize_key(key):
    """Key থেকে অদৃশ্য/স্মার্ট ক্যারেক্টার সরিয়ে, দুই পাশের স্পেস বাদ দিয়ে পরিষ্কার key রিটার্ন করে।"""
    if not key:
        return key
    key = _INVISIBLE_CHARS_RE.sub("", key)
    return key.strip()


def _is_ascii(text):
    try:
        text.encode("ascii")
        return True
    except UnicodeEncodeError:
        return False


# ================= API Key / Provider সংরক্ষণ / লোড =================

def _load_local_data():
    try:
        with open(_LOCAL_KEY_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def _save_local_data(data):
    try:
        existing = _load_local_data()
        existing.update(data)
        with open(_LOCAL_KEY_FILE, "w", encoding="utf-8") as f:
            json.dump(existing, f)
        return True
    except Exception:
        return False


def get_provider():
    """বর্তমানে সিলেক্ট করা AI Provider রিটার্ন করে: "anthropic" অথবা "openai"।"""
    data = _load_local_data()
    provider = data.get("ai_provider")
    if not provider and HAS_SETTINGS_HELPER:
        try:
            provider = sh.get_setting("ai_provider")
        except Exception:
            provider = None
    return provider or DEFAULT_PROVIDER


def save_provider(provider):
    provider = (provider or "").strip().lower()
    if provider not in ("anthropic", "openai", "gemini"):
        return False
    ok_local = _save_local_data({"ai_provider": provider})
    if HAS_SETTINGS_HELPER:
        try:
            sh.set_setting("ai_provider", provider)
        except Exception:
            pass
    return ok_local


def _load_local_key(field="anthropic_api_key"):
    return _load_local_data().get(field)


def _save_local_key(key, field="anthropic_api_key"):
    return _save_local_data({field: key})


def get_api_key(provider=None):
    """অগ্রাধিকার: ai_settings.json (নিশ্চিতভাবে পুরো Key রাখে, কোনো truncation নেই)
    -> settings_helper -> এনভায়রনমেন্ট ভ্যারিয়েবল।
    (আগে settings_helper আগে চেক করা হতো, কিন্তু কিছু পুরনো settings সিস্টেমে টেক্সট
    ফিল্ডের length-limit থাকতে পারে যা লম্বা API Key নীরবে কেটে ফেলতে পারে -- তাই এখন
    লোকাল ফাইলকে প্রাইমারি সোর্স হিসেবে ব্যবহার করা হচ্ছে।)"""
    provider = provider or get_provider()
    field = {"openai": "openai_api_key", "gemini": "gemini_api_key"}.get(provider, "anthropic_api_key")
    env_var = {"openai": "OPENAI_API_KEY", "gemini": "GEMINI_API_KEY"}.get(provider, "ANTHROPIC_API_KEY")

    key = _load_local_key(field)
    if not key and HAS_SETTINGS_HELPER:
        try:
            key = sh.get_setting(field)
        except Exception:
            key = None
    if not key:
        key = os.environ.get(env_var)
    if not key:
        key = DEFAULT_KEYS.get(field) or None
    return _sanitize_key(key) or None


def save_api_key(key, provider=None):
    """API Key সেভ করে -- আগে নিশ্চিতভাবে local ai_settings.json ফাইলে (কোনো length-limit
    নেই), তারপর সম্ভব হলে settings_helper-এও একটা কপি রাখার চেষ্টা করে (ঐচ্ছিক)।
    কপি-পেস্ট করার সময় প্রায়ই key-র সাথে অদৃশ্য/স্মার্ট ক্যারেক্টার চলে আসে -- সেগুলো
    এখানেই সয়ংক্রিয়ভাবে সরিয়ে ফেলা হয়। এরপরও যদি key-তে বাংলা/অন্য কোনো non-ASCII
    ক্যারেক্টার থেকে যায়, সেটা আসল key নয় বলে ধরে নিয়ে AIError তোলা হয়।"""
    provider = provider or get_provider()
    field = {"openai": "openai_api_key", "gemini": "gemini_api_key"}.get(provider, "anthropic_api_key")

    key = _sanitize_key(key)
    if not key:
        return False

    if not _is_ascii(key):
        raise AIError(
            "API Key-তে অস্বাভাবিক/অদৃশ্য ক্যারেক্টার পাওয়া গেছে -- সম্ভবত কপি করার সময় "
            "অতিরিক্ত কিছু চলে এসেছে।\nঅনুগ্রহ করে Key-টা সরাসরি Google AI Studio / প্রোভাইডারের "
            "ওয়েবসাইট থেকে আবার কপি করে, বক্সে আগের লেখা মুছে নতুন করে পেস্ট করুন।"
        )

    ok_local = _save_local_key(key, field=field)

    if HAS_SETTINGS_HELPER:
        try:
            sh.set_setting(field, key)
        except Exception:
            pass

    return ok_local


def key_debug_info(provider=None):
    """Key কতটুকু আসলে সেভ হয়েছে তা যাচাইয়ের জন্য (UI-তে দেখানোর উদ্দেশ্যে) -- পুরো Key না
    দেখিয়ে শুধু দৈর্ঘ্য ও শেষের কয়েকটা অক্ষর দেখায়, যাতে Key কেটে যাচ্ছে কিনা বোঝা যায়।"""
    key = get_api_key(provider)
    if not key:
        return "কোনো Key সেভ করা নেই।"
    prefix = key[:10]
    suffix = key[-4:] if len(key) > 4 else ""
    return f"দৈর্ঘ্য: {len(key)} অক্ষর, শুরু: {prefix}..., শেষ: ...{suffix}"


def is_configured(provider=None):
    provider = provider or get_provider()
    has_lib = HAS_OPENAI if provider in ("openai", "gemini") else HAS_ANTHROPIC
    return has_lib and bool(get_api_key(provider))


def test_connection():
    """একটা ছোট্ট টেস্ট রিকোয়েস্ট পাঠিয়ে API Key ও ইন্টারনেট কানেকশন আসলেই কাজ করছে কিনা
    যাচাই করে। সফল হলে AI-এর ছোট উত্তর রিটার্ন করে, ব্যর্থ হলে AIError তোলে (বাংলা মেসেজসহ)।"""
    return ask_ai("শুধু এই কথাটা বাংলায় লেখো: সংযোগ সফল হয়েছে।", max_tokens=30)


def _client():
    provider = get_provider()

    if provider == "gemini":
        if not HAS_OPENAI:
            raise AIError(
                "'openai' লাইব্রেরি ইনস্টল করা নেই (Gemini-এর জন্যও এই লাইব্রেরিটা লাগে)।\n"
                "টার্মিনালে চালান:  pip install openai"
            )
        api_key = get_api_key("gemini")
        if not api_key:
            raise AIError(
                "Gemini API Key সেট করা নেই।\n"
                "🤖 AI Assistant ট্যাবের উপরে Gemini Key বসিয়ে 'Save Key' চাপুন।\n"
                "ফ্রি Key: https://aistudio.google.com/apikey"
            )
        return openai.OpenAI(api_key=api_key, base_url=GEMINI_BASE_URL)

    if provider == "openai":
        if not HAS_OPENAI:
            raise AIError(
                "'openai' লাইব্রেরি ইনস্টল করা নেই।\nটার্মিনালে চালান:  pip install openai"
            )
        api_key = get_api_key("openai")
        if not api_key:
            raise AIError(
                "OpenAI API Key সেট করা নেই।\n"
                "🤖 AI Assistant ট্যাবের উপরে OpenAI Key বসিয়ে 'Save Key' চাপুন।"
            )
        return openai.OpenAI(api_key=api_key)

    if not HAS_ANTHROPIC:
        raise AIError(
            "'anthropic' লাইব্রেরি ইনস্টল করা নেই।\nটার্মিনালে চালান:  pip install anthropic"
        )
    api_key = get_api_key("anthropic")
    if not api_key:
        raise AIError(
            "Anthropic API Key সেট করা নেই।\n"
            "🤖 AI Assistant ট্যাবের উপরে API Key বসিয়ে 'Save Key' চাপুন।"
        )
    return anthropic.Anthropic(api_key=api_key)


def _extract_text(resp):
    parts = [b.text for b in resp.content if getattr(b, "type", "") == "text"]
    return "\n".join(parts).strip()


def ask_ai(prompt, system=None, max_tokens=1000):
    provider = get_provider()
    client = _client()
    try:
        if provider in ("openai", "gemini"):
            messages = []
            if system:
                messages.append({"role": "system", "content": system})
            messages.append({"role": "user", "content": prompt})
            resp = client.chat.completions.create(
                model=(MODEL_GEMINI if provider == "gemini" else MODEL_OPENAI),
                max_tokens=max_tokens,
                messages=messages,
            )
            return (resp.choices[0].message.content or "").strip()

        resp = client.messages.create(
            model=MODEL_ANTHROPIC,
            max_tokens=max_tokens,
            system=system or "",
            messages=[{"role": "user", "content": prompt}],
        )
        return _extract_text(resp)
    except AIError:
        raise
    except Exception as e:
        raise AIError(f"AI রিকোয়েস্ট পাঠাতে ব্যর্থ হয়েছে:\n{e}")


BASE_SYSTEM = (
    "তুমি একজন অভিজ্ঞ বাংলাদেশী স্কুল/মাদরাসা শিক্ষক এবং একাডেমিক পরামর্শদাতা। "
    "তুমি সবসময় সহজ, স্পষ্ট, নম্র ও উৎসাহব্যঞ্জক বাংলা ভাষায় উত্তর দাও যা শিক্ষার্থী এবং "
    "অভিভাবক উভয়েই সহজে বুঝতে পারেন। কোনো ভূমিকা, 'নিশ্চয়ই', 'অবশ্যই' জাতীয় বাক্য না লিখে "
    "সরাসরি মূল উত্তর দিয়ে শুরু করবে। প্রয়োজন ছাড়া ইংরেজি শব্দ ব্যবহার করবে না।"
)


# ================= সাহায্যকারী ফাংশন =================

def _fmt(v, nd=0):
    try:
        v = float(v)
        return f"{v:.{nd}f}" if nd else f"{v:g}"
    except (TypeError, ValueError):
        return str(v)


def _subject_lines(record, subjects):
    """record['per_subject'] ও subjects (id, name, full, pass, is_optional) মিলিয়ে
    বিষয়ভিত্তিক ফলাফলের একটা লাইন-বাই-লাইন সারাংশ তৈরি করে।"""
    lines = []
    per_subject = record.get("per_subject") or []
    for (sid, sname, full, pas, is_opt), obtained in zip(subjects, per_subject):
        tag = " (৪র্থ বিষয়)" if is_opt else ""
        if obtained is None:
            lines.append(f"- {sname}{tag}: মার্কস নেই")
            continue
        try:
            pct = (float(obtained) / float(full)) * 100 if full else 0
        except Exception:
            pct = 0
        status = "ফেল" if pas and float(obtained) < float(pas) else "পাস"
        lines.append(f"- {sname}{tag}: {_fmt(obtained)}/{_fmt(full)} ({pct:.0f}%, {status})")
    return "\n".join(lines) if lines else "(কোনো বিষয়ের তথ্য পাওয়া যায়নি)"


def record_brief(record, subjects, student_class="", exam_label="", institute_name=""):
    """Chat Assistant-এর context হিসেবে ব্যবহারের জন্য পাবলিক wrapper (নিচের _record_brief দেখুন)।"""
    return _record_brief(record, subjects, student_class, exam_label, institute_name)


def _record_brief(record, subjects, student_class="", exam_label="", institute_name=""):
    return (
        f"প্রতিষ্ঠান: {institute_name or '-'}\n"
        f"শ্রেণি: {student_class or '-'}   পরীক্ষা: {exam_label or '-'}\n"
        f"শিক্ষার্থীর নাম: {record.get('name', '-')}   রোল: {record.get('roll', '-')}\n"
        f"মোট নম্বর: {_fmt(record.get('total_obtained', 0))}/{_fmt(record.get('total_full', 0))}\n"
        f"GPA: {_fmt(record.get('gpa', 0), 2)}   গ্রেড: {record.get('grade', '-')}   ফলাফল: {record.get('status', '-')}\n"
        f"মেধাক্রম (Position): {record.get('position', '-')}\n"
        f"বিষয়ভিত্তিক ফলাফল:\n{_subject_lines(record, subjects)}"
    )


# ================= 🤖 মার্কশিটের অটো বাংলা কমেন্ট =================

def generate_bangla_comment(record, subjects, student_class="", exam_label="", institute_name=""):
    """মার্কশিটের 'Comment' বক্সে বসানোর জন্য একটা ছোট (সর্বোচ্চ ১৫-১৮ শব্দ) AI বাংলা মন্তব্য তৈরি করে।
    ব্যর্থ হলে AIError তোলে -- কলার চাইলে comment_for_result() দিয়ে ফলব্যাক করতে পারবে।"""
    brief = _record_brief(record, subjects, student_class, exam_label, institute_name)
    prompt = (
        f"{brief}\n\n"
        "উপরের ফলাফল দেখে মার্কশিটে বসানোর জন্য মাত্র একটা ছোট বাক্য (সর্বোচ্চ ১৮ শব্দ) বাংলায় লেখো -- "
        "এটা হবে শিক্ষার্থীর সামগ্রিক পারফরম্যান্স নিয়ে একটা গঠনমূলক, নম্র মন্তব্য (Comment/Remark)। "
        "ফলাফল ভালো হলে প্রশংসাসূচক, খারাপ হলে উৎসাহব্যঞ্জক ও দিকনির্দেশনামূলক টোন রাখবে। "
        "শুধু বাক্যটা লিখবে, আর কিছু নয়, কোনো উদ্ধৃতি চিহ্ন ছাড়া।"
    )
    text = ask_ai(prompt, system=BASE_SYSTEM, max_tokens=120)
    return text.strip().strip('"').strip("'")


# ================= 🥇 AI Result Summary =================

def result_summary(record, subjects, student_class="", exam_label="", institute_name=""):
    brief = _record_brief(record, subjects, student_class, exam_label, institute_name)
    prompt = (
        f"{brief}\n\n"
        "উপরের তথ্য থেকে এই শিক্ষার্থীর সামগ্রিক ফলাফলের একটা সংক্ষিপ্ত সারাংশ (৫-৭ লাইন) বাংলায় লেখো -- "
        "সামগ্রিক পারফরম্যান্স কেমন হয়েছে, শক্তিশালী দিকগুলো কী এবং ফলাফলের একটা সৎ ও সংক্ষিপ্ত মূল্যায়ন থাকবে।"
    )
    return ask_ai(prompt, system=BASE_SYSTEM, max_tokens=650)


# ================= 🥈 AI Subject Analysis =================

def subject_analysis(record, subjects, student_class="", exam_label="", institute_name=""):
    brief = _record_brief(record, subjects, student_class, exam_label, institute_name)
    prompt = (
        f"{brief}\n\n"
        "প্রতিটা বিষয় আলাদাভাবে বিশ্লেষণ করে বলো কোন কোন বিষয়ে শিক্ষার্থী ভালো করেছে (Strengths) এবং "
        "কোন কোন বিষয়ে দুর্বল (Weaknesses)। দুইটা আলাদা বুলেট-পয়েন্ট তালিকা বাংলায় লেখো: "
        "'শক্তিশালী দিক' ও 'দুর্বল দিক', এবং সবশেষে এক লাইনে সামগ্রিক পর্যবেক্ষণ যোগ করো।"
    )
    return ask_ai(prompt, system=BASE_SYSTEM, max_tokens=850)


# ================= 🥉 AI Study Recommendation =================

def study_recommendation(record, subjects, student_class="", exam_label="", institute_name=""):
    brief = _record_brief(record, subjects, student_class, exam_label, institute_name)
    prompt = (
        f"{brief}\n\n"
        "এই ফলাফলের ভিত্তিতে শিক্ষার্থীর জন্য একটা বাস্তবসম্মত পড়াশোনার পরামর্শ (Study Recommendation) "
        "বাংলায় তৈরি করো। এতে থাকবে: (১) কোন বিষয়ে বেশি সময় দেওয়া দরকার, (২) দুর্বল বিষয়ের জন্য "
        "সুনির্দিষ্ট করণীয়, (৩) একটা সহজ সাপ্তাহিক পড়ার রুটিনের ধারণা, (৪) শেষে ছোট্ট একটা "
        "উৎসাহব্যঞ্জক বার্তা। বুলেট পয়েন্ট আকারে সাজিয়ে লিখবে।"
    )
    return ask_ai(prompt, system=BASE_SYSTEM, max_tokens=900)


# ================= 🏅 AI Progress Analysis =================

def progress_analysis(student_name, student_roll, history, student_class=""):
    """history: সময়ানুক্রমে সাজানো dict-এর লিস্ট, প্রতিটাতে থাকবে
    {"exam": নাম, "total": মোট নম্বর, "full": পূর্ণমান, "percentage": %, "grade": গ্রেড, "status": Pass/Fail}
    (build_progress_history() ফাংশন থেকে এই আকারেই আসে)।"""
    if not history:
        return (
            "এই শিক্ষার্থীর একাধিক পরীক্ষার তথ্য পাওয়া যায়নি, তাই অগ্রগতি (Progress) বিশ্লেষণ করা সম্ভব হচ্ছে না। "
            "কমপক্ষে দুইটা পরীক্ষার মার্কস থাকলে এই ফিচারটা কাজ করবে।"
        )
    hist_lines = "\n".join(
        f"- {h.get('exam', '-')}: {_fmt(h.get('total', 0))}/{_fmt(h.get('full', 0))} "
        f"({h.get('percentage', 0):.0f}%), গ্রেড {h.get('grade', '-')}, ফলাফল {h.get('status', '-')}"
        for h in history
    )
    prompt = (
        f"শিক্ষার্থী: {student_name} (রোল: {student_roll}, শ্রেণি: {student_class or '-'})\n"
        f"বিভিন্ন পরীক্ষার ফলাফলের ইতিহাস (সময়ানুক্রমে, পুরোনো থেকে নতুন):\n{hist_lines}\n\n"
        "এই তথ্য বিশ্লেষণ করে শিক্ষার্থীর অগ্রগতি (Progress) নিয়ে একটা বিশ্লেষণ বাংলায় লেখো -- "
        "নম্বর/শতকরা হার বাড়ছে না কমছে, ফলাফলে ধারাবাহিকতা আছে কিনা, এবং সামনের পরীক্ষাগুলোর জন্য "
        "সংক্ষিপ্ত করণীয় পরামর্শ দাও। ৫-৮ লাইনে লিখবে।"
    )
    return ask_ai(prompt, system=BASE_SYSTEM, max_tokens=750)


# ================= 🎖️ AI Chat Assistant =================

def chat_reply(conversation, context=""):
    """conversation: [{"role": "user"/"assistant", "content": "..."}] আকারে চ্যাট হিস্ট্রি।
    context: বর্তমান শিক্ষার্থী/রেজাল্টের সংক্ষিপ্ত প্রসঙ্গ (ঐচ্ছিক), সিস্টেম প্রম্পটে যোগ হয়।"""
    provider = get_provider()
    client = _client()
    system = BASE_SYSTEM + (
        "\n\nতুমি এই School Result App-এর ভেতরের একটা সহায়ক Chat Assistant। "
        "ব্যবহারকারী (সাধারণত শিক্ষক/অভিভাবক) রেজাল্ট, পড়াশোনা বা শিক্ষার্থী সংক্রান্ত প্রশ্ন করবে -- "
        "সংক্ষিপ্ত, সহায়ক ও বাংলায় উত্তর দাও।"
    )
    if context:
        system += "\n\nবর্তমান প্রসঙ্গ (Context):\n" + context
    try:
        if provider in ("openai", "gemini"):
            messages = [{"role": "system", "content": system}] + list(conversation)
            resp = client.chat.completions.create(
                model=(MODEL_GEMINI if provider == "gemini" else MODEL_OPENAI),
                max_tokens=800,
                messages=messages,
            )
            return (resp.choices[0].message.content or "").strip()

        resp = client.messages.create(
            model=MODEL_ANTHROPIC,
            max_tokens=800,
            system=system,
            messages=conversation,
        )
        return _extract_text(resp)
    except AIError:
        raise
    except Exception as e:
        raise AIError(f"AI রিকোয়েস্ট পাঠাতে ব্যর্থ হয়েছে:\n{e}")


# ================= Progress History (DB থেকে) =================

def build_progress_history(db_name, student_id, student_class, get_grade_fn):
    """একই student_id-র জন্য তার Class-এর সব Exam-এ পাওয়া মার্কস থেকে
    (মার্কস না থাকা Exam বাদ দিয়ে) একটা সরল, সময়ানুক্রমিক Progress History বানায়।

    নোটঃ এখানে ৪র্থ বিষয় বোনাস/অফিসিয়াল GPA লজিক প্রয়োগ করা হয়নি (সরলীকৃত, দ্রুত হিসাব) --
    তাই এখানের 'grade' শুধুই মোট শতকরা হারের ওপর ভিত্তি করে আনুমানিক, ঠিক মার্কশিটের GPA নয়।
    get_grade_fn: result.py এর get_grade(obtained, full_marks) ফাংশন (পাস করে দিতে হবে)।
    """
    conn = sqlite3.connect(db_name)
    cur = conn.cursor()

    cur.execute(
        "SELECT id, exam_name FROM exams WHERE student_class=? ORDER BY id",
        (student_class,)
    )
    exams = cur.fetchall()

    cur.execute(
        "SELECT id, full_marks, pass_marks FROM subjects WHERE student_class=?",
        (student_class,)
    )
    subj_info = {r[0]: (r[1] or 0, r[2] or 0) for r in cur.fetchall()}

    history = []
    for exam_id, exam_name in exams:
        cur.execute(
            "SELECT subject_id, marks_obtained FROM marks WHERE exam_id=? AND student_id=?",
            (exam_id, student_id)
        )
        rows = cur.fetchall()
        if not rows:
            continue

        total_ob, total_full, has_fail = 0.0, 0.0, False
        for subj_id, obtained in rows:
            full, pas = subj_info.get(subj_id, (0, 0))
            total_ob += float(obtained or 0)
            total_full += float(full or 0)
            if obtained is None or (pas and float(obtained) < float(pas)):
                has_fail = True

        pct = (total_ob / total_full * 100) if total_full else 0.0
        grade, _pt = get_grade_fn(total_ob, total_full) if total_full else ("-", 0.0)
        history.append({
            "exam": exam_name,
            "total": total_ob,
            "full": total_full,
            "percentage": pct,
            "grade": grade,
            "status": "Fail" if has_fail else "Pass",
        })

    conn.close()
    return history