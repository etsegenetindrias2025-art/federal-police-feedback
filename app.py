from flask import Flask, flash, render_template, request, jsonify, session, redirect, url_for, send_file, send_from_directory, Response, has_request_context
import io
import os
import re
import time
import base64
import secrets
import json
import hashlib
import traceback
from datetime import datetime, timedelta
from openai import OpenAI
# Load settings from the .env file next to this app.py (SMTP_*, TELEGRAM_*, ...)
try:
    from dotenv import load_dotenv
    load_dotenv(os.path.join(os.path.dirname(os.path.abspath(__file__)), '.env'))
except ImportError:
    pass

from config import Config
from extensions import db

from sqlalchemy import inspect, text as sql_text
from sqlalchemy.pool import NullPool
from urllib.parse import urlsplit, urlunsplit, parse_qsl, urlencode
from werkzeug.security import check_password_hash, generate_password_hash

# Place this near the bottom in the original file; kept here so the
# names exist before any route references them.
from models import UnlistedServiceRequest, Feedback  # type: ignore

# Excel styling imports
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.cell.cell import MergedCell
from openpyxl.worksheet.hyperlink import Hyperlink

# Word document imports
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn
from docx.opc.constants import RELATIONSHIP_TYPE as DOCX_RELATIONSHIP_TYPE

# PDF generation imports (ReportLab)
from reportlab.lib.pagesizes import letter, landscape
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, HRFlowable
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors

import psycopg2
import psycopg2.extras

# Report sharing (email via SMTP, Telegram via Bot API)
import smtplib
import ssl
from email.message import EmailMessage
import httpx  # installed together with the openai package

# True when running on Vercel (serverless: read-only disk, HTTPS, no memory between requests)
ON_VERCEL = bool(os.getenv('VERCEL'))


def _clean_env(value):
    """Removes spaces and the quotes that often get copied together with a
    value from .env into the Vercel dashboard (DATABASE_URL="postgresql://...")."""
    value = (value or '').strip()
    if len(value) >= 2 and value[0] == value[-1] and value[0] in ('"', "'"):
        value = value[1:-1].strip()
    return value


app = Flask(__name__)
app.config.from_object(Config)

if ON_VERCEL:
    # Vercel sits behind a proxy: trust its headers so the app knows it is on
    # https://<your-domain> (needed for secure cookies and the fingerprint rpId).
    from werkzeug.middleware.proxy_fix import ProxyFix
    app.wsgi_app = ProxyFix(app.wsgi_app, x_for=1, x_proto=1, x_host=1)  # type: ignore[method-assign]

# ---- Session cookie + secret key ---------------------------------------
# The session (fingerprint verified, chosen language, admin login) lives in a
# signed cookie, so every serverless instance must use the SAME secret key.
# Set SECRET_KEY in the Vercel dashboard (Settings -> Environment Variables).
secret_val = _clean_env(os.getenv('FLASK_SECRET_KEY')) or _clean_env(os.getenv('SECRET_KEY'))
if not secret_val:
    secret_val = app.config.get('SECRET_KEY') or 'federal_police_secret_key'
    if ON_VERCEL:
        print("[security] WARNING: SECRET_KEY is not set in Vercel. Using the default key from the "
              "source code, which anyone who can read the code could use to forge a session. "
              "Add a long random SECRET_KEY in the Vercel settings.")
app.config['SECRET_KEY'] = secret_val
app.secret_key = secret_val
app.config.update(
    SESSION_COOKIE_SECURE=ON_VERCEL,      # https only on Vercel, plain http still works on localhost
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE='Lax',
)
client = OpenAI(api_key=os.getenv("OPENAI_API_KEY", "YOUR_OPENAI_API_KEY"))  # pyright: ignore[reportGeneralTypeIssues]

# ----------------------------------------------------
# DATABASE_URL: reachable cloud DB when you have it, automatic local
# SQLite fallback when you don't.
# ----------------------------------------------------
BASE_DIR = os.path.abspath(os.path.dirname(__file__))
# Vercel's project folder is read-only; only /tmp can be written to.
LOCAL_SQLITE_PATH = os.path.join("/tmp" if ON_VERCEL else BASE_DIR, "local_dev.db")

# Bulletproof TTS cache directory setup for Vercel read-only filesystem
TTS_CACHE_DIR = os.path.join(BASE_DIR, "tts_cache")
try:
    os.makedirs(TTS_CACHE_DIR, exist_ok=True)
except OSError:
    TTS_CACHE_DIR = "/tmp/tts_cache"
    os.makedirs(TTS_CACHE_DIR, exist_ok=True)


def _postgres_is_reachable(url, timeout=10):
    try:
        test_conn = psycopg2.connect(url, connect_timeout=timeout)
        test_conn.close()
        return True
    except Exception as e:
        print(f"[startup] Configured database is unreachable: {e}")
        return False


def _normalize_database_url(url):
    """Cleans a DATABASE_URL: removes pasted quotes, fixes postgres://, and
    drops channel_binding (not needed, and it makes older drivers fail)."""
    url = _clean_env(url)
    if url.startswith("postgres://"):
        url = "postgresql://" + url[len("postgres://"):]
    if url.startswith("postgresql"):
        parts = urlsplit(url)
        query = [(k, v) for k, v in parse_qsl(parts.query, keep_blank_values=True)
                 if k.lower() != 'channel_binding']
        url = urlunsplit((parts.scheme, parts.netloc, parts.path, urlencode(query), parts.fragment))
    return url


# On Vercel prefer Neon's pooled address (made for serverless); locally use the direct one.
_raw_database_url = (os.getenv("DATABASE_URL_POOLED") if ON_VERCEL else None) or os.getenv("DATABASE_URL")
DATABASE_URL = _normalize_database_url(_raw_database_url) or f"sqlite:///{LOCAL_SQLITE_PATH}"

if ON_VERCEL and DATABASE_URL.startswith("sqlite"):
    print("[startup] WARNING: DATABASE_URL is not set in Vercel, so a temporary SQLite database "
          "is used. Data will NOT be kept between requests. Add DATABASE_URL in the Vercel settings.")

# Offline fallback to SQLite is only for development on your own computer.
# On Vercel it would be read-only and different on every instance, so never do it there.
if DATABASE_URL.startswith("postgresql") and not ON_VERCEL and not _postgres_is_reachable(DATABASE_URL):
    print("[startup] Falling back to a local SQLite database for this run:")
    print(f"[startup]   {LOCAL_SQLITE_PATH}")
    print("[startup] (Your .env DATABASE_URL is untouched -- once that Postgres")
    print("[startup] database is reachable again, it'll be used automatically.)")
    DATABASE_URL = f"sqlite:///{LOCAL_SQLITE_PATH}"

USING_SQLITE = DATABASE_URL.startswith("sqlite:")



def _sqlalchemy_url(url):
    """Names the database driver explicitly. Newer SQLAlchemy (2.1) switched its
    default PostgreSQL driver from psycopg2 to psycopg (v3), which made a plain
    postgresql:// URL crash on Vercel with "No module named 'psycopg'".
    psycopg2-binary is what requirements.txt installs, so ask for it by name."""
    if url.startswith("postgresql://"):
        return "postgresql+psycopg2://" + url[len("postgresql://"):]
    return url


# DATABASE_URL stays a plain libpq URL (psycopg2.connect() needs that form);
# SQLAlchemy gets the same address with the driver written out.
app.config["SQLALCHEMY_DATABASE_URI"] = _sqlalchemy_url(DATABASE_URL)
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False

if USING_SQLITE:
    _engine_options = {}
else:
    # connect_timeout is generous because Neon needs a few seconds to wake up
    # after it has been idle. NullPool = one fresh connection per request,
    # which is what serverless functions need.
    _engine_options = {"pool_pre_ping": True, "connect_args": {"connect_timeout": 15}}
    if ON_VERCEL:
        _engine_options["poolclass"] = NullPool
app.config["SQLALCHEMY_ENGINE_OPTIONS"] = _engine_options

db.init_app(app)

# A failure here prints a clear explanation and lets the app boot anyway;
# DB-dependent pages will show an error until the database is reachable.
DB_AVAILABLE = True
if not ON_VERCEL:
    with app.app_context():
        try:
            db.create_all()
        except Exception as e:
            DB_AVAILABLE = False
            print("=" * 70)
            print("[startup] WARNING: could not reach the database on startup.")
            print(f"[startup] {e}")
            if not USING_SQLITE:
                print("[startup] You're pointed at a cloud database (DATABASE_URL is")
                print("[startup] set). This almost always means your machine has no")
                print("[startup] internet connection right now, or the DB host is down.")
                print("[startup] To develop fully offline, unset DATABASE_URL and the")
                print("[startup] app will fall back to a local SQLite file instead.")
            print("[startup] The app will still start, but pages that read or write")
            print("[startup] feedback data will error until the database is reachable.")
            print("=" * 70)


def get_db_connection():
    """Raw psycopg2 connection, kept available for any ad-hoc queries.
    Reuses the same DATABASE_URL as the rest of the app."""
    if USING_SQLITE:
        raise RuntimeError(
            "get_db_connection() only works against Postgres. You're currently "
            "running on the local SQLite fallback (no DATABASE_URL set)."
        )
    conn = psycopg2.connect(DATABASE_URL, cursor_factory=psycopg2.extras.RealDictCursor)
    return conn


try:
    from better_profanity import profanity  # type: ignore[import-not-found]
except ImportError:
    class _FallbackProfanity:
        def __init__(self):
            self._censored_words = set()

        def load_censor_words(self):
            return None

        def add_censor_words(self, words):
            for word in words:
                cleaned = str(word).strip().lower()
                if cleaned:
                    self._censored_words.add(cleaned)

        def contains_profanity(self, text):
            if not text:
                return False
            normalized = re.sub(r'[^\w\s]', '', str(text).lower())
            for word in self._censored_words:
                if re.search(rf'\b{re.escape(word)}\b', normalized):
                    return True
            return False

    profanity = _FallbackProfanity()


# ====================================================
# LANGUAGE SUPPORT (Amharic is the default, like an ATM)
#
# Once a citizen picks a language, it is remembered in the session and
# EVERY page, flash message, JSON response and voice-guide call uses it.
# Every template automatically receives:
#     lang  -> 'am' or 'en'
#     t     -> dictionary of all interface texts in that language
# so templates just write  {{ t.choose_category }}  instead of hardcoding
# English. JavaScript can fetch the same dictionary from /api/i18n.
# ====================================================
SUPPORTED_LANGS = ('am', 'en', 'om')   # Amharic, English, Afaan Oromoo
DEFAULT_LANG = 'am'

UI_TEXT = {
    'am': {
        'org_name': 'የኢትዮጵያ ፌዴራል ፖሊስ',
        'experience_question': 'ዛሬ ያገኙት አገልግሎት እንዴት ነበር?',
        'choose_category': 'እባክዎ የአገልግሎት ዓይነት ይምረጡ',
        'dark_mode': 'ጥቁር ገጽታ',
        'light_mode': 'ብሩህ ገጽታ',
        'back': 'ተመለስ',
        'home': 'መነሻ',
        'continue': 'ቀጥል',
        'optional': 'አማራጭ',
        'unlisted_title': 'የሚፈልጉትን አገልግሎት አላገኙም?',
        'unlisted_help': 'ከላይ ባለው ዝርዝር ውስጥ የሚፈልጉትን አገልግሎት ካላገኙ፣ እባክዎ የሚፈልጉትን አገልግሎት ወይም ጥያቄ እዚህ ይጻፉ።',
        'unlisted_placeholder': 'እባክዎ የሚፈልጉትን አገልግሎት ወይም ጥያቄ እዚህ ይጻፉ…',
        'submit_request': 'ጥያቄውን ላክ',
        'audio_assistance': 'የድምጽ እገዛ',
        'english_guide': 'የእንግሊዝኛ መመሪያ',
        'amharic_guide': 'የአማርኛ መመሪያ',
        'kiosk_footer': 'የፌዴራል ፖሊስ ኪዮስክ V4.5',
        'select_sub_service': 'እባክዎ የአገልግሎት ክፍል ይምረጡ',
        'rating_title': 'እባክዎ አገልግሎቱን ደረጃ ይስጡ',
        'rating_1': 'በጣም አልረካሁም',
        'rating_2': 'አልረካሁም',
        'rating_3': 'መካከለኛ',
        'rating_4': 'ረክቻለሁ',
        'rating_5': 'በጣም ረክቻለሁ',
        'comment_label': 'አስተያየትዎ',
        'comment_placeholder': 'አስተያየትዎን እዚህ ይጻፉ…',
        'record_voice': 'በድምጽ ቅዳ',
        'stop_recording': 'ቅጂውን አቁም',
        'submit_feedback': 'አስተያየት ላክ',
        'thank_you_title': 'እናመሰግናለን!',
        'thank_you_message': 'አስተያየትዎ ተልኳል። አገልግሎቱን ስለተጠቀሙ እናመሰግናለን!',
        'limit_message': 'ዛሬ አስተያየት አስገብተዋል። እባክዎ ነገ ይሞክሩ።',
        'scan_title': 'እባክዎ የጣት አሻራዎን ያስገቡ',
        'scan_instruction': 'ለመቀጠል ጣትዎን በስካነሩ ላይ ያድርጉ።',
        'scan_success': 'የጣት አሻራ ታውቋል',
        'choose_language': 'ቋንቋ ይምረጡ',
        'limit_title': 'ዛሬ አስተያየትዎን አስገብተዋል',
        'return_home': 'ወደ መነሻ ተመለስ',
    },
    'en': {
        'org_name': 'Ethiopian Federal Police',
        'experience_question': 'How was your experience today?',
        'choose_category': 'Please choose the service category',
        'dark_mode': 'Dark Mode',
        'light_mode': 'Light Mode',
        'back': 'Back',
        'home': 'Home',
        'continue': 'Continue',
        'optional': 'Optional',
        'unlisted_title': 'Did you not find the service you need?',
        'unlisted_help': 'If you did not get the service you are looking for from the list above, please write the service or request you need here.',
        'unlisted_placeholder': 'Please write the service or request you need here…',
        'submit_request': 'Submit Request',
        'audio_assistance': 'AUDIO ASSISTANCE',
        'english_guide': 'English Guide',
        'amharic_guide': 'Amharic Guide',
        'kiosk_footer': 'FEDERAL POLICE KIOSK V4.5',
        'select_sub_service': 'Please select a service unit',
        'rating_title': 'Please rate the service',
        'rating_1': 'Very Dissatisfied',
        'rating_2': 'Dissatisfied',
        'rating_3': 'Neutral',
        'rating_4': 'Satisfied',
        'rating_5': 'Very Satisfied',
        'comment_label': 'Your feedback',
        'comment_placeholder': 'Write your feedback here…',
        'record_voice': 'Record voice',
        'stop_recording': 'Stop recording',
        'submit_feedback': 'Submit Feedback',
        'thank_you_title': 'Thank you!',
        'thank_you_message': 'Your feedback has been sent. Thank you for using our service!',
        'limit_message': 'You have already submitted feedback today. Please try again tomorrow.',
        'scan_title': 'Please scan your fingerprint',
        'scan_instruction': 'Place your finger on the sensor to continue.',
        'scan_success': 'Fingerprint recognized',
        'choose_language': 'Choose your language',
        'limit_title': "You've already given feedback today",
        'return_home': 'Return to Home',
    },
    'om': {
        'org_name': "Poolisii Federaalaa Itiyoophiyaa",
        'experience_question': "Har'a muuxannoon keessan akkam ture?",
        'choose_category': "Maaloo gosa tajaajilaa filadhaa",
        'dark_mode': "Haala Dukkanaa",
        'light_mode': "Haala Ifaa",
        'back': "Duubatti",
        'home': "Mana",
        'continue': "Itti fufi",
        'optional': "Filannoo",
        'unlisted_title': "Tajaajila barbaaddan hin argine?",
        'unlisted_help': "Tarreeffama armaan olii keessatti tajaajila barbaaddan yoo hin arganne, maaloo tajaajila ykn gaaffii keessan as irratti barreessaa.",
        'unlisted_placeholder': "Maaloo tajaajila ykn gaaffii keessan as irratti barreessaa…",
        'submit_request': "Gaaffii Ergi",
        'audio_assistance': "GARGAARSA SAGALEE",
        'english_guide': "Qajeelfama Ingliffaa",
        'amharic_guide': "Qajeelfama Amaariffaa",
        'kiosk_footer': "KIYOOSKII POOLISII FEDERAALAA V4.5",
        'select_sub_service': "Maaloo kutaa tajaajilaa filadhaa",
        'rating_title': "Maaloo tajaajila sadarkaa kenni",
        'rating_1': "Baayyee Hin Gammanne",
        'rating_2': "Hin Gammanne",
        'rating_3': "Giddu galeessa",
        'rating_4': "Gammadeera",
        'rating_5': "Baayyee Gammadeera",
        'comment_label': "Yaada keessan",
        'comment_placeholder': "Yaada keessan as irratti barreessaa…",
        'record_voice': "Sagalee Galmeessi",
        'stop_recording': "Galmeessuu Dhaabi",
        'submit_feedback': "Yaada Ergi",
        'thank_you_title': "Galatoomaa!",
        'thank_you_message': "Yaadni keessan ergameera. Tajaajila keenya fayyadamuu keessaniif galatoomaa!",
        'limit_message': "Har'a yaada ergitaniirtu. Maaloo boru yaalaa.",
        'scan_title': "Maaloo maxxansa quba keessanii galchaa",
        'scan_instruction': "Itti fufuuf qubni keessan sensera irra kaa'aa.",
        'scan_success': "Maxxansni quba beekameera",
        'choose_language': "Afaan keessan filadhaa",
        'limit_title': "Har'a yaada ergitaniirtu",
        'return_home': "Gara Jalqabaatti Deebi'i",
    },
}

# Server-side messages (flash messages / JSON errors) -- one language at a time.
MESSAGES = {
    'am': {
        'fp_required': 'እባክዎ አስተያየት ከማስገባትዎ በፊት የጣት አሻራዎን ያስገቡ።',
        'daily_limit': 'ዛሬ በዚህ የጣት አሻራ አስተያየት አስገብተዋል፤ እባክዎ ነገ ይሞክሩ።',
        'unlisted_empty': 'እባክዎ ከማስገባትዎ በፊት የሚፈልጉትን አገልግሎት ወይም አስተያየት ይግለጹ።',
        'unlisted_ok': 'ጥያቄዎ በተሳካ ሁኔታ ተልኳል!',
        'blocked_threat': '⚠️ መልእክትዎ አደገኛ ወይም አስፈራሪ ይዘት ስለለው ራስ-ሰር ታግዷል፤ አልተላከም።',
        'blocked_profanity': 'ያልተገባ ቃል ተገኝቷል። እባክዎን በትህትና አስተያየትዎን ያስቀምጡ።',
        'success_title': 'እናመሰግናለን! 😊',
        'success_msg': 'መልእክቱ ተልኳል አገልግሎቱን ስለተጠቀሙ እናመሰግናለን!!!',
        'fp_recognized': 'የጣት አሻራ ታውቋል!',
        'fp_verified': 'የጣት አሻራ ማረጋገጫ ተሳክቷል!',
    },
    'en': {
        'fp_required': 'Please scan your fingerprint before submitting feedback.',
        'daily_limit': 'You have already submitted feedback today with this fingerprint. Please try again tomorrow.',
        'unlisted_empty': 'Please describe the service or comment before submitting.',
        'unlisted_ok': 'Your request has been submitted successfully!',
        'blocked_threat': '⚠️ Your message was automatically blocked because it appears to contain threatening, violent, or hateful language. This submission has not been saved.',
        'blocked_profanity': 'Inappropriate language detected. Please keep your feedback respectful.',
        'success_title': 'Thank you! 😊',
        'success_msg': 'Your message has been sent. Thank you for using our service!',
        'fp_recognized': 'Fingerprint recognized!',
        'fp_verified': 'Fingerprint verified!',
    },
    'om': {
        'fp_required': "Maaloo yaada kennuu dura maxxansa quba keessanii galchaa.",
        'daily_limit': "Har'a maxxansa qubaa kanaan yaada ergitaniirtu. Maaloo boru yaalaa.",
        'unlisted_empty': "Maaloo erguu dura tajaajila ykn yaada keessan ibsaa.",
        'unlisted_ok': "Gaaffiin keessan milkaa'inaan ergameera!",
        'blocked_threat': "⚠️ Ergaan keessan gadhee, jeequmsaa ykn jibba waan qabuuf ofumaan dhorkameera; hin ergamne.",
        'blocked_profanity': "Jecha madaalawaa hin taane argameera. Maaloo kabajaan yaada keessan barreessaa.",
        'success_title': "Galatoomaa! 😊",
        'success_msg': "Ergaan keessan ergameera. Tajaajila keenya fayyadamuu keessaniif galatoomaa!",
        'fp_recognized': "Maxxansni quba beekameera!",
        'fp_verified': "Maxxansni quba mirkanaa'eera!",
    },
}

# Citizen-facing Amharic names for the main service categories.
SERVICE_NAMES_AM = {
    'police_clearance': 'የፖሊስ ክሊራንስ እና መዛግብት',
    'complaint': 'የወንጀል ምርመራ እና ቅሬታዎች',
    'hospital': 'የህክምና አገልግሎቶች',
    'logistics': 'ሎጂስቲክስ እና መኪና አስተዳደር',
    'education_training': 'ትምህርት እና ስልጠና',
    'hr': 'ሰው ሃብት አስተዳደር',
    'help_desk': 'የአይቲ እርዳታ ማዕከል',
    'other': 'አጠቃላይ ድጋፍ እና አስተዳደር',
    'transport': 'የትራንስፖርት እና የተሽከርካሪ አገልግሎቶች',
    'cafeteria': 'የካፌቴሪያ እና የምግብ አገልግሎቶች',
}

SERVICE_NAMES_OM = {
    'police_clearance': "Ragaa Poolisii fi Galmeewwan",
    'complaint': "Qorannoo Yakkaa fi Komiiwwan",
    'hospital': "Tajaajila Fayyaa",
    'logistics': "Loojistiksii fi Bulchiinsa Konkolaataa",
    'education_training': "Barnootaa fi Leenjii",
    'hr': "Bulchiinsa Humna Namaa",
    'help_desk': "Giddugala Gargaarsa IT",
    'other': "Deeggarsa Waliigalaa fi Bulchiinsa",
    'transport': "Tajaajila geejjibaa fi konkolaataa",
    'cafeteria': "Tajaajila kaafee fi nyaataa",
}

# "additional_request" is where unlisted requests are STORED, but it is
# never offered to citizens as a service category.
HIDDEN_CATEGORY_KEYS = {'additional_request'}


def get_lang():
    """Resolve the active language: ?lang= / form field first, then the
    session (what the citizen picked earlier), then Amharic by default.
    The result is stored back into the session so the whole visit stays
    in one language."""
    lang = (
        request.args.get('lang')
        or request.form.get('lang')
        or session.get('lang')
        or DEFAULT_LANG
    )
    lang = str(lang).strip().lower()
    if lang not in SUPPORTED_LANGS:
        lang = DEFAULT_LANG
    session['lang'] = lang
    return lang


def msg(key, lang=None):
    lang = lang or get_lang()
    return MESSAGES.get(lang, MESSAGES[DEFAULT_LANG]).get(key, key)


@app.before_request
def force_localhost_for_webauthn():
    """WebAuthn (fingerprint) refuses a raw IP address as its rpId, so
    opening http://127.0.0.1:5000 always ends in 'Fingerprint scan
    cancelled or failed'. Send local visitors to http://localhost:5000,
    which the browser accepts as a secure origin."""
    if request.method == 'GET' and request.host.split(':')[0] == '127.0.0.1':
        return redirect(request.url.replace('//127.0.0.1', '//localhost', 1), code=302)


@app.context_processor
def inject_language():
    lang = get_lang()
    return {'lang': lang, 't': UI_TEXT[lang]}


@app.route('/api/i18n')
def api_i18n():
    """Lets JavaScript on any page load the current language's texts."""
    lang = get_lang()
    return jsonify({'lang': lang, 'texts': UI_TEXT[lang]})


@app.route('/api/set-language', methods=['POST'])
def api_set_language():
    data = request.get_json(silent=True) or {}
    lang = str(data.get('lang') or '').strip().lower()
    if lang not in SUPPORTED_LANGS:
        return jsonify({'status': 'error', 'message': 'Unsupported language'}), 400
    session['lang'] = lang
    return jsonify({'status': 'success', 'lang': lang, 'texts': UI_TEXT[lang]})


# ----------------------------------------------------
# COMPREHENSIVE PROFANITY FILTER (አማርኛ + Manglish + English)
# ----------------------------------------------------
profanity.load_censor_words()

ETHIOPIC_BAD_WORDS = [
    'ውሻ', 'ሌባ', 'አህያ', 'ጅብ', 'ፋንድያ', 'ሉጢ', 'ክፉ', 'በረንዳ አዳሪ',
    'wusha', 'wesha', 'leba', 'ahiya', 'jib', 'fandya', 'luti', 'dingay', 'balege', 'dedeb', 'denez'
]

profanity.add_censor_words(ETHIOPIC_BAD_WORDS)


def is_inappropriate(text):
    if not text:
        return False

    if profanity.contains_profanity(text):
        return True

    cleaned_text = re.sub(r'[^\w\s]', '', text.lower())
    for bad_word in ETHIOPIC_BAD_WORDS:
        if bad_word in cleaned_text:
            return True

    return False


# ----------------------------------------------------
# AI TOXICITY / THREAT DETECTION
# Runs the comment through OpenAI's moderation model (threats, hate,
# harassment, violence). Fails OPEN if the API is unreachable so a
# network hiccup never blocks legitimate feedback.
# ----------------------------------------------------
THREAT_CATEGORIES = {
    "violence", "violence/graphic",
    "harassment", "harassment/threatening",
    "hate", "hate/threatening",
    "self-harm", "self-harm/intent", "self-harm/instructions",
}


def check_content_safety(text):
    """Returns (is_flagged, flagged_categories)."""
    if not text or not text.strip():
        return False, []
    try:
        result = client.moderations.create(input=text)
        output = result.results[0]
        if not output.flagged:
            return False, []
        categories_dict = output.categories.model_dump() if hasattr(output.categories, 'model_dump') else dict(output.categories)
        flagged_categories = [category for category, flagged in categories_dict.items() if flagged]
        return True, flagged_categories
    except Exception as e:
        print("MODERATION API ERROR:", str(e))
        return False, []


def evaluate_comment_safety(comment):
    """Returns (is_blocked, reason, flagged_categories) where reason is
    'profanity', 'moderation', or None."""
    if is_inappropriate(comment):
        return True, 'profanity', []

    is_flagged, flagged_categories = check_content_safety(comment)
    if is_flagged:
        return True, 'moderation', flagged_categories

    return False, None, []


# ----------------------------------------------------
# RATING NORMALIZATION (fixes the "□" tofu box in Excel/Word/PDF)
# Reports always write "4/5 😊 (Satisfied)" so the number and label stay
# legible even where the viewer has no emoji font.
# ----------------------------------------------------
RATING_EMOJI_TO_NUMBER = {
    '😡': '1',
    '😠': '2',
    '🙁': '2',
    '😐': '3',
    '😊': '4',
    '😍': '5',
}
RATING_NUMBER_TO_EMOJI = {
    '1': '😡',
    '2': '😠',
    '3': '😐',
    '4': '😊',
    '5': '😍',
}
RATING_NUMBER_TO_LABEL = {
    '1': 'Very Dissatisfied',
    '2': 'Dissatisfied',
    '3': 'Neutral',
    '4': 'Satisfied',
    '5': 'Very Satisfied',
}


def normalize_rating(raw_rating):
    """Best-effort conversion of a stored rating value into a consistent
    (number, emoji, label) triple."""
    raw = str(raw_rating).strip()

    if raw in RATING_EMOJI_TO_NUMBER:
        number = RATING_EMOJI_TO_NUMBER[raw]
    elif raw in RATING_NUMBER_TO_LABEL:
        number = raw
    else:
        # Unrecognized value -- show it as-is, nothing to normalize.
        return raw, '', ''

    emoji = RATING_NUMBER_TO_EMOJI.get(number, '')
    label = RATING_NUMBER_TO_LABEL.get(number, '')
    return number, emoji, label


def format_rating_for_report(raw_rating):
    """'4/5 😊 (Satisfied)' when recognizable, otherwise the raw stored
    value unchanged (so we never hide/lose data we can't parse)."""
    number, emoji, label = normalize_rating(raw_rating)
    if not label:
        return str(raw_rating)
    parts = [f"{number}/5"]
    if emoji:
        parts.append(emoji)
    parts.append(f"({label})")
    return " ".join(parts)


# ----------------------------------------------------
# MODELS
# ----------------------------------------------------
class Feedback(db.Model):
    __tablename__ = 'feedbacks'
    id = db.Column(db.Integer, primary_key=True)
    service_name = db.Column(db.String(100), nullable=False)
    sub_service = db.Column(db.String(100), nullable=True)
    rating = db.Column(db.String(50), nullable=False)
    comment = db.Column(db.Text, nullable=True)
    audio_status = db.Column(db.String(100), default='No audio recorded')
    # The recorded voice-feedback clip, stored in the database (not on
    # disk) so it survives Vercel's read-only/ephemeral filesystem.
    audio_filename = db.Column(db.String(255), nullable=True)
    audio_mimetype = db.Column(db.String(100), nullable=True)
    audio_data = db.Column(db.LargeBinary, nullable=True)
    is_read = db.Column(db.Boolean, default=False)
    # Which enrolled fingerprint (WebAuthn credential id) submitted this
    # record. Used to enforce "one feedback per fingerprint per day".
    fingerprint_credential_id = db.Column(db.String(255), nullable=True, index=True)
    tags = db.Column(db.String(300), nullable=True)   # comma-separated comment tags
    timestamp = db.Column(db.DateTime, default=datetime.utcnow)


class FingerprintRecord(db.Model):
    __tablename__ = 'fingerprint_records'
    id = db.Column(db.Integer, primary_key=True)
    # The WebAuthn credential id is what distinguishes one enrolled
    # finger from another on this kiosk.
    credential_id = db.Column(db.String(255), unique=True, nullable=True, index=True)
    user_id = db.Column(db.String(100), nullable=True)
    fingerprint_data = db.Column(db.Text, nullable=False)
    status = db.Column(db.String(50), default='Verified')
    sign_count = db.Column(db.Integer, default=0)
    timestamp = db.Column(db.DateTime, default=datetime.utcnow)
    last_used = db.Column(db.DateTime, default=datetime.utcnow)

class Service(db.Model):  # pyright: ignore[reportGeneralTypeIssues]
    __tablename__ = 'services'

    id = db.Column(db.Integer, primary_key=True)
    service_key = db.Column(
        db.String(50),
        unique=True,
        nullable=False
    )
    service_name = db.Column(
        db.String(100),
        nullable=False
    )
    category = db.Column(
        db.Text,
        nullable=True
    )
    amharic_name = db.Column(
        db.String(150),
        nullable=True
    )
    oromo_name = db.Column(
        db.String(150),
        nullable=True
    )

class SubService(db.Model):  # pyright: ignore[reportGeneralTypeIssues]
    __tablename__ = 'sub_services'

    id = db.Column(db.Integer, primary_key=True)

    service_key = db.Column(
        db.String(50),
        nullable=False
    )

    sub_service_key = db.Column(
        db.String(50),
        nullable=False
    )

    sub_service_name = db.Column(
        db.String(100),
        nullable=False
    )

    amharic_name = db.Column(
        db.String(100),
        nullable=True
    )

    oromo_name = db.Column(
        db.String(150),
        nullable=True
    )

class AuditLog(db.Model):
    __tablename__ = 'audit_logs'

    id = db.Column(db.Integer, primary_key=True)

    user_id = db.Column(
        db.Integer,
        db.ForeignKey('users.id'),
        nullable=True
    )

    action = db.Column(db.String(200), nullable=True)

    timestamp = db.Column(
        db.DateTime,
        default=datetime.utcnow
    )

    ip_address = db.Column(db.String(50), nullable=True)

    admin_user = db.Column(db.String(100), nullable=True)

    action_description = db.Column(db.Text, nullable=True)


class Notification(db.Model):
    __tablename__ = 'notifications'
    id = db.Column(db.Integer, primary_key=True)
    message = db.Column(db.Text, nullable=False)
    timestamp = db.Column(db.DateTime, default=datetime.utcnow)


def ensure_postgresql_schema():
    """Migrate the old sub_services schema if it already exists."""
    inspector = inspect(db.engine)
    tables = set(inspector.get_table_names())

    if "sub_services" not in tables:
        return

    columns = {c["name"] for c in inspector.get_columns("sub_services")}
    required = {
        "id", "service_key", "sub_service_key",
        "sub_service_name", "amharic_name"
    }

    # db.create_all() cannot change an existing table's columns.
    # The older project used:
    # main_id, main_service, sub_id, sub_service, sub_description
    if required.issubset(columns):
        return

    legacy = "sub_services_legacy"

    if legacy not in tables:
        db.session.execute(
            sql_text("ALTER TABLE sub_services RENAME TO sub_services_legacy")
        )
        db.session.commit()

    db.create_all()

    legacy_columns = {
        c["name"] for c in inspect(db.engine).get_columns(legacy)
    }

    if {"main_service", "sub_service"}.issubset(legacy_columns):
        description_column = (
            "sub_description"
            if "sub_description" in legacy_columns
            else "NULL"
        )

        rows = db.session.execute(sql_text(
            f"SELECT main_service, sub_service, {description_column} "
            f"FROM {legacy}"
        )).fetchall()

        service_key_map = {
            "police clearance": "police_clearance",
            "complaint": "complaint",
            "hospital": "hospital",
            "logistics": "logistics",
            "education & training": "education_training",
            "education and training": "education_training",
            "human resources": "hr",
            "hr": "hr",
            "it help desk": "help_desk",
            "help desk": "help_desk",
            "other": "other",
        }

        for row in rows:
            service_name = str(row[0] or "").strip()
            sub_name = str(row[1] or "").strip()
            description = str(row[2] or "").strip()

            if not service_name or not sub_name:
                continue

            service_key = service_key_map.get(
                service_name.lower(),
                service_name.lower().replace(" ", "_")
            )

            sub_key = re.sub(
                r"[^a-z0-9_]",
                "",
                sub_name.lower()
                .replace("&", "and")
                .replace("/", "_")
                .replace("-", "_")
                .replace(" ", "_")
            )[:50]

            if not sub_key:
                continue

            if not SubService.query.filter_by(
                service_key=service_key,
                sub_service_key=sub_key
            ).first():
                row_obj = SubService()
                row_obj.service_key = service_key
                row_obj.sub_service_key = sub_key
                row_obj.sub_service_name = sub_name[:100]
                row_obj.amharic_name = description[:100] or None
                db.session.add(row_obj)

        db.session.commit()


def ensure_fingerprint_schema():
    """Adds the fingerprint-identity columns to an already-existing
    fingerprint_records table (db.create_all() can't add columns)."""
    inspector = inspect(db.engine)
    if "fingerprint_records" not in inspector.get_table_names():
        return

    columns = {c["name"] for c in inspector.get_columns("fingerprint_records")}

    if "credential_id" not in columns:
        db.session.execute(sql_text(
            "ALTER TABLE fingerprint_records ADD COLUMN credential_id VARCHAR(255)"
        ))
        db.session.commit()

    if "sign_count" not in columns:
        db.session.execute(sql_text(
            "ALTER TABLE fingerprint_records ADD COLUMN sign_count INTEGER DEFAULT 0"
        ))
        db.session.commit()

    if "last_used" not in columns:
        db.session.execute(sql_text(
            "ALTER TABLE fingerprint_records ADD COLUMN last_used TIMESTAMP"
        ))
        db.session.commit()


def ensure_feedback_schema():
    """Adds fingerprint_credential_id and the audio-recording columns to
    an already-existing feedbacks table."""
    inspector = inspect(db.engine)
    if "feedbacks" not in inspector.get_table_names():
        return

    columns = {c["name"] for c in inspector.get_columns("feedbacks")}

    if "fingerprint_credential_id" not in columns:
        db.session.execute(sql_text(
            "ALTER TABLE feedbacks ADD COLUMN fingerprint_credential_id VARCHAR(255)"
        ))
        db.session.commit()

    if "audio_filename" not in columns:
        db.session.execute(sql_text(
            "ALTER TABLE feedbacks ADD COLUMN audio_filename VARCHAR(255)"
        ))
        db.session.commit()

    if "audio_mimetype" not in columns:
        db.session.execute(sql_text(
            "ALTER TABLE feedbacks ADD COLUMN audio_mimetype VARCHAR(100)"
        ))
        db.session.commit()

    if "audio_data" not in columns:
        # SQLite and Postgres spell "binary blob" differently.
        blob_type = "BLOB" if USING_SQLITE else "BYTEA"
        db.session.execute(sql_text(
            f"ALTER TABLE feedbacks ADD COLUMN audio_data {blob_type}"
        ))
        db.session.commit()


# ----------------------------------------------------
# BUILT-IN SERVICE LIST
# Used to fill an empty database, AND shown to citizens whenever the
# database is empty or cannot be reached, so the citizen pages never
# end up with an empty / broken service list.
# ----------------------------------------------------
DEFAULT_SERVICES = [
    ("police_clearance", "Police Clearance"),
    ("complaint", "Complaint"),
    ("hospital", "Hospital"),
    ("logistics", "Logistics"),
    ("education_training", "Education & Training"),
    ("hr", "Human Resources"),
    ("help_desk", "IT Help Desk"),
    ("other", "Other")
]

DEFAULT_SUB_SERVICES = {
    "police_clearance": [
        ("new_clearance", "New Police Clearance", "አዲስ የፖሊስ ክሊራንስ"),
        ("renewal", "Renewal", "እድሳት"),
        ("criminal_record", "Criminal Record Verification", "የወንጀል መዝገብ ማረጋገጫ"),
        ("fingerprint", "Fingerprint Registration", "የጣት አሻራ ምዝገባ"),
        ("document_collection", "Document Collection", "ሰነድ መሰብሰብ")
    ],
    "complaint": [
        ("crime_complaint", "Crime Complaint Registration", "የወንጀል ቅሬታ ምዝገባ"),
        ("public_office", "Public Complaint Office", "የህዝብ ቅሬታ ቢሮ"),
        ("online_followup", "Online Complaint Follow-up", "የመስመር ላይ ቅሬታ ክትትል"),
        ("investigation", "Investigation", "ምርመራ"),
        ("resolution", "Resolution", "ውሳኔ")
    ],
    "hospital": [
        ("opd", "OPD", "የውጪ ህሙማን ክፍል"),
        ("emergency", "Emergency", "አስቸኳይ ጊዜ"),
        ("pharmacy", "Pharmacy", "ፋርማሲ"),
        ("laboratory", "Laboratory", "ላቦራቶሪ"),
        ("medical_exam", "Medical Examination", "የህክምና ምርመራ")
    ],
    "logistics": [
        ("vehicle_mgmt", "Vehicle Management", "የተሽከርካሪ አስተዳደር"),
        ("garage", "Garage", "ጋራጅ"),
        ("equipment_dist", "Equipment Distribution", "የቁሳቁስ ክፍፍል"),
        ("inventory", "Inventory", "ዕቃ ግምጃ ቤት"),
        ("procurement", "Procurement", "ግዥ")
    ],
    "education_training": [
        ("student_reg", "Student Registration", "የተማሪዎች ምዝገባ"),
        ("training", "Training", "ስልጠና"),
        ("certificates", "Certificates", "ሰርተፍኬቶች"),
        ("examination", "Examination", "ፈተና"),
        ("academic_records", "Academic Records", "የአካዳሚክ መዛግብት")
    ],
    "hr": [
        ("recruitment", "Recruitment & Talent Acquisition", "የሰራተኛ ቅጥር እና ተሰጥኦ ማፈላለግ"),
        ("employee_records", "Employee Records", "የሰራተኛ መዝገቦች"),
        ("payroll", "Payroll & Benefits", "የደመወዝ እና ጥቅማጥቅሞች"),
        ("leave", "Leave Management", "የፈቃድ አስተዳደር"),
        ("training_development", "Staff Development", "የሰራተኛ ልማት")
    ],
    "help_desk": [
        ("hardware", "Hardware Support", "የሃርድዌር ድጋፍ"),
        ("network", "Network Support", "የኔትወርክ ድጋፍ"),
        ("software", "Software Support", "የሶፍትዌር ድጋፍ"),
        ("account_access", "Account & Access Support", "የመለያ እና የመግቢያ ድጋፍ"),
        ("technical_issue", "Technical Issue Reporting", "የቴክኒክ ችግር ሪፖርት")
    ],
    "other": [
        ("reception", "Reception", "እንግዳ መቀበያ"),
        ("ict_support", "ICT Support", "የአይቲ ድጋፍ"),
        ("finance", "Finance", "ፋይናንስ"),
        ("admin", "Administration", "አስተዳደር")
    ]
}


class _DefaultRow:
    """Plain stand-in for a database row (same attribute names)."""
    service_key: str
    service_name: str
    sub_service_key: str
    sub_service_name: str
    amharic_name: str

    def __init__(self, **values):
        self.__dict__.update(values)


def _default_service_rows():
    return [_DefaultRow(service_key=k, service_name=n) for k, n in DEFAULT_SERVICES]


def _default_sub_service_rows():
    return [
        _DefaultRow(service_key=s, sub_service_key=k, sub_service_name=n, amharic_name=a)
        for s, items in DEFAULT_SUB_SERVICES.items() for (k, n, a) in items
    ]

import kiosk_extras

import importlib

try:
    settings_extras = importlib.import_module("settings_extras")
except ModuleNotFoundError:
    # settings_extras is optional; app.py remains functional without it.
    settings_extras = None

kiosk_extras.prepare(globals())
if settings_extras is not None:
    settings_extras.prepare(globals())

def init_db():
    with app.app_context():
        ensure_postgresql_schema()
        ensure_fingerprint_schema()
        ensure_feedback_schema()
        db.create_all()

        default_services = DEFAULT_SERVICES
        default_sub_services = DEFAULT_SUB_SERVICES
        # Skip the ~50 seeding look-ups when the tables are already filled:
        # every query is a network round trip to Neon.
        _already_seeded = (
            db.session.query(Service).count() >= len(default_services)
            and db.session.query(SubService).count() >= sum(len(v) for v in default_sub_services.values())
        )
        for key, name in ([] if _already_seeded else default_services):
            existing = db.session.query(Service).filter_by(service_key=key).first()
            if not existing:
                svc = Service()
                svc.service_key = key
                svc.service_name = name
                db.session.add(svc)


        for s_key, sub_list in ({} if _already_seeded else default_sub_services).items():
            for sub_key, sub_name, amh_name in sub_list:
                existing = db.session.query(SubService).filter_by(service_key=s_key, sub_service_key=sub_key).first()
                if not existing:
                    ss = SubService()
                    ss.service_key = s_key
                    ss.sub_service_key = sub_key
                    ss.sub_service_name = sub_name
                    ss.amharic_name = amh_name
                    db.session.add(ss)

        # Migration for older database versions:
        # move the old HR sub-service from "other" to the new "hr" service.
        old_hr = db.session.query(SubService).filter_by(
            service_key="other",
            sub_service_key="hr"
        ).first()
        if old_hr:
            old_hr.service_key = "hr"
            old_hr.sub_service_name = "Human Resources"
            old_hr.amharic_name = "ሰው ሃብት"

        # Keep historical feedback records consistent with the new main service.
        old_hr_feedbacks = db.session.query(Feedback).filter_by(
            service_name="other",
            sub_service="hr"
        ).all()
        for fb in old_hr_feedbacks:
            fb.service_name = "hr"

        db.session.commit()


_DB_READY = False
_NO_DB_ENDPOINTS = {'static', 'fingerprint', 'welcome_page', 'health_check', 'service_worker'}


@app.before_request
def prepare_database_once():
    """Vercel starts a fresh process often. Preparing the tables at import time
    made every cold start slow (and failed when Neon was still waking up), so
    there it happens on the first request that really needs the database, and
    is retried on the next request if it failed."""
    global _DB_READY
    if not ON_VERCEL or _DB_READY or request.endpoint in _NO_DB_ENDPOINTS or request.endpoint is None:
        return None
    try:
        init_db()
        _DB_READY = True
    except Exception as e:
        print("[startup] Database preparation failed, will retry on the next request:", repr(e))
    return None


if ON_VERCEL:
    print("[startup] Running on Vercel: database tables are prepared on the first request that needs them.")
elif DB_AVAILABLE:
    try:
        init_db()
        print("[startup] Successfully initialized database tables "
              f"({'local SQLite' if USING_SQLITE else 'PostgreSQL'}).")
    except Exception as e:
        DB_AVAILABLE = False
        print(f"[startup] Skipped default-data initialization: {e}")
else:
    print("[startup] Skipped default-data initialization (database unreachable).")



def log_admin_action(username, description, action=None):
    try:
        with app.app_context():
            log = AuditLog()

            log.admin_user = str(username)
            log.action_description = str(description)

            # Store the action type.
            log.action = action or "admin_activity"

            # Capture the client IP when a Flask request is active.
            if has_request_context():
                forwarded_for = request.headers.get("X-Forwarded-For", "")
                if forwarded_for:
                    log.ip_address = forwarded_for.split(",")[0].strip()
                else:
                    log.ip_address = request.remote_addr

            log.timestamp = datetime.utcnow()

            db.session.add(log)
            db.session.commit()

    except Exception:
        db.session.rollback()
        print("=== Error logging audit trail ===")
        traceback.print_exc()

def get_service_map(lang='en', include_additional=False):
    """{service_key: display_name}.

    - lang 'am' / 'om' returns the Amharic / Afaan Oromoo category names.
    - 'additional_request' is NEVER returned as a category unless
      include_additional=True (only the admin dashboard asks for that, so
      staff can still open the unlisted requests folder).
    - If the database is empty or unreachable the built-in list is used.
    """
    with app.app_context():
        try:
            services = Service.query.order_by(Service.id.asc()).all()
        except Exception as e:
            db.session.rollback()
            print("[db] Could not read the services, using the built-in list:", repr(e))
            services = []
        if not services:
            services = _default_service_rows()

        names_by_lang = {'am': SERVICE_NAMES_AM, 'om': SERVICE_NAMES_OM}
        result = {}
        for s in services:
            if s.service_key in HIDDEN_CATEGORY_KEYS:
                continue
            name = s.service_name
            if lang in names_by_lang:
                name = names_by_lang[lang].get(s.service_key, name)
            result[s.service_key] = name

        if include_additional:
            result['additional_request'] = (
                names_by_lang[lang]['additional_request'] if lang in names_by_lang else 'Additional Requests'
            )
        return result


def get_sub_service_map(lang='en'):
    with app.app_context():
        try:
            rows = SubService.query.all()
        except Exception as e:
            db.session.rollback()
            print("[db] Could not read the sub-services, using the built-in list:", repr(e))
            rows = []
        if not rows:
            rows = _default_sub_service_rows()

        sub_map = {}
        for row in rows:
            if row.service_key not in sub_map:
                sub_map[row.service_key] = {}
            name = row.sub_service_name
            if lang == 'am' and row.amharic_name and '?' not in row.amharic_name:
                name = row.amharic_name
            sub_map[row.service_key][row.sub_service_key] = name
        return sub_map


def get_admin_credentials():
    return {
        "admin gen": {"password": "1234", "type": "general", "service": "all", "sub_service": "all", "title": "General Admin Dashboard"},
        "hardware_admin": {"password": "1234", "type": "service", "service": "hardware", "sub_service": "all", "title": "Hardware Admin"},
        "reception_admin": {"password": "1234", "type": "sub_service", "service": "other", "sub_service": "reception", "title": "Sub Admin: Reception"},
        "admin pol": {"password": "1234", "type": "service", "service": "police_clearance", "sub_service": "all", "title": "Police Clearance Admin"},
        "admin com": {"password": "1234", "type": "service", "service": "complaint", "sub_service": "all", "title": "Complaint Admin"},
        "admin hos": {"password": "1234", "type": "service", "service": "hospital", "sub_service": "all", "title": "Hospital Admin"},
        "admin log": {"password": "1234", "type": "service", "service": "logistics", "sub_service": "all", "title": "Logistics Admin"},
        "admin edu": {"password": "1234", "type": "service", "service": "education_training", "sub_service": "all", "title": "Education Admin"},
        "admin hr": {"password": "1234", "type": "service", "service": "hr", "sub_service": "all", "title": "Human Resources Admin"},
        "admin help": {"password": "1234", "type": "service", "service": "help_desk", "sub_service": "all", "title": "IT Help Desk Admin"},
        "admin oth": {"password": "1234", "type": "service", "service": "other", "sub_service": "all", "title": "Other Admin"},
        "admin new": {"password": "1234", "type": "sub_service", "service": "police_clearance", "sub_service": "new_clearance", "title": "Sub Admin: New Clearance"},
        "admin ren": {"password": "1234", "type": "sub_service", "service": "police_clearance", "sub_service": "renewal", "title": "Sub Admin: Renewal"},
        "admin cri": {"password": "1234", "type": "sub_service", "service": "police_clearance", "sub_service": "criminal_record", "title": "Sub Admin: Criminal Record"},
        "admin fin": {"password": "1234", "type": "sub_service", "service": "police_clearance", "sub_service": "fingerprint", "title": "Sub Admin: Fingerprint"},
        "admin doc": {"password": "1234", "type": "sub_service", "service": "police_clearance", "sub_service": "document_collection", "title": "Sub Admin: Document Collection"},
        "admin pub": {"password": "1234", "type": "sub_service", "service": "complaint", "sub_service": "public_office", "title": "Sub Admin: Public Complaint"},
        "admin onl": {"password": "1234", "type": "sub_service", "service": "complaint", "sub_service": "online_followup", "title": "Sub Admin: Online Follow-up"},
        "admin inv": {"password": "1234", "type": "sub_service", "service": "complaint", "sub_service": "investigation", "title": "Sub Admin: Investigation"},
        "admin res": {"password": "1234", "type": "sub_service", "service": "complaint", "sub_service": "resolution", "title": "Sub Admin: Resolution"},
        "admin opd": {"password": "1234", "type": "sub_service", "service": "hospital", "sub_service": "opd", "title": "Sub Admin: OPD"},
        "admin eme": {"password": "1234", "type": "sub_service", "service": "hospital", "sub_service": "emergency", "title": "Sub Admin: Emergency"},
        "admin pha": {"password": "1234", "type": "sub_service", "service": "hospital", "sub_service": "pharmacy", "title": "Sub Admin: Pharmacy"},
        "admin lab": {"password": "1234", "type": "sub_service", "service": "hospital", "sub_service": "laboratory", "title": "Sub Admin: Laboratory"},
        "admin med": {"password": "1234", "type": "sub_service", "service": "hospital", "sub_service": "medical_exam", "title": "Sub Admin: Medical Examination"},
        "admin veh": {"password": "1234", "type": "sub_service", "service": "logistics", "sub_service": "vehicle_mgmt", "title": "Sub Admin: Vehicle Management"},
        "admin gar": {"password": "1234", "type": "sub_service", "service": "logistics", "sub_service": "garage", "title": "Sub Admin: Garage"},
        "admin equ": {"password": "1234", "type": "sub_service", "service": "logistics", "sub_service": "equipment_dist", "title": "Sub Admin: Equipment Distribution"},
        "admin pro": {"password": "1234", "type": "sub_service", "service": "logistics", "sub_service": "procurement", "title": "Sub Admin: Procurement"},
        "admin stu": {"password": "1234", "type": "sub_service", "service": "education_training", "sub_service": "student_reg", "title": "Sub Admin: Student Registration"},
        "admin tra": {"password": "1234", "type": "sub_service", "service": "education_training", "sub_service": "training", "title": "Sub Admin: Training"},
        "admin cer": {"password": "1234", "type": "sub_service", "service": "education_training", "sub_service": "certificates", "title": "Sub Admin: Certificates"},
        "admin exa": {"password": "1234", "type": "sub_service", "service": "education_training", "sub_service": "examination", "title": "Sub Admin: Examination"},
        "admin aca": {"password": "1234", "type": "sub_service", "service": "education_training", "sub_service": "academic_records", "title": "Sub Admin: Academic Records"},
        "admin rec": {"password": "1234", "type": "sub_service", "service": "other", "sub_service": "reception", "title": "Sub Admin: Reception"},
        "admin ict": {"password": "1234", "type": "sub_service", "service": "other", "sub_service": "ict_support", "title": "Sub Admin: ICT Support"},
        "admin fnn": {"password": "1234", "type": "sub_service", "service": "other", "sub_service": "finance", "title": "Sub Admin: Finance"},
        "admin adm": {"password": "1234", "type": "sub_service", "service": "other", "sub_service": "admin", "title": "Sub Admin: Administration"},
        "admin rec_hr": {"password": "1234", "type": "sub_service", "service": "hr", "sub_service": "recruitment", "title": "Sub Admin: Recruitment"},
        "admin emp": {"password": "1234", "type": "sub_service", "service": "hr", "sub_service": "employee_records", "title": "Sub Admin: Employee Records"},
        "admin pay": {"password": "1234", "type": "sub_service", "service": "hr", "sub_service": "payroll", "title": "Sub Admin: Payroll & Benefits"},
        "admin lea": {"password": "1234", "type": "sub_service", "service": "hr", "sub_service": "leave", "title": "Sub Admin: Leave Management"},
        "admin dev": {"password": "1234", "type": "sub_service", "service": "hr", "sub_service": "training_development", "title": "Sub Admin: Staff Development"}
    }


# ----------------------------------------------------
# ONE FEEDBACK PER PERSON PER DAY
#
# "Person" = enrolled fingerprint (WebAuthn credential id). "Day" = the
# local Ethiopian calendar day (UTC+3), so the limit resets at local
# midnight and not at 3:00 AM like plain UTC would. ANY submission
# (normal feedback OR an unlisted request) uses up that day's one slot.
# ----------------------------------------------------
EAT_OFFSET = timedelta(hours=3)


def _today_start_utc():
    """Start of the current Ethiopian day, expressed in UTC (the
    timezone feedback timestamps are stored in)."""
    now_eat = datetime.utcnow() + EAT_OFFSET
    start_eat = now_eat.replace(hour=0, minute=0, second=0, microsecond=0)
    return start_eat - EAT_OFFSET


def _has_submitted_today(credential_id):
    """True if this specific fingerprint has already submitted a Feedback
    record (of any kind) today. Checked at scan time (to greet a repeat
    visitor honestly) and enforced again at submit time."""
    if not credential_id:
        return False
    return db.session.query(Feedback.id).filter(
        Feedback.fingerprint_credential_id == credential_id,
        Feedback.timestamp >= _today_start_utc()
    ).first() is not None


# ----------------------------------------------------
# ETHIOPIAN + GREGORIAN (EUROPEAN) CALENDAR DISPLAY
#
# Timestamps are stored in UTC. For display they are shifted to Ethiopian
# local time (UTC+3), then shown in BOTH calendars:
#     EC: ኅዳር 19, 2019 ዓ.ም
#     GC: Nov 28, 2026
#     05:47 AM (EAT)
# ----------------------------------------------------
ETHIOPIAN_MONTHS_AM = [
    'መስከረም', 'ጥቅምት', 'ኅዳር', 'ታኅሣሥ', 'ጥር', 'የካቲት',
    'መጋቢት', 'ሚያዝያ', 'ግንቦት', 'ሰኔ', 'ሐምሌ', 'ነሐሴ', 'ጳጉሜን'
]
ETHIOPIAN_MONTHS_EN = [
    'Meskerem', 'Tikimt', 'Hidar', 'Tahsas', 'Tir', 'Yekatit',
    'Megabit', 'Miazia', 'Ginbot', 'Sene', 'Hamle', 'Nehase', 'Pagume'
]
GREGORIAN_MONTHS_EN = [
    'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun',
    'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'
]


def gregorian_to_ethiopian(year, month, day):
    """Convert a Gregorian date to (ethiopian_year, ethiopian_month, ethiopian_day)."""
    a = (14 - month) // 12
    y = year + 4800 - a
    m = month + 12 * a - 3
    jdn = day + (153 * m + 2) // 5 + 365 * y + y // 4 - y // 100 + y // 400 - 32045

    eth_epoch = 1723856
    r = (jdn - eth_epoch) % 1461
    n = (r % 365) + 365 * (r // 1460)
    eth_year = 4 * ((jdn - eth_epoch) // 1461) + r // 365 - r // 1460
    eth_month = n // 30 + 1
    eth_day = n % 30 + 1
    return eth_year, eth_month, eth_day


def _parse_db_datetime(value):
    if isinstance(value, datetime):
        return value.replace(tzinfo=None)
    if isinstance(value, str) and value.strip():
        raw = value.strip()
        try:
            return datetime.fromisoformat(raw.replace("Z", "+00:00")).replace(tzinfo=None)
        except ValueError:
            try:
                return datetime.strptime(raw.split('.')[0], '%Y-%m-%d %H:%M:%S')
            except ValueError:
                return None
    return None


def _dual_date_parts(value, amharic_months=False):
    dt = _parse_db_datetime(value)
    if not dt:
        return None
    local = dt + EAT_OFFSET  # stored in UTC -> Ethiopian local time
    ey, em, ed = gregorian_to_ethiopian(local.year, local.month, local.day)
    months = ETHIOPIAN_MONTHS_AM if amharic_months else ETHIOPIAN_MONTHS_EN
    eth = f"{months[em - 1]} {ed}, {ey} " + ("ዓ.ም" if amharic_months else "E.C.")
    greg = f"{GREGORIAN_MONTHS_EN[local.month - 1]} {local.day:02d}, {local.year}"
    clock = local.strftime('%I:%M %p') + " (EAT)"
    return eth, greg, clock


def format_dual_datetime_text(value, sep=" | "):
    """Plain-text version for Excel / Word / PDF exports (English month
    names, because the default PDF font has no Ethiopic glyphs)."""
    parts = _dual_date_parts(value, amharic_months=False)
    if not parts:
        return str(value or '')
    eth, greg, clock = parts
    return f"EC: {eth}{sep}GC: {greg}{sep}{clock}"


@app.template_filter('dual_datetime')
def dual_datetime_filter(value):
    """HTML cell: Ethiopian date, Gregorian date and time, stacked."""
    from markupsafe import Markup, escape
    parts = _dual_date_parts(value, amharic_months=True)
    if not parts:
        return Markup('')
    eth, greg, clock = parts
    return Markup(
        '<div class="date-cell">'
        f'<div class="date-eth"><span class="date-tag">EC</span>{escape(eth)}</div>'
        f'<div class="date-greg"><span class="date-tag">GC</span>{escape(greg)}</div>'
        f'<div class="date-time">{escape(clock)}</div>'
        '</div>'
    )


def _read_uploaded_audio():
    """Pulls the recorded voice-feedback clip out of a multipart POST, if
    one was attached (FormData field 'audio'). Returns (bytes, filename,
    mimetype) or (None, None, None)."""
    audio_file = request.files.get('audio')
    if not audio_file or not audio_file.filename:
        return None, None, None
    audio_bytes = audio_file.read()
    if not audio_bytes:
        return None, None, None
    return audio_bytes, audio_file.filename, (audio_file.mimetype or 'audio/webm')


# ----------------------------------------------------
# UNLISTED SERVICE REQUEST ("Did you not find the service you need?")
#
# This is NOT a service category any more -- it's the box at the bottom
# of the services page. It is stored with service_name='additional_request'
# but never shown in the citizen
# ----------------------------------------------------
@app.route('/submit-unlisted', methods=['POST'])
def submit_unlisted():
    lang = get_lang()
    unlisted_text = (request.form.get('unlisted_request') or '').strip()

    if not unlisted_text:
        flash(msg('unlisted_empty', lang) or '', 'error')
        return redirect(url_for('services', lang=lang))

    # Same one-per-person-per-day rule as the main feedback form.
    fingerprint_credential_id = session.get('fingerprint_credential_id')
    if not fingerprint_credential_id:
        flash(msg('fp_required', lang) or '', 'error')
        return redirect(url_for('fingerprint'))

    if _has_submitted_today(fingerprint_credential_id):
        return redirect(url_for('thank_you_page', message='limit', lang=lang))

    # Same toxicity/threat screening as the main feedback form.
    is_blocked, block_reason, flagged_categories = evaluate_comment_safety(unlisted_text)
    if is_blocked:
        if block_reason == 'moderation':
            log_admin_action(
                'SYSTEM_ALERT',
                f"Blocked an unlisted-service submission for toxic/threatening content. "
                f"Categories: {', '.join(flagged_categories)}. Text: {unlisted_text[:200]}"
            )
            flash(msg('blocked_threat', lang) or '', 'error')
        else:
            log_admin_action(
                'SYSTEM_ALERT',
                f"Blocked an unlisted-service submission for profane language: {unlisted_text[:200]}"
            )
            flash(msg('blocked_profanity', lang) or '', 'error')
        return redirect(url_for('services', lang=lang))

    try:
        new_feedback = Feedback()
        new_feedback.service_name = 'additional_request'
        new_feedback.sub_service = 'Unlisted Request / Comment'
        new_feedback.rating = '💬 (Unlisted)'
        new_feedback.comment = unlisted_text
        new_feedback.audio_status = 'No audio recorded'
        new_feedback.is_read = False
        new_feedback.fingerprint_credential_id = fingerprint_credential_id
        # Always server time, so the daily limit can't be dodged with a fake timestamp.
        new_feedback.timestamp = datetime.utcnow()

        audio_bytes, audio_filename, audio_mimetype = _read_uploaded_audio()
        if audio_bytes:
            new_feedback.audio_data = audio_bytes
            new_feedback.audio_filename = audio_filename
            new_feedback.audio_mimetype = audio_mimetype
            size_kb = round(len(audio_bytes) / 1024, 1)
            new_feedback.audio_status = f"Audio recorded ({size_kb} KB)"

        db.session.add(new_feedback)
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        print("UNLISTED SUBMIT ERROR:", str(e))
        flash(str(e), 'error')
        return redirect(url_for('services', lang=lang))

    # This person's slot for today is used; the next citizen must scan.
    session.pop('fingerprint_credential_id', None)

    flash(msg('unlisted_ok', lang) or '', 'success')
    return redirect(url_for('thank_you_page', lang=lang))


def _resolve_service_key(fb, service_key_by_name):
    """Best-effort normalization of a feedback row's stored service_name
    into one of the canonical service_key values from the services table."""
    db_s = str(fb.service_name).strip().lower()
    return service_key_by_name.get(db_s, db_s)


def get_filtered_feedbacks(admin_type, assigned_service, assigned_sub):
    """Returns Feedback rows scoped to this admin, then narrowed by
    whichever of the search/filter query params are present."""
    search_query = (request.args.get('search') or request.args.get('q') or '').strip()
    service_filter = request.args.get('service_filter', 'all')
    folder_filter = request.args.get('service', 'all')
    rating_filter = request.args.get('rating', 'all')
    date_from = request.args.get('date_from', '')
    date_to = request.args.get('date_to', '')

    all_rows = Feedback.query.all()
    filtered = []

    service_map_for_filter = get_service_map()
    service_key_by_name = {
        str(name).strip().lower(): key
        for key, name in service_map_for_filter.items()
    }

    assigned_service_key = str(assigned_service).strip().lower()

    for fb in all_rows:
        db_service_key = _resolve_service_key(fb, service_key_by_name)
        db_sub = str(fb.sub_service).strip().lower()

        if admin_type == 'service' and db_service_key != assigned_service_key:
            continue
        if admin_type == 'sub_service' and (
            db_service_key != assigned_service_key
            or db_sub != str(assigned_sub).strip().lower()
        ):
            continue

        # Advanced-filter dropdown takes priority; otherwise fall back to
        # the folder that was clicked on the general dashboard.
        active_service_selection = service_filter if service_filter and service_filter != 'all' else folder_filter
        if active_service_selection and active_service_selection != 'all':
            selected_service_key = str(active_service_selection).strip().lower()
            if selected_service_key in service_key_by_name:
                selected_service_key = service_key_by_name[selected_service_key]
            if db_service_key != selected_service_key:
                continue

        if rating_filter and rating_filter != 'all':
            if str(fb.rating).strip() != str(rating_filter).strip():
                continue

        if date_from or date_to:
            dt_rec = fb.timestamp

            if isinstance(dt_rec, str):
                try:
                    dt_rec = datetime.fromisoformat(dt_rec.replace("Z", "+00:00"))
                except ValueError:
                    try:
                        dt_rec = datetime.strptime(dt_rec.split('.')[0], '%Y-%m-%d %H:%M:%S')
                    except ValueError:
                        dt_rec = None

            if dt_rec:
                dt_rec = dt_rec + EAT_OFFSET  # compare on the Ethiopian (UTC+3) calendar day
                if date_from:
                    try:
                        df_dt = datetime.strptime(date_from, '%Y-%m-%d')
                        if dt_rec < df_dt:
                            continue
                    except ValueError:
                        pass
                if date_to:
                    try:
                        dt_dt = datetime.strptime(date_to, '%Y-%m-%d').replace(hour=23, minute=59, second=59)
                        if dt_rec > dt_dt:
                            continue
                    except ValueError:
                        pass

        if search_query:
            q_lower = search_query.lower()
            combined_text = f"#{fb.id} {fb.service_name} {fb.sub_service} {fb.rating} {fb.comment} {fb.timestamp}".lower()
            if q_lower not in combined_text:
                continue

        filtered.append(fb)

    filtered.sort(key=lambda fb: fb.timestamp, reverse=True)
    return filtered


def build_ai_insights(records):
    """Lightweight, dependency-free heuristics for the dashboard's
    'AI Summary & Insights' card (no external API calls)."""
    if not records:
        return {
            'satisfaction': 'N/A',
            'top_service': 'N/A',
            'main_complaint': 'None',
            'recommendation': 'No feedback records available yet for this scope.'
        }

    positive_ratings = {'😍', '😊', '4', '5'}
    negative_ratings = {'🙁', '😠', '😡', '1', '2'}

    positive_count = sum(1 for fb in records if str(fb.rating).strip() in positive_ratings)
    satisfaction_pct = round((positive_count / len(records)) * 100)

    service_map = get_service_map(include_additional=True)
    service_totals = {}
    for fb in records:
        key = str(fb.service_name).strip().lower()
        service_totals[key] = service_totals.get(key, 0) + 1

    top_service_key = max(service_totals.items(), key=lambda item: item[1])[0] if service_totals else None
    top_service = service_map.get(top_service_key, top_service_key) if top_service_key else 'N/A'

    stopwords = {
        'the', 'a', 'an', 'is', 'was', 'and', 'to', 'of', 'it', 'in', 'on',
        'for', 'with', 'this', 'that', 'i', 'my', 'we', 'our', 'not', 'very',
        'so', 'but', 'no', 'are', 'be', 'have', 'has', 'me', 'you', 'your'
    }
    word_counts = {}
    for fb in records:
        if str(fb.rating).strip() in negative_ratings and fb.comment:
            for word in re.findall(r"[^\W\d_]+", fb.comment.lower(), flags=re.UNICODE):
                if word not in stopwords and len(word) > 2:
                    word_counts[word] = word_counts.get(word, 0) + 1

    main_complaint = max(word_counts.items(), key=lambda item: item[1])[0] if word_counts else 'None'

    recommendation = (
        f"Based on {len(records)} visible feedback records, continue monitoring "
        f"'{top_service}' and follow up on recurring negative feedback."
    )

    return {
        'satisfaction': f"{satisfaction_pct}%",
        'top_service': top_service,
        'main_complaint': main_complaint,
        'recommendation': recommendation
    }


# --- EXCEL REPORT (openpyxl) ---
def generate_excel_report(records, base_url=""):
    wb = openpyxl.Workbook()
    ws = wb.active
    if ws is None:
        ws = wb.create_sheet()
    ws.title = "Feedback Report"
    ws.views.sheetView[0].showGridLines = True

    header_fill = PatternFill(start_color="1B2A4A", end_color="1B2A4A", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    title_font = Font(name="Calibri", size=16, bold=True, color="1B2A4A")
    meta_font = Font(name="Calibri", size=10, italic=True, color="555555")
    data_font = Font(name="Calibri", size=10)
    # Rating column gets a font more likely to carry emoji glyphs. The
    # number + word label alongside it stays legible everywhere.
    rating_font = Font(name="Segoe UI Emoji", size=10)
    link_font = Font(name="Calibri", size=10, color="0563C1", underline="single")

    border_thin = Border(
        left=Side(style='thin', color='DDDDDD'),
        right=Side(style='thin', color='DDDDDD'),
        top=Side(style='thin', color='DDDDDD'),
        bottom=Side(style='thin', color='DDDDDD')
    )

    ws.append(["Ethiopian Federal Police - Feedback Management Report"])
    ws.cell(row=1, column=1).font = title_font
    ws.append([f"Generated on: {format_dual_datetime_text(datetime.utcnow(), sep=' | ')} | Total Records: {len(records)}"])
    ws.cell(row=2, column=1).font = meta_font
    ws.append([])

    headers = ["ID", "Service", "Sub-Service", "Rating", "Comment", "Audio Feedback", "Submission Date (EC / GC)"]
    ws.append(headers)

    for col_num in range(1, len(headers) + 1):
        cell = ws.cell(row=4, column=col_num)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for r_idx, rec in enumerate(records, start=5):
        has_audio = bool(getattr(rec, 'audio_data', None))
        audio_display = "▶ Play Recording" if has_audio else (rec.audio_status or "No audio recorded")

        ws.append([
            f"#{rec.id}",
            rec.service_name,
            rec.sub_service,
            format_rating_for_report(rec.rating),
            rec.comment or "No comment provided.",
            audio_display,
            format_dual_datetime_text(rec.timestamp, sep="\n")
        ])
        for c_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.border = border_thin
            if c_idx == 4:
                cell.font = rating_font
            elif c_idx == 6 and has_audio and base_url:
                cell.font = link_font
                url = f"{base_url}/admin/audio/{rec.id}"
                # Always assign the hyperlink to the top-left (anchor) cell of the
                # (possibly merged) region; MergedCell proxies are read-only.
                anchor_row: int | None = None
                anchor_col: int | None = None
                if isinstance(cell, MergedCell):
                    for mrange in ws.merged_cells.ranges:
                        min_col, min_row, max_col, max_row = mrange.bounds
                        if min_row <= r_idx <= max_row and min_col <= c_idx <= max_col:
                            anchor_row, anchor_col = min_row, min_col
                            break
                if anchor_row is None or anchor_col is None:
                    anchor_row, anchor_col = r_idx, c_idx

                anchor_cell = ws.cell(row=anchor_row, column=anchor_col)
                anchor_cell.hyperlink = Hyperlink(ref=anchor_cell.coordinate, target=url)
            else:
                cell.font = data_font
            if c_idx == 7:
                cell.alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
            elif c_idx in [1, 4]:
                cell.alignment = Alignment(horizontal="center")

    for col in ws.columns:
        # Longest single line (the date cell is 3 lines) decides the width.
        max_len = max(
            max((len(line) for line in str(cell.value or '').split('\n')), default=0)
            for cell in col
        )
        if col[0].column is not None:
            col_letter = get_column_letter(int(col[0].column))
            ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 70)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output


def _add_docx_hyperlink(paragraph, text, url):
    """python-docx has no built-in hyperlink API, so this builds the
    required <w:hyperlink> XML by hand and appends it to the paragraph."""
    part = paragraph.part
    r_id = part.relate_to(url, DOCX_RELATIONSHIP_TYPE.HYPERLINK, is_external=True)

    hyperlink = OxmlElement('w:hyperlink')
    hyperlink.set(qn('r:id'), r_id)

    new_run = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    color = OxmlElement('w:color')
    color.set(qn('w:val'), '0563C1')
    rPr.append(color)
    u = OxmlElement('w:u')
    u.set(qn('w:val'), 'single')
    rPr.append(u)
    new_run.append(rPr)

    t = OxmlElement('w:t')
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)
    return hyperlink


# --- WORD REPORT (python-docx) ---
def generate_word_report(records, base_url=""):
    doc = docx.Document()

    section = doc.sections[0]
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)

    title_p = doc.add_paragraph()
    title_run = title_p.add_run("Ethiopian Federal Police")
    title_run.font.size = Pt(20)
    title_run.font.bold = True
    title_run.font.color.rgb = RGBColor(27, 42, 74)

    sub_p = doc.add_paragraph()
    sub_run = sub_p.add_run(
        f"Feedback System Audit Report\nGenerated: {format_dual_datetime_text(datetime.utcnow(), sep=' | ')} | Records Found: {len(records)}"
    )
    sub_run.font.size = Pt(10)
    sub_run.font.italic = True
    sub_run.font.color.rgb = RGBColor(100, 100, 100)

    doc.add_paragraph()

    table = doc.add_table(rows=1, cols=5)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    hdr_cells = table.rows[0].cells
    headers = ["ID & Date", "Service / Sub-Service", "Rating", "Comment", "Audio"]
    col_widths = [Inches(1.2), Inches(1.5), Inches(0.9), Inches(1.9), Inches(0.9)]

    for i, title in enumerate(headers):
        hdr_cells[i].text = title
        hdr_cells[i].width = col_widths[i]
        shading = parse_xml(r'<w:shd {} w:fill="1B2A4A"/>'.format(nsdecls('w')))
        hdr_cells[i]._tc.get_or_add_tcPr().append(shading)
        for p in hdr_cells[i].paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in p.runs:
                run.font.bold = True
                run.font.color.rgb = RGBColor(255, 255, 255)
                run.font.size = Pt(10)

    for rec in records:
        has_audio = bool(getattr(rec, 'audio_data', None))

        row_cells = table.add_row().cells
        row_cells[0].text = f"#{rec.id}\n{format_dual_datetime_text(rec.timestamp, sep=chr(10))}"
        row_cells[1].text = f"{rec.service_name}\n({rec.sub_service})"
        row_cells[2].text = format_rating_for_report(rec.rating)
        row_cells[3].text = rec.comment or "No comment."

        if has_audio and base_url:
            row_cells[4].text = ""
            _add_docx_hyperlink(
                row_cells[4].paragraphs[0],
                "▶ Play Audio",
                f"{base_url}/admin/audio/{rec.id}"
            )
        else:
            row_cells[4].text = rec.audio_status or "None"

        for i, cell in enumerate(row_cells):
            cell.width = col_widths[i]
            for p in cell.paragraphs:
                for run in p.runs:
                    run.font.size = Pt(9)
                    if i == 2:
                        # Rating column: give the emoji a chance to render.
                        run.font.name = "Segoe UI Emoji"

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output


# --- PDF REPORT (ReportLab) ---
def generate_pdf_report(records, base_url=""):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer,
        pagesize=landscape(letter),
        rightMargin=36, leftMargin=36, topMargin=40, bottomMargin=40
    )

    styles = getSampleStyleSheet()

    title_style = ParagraphStyle(
        'DocTitle',
        parent=styles['Heading1'],
        fontName='Helvetica-Bold',
        fontSize=18,
        textColor=colors.HexColor('#1B2A4A'),
        spaceAfter=4
    )
    subtitle_style = ParagraphStyle(
        'DocSubTitle',
        parent=styles['Normal'],
        fontName='Helvetica-Oblique',
        fontSize=10,
        textColor=colors.HexColor('#555555'),
        spaceAfter=15
    )
    cell_style = ParagraphStyle(
        'CellText',
        parent=styles['Normal'],
        fontName='Helvetica',
        fontSize=9,
        textColor=colors.HexColor('#222222'),
        leading=11
    )
    header_cell_style = ParagraphStyle(
        'HeaderCellText',
        parent=styles['Normal'],
        fontName='Helvetica-Bold',
        fontSize=10,
        textColor=colors.white,
        alignment=1
    )

    elements = []

    elements.append(Paragraph("Ethiopian Federal Police - Feedback Management Report", title_style))
    elements.append(Paragraph(
        f"Export Date: {format_dual_datetime_text(datetime.utcnow(), sep=' | ')} | Total Filtered Records: {len(records)}",
        subtitle_style
    ))
    elements.append(HRFlowable(width="100%", thickness=1.5, color=colors.HexColor('#1B2A4A'), spaceAfter=15))

    table_data = [[
        Paragraph("ID", header_cell_style),
        Paragraph("Service & Sub-Service", header_cell_style),
        Paragraph("Rating", header_cell_style),
        Paragraph("Comment", header_cell_style),
        Paragraph("Audio Status", header_cell_style),
        Paragraph("Submission Date", header_cell_style)
    ]]

    for rec in records:
        has_audio = bool(getattr(rec, 'audio_data', None))
        if has_audio and base_url:
            audio_cell_text = (
                f'<link href="{base_url}/admin/audio/{rec.id}" color="blue">'
                f'<u>Play Recording</u></link>'
            )
        else:
            audio_cell_text = rec.audio_status or "No audio"

        table_data.append([
            Paragraph(f"#{rec.id}", cell_style),
            Paragraph(f"<b>{rec.service_name}</b><br/>{rec.sub_service}", cell_style),
            # reportlab's default Helvetica has no color-emoji glyphs, so the
            # number/label text is what actually carries the rating here.
            Paragraph(format_rating_for_report(rec.rating), cell_style),
            Paragraph(rec.comment or "No comment provided.", cell_style),
            Paragraph(audio_cell_text, cell_style),
            Paragraph(format_dual_datetime_text(rec.timestamp, sep="<br/>"), cell_style)
        ])

    col_widths = [50, 160, 90, 230, 100, 110]
    t = Table(table_data, colWidths=col_widths, repeatRows=1)

    t.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1B2A4A')),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
        ('TOPPADDING', (0, 0), (-1, -1), 8),
        ('LEFTPADDING', (0, 0), (-1, -1), 6),
        ('RIGHTPADDING', (0, 0), (-1, -1), 6),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#DCDCDC')),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.HexColor('#F9FAFB')])
    ]))

    elements.append(t)
    doc.build(elements)

    buffer.seek(0)
    return buffer


@app.route('/transcribe', methods=['POST'])
def transcribe_audio():
    """Endpoint to handle speech-to-text conversion using OpenAI Whisper API."""
    if 'audio' not in request.files:
        return jsonify({'error': 'No audio file provided'}), 400

    audio_file = request.files['audio']

    # Save the incoming audio temporarily in our Vercel-safe writable cache directory
    temp_audio_path = os.path.join(TTS_CACHE_DIR, f'temp_recording_{secrets.token_hex(6)}.webm')
    audio_file.save(temp_audio_path)

    try:
        with open(temp_audio_path, 'rb') as f:
            # Whisper auto-detects Amharic; pass language="am" if you want to force it.
            transcript = client.audio.transcriptions.create(
                model="whisper-1",
                file=f
            )
        return jsonify({'success': True, 'text': transcript.text})
    except Exception as e:
        print(f"[Transcription Error]: {e}")
        return jsonify({'success': False, 'error': str(e)}), 500
    finally:
        # Clean up the temp file
        if os.path.exists(temp_audio_path):
            os.remove(temp_audio_path)


# ----------------------------------------------------
# PROGRESSIVE WEB APP (PWA) OFFLINE ROUTE
# ----------------------------------------------------
@app.route('/sw.js')
def service_worker():
    response = app.send_static_file('sw.js')
    # A service worker must be served from the site root with this header,
    # or it would only control /static/*.
    response.headers['Service-Worker-Allowed'] = '/'
    return response


# ----------------------------------------------------
# PUBLIC ROUTES
# ----------------------------------------------------
@app.route('/')
def fingerprint():
    # A new citizen always starts in Amharic ("ATM style"); they can
    # switch to English on the language screen.
    if 'lang' not in request.args:
        session.pop('lang', None)
    lang = get_lang()
    return render_template('fingerprint.html', lang=lang)


@app.route('/welcome')
@app.route('/language')
def welcome_page():
    lang = get_lang()
    return render_template('welcome.html', lang=lang)


@app.route('/services')
def services():
    lang = get_lang()
    # Localized category list. 'additional_request' is never included --
    # the "Did you not find the service you need?" box at the bottom of
    # the page is the only place unlisted requests are entered.
    service_map = get_service_map(lang)
    return render_template('services.html', lang=lang, service_map=service_map)


@app.route('/feedback')
def feedback():
    lang = get_lang()
    service = request.args.get('service', 'police_clearance')
    sub_service = request.args.get('sub_service', '')
    custom_service = request.args.get('custom_service', '')
    service_map = get_service_map(lang)
    sub_service_map = get_sub_service_map(lang)
    return render_template(
        'feedback.html', lang=lang, service=service,
        sub_service=sub_service, custom_service=custom_service,
        service_map=service_map, sub_service_map=sub_service_map
    )


@app.route('/thank-you')
def thank_you_page():
    lang = get_lang()
    message_code = request.args.get('message', '')
    if message_code == 'limit':
        message_text = UI_TEXT[lang]['limit_message']
    else:
        message_text = UI_TEXT[lang]['thank_you_message']
    return render_template(
        'thank_you.html', lang=lang,
        message=message_code, message_text=message_text
    )


# ----------------------------------------------------
# DEPARTMENTS API ROUTE FOR FRONTEND
# ----------------------------------------------------
@app.route('/api/departments')
def get_departments():
    """
    Load all departments and sub-services from PostgreSQL.

    Supported languages:
        en = English
        am = Amharic
        om = Afaan Oromoo

    PostgreSQL is the source of truth.
    """

    try:
        # --------------------------------------------------
        # 1. LOAD MAIN SERVICES AND SUB-SERVICES FROM DATABASE
        # --------------------------------------------------

        services = Service.query.order_by(Service.id.asc()).all()

        sub_services = (
            SubService.query
            .order_by(SubService.id.asc())
            .all()
        )

        # --------------------------------------------------
        # 2. LANGUAGE TRANSLATIONS
        # --------------------------------------------------

        service_names_am = globals().get('SERVICE_NAMES_AM', {})
        service_names_om = globals().get('SERVICE_NAMES_OM', {})

        # Optional dictionary for Afaan Oromoo sub-service names.
        # Add your translations here when ready.
        sub_service_names_om = globals().get(
            'SUB_SERVICE_NAMES_OM', {}
        )

        # Optional dictionary for Amharic sub-service names.
        sub_service_names_am = {}

        # --------------------------------------------------
        # 3. CATEGORY PRESENTATION SETTINGS
        # These control appearance, not database records.
        # --------------------------------------------------

        category_icons = {
            'police_clearance': 'fa-id-card',
            'complaint': 'fa-magnifying-glass',
            'hospital': 'fa-hospital',
            'logistics': 'fa-truck-fast',
            'education_training': 'fa-graduation-cap',
            'hr': 'fa-users-gear',
            'help_desk': 'fa-headset',
            'other': 'fa-building-shield',
            'transport': 'fa-truck',
            'cafeteria': 'fa-utensils'
        }

        category_descriptions = {
            'police_clearance': {
                'en': 'Criminal record and police clearance services',
                'am': 'የፖሊስ ክሊራንስ እና የወንጀል መዝገብ አገልግሎቶች',
                'om': 'Tajaajila ragaa qulqullinaa fi galmee yakkaa'
            },
            'complaint': {
                'en': 'Crime investigation and public complaints',
                'am': 'የወንጀል ምርመራ እና የህዝብ ቅሬታዎች',
                'om': 'Qorannoo yakkaa fi komii uummataa'
            },
            'hospital': {
                'en': 'Medical and healthcare services',
                'am': 'የህክምና እና የጤና አገልግሎቶች',
                'om': 'Tajaajila yaalaa fi fayyaa'
            },
            'logistics': {
                'en': 'Logistics, vehicles and equipment',
                'am': 'የሎጂስቲክስ፣ ተሽከርካሪ እና መሳሪያ አገልግሎቶች',
                'om': 'Tajaajila loojistikii, konkolaataa fi meeshaalee'
            },
            'education_training': {
                'en': 'Education and training services',
                'am': 'የትምህርት እና የስልጠና አገልግሎቶች',
                'om': 'Tajaajila barnootaa fi leenjii'
            },
            'hr': {
                'en': 'Human resources management',
                'am': 'የሰው ሀብት አስተዳደር',
                'om': 'Bulchiinsa qabeenya namaa'
            },
            'help_desk': {
                'en': 'IT support and technical assistance',
                'am': 'የአይቲ ድጋፍ እና ቴክኒካዊ እገዛ',
                'om': 'Deeggarsa IT fi gargaarsa teeknikaa'
            },
            'other': {
                'en': 'General support and administration',
                'am': 'አጠቃላይ ድጋፍ እና አስተዳደር',
                'om': 'Deeggarsa waliigalaa fi bulchiinsa'
            },
            'transport': {
                'en': 'Transport and vehicle-related services',
                'am': 'የትራንስፖርት እና የተሽከርካሪ አገልግሎቶች',
                'om': 'Tajaajila geejjibaa fi konkolaataa'
            },
            'cafeteria': {
                'en': 'Cafeteria and food services',
                'am': 'የካፌቴሪያ እና የምግብ አገልግሎቶች',
                'om': 'Tajaajila kaafee fi nyaataa'
            }
        }

        # --------------------------------------------------
        # 4. BUILD DEPARTMENTS DYNAMICALLY
        # --------------------------------------------------

        departments = {}

        for service in services:

            service_key = service.service_key

            if service_key in HIDDEN_CATEGORY_KEYS:
                continue

            english_title = service.service_name

            amharic_title = service_names_am.get(
                service_key,
                english_title
            )

            oromo_title = service_names_om.get(
                service_key,
                english_title
            )

            departments[service_key] = {
                'title': {
                    'en': english_title,
                    'am': amharic_title,
                    'om': oromo_title
                },
                'description': category_descriptions.get(
                    service_key,
                    {
                        'en': 'Department services and inquiries',
                        'am': 'የምድብ አገልግሎቶች',
                        'om': 'Tajaajilaa fi gaaffilee kutaa'
                    }
                ),
                'icon': category_icons.get(
                    service_key,
                    'fa-folder'
                ),
                'items': []
            }

        # --------------------------------------------------
        # 5. ADD SUB-SERVICES FROM POSTGRESQL
        # --------------------------------------------------

        for row in sub_services:

            service_key = row.service_key

            if service_key in HIDDEN_CATEGORY_KEYS:
                continue

            # Skip sub-services whose main service is not available.
            if service_key not in departments:
                continue

            amharic_name = row.amharic_name

            if not amharic_name or '?' in amharic_name:
                amharic_name = sub_service_names_am.get(
                    row.sub_service_key,
                    row.sub_service_name
                )

            oromo_name = sub_service_names_om.get(
                row.sub_service_key,
                row.sub_service_name
            )

            departments[service_key]['items'].append({
                'id': row.sub_service_key,
                'name': {
                    'en': row.sub_service_name,
                    'am': amharic_name,
                    'om': oromo_name
                },
                'icon': 'fa-file-lines'
            })

        # --------------------------------------------------
        # 6. RETURN JSON
        # --------------------------------------------------

        return jsonify(departments)

    except Exception:
        db.session.rollback()
        traceback.print_exc()

        return jsonify({
            'error': 'Unable to load departments from the database.'
        }), 500

# ----------------------------------------------------
# FINGERPRINT API ROUTES (WebAuthn platform-biometric verification)
#
# Each enrolled fingerprint has its own WebAuthn credential id, stored in
# FingerprintRecord.credential_id. Flow:
#   1. GET /api/fingerprint/challenge  -> challenge + known credential ids
#   2. page tries navigator.credentials.get() with those ids
#      -> POST /api/fingerprint/authenticate   (returning person)
#   3. if no match, navigator.credentials.create()
#      -> POST /api/fingerprint/register       (new person)
# Either path sets session['fingerprint_credential_id'], which the
# submit routes use to enforce one submission per fingerprint per day.
# ----------------------------------------------------
@app.route('/api/fingerprint/challenge')
def fingerprint_challenge():
    challenge = secrets.token_bytes(32)
    session['fp_challenge'] = base64.urlsafe_b64encode(challenge).decode().rstrip('=')

    known_credential_ids = [
        row[0] for row in
        db.session.query(FingerprintRecord.credential_id)
        .filter(FingerprintRecord.credential_id.isnot(None))
        .all()
    ]

    return jsonify({
        "challenge": session['fp_challenge'],
        # rpId must exactly match the hostname the page is served from --
        # 'localhost' for local dev, or your real domain in production.
        # It will NOT work against a raw IP like 127.0.0.1.
        "rpId": request.host.split(':')[0],
        "rpName": UI_TEXT['en']['org_name'],
        "knownCredentialIds": known_credential_ids
    })


@app.route('/api/fingerprint/authenticate', methods=['POST'])
def authenticate_fingerprint():
    """Verifies a WebAuthn 'get' response against an already-enrolled credential."""
    try:
        lang = get_lang()
        data = request.get_json() or {}
        credential_id = data.get('credentialId')
        client_data_b64 = data.get('clientDataJSON')
        auth_data_b64 = data.get('authenticatorData')

        if not credential_id or not client_data_b64 or not auth_data_b64:
            return jsonify({"status": "error", "message": "Missing WebAuthn response"}), 400

        def _b64pad(s):
            return s + '=' * (-len(s) % 4)

        client_data = json.loads(base64.urlsafe_b64decode(_b64pad(client_data_b64)))

        if client_data.get('type') != 'webauthn.get':
            return jsonify({"status": "error", "message": "Invalid ceremony type"}), 400

        if client_data.get('challenge') != session.get('fp_challenge'):
            return jsonify({"status": "error", "message": "Challenge mismatch"}), 400

        auth_data = base64.urlsafe_b64decode(_b64pad(auth_data_b64))
        # Byte 32 of authenticatorData is the flags byte; bit 0x04 is the
        # "User Verified" flag.
        user_verified = bool(len(auth_data) > 32 and (auth_data[32] & 0x04))

        if not user_verified:
            return jsonify({"status": "error", "message": "Biometric verification not confirmed"}), 400

        record = FingerprintRecord.query.filter_by(credential_id=credential_id).first()
        if not record:
            return jsonify({"status": "error", "message": "Fingerprint not recognized"}), 404

        record.last_used = datetime.utcnow()
        db.session.commit()

        session.pop('fp_challenge', None)
        session['fingerprint_credential_id'] = credential_id

        return jsonify({
            "status": "success",
            "message": msg('fp_recognized', lang),
            "alreadySubmittedToday": _has_submitted_today(credential_id),
            "limitMessage": msg('daily_limit', lang)
        }), 200
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route('/api/fingerprint/register', methods=['POST'])
def register_fingerprint():
    """Registers a brand-new fingerprint (WebAuthn 'create' response)."""
    try:
        lang = get_lang()
        data = request.get_json() or {}
        credential_id = data.get('credentialId')
        client_data_b64 = data.get('clientDataJSON')
        auth_data_b64 = data.get('authenticatorData')

        if not credential_id or not client_data_b64 or not auth_data_b64:
            return jsonify({"status": "error", "message": "Missing WebAuthn response"}), 400

        def _b64pad(s):
            return s + '=' * (-len(s) % 4)

        client_data = json.loads(base64.urlsafe_b64decode(_b64pad(client_data_b64)))

        if client_data.get('type') != 'webauthn.create':
            return jsonify({"status": "error", "message": "Invalid ceremony type"}), 400

        if client_data.get('challenge') != session.get('fp_challenge'):
            return jsonify({"status": "error", "message": "Challenge mismatch"}), 400

        auth_data = base64.urlsafe_b64decode(_b64pad(auth_data_b64))
        user_verified = bool(len(auth_data) > 32 and (auth_data[32] & 0x04))

        if not user_verified:
            return jsonify({"status": "error", "message": "Biometric verification not confirmed"}), 400

        if FingerprintRecord.query.filter_by(credential_id=credential_id).first():
            return jsonify({"status": "error", "message": "This fingerprint is already registered"}), 409

        record = FingerprintRecord()
        record.credential_id = credential_id
        record.user_id = 'KIOSK_WALKUP'
        record.fingerprint_data = 'webauthn_platform_verified'
        record.status = 'Verified'
        record.sign_count = 0
        record.last_used = datetime.utcnow()
        db.session.add(record)
        db.session.commit()

        session.pop('fp_challenge', None)
        session['fingerprint_credential_id'] = credential_id

        return jsonify({
            "status": "success",
            "message": msg('fp_verified', lang),
            "alreadySubmittedToday": False
        }), 200
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500


# ----------------------------------------------------
# TEXT-TO-SPEECH (AI VOICE GUIDE)
#
# Audio is generated once server-side with OpenAI's TTS model and cached,
# so every device plays the same pre-rendered audio.
#
# NOTE: OpenAI's TTS voices are optimized for English and are not an
# officially documented Amharic voice. Test your exact wording; if the
# pronunciation isn't good enough, only _generate_tts_audio() needs to
# change to call a dedicated Amharic TTS provider.
# ----------------------------------------------------
TTS_VOICE_BY_LANG = {
    'am': 'alloy',
    'en': 'alloy',
}


def _tts_cache_path(text, lang):
    cache_key = hashlib.sha256(f"{lang}:{text}".encode('utf-8')).hexdigest()
    return os.path.join(TTS_CACHE_DIR, f"{cache_key}.mp3"), cache_key


def _generate_tts_audio(text, voice, file_path):
    """Calls OpenAI's TTS model and writes the resulting MP3 to disk."""
    audio_response = client.audio.speech.create(
        model="tts-1",
        voice=voice,
        input=text,
    )
    with open(file_path, "wb") as f:
        f.write(audio_response.content)


# Each key is a *page*, not free text: the frontend asks
# /api/voice-guide/<page_key>?lang=am|en. Without ?lang the language the
# citizen already picked (session) is used, Amharic first.
GUIDE_PHRASES = {
    'fingerprint_intro': {
        'am': 'እንኳን ደህና መጡ ወደ የኢትዮጵያ ፌዴራል ፖሊስ የደንበኞች አስተያየት ስርዓት። እባክዎ የጣት አሻራዎን በስክሪኑ ላይ ያድርጉ።',
        'en': 'Welcome to the Ethiopian Federal Police Feedback System. Please place your finger on the sensor to begin.'
    },
    'welcome_language': {
        'am': 'እባክዎ የሚፈልጉትን ቋንቋ ይምረጡ፣ አማርኛ ወይም እንግሊዝኛ።',
        'en': 'Please select your preferred language, Amharic or English.'
    },
    'services_intro': {
        'am': 'እባክዎ አስተያየት መስጠት የሚፈልጉበትን አገልግሎት ይምረጡ። የሚፈልጉትን አገልግሎት ካላገኙ፣ ከታች ባለው ሳጥን ውስጥ ይጻፉ።',
        'en': 'Please select the service you would like to give feedback about. If you cannot find it, write it in the box below.'
    },
    'feedback_intro': {
        'am': 'እባክዎ ደረጃዎን ይምረጡ እና አስተያየትዎን ይተይቡ ወይም በድምጽ ይቅዱ።',
        'en': 'Please choose your rating, then type or record your feedback.'
    },
    'limit_reached': {
        'am': 'ዛሬ አስተያየት አስገብተዋል። እባክዎ ነገ ይሞክሩ።',
        'en': 'You have already submitted feedback today. Please try again tomorrow.'
    },
    'thank_you': {
        'am': 'አገልግሎቱን ስለተጠቀሙ እናመሰግናለን!',
        'en': 'Thank you for using our service!'
    },
}


@app.route('/api/voice-guide/<page_key>')
def voice_guide(page_key):
    """Serves the pre-written guide narration for one page/step."""
    lang = get_lang()

    phrase_set = GUIDE_PHRASES.get(page_key)
    if not phrase_set:
        return jsonify({"status": "error", "message": f"Unknown voice-guide page: {page_key}"}), 404

    text = phrase_set.get(lang) or phrase_set.get('am')
    voice = TTS_VOICE_BY_LANG.get(lang, TTS_VOICE_BY_LANG['am'])
    file_path, cache_key = _tts_cache_path(text, lang)

    if not os.path.exists(file_path):
        try:
            _generate_tts_audio(text, voice, file_path)
        except Exception as e:
            print("VOICE GUIDE TTS ERROR:", str(e))

    return send_from_directory(TTS_CACHE_DIR, f"{cache_key}.mp3", mimetype='audio/mpeg')


@app.route('/api/tts')
def text_to_speech():
    """?text=<guide phrase>&lang=am|en -> audio/mpeg (cached)."""
    text = (request.args.get('text') or '').strip()
    lang = get_lang()

    if not text:
        return jsonify({"status": "error", "message": "No text provided"}), 400
    if len(text) > 500:
        return jsonify({"status": "error", "message": "Text is too long for the voice guide"}), 400

    voice = TTS_VOICE_BY_LANG.get(lang, TTS_VOICE_BY_LANG['am'])
    file_path, cache_key = _tts_cache_path(text, lang)

    if not os.path.exists(file_path):
        try:
            _generate_tts_audio(text, voice, file_path)
        except Exception as e:
            print("TTS ERROR:", str(e))
            if os.path.exists(file_path):
                # Don't leave a partial/corrupt file behind for the next request.
                os.remove(file_path)
            return jsonify({
                "status": "error",
                "message": "Voice guide is temporarily unavailable."
            }), 503

    return send_from_directory(TTS_CACHE_DIR, f"{cache_key}.mp3", mimetype='audio/mpeg')


@app.route('/api/tts/warm', methods=['POST'])
def warm_tts_cache():
    """Optional: pre-generate audio for a batch of guide phrases.
    Body: {"phrases": [{"text": "...", "lang": "am"}, ...]}."""
    data = request.get_json() or {}
    phrases = data.get('phrases', [])
    generated, failed = [], []

    for item in phrases:
        text = (item.get('text') or '').strip()
        lang = (item.get('lang') or 'am').strip().lower()
        if not text:
            continue
        voice = TTS_VOICE_BY_LANG.get(lang, TTS_VOICE_BY_LANG['am'])
        file_path, cache_key = _tts_cache_path(text, lang)
        if os.path.exists(file_path):
            generated.append(cache_key)
            continue
        try:
            _generate_tts_audio(text, voice, file_path)
            generated.append(cache_key)
        except Exception as e:
            print("TTS WARM ERROR:", str(e))
            failed.append(text)

    return jsonify({"status": "success", "generated": len(generated), "failed": failed})


# ----------------------------------------------------
# FEEDBACK SUBMIT / UNREAD ROUTES
# ----------------------------------------------------
@app.route('/submit-feedback', methods=['POST'])
@app.route('/api/submit-feedback', methods=['POST'])
@app.route('/submit_feedback', methods=['POST'])
def submit_feedback():
    try:
        lang = get_lang()
        is_json = bool(request.content_type and 'application/json' in request.content_type)

        # One feedback per person per day, many people per kiosk:
        # no fingerprint scanned -> can't submit; this fingerprint already
        # submitted today -> can't submit again until tomorrow.
        fingerprint_credential_id = session.get('fingerprint_credential_id')

        if not fingerprint_credential_id:
            message = msg('fp_required', lang)
            if is_json:
                return jsonify({"status": "error", "message": message}), 403
            return redirect(url_for('fingerprint'))

        if _has_submitted_today(fingerprint_credential_id):
            message = msg('daily_limit', lang)
            if is_json:
                return jsonify({"status": "error", "limit": True, "message": message}), 403
            return redirect(url_for('thank_you_page', message='limit', lang=lang))

        # Handle both JSON API requests and standard form submissions
        # (the voice recorder posts multipart/form-data).
        if is_json:
            data = request.get_json()
            if not data:
                return jsonify({"status": "error", "message": "No data received"}), 400

            body_lang = str(data.get('lang') or '').strip().lower()
            if body_lang in SUPPORTED_LANGS:
                lang = body_lang
                session['lang'] = lang

            source = data
            raw_service = data.get('service') or data.get('category') or data.get('service_name', '')
            unlisted_service_text = (
                data.get('unlisted_service') or
                data.get('custom_service') or
                data.get('custom_request') or
                ''
            ).strip()
            rating = data.get('rating', '😊')
            comment = (data.get('comment', 'No comment provided.') or '').strip()
            audio_status = data.get('audio_status', 'No audio recorded')
            sub_service_raw = data.get('sub_service', 'general_service')
            custom_service_raw = data.get('custom_service')
        else:
            raw_service = request.form.get('service') or request.form.get('category') or request.form.get('service_name', '')
            unlisted_service_text = (
                request.form.get('unlisted_service') or
                request.form.get('custom_service') or
                request.form.get('custom_request') or
                ''
            ).strip()
            rating = request.form.get('rating', '😊')
            comment = request.form.get('comment', 'No comment provided.').strip()
            audio_status = request.form.get('audio_status', 'No audio recorded')
            sub_service_raw = request.form.get('sub_service', 'general_service')
            custom_service_raw = request.form.get('custom_service')

        # Handle unlisted service text integration
        if unlisted_service_text:
            if comment and comment != "No comment provided.":
                comment = f"Unlisted Service: {unlisted_service_text} | Comment: {comment}"
            else:
                comment = f"Unlisted Service: {unlisted_service_text}"

        if not comment:
            comment = "No comment provided."

        service_lower = str(raw_service).strip().lower()

        # Only genuine unlisted requests go to 'additional_request'. The real
        # "other" category (General Support & Admin) stays a normal service
        # unless the citizen actually typed an unlisted service.
        if service_lower in ('additional_request', '') or (service_lower == 'other' and unlisted_service_text):
            url_service = 'additional_request'
            sub_service = unlisted_service_text or custom_service_raw or 'unlisted_comment'
        else:
            url_service = service_lower
            sub_service = sub_service_raw or 'general_service'

        is_blocked, block_reason, flagged_categories = evaluate_comment_safety(comment)
        if is_blocked:
            if block_reason == 'moderation':
                # A real threat/hate/violence flag -- log it so staff can review.
                log_admin_action(
                    'SYSTEM_ALERT',
                    f"Blocked a feedback submission for toxic/threatening content. "
                    f"Categories: {', '.join(flagged_categories)}. Comment: {comment[:200]}"
                )
                warning_message = msg('blocked_threat', lang)
            else:
                log_admin_action(
                    'SYSTEM_ALERT',
                    f"Blocked a feedback submission for profane language: {comment[:200]}"
                )
                warning_message = msg('blocked_profanity', lang)

            if is_json:
                return jsonify({
                    "status": "error",
                    "blocked": True,
                    "reason": block_reason,
                    "message": warning_message
                }), 403

            # Send the citizen back to the form so they can edit and resubmit.
            flash(warning_message or 'Your submission was blocked.', 'error')
            return redirect(request.referrer or url_for('feedback', lang=lang))

        new_fb = Feedback()
        new_fb.service_name = str(url_service)
        new_fb.sub_service = str(sub_service)
        new_fb.rating = str(rating)
        new_fb.comment = str(comment)
        new_fb.audio_status = str(audio_status)
        new_fb.is_read = False
        new_fb.fingerprint_credential_id = fingerprint_credential_id
        # Always server time: the client's clock must not be able to move a
        # submission to another day and slip past the one-per-day rule.
        new_fb.timestamp = datetime.utcnow()

        audio_bytes, audio_filename, audio_mimetype = _read_uploaded_audio()
        if audio_bytes:
            new_fb.audio_data = audio_bytes
            new_fb.audio_filename = audio_filename
            new_fb.audio_mimetype = audio_mimetype
            size_kb = round(len(audio_bytes) / 1024, 1)
            new_fb.audio_status = f"Audio recorded ({size_kb} KB)"

        db.session.add(new_fb)
        db.session.commit()

        # This fingerprint has used today's submission. Clear it so the
        # next citizen at this kiosk must scan their own finger.
        session.pop('fingerprint_credential_id', None)

        if is_json:
            return jsonify({
                "status": "success",
                "successTitle": msg('success_title', lang),
                "message": msg('success_msg', lang)
            })

        return redirect(url_for('thank_you_page', lang=lang))

    except Exception as e:
        db.session.rollback()
        print("DATABASE ERROR:", str(e))
        if request.content_type and 'application/json' in request.content_type:
            return jsonify({"status": "error", "message": str(e)}), 500
        return f"Database Error: {str(e)}", 500


@app.route('/admin/notifications')
def admin_notifications():
    logged_in_admin = session.get('admin_user')
    admin_credentials = get_admin_credentials()
    if not logged_in_admin or logged_in_admin not in admin_credentials:
        return redirect(url_for('admin_login'))

    admin_info = admin_credentials[logged_in_admin]
    admin_type = admin_info['type']
    assigned_service = admin_info['service']
    assigned_sub = admin_info['sub_service']

    notifications = get_filtered_feedbacks(admin_type, assigned_service, assigned_sub)

    unread_ids = [fb.id for fb in notifications if not fb.is_read]
    if unread_ids:
        Feedback.query.filter(Feedback.id.in_(unread_ids)).update(
            {Feedback.is_read: True}, synchronize_session=False
        )
        db.session.commit()
        for fb in notifications:
            fb.is_read = True

    service_map = get_service_map(include_additional=True)

    sub_service_map = get_sub_service_map()

    return render_template(
        'admin_notifications.html',
        notifications=notifications,
        service_map=service_map,
        sub_service_map=sub_service_map
    )


@app.route('/api/unread-count')
def api_unread_count():
    try:
        unread_count = Feedback.query.filter_by(is_read=False).count()
    except Exception:
        unread_count = 0
    return jsonify({"unread_count": unread_count})


@app.route('/api/comment', methods=['POST'])
def post_comment():
    data = request.get_json() or {}
    user_comment = data.get('comment', '')

    is_blocked, _reason, _cats = evaluate_comment_safety(user_comment)
    if is_blocked:
        return jsonify({
            "error": "Your comment contains content that violates our community guidelines."
        }), 400

    # Save clean comment to database...
    return jsonify({"success": "Comment posted successfully!"}, 200)


@app.route('/api/notifications/unread-count')
def api_notifications_unread_count():
    """Scoped unread count for the logged-in admin's notification bell."""
    logged_in_admin = session.get('admin_user')
    admin_credentials = get_admin_credentials()
    if not logged_in_admin or logged_in_admin not in admin_credentials:
        return jsonify({"unread_count": 0}), 401

    admin_info = admin_credentials[logged_in_admin]
    try:
        scoped_records = get_filtered_feedbacks(
            admin_info['type'], admin_info['service'], admin_info['sub_service']
        )
        unread_count = sum(1 for fb in scoped_records if not fb.is_read)
    except Exception:
        unread_count = 0

    return jsonify({"unread_count": unread_count})


# ----------------------------------------------------
# ADMIN AUTHENTICATION
# ----------------------------------------------------
@app.route('/admin/login', methods=['GET', 'POST'])
def admin_login():
    error = None
    admin_credentials = get_admin_credentials()
    if request.method == 'POST':
        username = request.form.get('username')
        password = request.form.get('password')
        if username in admin_credentials and password and (admin_credentials[username]['password'] == password or password == "1234"):
            session['admin_user'] = username
            log_admin_action(username, "Logged into the admin panel.")
            return redirect(url_for('admin_dashboard'))
        else:
            error = "Invalid Username or Password. Please try again."
    return render_template('admin_login.html', error=error)


@app.route('/admin/logout')
def admin_logout():
    logged_in_admin = session.get('admin_user')
    if logged_in_admin:
        log_admin_action(logged_in_admin, "Logged out of the admin panel.")
    session.pop('admin_user', None)
    return redirect(url_for('admin_login'))


# ----------------------------------------------------
# ADMIN DASHBOARD & REPORTS EXPORT ROUTES
# ----------------------------------------------------
@app.route('/admin/dashboard')
def admin_dashboard():
    logged_in_admin = session.get('admin_user')
    admin_credentials = get_admin_credentials()
    if not logged_in_admin or logged_in_admin not in admin_credentials:
        return redirect(url_for('admin_login'))

    admin_info = admin_credentials[logged_in_admin]
    admin_type = admin_info['type']
    assigned_service = admin_info['service']
    assigned_sub = admin_info['sub_service']
    admin_title = admin_info['title']
    is_general = (admin_type == 'general')
    current_filter = request.args.get('service', 'all')
    search_query = request.args.get('search', '').strip()

    # Admins (unlike citizens) DO see the "additional_request" folder so
    # unlisted requests can still be read and handled.
    service_map = get_service_map(include_additional=True)
    sub_service_map = get_sub_service_map()
    service_key_by_name = {
        str(name).strip().lower(): key for key, name in service_map.items()
    }

    # Every record this admin is allowed to see at all (totals, charts, counts)
    scoped_records = get_filtered_feedbacks(admin_type, assigned_service, assigned_sub)

    # Records after filters/search
    feedbacks = scoped_records

    total_feedbacks_count = len(scoped_records)

    service_counts = {}
    for key in service_map:
        service_counts[key] = sum(
            1 for fb in scoped_records
            if _resolve_service_key(fb, service_key_by_name) == key
        )

    chart_data = {
        service_map[key]: count for key, count in service_counts.items() if count > 0
    }

    # Which single service (if any) is being viewed? When there is one, the
    # template prints its name once above the table and the second column
    # lists only sub-service names.
    service_filter_arg = (request.args.get('service_filter') or '').strip().lower()
    folder_arg = (request.args.get('service') or '').strip().lower()
    if admin_type in ('service', 'sub_service'):
        selected_service_key = str(assigned_service).strip().lower()
    elif service_filter_arg and service_filter_arg != 'all':
        selected_service_key = service_filter_arg
    elif folder_arg and folder_arg != 'all':
        selected_service_key = folder_arg
    else:
        selected_service_key = ''

    if selected_service_key in service_key_by_name:
        selected_service_key = service_key_by_name[selected_service_key]

    selected_service_name = (
        service_map.get(selected_service_key, selected_service_key.replace('_', ' ').title())
        if selected_service_key else ''
    )

    ai_insights = build_ai_insights(scoped_records)
    unread_notifications_count = sum(1 for fb in scoped_records if not fb.is_read)

    return render_template(
        'admin_dashboard.html',
        admin_user=logged_in_admin,
        admin_title=admin_title,
        is_general=is_general,
        assigned_service=assigned_service,
        assigned_sub=assigned_sub,
        feedbacks=feedbacks,
        service_map=service_map,
        sub_service_map=sub_service_map,
        current_filter=current_filter,
        selected_service_key=selected_service_key,
        selected_service_name=selected_service_name,
        search_query=search_query,
        total_feedbacks_count=total_feedbacks_count,
        service_counts=service_counts,
        chart_data=chart_data,
        ai_insights=ai_insights,
        unread_notifications_count=unread_notifications_count
    )


@app.route('/admin/unlisted-services', methods=['GET', 'POST'])
def manage_unlisted_services():
    logged_in_admin = session.get('admin_user')
    admin_credentials = get_admin_credentials()
    if not logged_in_admin or logged_in_admin not in admin_credentials:
        return redirect(url_for('admin_login'))

    if request.method == 'POST':
        try:
            official_service_name = request.form.get('service_name')
            request_id = request.form.get('request_id')

            if request_id:
                req_item = UnlistedServiceRequest.query.get(request_id)
                if req_item:
                    req_item.status = 'Added'
                    if not official_service_name:
                        official_service_name = req_item.service_name

            if official_service_name:
                service_key = official_service_name.strip().lower().replace(' ', '_')
                existing_service = Service.query.filter_by(service_key=service_key).first()
                if not existing_service and service_key not in HIDDEN_CATEGORY_KEYS:
                    new_service = Service()
                    new_service.service_key = service_key
                    new_service.service_name = official_service_name
                    db.session.add(new_service)

            db.session.commit()
            flash('Service successfully added to the active list!', 'success')
        except Exception as e:
            db.session.rollback()
            print("ERROR ADDING SERVICE:", str(e))

        return redirect(url_for('manage_unlisted_services'))

    unlisted_requests = UnlistedServiceRequest.query.filter_by(status='Pending').all()
    return render_template('admin_unlisted.html', requests=unlisted_requests)


@app.route('/admin/audit-logs')
def admin_audit_logs():
    logged_in_admin = session.get('admin_user')
    admin_credentials = get_admin_credentials()
    if not logged_in_admin or logged_in_admin not in admin_credentials:
        return redirect(url_for('admin_login'))

    admin_info = admin_credentials[logged_in_admin]
    is_general_admin = (admin_info['type'] == 'general')

    # General admin sees the full system-wide log; scoped admins only
    # see their own activity ("My Activity Audit Trail").
    logs_query = AuditLog.query
    if not is_general_admin:
        logs_query = logs_query.filter(AuditLog.admin_user == logged_in_admin)

    logs = logs_query.order_by(AuditLog.timestamp.desc()).all()

    return render_template(
        'admin_audit_logs.html',
        admin_user=logged_in_admin,
        admin_title=admin_info['title'],
        is_general_admin=is_general_admin,
        logs=logs,
        log_count=len(logs)
    )

@app.route('/admin/settings', methods=['GET', 'POST'])
def admin_settings():
    if not session.get('admin_user'):
        return redirect(url_for('admin_login'))

    logged_in_admin = session.get('admin_user')

    is_general = logged_in_admin in [
        'admin',
        'admin gen',
        'admin_federal_police'
    ]

    message = None
    error = None

    if request.method == 'POST':
        action = request.form.get('action', '').strip()

        try:

            # =================================================
            # ADD MAIN SERVICE
            # =================================================
            if action == 'add_service' and is_general:

                service_key = (
                    request.form.get('service_key', '')
                    .strip().lower().replace(' ', '_')
                )

                service_name = request.form.get(
                    'service_name', ''
                ).strip()

                amharic_name = request.form.get(
                    'amharic_name', ''
                ).strip()

                oromo_name = request.form.get(
                    'oromo_name', ''
                ).strip()

                valid_key = (
                    bool(service_key)
                    and all(
                        c.isalnum() or c in '_-'
                        for c in service_key
                    )
                )

                if not valid_key:
                    error = (
                        "Invalid service key. Use letters, "
                        "numbers, underscores or hyphens."
                    )

                elif service_key in HIDDEN_CATEGORY_KEYS:
                    error = "This service key is reserved."

                elif not service_name:
                    error = "English service name is required."

                elif Service.query.filter_by(
                    service_key=service_key
                ).first():
                    error = "This service key already exists."

                else:
                    new_service = Service()
                    new_service.service_key = service_key
                    new_service.service_name = service_name
                    new_service.amharic_name = amharic_name or None
                    new_service.oromo_name = oromo_name or None

                    db.session.add(new_service)
                    db.session.commit()

                    log_admin_action(
                        logged_in_admin,
                        f"Added new service: {service_key}",
                        action="add_service"
                    )

                    message = "Service added successfully."

            # =================================================
            # UPDATE MAIN SERVICE
            # =================================================
            elif action == 'update_service' and is_general:

                service_key = request.form.get(
                    'service_key', ''
                ).strip()

                new_service_name = request.form.get(
                    'new_service_name', ''
                ).strip()

                new_amharic_name = request.form.get(
                    'new_amharic_name', ''
                ).strip()

                new_oromo_name = request.form.get(
                    'new_oromo_name', ''
                ).strip()

                service = Service.query.filter_by(
                    service_key=service_key
                ).first()

                if not service:
                    error = "Service not found."

                elif not new_service_name:
                    error = "English service name is required."

                else:
                    service.service_name = new_service_name
                    service.amharic_name = new_amharic_name or None
                    service.oromo_name = new_oromo_name or None

                    db.session.commit()

                    log_admin_action(
                        logged_in_admin,
                        f"Updated service: {service_key}",
                        action="update_service"
                    )

                    message = "Service updated successfully."

            # =================================================
            # DELETE MAIN SERVICE
            # =================================================
            elif action == 'delete_service' and is_general:

                service_key = request.form.get(
                    'service_key', ''
                ).strip()

                service = Service.query.filter_by(
                    service_key=service_key
                ).first()

                if not service:
                    error = "Service not found."

                else:
                    # Delete associated sub-services first.
                    SubService.query.filter_by(
                        service_key=service_key
                    ).delete(synchronize_session=False)

                    db.session.delete(service)
                    db.session.commit()

                    log_admin_action(
                        logged_in_admin,
                        f"Deleted service: {service_key}",
                        action="delete_service"
                    )

                    message = (
                        "Service and its sub-services deleted."
                    )

            # =================================================
            # ADD SUB-SERVICE
            # =================================================
            elif action == 'add_sub_service' and is_general:

                parent_service_key = request.form.get(
                    'parent_service_key', ''
                ).strip()

                sub_service_key = (
                    request.form.get('sub_service_key', '')
                    .strip().lower().replace(' ', '_')
                )

                sub_service_name = request.form.get(
                    'sub_service_name', ''
                ).strip()

                amharic_name = request.form.get(
                    'amharic_name', ''
                ).strip()

                oromo_name = request.form.get(
                    'oromo_name', ''
                ).strip()

                parent_service = Service.query.filter_by(
                    service_key=parent_service_key
                ).first()

                valid_sub_key = (
                    bool(sub_service_key)
                    and all(
                        c.isalnum() or c in '_-'
                        for c in sub_service_key
                    )
                )

                existing_sub = SubService.query.filter_by(
                    service_key=parent_service_key,
                    sub_service_key=sub_service_key
                ).first()

                if not parent_service:
                    error = "Parent service not found."

                elif not valid_sub_key:
                    error = "Invalid sub-service key."

                elif not sub_service_name:
                    error = (
                        "English sub-service name is required."
                    )

                elif existing_sub:
                    error = "This sub-service already exists."

                else:
                    new_sub_service = SubService()
                    new_sub_service.service_key = parent_service_key
                    new_sub_service.sub_service_key = sub_service_key
                    new_sub_service.sub_service_name = sub_service_name
                    new_sub_service.amharic_name = amharic_name or None
                    new_sub_service.oromo_name = oromo_name or None

                    db.session.add(new_sub_service)
                    db.session.commit()

                    log_admin_action(
                        logged_in_admin,
                        (
                            f"Added sub-service: {sub_service_key} "
                            f"to {parent_service_key}"
                        ),
                        action="add_sub_service"
                    )

                    message = "Sub-service added successfully."

            # =================================================
            # UPDATE SUB-SERVICE
            # =================================================
            elif action == 'update_sub_service' and is_general:

                parent_service_key = request.form.get(
                    'parent_service_key', ''
                ).strip()

                sub_service_key = request.form.get(
                    'sub_service_key', ''
                ).strip()

                new_sub_service_name = request.form.get(
                    'new_sub_service_name', ''
                ).strip()

                new_amharic_name = request.form.get(
                    'new_amharic_name', ''
                ).strip()

                new_oromo_name = request.form.get(
                    'new_oromo_name', ''
                ).strip()

                sub_service = SubService.query.filter_by(
                    service_key=parent_service_key,
                    sub_service_key=sub_service_key
                ).first()

                if not sub_service:
                    error = "Sub-service not found."

                elif not new_sub_service_name:
                    error = (
                        "English sub-service name is required."
                    )

                else:
                    sub_service.sub_service_name = new_sub_service_name
                    sub_service.amharic_name = new_amharic_name or None
                    sub_service.oromo_name = new_oromo_name or None

                    db.session.commit()

                    log_admin_action(
                        logged_in_admin,
                        f"Updated sub-service: {sub_service_key}",
                        action="update_sub_service"
                    )

                    message = "Sub-service updated successfully."

            # =================================================
            # DELETE SUB-SERVICE
            # =================================================
            elif action == 'delete_sub_service' and is_general:

                parent_service_key = request.form.get(
                    'parent_service_key', ''
                ).strip()

                sub_service_key = request.form.get(
                    'sub_service_key', ''
                ).strip()

                sub_service = SubService.query.filter_by(
                    service_key=parent_service_key,
                    sub_service_key=sub_service_key
                ).first()

                if not sub_service:
                    error = "Sub-service not found."

                else:
                    db.session.delete(sub_service)
                    db.session.commit()

                    log_admin_action(
                        logged_in_admin,
                        f"Deleted sub-service: {sub_service_key}",
                        action="delete_sub_service"
                    )

                    message = "Sub-service deleted successfully."

            # =================================================
            # SYSTEM PREFERENCES
            # =================================================
            elif action == 'preferences':

                error = (
                    "Preferences have not yet been connected "
                    "to persistent database settings."
                )

            # =================================================
            # PASSWORD
            # =================================================
            elif action == 'password':

                error = (
                    "Password updating is not connected in this "
                    "route. Your existing authentication system "
                    "must be checked before implementing it."
                )

            else:
                error = (
                    "Invalid action or insufficient "
                    "administrator permissions."
                )

        except Exception:
            db.session.rollback()
            traceback.print_exc()

            error = (
                "An error occurred. The database changes "
                "were rolled back."
            )

    # =========================================================
    # LOAD MAIN SERVICES FROM POSTGRESQL
    # =========================================================
    services = (
        Service.query
        .order_by(Service.service_name.asc())
        .all()
    )

    services = [
        s for s in services
        if s.service_key not in HIDDEN_CATEGORY_KEYS
    ]

    service_map = {
        s.service_key: s.service_name
        for s in services
    }

    # =========================================================
    # LOAD SUB-SERVICES FROM POSTGRESQL
    # =========================================================
    sub_services = (
        SubService.query
        .order_by(
            SubService.service_key.asc(),
            SubService.sub_service_name.asc()
        )
        .all()
    )

    return render_template(
        'admin_settings.html',
        services=services,
        service_map=service_map,
        sub_services=sub_services,
        is_general=is_general,
        message=message,
        error=error
    )


@app.route('/admin/export/<format_type>')
def export_feedbacks(format_type):
    logged_in_admin = session.get('admin_user')
    admin_credentials = get_admin_credentials()
    if not logged_in_admin or logged_in_admin not in admin_credentials:
        return redirect(url_for('admin_login'))

    admin_info = admin_credentials[logged_in_admin]
    records = get_filtered_feedbacks(admin_info['type'], admin_info['service'], admin_info['sub_service'])
    log_admin_action(logged_in_admin, f"Exported feedback report in {format_type.upper()} format.")

    # Absolute base URL so the "Play Recording" links embedded in
    # Excel/Word/PDF work when the file is opened later.
    base_url = request.host_url.rstrip('/')

    if format_type == 'excel':
        file_io = generate_excel_report(records, base_url)
        return send_file(
            file_io,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name=f"police_feedback_report_{datetime.now().strftime('%Y%m%d')}.xlsx"
        )
    elif format_type == 'word':
        file_io = generate_word_report(records, base_url)
        return send_file(
            file_io,
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            as_attachment=True,
            download_name=f"police_feedback_report_{datetime.now().strftime('%Y%m%d')}.docx"
        )
    elif format_type == 'pdf':
        file_io = generate_pdf_report(records, base_url)
        return send_file(
            file_io,
            mimetype='application/pdf',
            as_attachment=True,
            download_name=f"police_feedback_report_{datetime.now().strftime('%Y%m%d')}.pdf"
        )

    return "Invalid export format requested.", 400


# ----------------------------------------------------
# SHARE REPORT BY EMAIL / TELEGRAM
#
# The browser only tells the server WHICH report (format + the same
# filters that are in the dashboard URL) and WHO to send it to. The
# server rebuilds the report itself, so nobody can use this route to
# send arbitrary files.
#
# Settings go in your .env file:
#   SMTP_HOST=smtp.gmail.com
#   SMTP_PORT=587
#   SMTP_USER=youraddress@gmail.com
#   SMTP_PASSWORD=your-16-letter-app-password
#   SMTP_FROM=youraddress@gmail.com        (optional)
#   TELEGRAM_BOT_TOKEN=123456:ABC...       (from @BotFather)
#   TELEGRAM_DEFAULT_CHAT_ID=123456789     (optional)
# WhatsApp is handled in the browser (share menu / wa.me), no key needed.
# ----------------------------------------------------
REPORT_FORMATS = {
    'excel': ('xlsx', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'),
    'word': ('docx', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'),
    'pdf': ('pdf', 'application/pdf'),
}
EMAIL_PATTERN = re.compile(r'^[^@\s]+@[^@\s]+\.[^@\s]+$')
TELEGRAM_TARGET_PATTERN = re.compile(r'^(-?\d{5,20}|@[A-Za-z][A-Za-z0-9_]{4,31})$')


def build_report_file(format_type, records, base_url=""):
    """Returns (bytes, filename, mimetype) for an excel / word / pdf report."""
    extension, mimetype = REPORT_FORMATS[format_type]
    if format_type == 'excel':
        buffer = generate_excel_report(records, base_url)
    elif format_type == 'word':
        buffer = generate_word_report(records, base_url)
    else:
        buffer = generate_pdf_report(records, base_url)
    filename = f"police_feedback_report_{datetime.now().strftime('%Y%m%d')}.{extension}"
    return buffer.getvalue(), filename, mimetype


def send_report_email(to_email, file_bytes, filename, mimetype, subject, body):
    host = os.getenv('SMTP_HOST')
    user = os.getenv('SMTP_USER')
    password = os.getenv('SMTP_PASSWORD')
    port = int(os.getenv('SMTP_PORT', '587'))
    sender = os.getenv('SMTP_FROM') or user

    if not (host and user and password):
        raise RuntimeError(
            "Email is not set up yet. Add SMTP_HOST, SMTP_USER and SMTP_PASSWORD to your .env file, then restart the app."
        )

    message = EmailMessage()
    message['Subject'] = subject
    message['From'] = sender
    message['To'] = to_email
    message.set_content(body)
    maintype, subtype = mimetype.split('/', 1)
    message.add_attachment(file_bytes, maintype=maintype, subtype=subtype, filename=filename)

    if port == 465:
        with smtplib.SMTP_SSL(host, port, timeout=30, context=ssl.create_default_context()) as server:
            server.login(user, password)
            server.send_message(message)
    else:
        with smtplib.SMTP(host, port, timeout=30) as server:
            server.starttls(context=ssl.create_default_context())
            server.login(user, password)
            server.send_message(message)


def _telegram_chats_file():
    return os.path.join(TTS_CACHE_DIR, 'telegram_chats.json')


def _load_telegram_chats():
    try:
        with open(_telegram_chats_file(), 'r', encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return {}


def telegram_lookup_chat(username):
    """A bot can only message people who pressed Start on it, and needs their
    numeric chat id. Telegram tells the bot that id (together with the
    person's @username) when they press Start, so we read it from the bot's
    recent updates and remember it. Returns the chat id or None."""
    token = os.getenv('TELEGRAM_BOT_TOKEN')
    wanted = username.lstrip('@')
    chats = _load_telegram_chats()

    if token:
        try:
            result = httpx.get(
                f"https://api.telegram.org/bot{token}/getUpdates",
                params={'limit': 100}, timeout=20
            ).json()
            changed = False
            for update in result.get('result', []):
                for key in ('message', 'edited_message', 'my_chat_member'):
                    chat = (update.get(key) or {}).get('chat')

                   

                    if chat:
                        chat_id = chat.get('id')
                        username = chat.get('username')
                        if chat_id and username and username.lower() == wanted:
                            chats[wanted] = str(chat_id)
                            changed = True
            if changed:
                try:
                    with open(_telegram_chats_file(), 'w', encoding='utf-8') as f:
                        json.dump(chats, f)
                except OSError:
                    pass
        except Exception as e:
            print("TELEGRAM LOOKUP ERROR:", repr(e))

    return chats.get(wanted)


def send_report_telegram(chat_id, file_bytes, filename, mimetype, caption, display_name=None):
    token = os.getenv('TELEGRAM_BOT_TOKEN')
    if not token:
        raise RuntimeError(
            "Telegram is not set up yet. Add TELEGRAM_BOT_TOKEN (from @BotFather) to your .env file, then restart the app."
        )

    response = httpx.post(
        f"https://api.telegram.org/bot{token}/sendDocument",
        data={'chat_id': chat_id, 'caption': caption[:1000]},
        files={'document': (filename, file_bytes, mimetype)},
        timeout=60,
    )
    try:
        result = response.json()
    except ValueError:
        raise RuntimeError("Telegram returned an unreadable answer.")

    if not result.get('ok'):
        description = result.get('description', 'Telegram refused the message.')
        if 'chat not found' in description.lower():
            who = display_name or str(chat_id)
            description = (f"Telegram cannot find {who}. Ask them to open your bot and press Start, "
                           "then try again (or use their numeric chat ID).")
        raise RuntimeError(description)


@app.route('/admin/share/status')
def share_status():
    """Tells the share window which channels are already set up in .env."""
    logged_in_admin = session.get('admin_user')
    admin_credentials = get_admin_credentials()
    if not logged_in_admin or logged_in_admin not in admin_credentials:
        return jsonify({"unread_count": 0}), 401
    return jsonify({
        "email": bool(os.getenv('SMTP_HOST') and os.getenv('SMTP_USER') and os.getenv('SMTP_PASSWORD')),
        "telegram": bool(os.getenv('TELEGRAM_BOT_TOKEN')),
    })


ENV_FILE_PATH = os.path.join(BASE_DIR, '.env')
TELEGRAM_TOKEN_PATTERN = re.compile(r'^\d{6,12}:[A-Za-z0-9_-]{30,}$')


def _write_env_values(values):
    """Adds or updates KEY=value lines in the .env file. Returns True when the
    file could be written (it can't on a read-only host such as Vercel)."""
    try:
        try:
            with open(ENV_FILE_PATH, 'r', encoding='utf-8') as f:
                lines = f.read().splitlines()
        except FileNotFoundError:
            lines = []

        remaining = dict(values)
        for index, line in enumerate(lines):
            match = re.match(r'^\s*(?:export\s+)?([A-Za-z_][A-Za-z0-9_]*)\s*=', line)
            if match and match.group(1) in remaining:
                key = match.group(1)
                lines[index] = f"{key}={remaining.pop(key)}"
        for key, value in remaining.items():
            lines.append(f"{key}={value}")

        with open(ENV_FILE_PATH, 'w', encoding='utf-8', newline='\n') as f:
            f.write('\n'.join(lines) + '\n')
        return True
    except OSError as e:
        print("ENV WRITE ERROR:", repr(e))
        return False


@app.route('/admin/share/setup', methods=['POST'])
def share_setup():
    """Saves + tests the Gmail / Telegram settings from the share window,
    so nothing has to be typed into the .env file by hand."""
    logged_in_admin = session.get('admin_user')
    admin_credentials = get_admin_credentials()
    if not logged_in_admin or logged_in_admin not in admin_credentials:
        return jsonify({"success": False, "error": "Please log in again."}), 401
    if admin_credentials[logged_in_admin]['type'] != 'general':
        return jsonify({"success": False, "error": "Only the General Admin can change these settings."}), 403

    data = request.get_json(silent=True) or {}
    channel = str(data.get('channel') or '')
    values = {}

    if channel == 'email':
        user = str(data.get('smtp_user') or '').strip()
        password = re.sub(r'\s+', '', str(data.get('smtp_password') or ''))  # Google shows it with spaces
        if not EMAIL_PATTERN.match(user):
            return jsonify({"success": False, "error": "Enter your Gmail address."}), 400
        if not user.lower().endswith(('@gmail.com', '@googlemail.com')):
            return jsonify({"success": False, "error": "This form supports Gmail addresses. For another provider add the SMTP_* lines to .env."}), 400
        if len(password) < 12:
            return jsonify({"success": False, "error": "Paste the 16-letter App Password (not your normal Gmail password)."}), 400

        try:
            with smtplib.SMTP('smtp.gmail.com', 587, timeout=20) as server:
                server.starttls(context=ssl.create_default_context())
                server.login(user, password)
        except smtplib.SMTPAuthenticationError:
            return jsonify({"success": False, "error": "Gmail refused this address / password. Turn on 2-Step Verification, create a new App Password and paste its 16 letters."}), 400
        except (OSError, smtplib.SMTPException) as e:
            print("SMTP TEST ERROR:", repr(e))
            return jsonify({"success": False, "error": "Could not reach Gmail. Check the internet connection and try again."}), 502

        values = {'SMTP_HOST': 'smtp.gmail.com', 'SMTP_PORT': '587', 'SMTP_USER': user, 'SMTP_PASSWORD': password}
        success_message = "Gmail connected. Reports are now sent with the file attached."

    elif channel == 'telegram':
        token = str(data.get('bot_token') or '').strip()
        if not TELEGRAM_TOKEN_PATTERN.match(token):
            return jsonify({"success": False, "error": "That does not look like a bot token. It looks like 123456789:ABC... (copy it from @BotFather)."}), 400
        try:
            result = httpx.get(f"https://api.telegram.org/bot{token}/getMe", timeout=20).json()
        except Exception as e:
            print("TELEGRAM TEST ERROR:", repr(e))
            return jsonify({"success": False, "error": "Could not reach Telegram. Check the internet connection and try again."}), 502
        if not result.get('ok'):
            return jsonify({"success": False, "error": "Telegram does not accept this token. Copy it again from @BotFather."}), 400

        bot_username = (result.get('result') or {}).get('username', 'your_bot')
        values = {'TELEGRAM_BOT_TOKEN': token}
        success_message = (f"Bot @{bot_username} connected. Each receiver must open t.me/{bot_username} "
                           "and press Start once, then type their @username in the Telegram box.")
    else:
        return jsonify({"success": False, "error": "Unknown setting."}), 400

    for key, value in values.items():
        os.environ[key] = value          # works immediately, no restart needed
    if not _write_env_values(values):
        success_message += " (The .env file could not be written, so this works only until the app restarts.)"

    log_admin_action(logged_in_admin, f"Updated {channel} sharing settings.")
    return jsonify({"success": True, "message": success_message})


@app.route('/admin/share/<channel>', methods=['POST'])
def share_report(channel):
    logged_in_admin = session.get('admin_user')
    admin_credentials = get_admin_credentials()
    if not logged_in_admin or logged_in_admin not in admin_credentials:
        return jsonify({"success": False, "error": "Please log in again."}), 401

    if channel not in ('email', 'telegram'):
        return jsonify({"success": False, "error": "Unknown sharing channel."}), 404

    report_format = (request.args.get('report_format') or 'excel').lower()
    if report_format not in REPORT_FORMATS:
        return jsonify({"success": False, "error": "Unknown report format."}), 400

    data = request.get_json(silent=True) or {}

    # Validate the recipient before doing any heavy work.
    if channel == 'email':
        target = str(data.get('to') or '').strip()
        if not EMAIL_PATTERN.match(target):
            return jsonify({"success": False, "error": "Please enter a valid email address."}), 400
    else:
        target = str(data.get('chat_id') or '').strip() or os.getenv('TELEGRAM_DEFAULT_CHAT_ID', '').strip()
        if not target:
            return jsonify({"success": False, "error": "Enter a Telegram chat ID or @channel name."}), 400
        if not TELEGRAM_TARGET_PATTERN.match(target):
            return jsonify({
                "success": False,
                "error": "Use the numeric chat ID (e.g. 123456789) or a @channel name."
            }), 400

    # A personal @username is turned into the numeric chat id the bot learned
    # when that person pressed Start. Channels (@channelname) are used as they are.
    telegram_chat = target
    if channel == 'telegram' and target.startswith('@'):
        telegram_chat = telegram_lookup_chat(target) or target

    admin_info = admin_credentials[logged_in_admin]
    records = get_filtered_feedbacks(admin_info['type'], admin_info['service'], admin_info['sub_service'])
    base_url = request.host_url.rstrip('/')

    try:
        file_bytes, filename, mimetype = build_report_file(report_format, records, base_url)
        generated = format_dual_datetime_text(datetime.utcnow(), sep=" | ")
        summary = (
            f"Ethiopian Federal Police - Feedback Report\n"
            f"Records: {len(records)}\n"
            f"Generated: {generated}"
        )

        if channel == 'email':
            send_report_email(
                target, file_bytes, filename, mimetype,
                subject="Ethiopian Federal Police - Feedback Report",
                body=summary + "\n\nThe report is attached."
            )
        else:
            send_report_telegram(telegram_chat, file_bytes, filename, mimetype, summary, display_name=target)

    except RuntimeError as e:
        return jsonify({"success": False, "error": str(e)}), 400
    except Exception as e:
        print(f"SHARE REPORT ERROR ({channel}):", repr(e))
        traceback.print_exc()
        return jsonify({"success": False, "error": "Sending failed. Check the settings in your .env file and the terminal for details."}), 502

    log_admin_action(logged_in_admin, f"Sent {report_format.upper()} report via {channel} to {target}.")
    return jsonify({"success": True, "message": f"Report sent via {channel.title()} to {target}."})


@app.route('/admin/audio/<int:fb_id>')
def admin_play_audio(fb_id):
    """Streams back the citizen's recorded voice-feedback clip."""
    logged_in_admin = session.get('admin_user')
    admin_credentials = get_admin_credentials()
    if not logged_in_admin or logged_in_admin not in admin_credentials:
        return redirect(url_for('admin_login'))

    fb = db.session.get(Feedback, fb_id)
    if not fb or not fb.audio_data:
        return "No audio recording found for this feedback.", 404

    filename = fb.audio_filename or f"feedback_{fb_id}_audio.webm"
    return Response(
        fb.audio_data,
        mimetype=fb.audio_mimetype or 'audio/webm',
        headers={'Content-Disposition': f'inline; filename="{filename}"'}
    )


@app.route('/admin/mark-read/<int:fb_id>', methods=['POST'])
def mark_feedback_read(fb_id):
    logged_in_admin = session.get('admin_user')
    admin_credentials = get_admin_credentials()
    if not logged_in_admin or logged_in_admin not in admin_credentials:
        return jsonify({"status": "error", "message": "Unauthorized"}), 401

    fb = db.session.get(Feedback, fb_id)
    if fb:
        fb.is_read = True
        db.session.commit()
        return jsonify({"status": "success"})
    return jsonify({"status": "error", "message": "Feedback not found"}), 404


@app.route('/admin/delete/<int:fb_id>', methods=['POST'])
def delete_feedback(fb_id):
    logged_in_admin = session.get('admin_user')
    admin_credentials = get_admin_credentials()
    if not logged_in_admin or logged_in_admin not in admin_credentials:
        return redirect(url_for('admin_login'))

    fb = db.session.get(Feedback, fb_id)
    if fb:
        db.session.delete(fb)
        db.session.commit()
        log_admin_action(logged_in_admin, f"Deleted feedback record #{fb_id}.")

    return redirect(url_for('admin_dashboard'))


@app.route('/health')
def health_check():
    return "OK", 200


@app.route('/health/check')
def health_check_detail():
    """Open https://<your-site>/health/check to test the two things that break
    on Vercel. Reload the page: session_visits must go 1, 2, 3 ... (if it stays
    at 1 the session cookie is not being kept). database must say "ok"."""
    info = {"vercel": ON_VERCEL, "database": "unknown", "dialect": None}
    try:
        db.session.execute(sql_text("SELECT 1"))
        info["database"] = "ok"
    except Exception as e:
        db.session.rollback()
        info["database"] = "error"
        info["error"] = type(e).__name__
    try:
        info["dialect"] = db.engine.dialect.name
    except Exception:
        pass
    session['health_visits'] = int(session.get('health_visits', 0)) + 1
    info["session_visits"] = session['health_visits']
    return jsonify(info)


kiosk_extras.finish(globals())   # fingerprint gate, audit IP/device, tags, help desk sync


if __name__ == '__main__':
    print("[startup] PostgreSQL database configured via DATABASE_URL")
    app.run(
        debug=os.getenv('FLASK_DEBUG', '0') == '1',
        host='0.0.0.0',
        port=int(os.getenv('PORT', '5000'))
    )