"""
settings_extras.py  -  backend for admin_settings.html (10 sections)

Plugs into app.py the same way kiosk_extras does:
    settings_extras.prepare(globals())     # after kiosk_extras.prepare(globals())
    settings_extras.ensure_schema()        # inside init_db(), after ensure_feedback_schema()
    settings_extras.finish(globals())      # after kiosk_extras.finish(globals())

Adds: DB-backed settings, hashed-password administrator accounts (the old
hardcoded ones keep working until replaced), login lockout + attempt log,
revocable sessions, per-route permissions, service deactivation instead of
deletion, language table, feedback classification/history routes.

NOTE: the Language model is NOT defined here. It is owned by kiosk_extras.py
(or wherever app.py defines it) and is received through prepare(ns).
"""
import csv
import hmac
import io
import json
import os
import re
import secrets
import smtplib
import ssl
from datetime import datetime, timedelta
from email.message import EmailMessage
from typing import Any

from flask import (Response, g as flask_g, has_request_context, jsonify,
                   redirect, render_template, request, session, url_for)
from sqlalchemy import func, inspect, text as sql_text, true as sql_true, false as sql_false
from werkzeug.security import check_password_hash, generate_password_hash

from extensions import db

APP_VERSION = '4.5'
NS = {}                     # app.py globals, filled by prepare()
Language: Any = None        # the existing Language model, set by prepare()
ROLES = ('super_admin', 'service_admin', 'viewer')
PERMS = ('view', 'classify', 'tag', 'export', 'settings')
PAGES = ('kiosk_welcome', 'kiosk_services', 'kiosk_rating', 'kiosk_comment', 'kiosk_thanks', 'admin_login')
EMAIL_RE = re.compile(r'^[^@\s]+@[^@\s]+\.[^@\s]+$')
KEY_RE = re.compile(r'^[a-z0-9_-]{1,50}$')
USER_RE = re.compile(r'^[A-Za-z0-9_.-]{3,50}$')
LANG_RE = re.compile(r'^[a-z]{2,3}(-[A-Za-z]{2,4})?$')
TKEY_RE = re.compile(r'^[A-Za-z0-9_.-]{1,80}$')


class Fail(Exception):
    """A validation problem to show to the administrator."""


def new(model, **values):
    """Create a model row without keyword arguments to __init__ (keeps Pylance
    happy; the same style app.py uses) and set the attributes one by one."""
    obj = model()
    for name, value in values.items():
        setattr(obj, name, value)
    return obj


# ======================================================================
# MODELS (new tables; db.create_all() creates them)
# Language is intentionally absent: it already exists elsewhere.
# ======================================================================
class AppSetting(db.Model):
    __tablename__ = 'app_settings'
    key = db.Column(db.String(80), primary_key=True)
    value = db.Column(db.Text)


class AdminAccount(db.Model):
    __tablename__ = 'admin_accounts'
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(50), unique=True, nullable=False)
    full_name = db.Column(db.String(120))
    email = db.Column(db.String(150))
    password_hash = db.Column(db.String(255), nullable=False)
    role = db.Column(db.String(30), nullable=False, default='service_admin')
    assigned_service = db.Column(db.String(50))
    assigned_sub_service = db.Column(db.String(50))
    permissions = db.Column(db.Text, default='view')
    active = db.Column(db.Boolean, nullable=False, default=True)
    must_change_password = db.Column(db.Boolean, nullable=False, default=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    last_login = db.Column(db.DateTime)
    password_changed_at = db.Column(db.DateTime)


class AdminSession(db.Model):
    __tablename__ = 'admin_sessions'
    id = db.Column(db.Integer, primary_key=True)
    token = db.Column(db.String(64), unique=True, index=True, nullable=False)
    username = db.Column(db.String(50), nullable=False)
    ip = db.Column(db.String(50))
    started = db.Column(db.DateTime, default=datetime.utcnow)
    last_seen = db.Column(db.DateTime, default=datetime.utcnow)
    revoked = db.Column(db.Boolean, default=False)


class LoginAttempt(db.Model):
    __tablename__ = 'login_attempts'
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(50), index=True)
    ip = db.Column(db.String(50))
    success = db.Column(db.Boolean, default=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow, index=True)


class Translation(db.Model):
    __tablename__ = 'translations'
    __table_args__ = (db.UniqueConstraint('language_code', 'page', 'key', name='uq_translation'),)
    id = db.Column(db.Integer, primary_key=True)
    language_code = db.Column(db.String(10), nullable=False, index=True)
    page = db.Column(db.String(40), nullable=False)
    key = db.Column(db.String(80), nullable=False)
    text = db.Column(db.Text, nullable=False)


class FeedbackHistory(db.Model):
    __tablename__ = 'feedback_history'
    id = db.Column(db.Integer, primary_key=True)
    feedback_id = db.Column(db.Integer, index=True, nullable=False)
    category = db.Column(db.String(30))
    status = db.Column(db.String(30))
    note = db.Column(db.Text)
    changed_by = db.Column(db.String(100))
    changed_at = db.Column(db.DateTime, default=datetime.utcnow)


# ======================================================================
# SETTINGS STORE
# ======================================================================
DEFAULTS = {
    'system_name': 'Feedback Management System', 'org_name': 'Ethiopian Federal Police',
    'org_phone': '', 'org_address': '', 'default_language': 'am', 'export_format': 'excel',
    'notification_email': '', 'email_notifications_enabled': '1', 'alert_new_feedback': '1',
    'pw_min_length': '8', 'pw_expiry_days': '0', 'max_failed_logins': '5',
    'lockout_minutes': '15', 'session_timeout': '30',
    'pw_require_upper': '1', 'pw_require_number': '1', 'pw_require_symbol': '0',
    'channel_email': '1', 'channel_telegram': '0', 'smtp_user': '', 'telegram_chat_id': '', 'recipients': '',
    'categories': 'complaint|Complaint\nsuggestion|Suggestion\npraise|Praise',
    'statuses': 'urgent|Urgent\nunresolved|Unresolved\nunder_investigation|Under Investigation\nresolved|Resolved',
    'ratings': '1|😡|Very Dissatisfied\n2|🙁|Not Satisfied\n3|😐|Neutral\n4|😊|Satisfied\n5|😍|Very Satisfied',
    'require_resolution_note': '1', 'min_note_length': '3', 'auto_close_days': '0',
    'retention_enabled': '0', 'retention_days': '365', 'retention_action': 'archive', 'last_backup': '',
}
BOOL_KEYS = {'email_notifications_enabled', 'alert_new_feedback', 'pw_require_upper', 'pw_require_number',
             'pw_require_symbol', 'channel_email', 'channel_telegram', 'require_resolution_note', 'retention_enabled'}
INT_KEYS = {'pw_min_length', 'pw_expiry_days', 'max_failed_logins', 'lockout_minutes', 'session_timeout',
            'min_note_length', 'auto_close_days', 'retention_days'}


def get_cfg():
    raw = dict(DEFAULTS)
    try:
        raw.update({r.key: r.value for r in AppSetting.query.all() if r.value is not None})
    except Exception:
        db.session.rollback()
    cfg = {}
    for k, v in raw.items():
        if k in BOOL_KEYS:
            cfg[k] = (v == '1')
        elif k in INT_KEYS:
            cfg[k] = int(v) if str(v).lstrip('-').isdigit() else int(DEFAULTS[k])
        else:
            cfg[k] = v
    cfg['smtp_password_set'] = bool(os.getenv('SMTP_PASSWORD'))
    cfg['bot_token_set'] = bool(os.getenv('TELEGRAM_BOT_TOKEN'))
    return cfg


def set_cfg(values):
    for k, v in values.items():
        row = db.session.get(AppSetting, k)
        if row:
            row.value = str(v)
        else:
            db.session.add(new(AppSetting, key=k, value=str(v)))


def _flag(f, name):
    return '1' if f.get(name) == '1' else '0'


def _int(f, name, lo, hi):
    try:
        n = int(str(f.get(name, '')).strip())
    except ValueError:
        raise Fail(f"'{name}' must be a whole number.")
    if not lo <= n <= hi:
        raise Fail(f"'{name}' must be between {lo} and {hi}.")
    return n


def parse_lines(text, n):
    """'key|Label' (n=2) or 'value|emoji|label' (n=3) lines -> list of tuples."""
    out = []
    for i, line in enumerate((text or '').splitlines(), 1):
        if not line.strip():
            continue
        parts = [p.strip() for p in line.split('|')]
        if len(parts) != n or not all(parts):
            raise Fail(f"Line {i} must have {n} parts separated by |.")
        out.append(tuple(parts))
    return out


def check_password_policy(pw, cfg):
    if len(pw) < cfg['pw_min_length']:
        raise Fail(f"Password must be at least {cfg['pw_min_length']} characters.")
    if cfg['pw_require_upper'] and not re.search(r'[A-Z]', pw):
        raise Fail("Password needs an uppercase letter.")
    if cfg['pw_require_number'] and not re.search(r'\d', pw):
        raise Fail("Password needs a number.")
    if cfg['pw_require_symbol'] and not re.search(r'[^A-Za-z0-9]', pw):
        raise Fail("Password needs a symbol.")


# ======================================================================
# SCHEMA (adds columns to the tables app.py already owns)
# ======================================================================
def prepare(ns):
    global Language
    NS.update(ns)
    db_ = ns['db']

    # Reuse the Language model that already exists (kiosk_extras / app.py).
    # Do NOT define a second class for the 'languages' table.
    _lang_cls = ns.get('Language') or globals().get('Language')
    if _lang_cls is None:
        if 'languages' in db.Model.metadata.tables:
            _registry = getattr(db.Model, 'registry', None)
            if _registry is not None:
                _class_registry = getattr(_registry, '_class_registry', {})
            else:
                _class_registry = getattr(db.Model, '_decl_class_registry', {})
            _lang_cls = next((c for c in _class_registry.values() if getattr(c, '__tablename__', None) == 'languages'), None)
        if _lang_cls is None:
            class _FallbackLanguage(db.Model):
                __tablename__ = 'languages'
                __table_args__ = {'extend_existing': True}
                id = db.Column(db.Integer, primary_key=True)
                code = db.Column(db.String(10), unique=True, nullable=False)
                name = db.Column(db.String(60), nullable=False)
                native_name = db.Column(db.String(60))
                enabled = db.Column(db.Boolean, nullable=False, default=True)
                is_default = db.Column(db.Boolean, nullable=False, default=False)
            _lang_cls = _FallbackLanguage
    Language = _lang_cls
    globals()['Language'] = _lang_cls
    ns['Language'] = _lang_cls

    extra = {
        'Service': {
            'active': db_.Column(
                db_.Boolean, nullable=False,
                default=True, server_default=sql_true()
            ),
            'show_on_kiosk': db_.Column(
                db_.Boolean, nullable=False,
                default=True, server_default=sql_true()
            )
        },
        'SubService': {
            'active': db_.Column(
                db_.Boolean, nullable=False,
                default=True, server_default=sql_true()
            )
        },
        'Feedback': {
            'category': db_.Column(db_.String(30)),
            'status': db_.Column(db_.String(30)),
            'resolution_note': db_.Column(db_.Text),
            'resolved_by': db_.Column(db_.String(100)),
            'resolved_at': db_.Column(db_.DateTime)
        },
        'Language': {
            'native_name': db_.Column(db_.String(60), nullable=True),
            'enabled': db_.Column(
                db_.Boolean, nullable=False,
                default=True, server_default=sql_true()
            ),
            'is_default': db_.Column(
                db_.Boolean, nullable=False,
                default=False, server_default=sql_false()
            )
        }
    }

    # Only add a column when the existing model does not already have it.
    for cls_name, cols in extra.items():
        cls = ns[cls_name]
        for name, col in cols.items():
            if not hasattr(cls, name):
                setattr(cls, name, col)


def ensure_schema():
    """ALTER TABLE for databases that already exist (create_all cannot)."""
    true_lit = '1' if NS.get('USING_SQLITE') else 'TRUE'
    false_lit = '0' if NS.get('USING_SQLITE') else 'FALSE'
    wanted = {
        'services': [('active', f'BOOLEAN NOT NULL DEFAULT {true_lit}'), ('show_on_kiosk', f'BOOLEAN NOT NULL DEFAULT {true_lit}')],
        'sub_services': [('active', f'BOOLEAN NOT NULL DEFAULT {true_lit}')],
        'feedbacks': [('category', 'VARCHAR(30)'), ('status', 'VARCHAR(30)'), ('resolution_note', 'TEXT'),
                      ('resolved_by', 'VARCHAR(100)'), ('resolved_at', 'TIMESTAMP')],
        'languages': [('native_name', 'VARCHAR(60)'), ('enabled', f'BOOLEAN NOT NULL DEFAULT {true_lit}'),
                      ('is_default', f'BOOLEAN NOT NULL DEFAULT {false_lit}')],
    }
    insp = inspect(db.engine)
    tables = set(insp.get_table_names())
    for table, cols in wanted.items():
        if table not in tables:
            continue
        have = {c['name'] for c in insp.get_columns(table)}
        for name, ddl in cols:
            if name not in have:
                db.session.execute(sql_text(f'ALTER TABLE {table} ADD COLUMN {name} {ddl}'))
                db.session.commit()


def _seed():
    if Language.query.count() == 0:
        for code, name, native, default in (('am', 'Amharic', 'አማርኛ', True), ('en', 'English', 'English', False),
                                            ('om', 'Afaan Oromoo', 'Afaan Oromoo', False)):
            db.session.add(new(Language, code=code, name=name, native_name=native, enabled=True, is_default=default))
        db.session.commit()


# ======================================================================
# ADMIN ACCOUNTS / LOGIN
# ======================================================================
def _ip():
    fwd = request.headers.get('X-Forwarded-For', '')
    return fwd.split(',')[0].strip() if fwd else (request.remote_addr or '')


def _log(user, description, action):
    NS['log_admin_action'](user, description, action=action)


def _acct_to_cred(a):
    if a.role == 'super_admin':
        t, svc, sub = 'general', 'all', 'all'
    elif a.assigned_sub_service:
        t, svc, sub = 'sub_service', a.assigned_service or '', a.assigned_sub_service
    else:
        t, svc, sub = 'service', a.assigned_service or '', 'all'
    return {'password': None, 'type': t, 'service': svc, 'sub_service': sub, 'title': a.full_name or a.username}


def merged_credentials():
    """Hardcoded legacy accounts + database accounts (database wins)."""
    if has_request_context() and hasattr(flask_g, '_merged_creds'):
        return flask_g._merged_creds
    creds = dict(NS['_orig_creds']())
    try:
        for a in AdminAccount.query.all():
            if a.active:
                creds[a.username] = _acct_to_cred(a)
            else:
                creds.pop(a.username, None)
    except Exception:
        db.session.rollback()
    if has_request_context():
        flask_g._merged_creds = creds
    return creds


def _perms(a):
    return [p for p in (a.permissions or '').split(',') if p]


def authenticate(username, password):
    """Returns (ok, error, must_change_password)."""
    generic = "Invalid Username or Password. Please try again."
    cfg = get_cfg()
    now = datetime.utcnow()
    since = now - timedelta(minutes=cfg['lockout_minutes'])
    last_ok = db.session.query(func.max(LoginAttempt.created_at)).filter_by(username=username, success=True).scalar()
    if last_ok and last_ok > since:
        since = last_ok
    fails = LoginAttempt.query.filter(LoginAttempt.username == username, LoginAttempt.success == False,  # noqa: E712
                                      LoginAttempt.created_at > since).count()
    if cfg['max_failed_logins'] and fails >= cfg['max_failed_logins']:
        return False, f"Too many failed attempts. Try again in {cfg['lockout_minutes']} minutes.", False

    ok, must = False, False
    acct = AdminAccount.query.filter_by(username=username).first()
    if acct:
        ok = acct.active and check_password_hash(acct.password_hash, password)
        if ok:
            acct.last_login = now
            must = bool(acct.must_change_password)
            if cfg['pw_expiry_days'] and acct.password_changed_at and \
                    now - acct.password_changed_at > timedelta(days=cfg['pw_expiry_days']):
                must = True
    else:
        legacy = NS['_orig_creds']().get(username)
        ok = bool(legacy) and hmac.compare_digest(str(legacy['password']), password)

    db.session.add(new(LoginAttempt, username=username[:50], ip=_ip(), success=bool(ok), created_at=now))
    db.session.commit()
    return bool(ok), (None if ok else generic), must


def admin_login_view():
    error = None
    if request.method == 'POST':
        username = (request.form.get('username') or '').strip()
        password = request.form.get('password') or ''
        try:
            ok, error, must = authenticate(username, password)
            if ok:
                sid = secrets.token_urlsafe(32)
                db.session.add(new(AdminSession, token=sid, username=username, ip=_ip()))
                db.session.commit()
                session['admin_user'] = username
                session['admin_sid'] = sid
                session['must_change'] = must
                _log(username, 'Logged into the admin panel.', 'login:success')
                return redirect(url_for('admin_settings', tab='security') if must else url_for('admin_dashboard'))
            _log(username or '?', 'Failed login attempt.', 'login:failed')
        except Exception:
            db.session.rollback()
            error = 'Login is temporarily unavailable. Please try again.'
    return render_template('admin_login.html', error=error)


def _revoke_current_session():
    sid = session.get('admin_sid')

    if sid:
        try:
            admin_session = AdminSession.query.filter_by(
                token=sid
            ).first()

            if admin_session:
                admin_session.revoked = True
                db.session.commit()

        except Exception:
            db.session.rollback()

    session.pop('admin_sid', None)
    session.pop('must_change', None)


# Permissions required for specific admin routes.
PERM_BY_ENDPOINT = {
    'export_feedbacks': 'export',
    'share_report': 'export',
    'share_setup': 'settings',
    'classify_feedback': 'classify',
    'delete_feedback': 'super'
}


def _admin_guard():
    """Runs before every /admin request: session validity, forced password
    change, and permissions for database-backed accounts."""
    if not request.path.startswith('/admin') or request.endpoint in (None, 'static', 'admin_login'):
        return None
    user = session.get('admin_user')
    if not user:
        return None
    try:
        sid = session.get('admin_sid')
        if sid:
            row = AdminSession.query.filter_by(token=sid).first()
            now = datetime.utcnow()
            timeout = get_cfg()['session_timeout']
            if (not row) or row.revoked or (timeout and now - row.last_seen > timedelta(minutes=timeout)):
                if row and not row.revoked:
                    row.revoked = True
                    db.session.commit()
                session.pop('admin_user', None)
                session.pop('admin_sid', None)
                return redirect(url_for('admin_login'))
            if now - row.last_seen > timedelta(seconds=60):
                row.last_seen = now
                db.session.commit()

        if session.get('must_change') and request.endpoint not in ('admin_settings', 'admin_logout'):
            return redirect(url_for('admin_settings', tab='security'))

        need = PERM_BY_ENDPOINT.get(request.endpoint) or ('tag' if request.path.startswith('/admin/tag/') else None)
        if need:
            acct = AdminAccount.query.filter_by(username=user).first()
            if acct and acct.role != 'super_admin' and (need == 'super' or need not in _perms(acct)):
                return ('You do not have permission for this action.', 403)
    except Exception:
        db.session.rollback()          # fail open so a DB hiccup does not lock everyone out
    return None


# ======================================================================
# ACTION HANDLERS  (each returns a message, raises Fail, or returns a Response)
# ======================================================================
ACTIONS = {}


def action(name, super_only=True):
    def deco(fn):
        ACTIONS[name] = (fn, super_only)
        return fn
    return deco


# ---- 1. general -------------------------------------------------------
@action('preferences', super_only=True)
def h_general(user, f):
    name, org = f.get('system_name', '').strip(), f.get('org_name', '').strip()
    if not name or not org:
        raise Fail('System name and organization name are required.')
    email = f.get('notification_email', '').strip()
    if email and not EMAIL_RE.match(email):
        raise Fail('Enter a valid notification email.')
    fmt = f.get('export_format', 'excel')
    if fmt not in ('excel', 'pdf', 'word'):
        raise Fail('Unknown export format.')
    lang = f.get('default_language', 'am')
    row = Language.query.filter_by(code=lang).first()
    if row and not row.enabled:
        raise Fail('The default language must be enabled.')
    set_cfg({'system_name': name[:100], 'org_name': org[:150], 'org_phone': f.get('org_phone', '').strip()[:40],
             'org_address': f.get('org_address', '').strip()[:200], 'default_language': lang, 'export_format': fmt,
             'notification_email': email, 'email_notifications_enabled': _flag(f, 'email_notifications_enabled'),
             'alert_new_feedback': _flag(f, 'alert_new_feedback')})
    db.session.commit()
    _log(user, 'Updated general system settings.', 'settings:general')
    return 'General settings saved.'


# ---- 2. languages -----------------------------------------------------
@action('add_language')
def h_add_language(user, f):
    code, name = f.get('code', '').strip().lower(), f.get('name', '').strip()
    if not LANG_RE.match(code) or not name:
        raise Fail('Enter a valid language code (e.g. ti) and an English name.')
    if Language.query.filter_by(code=code).first():
        raise Fail('That language code already exists.')
    db.session.add(new(Language, code=code, name=name[:60], native_name=f.get('native_name', '').strip()[:60] or None))
    db.session.commit()
    _log(user, f'Added language {code}.', 'language:add')
    return 'Language added. It becomes visible on the kiosk once the kiosk is connected to the language table.'


@action('edit_language')
def h_edit_language(user, f):
    lang = Language.query.filter_by(code=f.get('old_code', '')).first()
    code, name = f.get('code', '').strip().lower(), f.get('name', '').strip()
    if not lang:
        raise Fail('Language not found.')
    if not LANG_RE.match(code) or not name:
        raise Fail('Enter a valid code and name.')
    if code != lang.code:
        if Language.query.filter_by(code=code).first():
            raise Fail('That language code already exists.')
        Translation.query.filter_by(language_code=lang.code).update({'language_code': code})
        if lang.is_default:
            set_cfg({'default_language': code})
        lang.code = code
    lang.name, lang.native_name = name[:60], f.get('native_name', '').strip()[:60] or None
    db.session.commit()
    _log(user, f'Edited language {code}.', 'language:edit')
    return 'Language updated.'


@action('toggle_language')
def h_toggle_language(user, f):
    lang = Language.query.filter_by(code=f.get('code', '')).first()
    if not lang:
        raise Fail('Language not found.')
    if lang.enabled and lang.is_default:
        raise Fail('Choose another default language before disabling this one.')
    lang.enabled = not lang.enabled
    db.session.commit()
    _log(user, f"{'Enabled' if lang.enabled else 'Disabled'} language {lang.code}.", 'language:toggle')
    return f"Language {'enabled' if lang.enabled else 'disabled'}."


@action('set_default_language')
def h_default_language(user, f):
    lang = Language.query.filter_by(code=f.get('code', '')).first()
    if not lang or not lang.enabled:
        raise Fail('Only an enabled language can be the default.')
    Language.query.update({'is_default': False})
    lang.is_default = True
    set_cfg({'default_language': lang.code})
    db.session.commit()
    _log(user, f'Default language set to {lang.code}.', 'language:default')
    return 'Default language updated.'


@action('save_translation')
def h_save_translation(user, f):
    code, page, key = f.get('tr_language', ''), f.get('tr_page', ''), f.get('tr_key', '').strip()
    text = f.get('tr_text', '').strip()
    if not Language.query.filter_by(code=code).first() or page not in PAGES:
        raise Fail('Choose a valid language and page.')
    if not TKEY_RE.match(key) or not text or len(text) > 2000:
        raise Fail('Enter a valid key and the translated text (max 2000 characters).')
    row = Translation.query.filter_by(language_code=code, page=page, key=key).first()
    if row:
        row.text = text
    else:
        db.session.add(new(Translation, language_code=code, page=page, key=key, text=text))
    db.session.commit()
    _log(user, f'Saved translation {code}/{page}/{key}.', 'language:translation')
    return 'Translation saved.'


@action('upload_audio')
def h_upload_audio(user, f):
    raise Fail('Audio guidance upload is the next step; it needs the kiosk voice-guide route to read it.')


# ---- 3. services ------------------------------------------------------
def _svc(key):
    s = NS['Service'].query.filter_by(service_key=key).first()
    if not s:
        raise Fail('Service not found.')
    return s


def _sub(parent, key):
    s = NS['SubService'].query.filter_by(service_key=parent, sub_service_key=key).first()
    if not s:
        raise Fail('Sub-service not found.')
    return s


@action('add_service')
def h_add_service(user, f):
    key = f.get('service_key', '').strip().lower().replace(' ', '_')
    name = f.get('service_name', '').strip()
    if not KEY_RE.match(key):
        raise Fail('Invalid service key. Use letters, numbers, underscore or hyphen.')
    if key in NS['HIDDEN_CATEGORY_KEYS']:
        raise Fail('This service key is reserved.')
    if not name:
        raise Fail('English service name is required.')
    if NS['Service'].query.filter_by(service_key=key).first():
        raise Fail('This service key already exists.')
    s = NS['Service']()
    s.service_key, s.service_name = key, name[:100]
    s.amharic_name, s.oromo_name = f.get('amharic_name', '').strip() or None, f.get('oromo_name', '').strip() or None
    s.active, s.show_on_kiosk = True, f.get('show_on_kiosk') == '1'
    db.session.add(s)
    db.session.commit()
    _log(user, f'Added service {key}.', 'service:add')
    return 'Service added.'


@action('update_service')
def h_update_service(user, f):
    s = _svc(f.get('service_key', '').strip())
    name = f.get('new_service_name', '').strip()
    if not name:
        raise Fail('English service name is required.')
    s.service_name = name[:100]
    s.amharic_name = f.get('new_amharic_name', '').strip() or None
    s.oromo_name = f.get('new_oromo_name', '').strip() or None
    db.session.commit()
    _log(user, f'Updated service {s.service_key}.', 'service:update')
    return 'Service updated.'


@action('toggle_service')
def h_toggle_service(user, f):
    s = _svc(f.get('service_key', '').strip())
    s.active = not s.active
    db.session.commit()
    _log(user, f"{'Activated' if s.active else 'Deactivated'} service {s.service_key}.", 'service:toggle')
    return f"Service {'activated' if s.active else 'deactivated'}."


@action('toggle_service_kiosk')
def h_toggle_kiosk(user, f):
    s = _svc(f.get('service_key', '').strip())
    s.show_on_kiosk = not s.show_on_kiosk
    db.session.commit()
    _log(user, f"Kiosk visibility of {s.service_key}: {s.show_on_kiosk}.", 'service:kiosk')
    return 'Kiosk visibility updated.'


@action('delete_service')
def h_delete_service(user, f):
    s = _svc(f.get('service_key', '').strip())
    Feedback = NS['Feedback']
    used = db.session.query(func.count(Feedback.id)).filter(func.lower(Feedback.service_name) == s.service_key.lower()).scalar()
    if used:
        raise Fail(f'This service is linked to {used} feedback record(s) and cannot be deleted. Deactivate it instead.')
    NS['SubService'].query.filter_by(service_key=s.service_key).delete(synchronize_session=False)
    db.session.delete(s)
    db.session.commit()
    _log(user, f'Deleted service {s.service_key} (no feedback linked).', 'service:delete')
    return 'Service deleted.'


@action('add_sub_service')
def h_add_sub(user, f):
    parent = f.get('parent_service_key', '').strip()
    key = f.get('sub_service_key', '').strip().lower().replace(' ', '_')
    name = f.get('sub_service_name', '').strip()
    _svc(parent)
    if not KEY_RE.match(key):
        raise Fail('Invalid sub-service key.')
    if not name:
        raise Fail('English sub-service name is required.')
    if NS['SubService'].query.filter_by(service_key=parent, sub_service_key=key).first():
        raise Fail('This sub-service already exists.')
    s = NS['SubService']()
    s.service_key, s.sub_service_key, s.sub_service_name = parent, key, name[:100]
    s.amharic_name, s.oromo_name = f.get('amharic_name', '').strip() or None, f.get('oromo_name', '').strip() or None
    s.active = True
    db.session.add(s)
    db.session.commit()
    _log(user, f'Added sub-service {key} to {parent}.', 'service:sub_add')
    return 'Sub-service added.'


@action('update_sub_service')
def h_update_sub(user, f):
    s = _sub(f.get('parent_service_key', '').strip(), f.get('sub_service_key', '').strip())
    name = f.get('new_sub_service_name', '').strip()
    if not name:
        raise Fail('English sub-service name is required.')
    s.sub_service_name = name[:100]
    s.amharic_name = f.get('new_amharic_name', '').strip() or None
    s.oromo_name = f.get('new_oromo_name', '').strip() or None
    db.session.commit()
    _log(user, f'Updated sub-service {s.sub_service_key}.', 'service:sub_update')
    return 'Sub-service updated.'


@action('toggle_sub_service')
def h_toggle_sub(user, f):
    s = _sub(f.get('parent_service_key', '').strip(), f.get('sub_service_key', '').strip())
    s.active = not s.active
    db.session.commit()
    _log(user, f"{'Activated' if s.active else 'Deactivated'} sub-service {s.sub_service_key}.", 'service:sub_toggle')
    return f"Sub-service {'activated' if s.active else 'deactivated'}."


@action('delete_sub_service')
def h_delete_sub(user, f):
    s = _sub(f.get('parent_service_key', '').strip(), f.get('sub_service_key', '').strip())
    Feedback = NS['Feedback']
    used = db.session.query(func.count(Feedback.id)).filter(
        func.lower(Feedback.service_name) == s.service_key.lower(),
        func.lower(Feedback.sub_service) == s.sub_service_key.lower()).scalar()
    if used:
        raise Fail(f'This sub-service is linked to {used} feedback record(s). Deactivate it instead.')
    db.session.delete(s)
    db.session.commit()
    _log(user, f'Deleted sub-service {s.sub_service_key}.', 'service:sub_delete')
    return 'Sub-service deleted.'


# ---- 4. administrators -------------------------------------------------
def _read_perms(f):
    return ','.join(p for p in PERMS if f.get('perm_' + p) == '1') or 'view'


def _acct(f):
    a = db.session.get(AdminAccount, int(f.get('admin_id') or 0))
    if not a:
        raise Fail('Administrator not found.')
    return a


def _check_scope(role, service):
    if role not in ROLES:
        raise Fail('Unknown role.')
    if role != 'super_admin':
        if not service:
            raise Fail('Choose the service this administrator manages.')
        _svc(service)


@action('create_admin')
def h_create_admin(user, f):
    username = f.get('new_username', '').strip()
    role, service = f.get('role', ''), f.get('assigned_service', '').strip()
    email, pw = f.get('email', '').strip(), f.get('new_admin_password', '')
    if not USER_RE.match(username):
        raise Fail('Username: 3-50 letters, numbers, dot, underscore or hyphen (no spaces).')
    if username in NS['_orig_creds']() or AdminAccount.query.filter_by(username=username).first():
        raise Fail('That username already exists.')
    if email and not EMAIL_RE.match(email):
        raise Fail('Enter a valid email address.')
    _check_scope(role, service)
    check_password_policy(pw, get_cfg())
    db.session.add(new(AdminAccount, username=username, full_name=f.get('full_name', '').strip()[:120], email=email or None,
        password_hash=generate_password_hash(pw), role=role,
        assigned_service=None if role == 'super_admin' else service,
        permissions=','.join(PERMS) if role == 'super_admin' else _read_perms(f),
        active=True, must_change_password=True, password_changed_at=datetime.utcnow()))
    db.session.commit()
    _log(user, f'Created administrator {username} ({role}).', 'account:create')
    return 'Administrator created. They must change the password at first login.'


@action('edit_admin')
def h_edit_admin(user, f):
    a = _acct(f)

    role = f.get('role', '')
    service = f.get('assigned_service', '').strip()
    email = f.get('email', '').strip()

    if email and not EMAIL_RE.match(email):
        raise Fail('Enter a valid email address.')

    _check_scope(role, service)

    if (
        a.username == user
        and role != 'super_admin'
        and a.role == 'super_admin'
    ):
        raise Fail('You cannot remove your own Super Admin role.')

    # Keep the previous service before changing it.
    old_service = a.assigned_service

    a.full_name = f.get('full_name', '').strip()[:120]
    a.email = email or None
    a.role = role

    if role == 'super_admin':
        a.assigned_service = None
        a.assigned_sub_service = None
        a.permissions = ','.join(PERMS)

    else:
        a.assigned_service = service or None

        # Clear the previous sub-service if the service changes.
        if service != (old_service or ''):
            a.assigned_sub_service = None

        a.permissions = _read_perms(f)

    db.session.commit()

    _log(
        user,
        f'Edited administrator {a.username}.',
        'account:edit'
    )

    return 'Administrator updated.'


@action('toggle_admin')
def h_toggle_admin(user, f):
    a = _acct(f)
    if a.username == user:
        raise Fail('You cannot deactivate your own account.')
    a.active = not a.active
    if not a.active:
        AdminSession.query.filter_by(username=a.username).update({'revoked': True})
    db.session.commit()
    _log(user, f"{'Activated' if a.active else 'Deactivated'} administrator {a.username}.", 'account:toggle')
    return f"Administrator {'activated' if a.active else 'deactivated'}."


@action('reset_admin_password')
def h_reset_password(user, f):
    a = _acct(f)
    pw = f.get('temp_password', '')
    check_password_policy(pw, get_cfg())
    a.password_hash = generate_password_hash(pw)
    a.must_change_password, a.password_changed_at = True, datetime.utcnow()
    AdminSession.query.filter_by(username=a.username).update({'revoked': True})
    db.session.commit()
    _log(user, f'Reset password of {a.username}.', 'account:reset_password')
    return 'Password reset. The administrator must choose a new one at next login.'


# ---- 5. security -------------------------------------------------------
@action('password', super_only=False)
def h_password(user, f):
    current = f.get('current_password', '')
    new_password = f.get('new_password', '')

    acct = AdminAccount.query.filter_by(username=user).first()

    if acct:
        if not check_password_hash(acct.password_hash, current):
            raise Fail('Current password is incorrect.')
    else:
        legacy = NS['_orig_creds']().get(user)
        if not legacy or not hmac.compare_digest(
            str(legacy['password']), current
        ):
            raise Fail('Current password is incorrect.')

    if new_password == current:
        raise Fail('Choose a password different from the current one.')

    check_password_policy(new_password, get_cfg())

    if not acct:
        # First change of a hardcoded account: move it into the database.
        info = merged_credentials()[user]
        role = 'super_admin' if info['type'] == 'general' else 'service_admin'

        acct = new(
            AdminAccount,
            username=user,
            full_name=info.get('title', user),
            role=role,
            assigned_service=None if role == 'super_admin' else (
                info.get('service') or None
            ),
            assigned_sub_service=(
                info['sub_service']
                if info['type'] == 'sub_service'
                else None
            ),
            permissions=(
                ','.join(PERMS)
                if role == 'super_admin'
                else ','.join(PERMS[:4])
            ),
            active=True
        )

        db.session.add(acct)

    acct.password_hash = generate_password_hash(new_password)
    acct.must_change_password = False
    acct.password_changed_at = datetime.utcnow()

    db.session.commit()

    session['must_change'] = False

    _log(user, 'Changed own password.', 'account:password')

    return 'Password updated.'


@action('security_policy')
def h_policy(user, f):
    set_cfg({'pw_min_length': _int(f, 'pw_min_length', 6, 64), 'pw_expiry_days': _int(f, 'pw_expiry_days', 0, 730),
             'max_failed_logins': _int(f, 'max_failed_logins', 3, 20), 'lockout_minutes': _int(f, 'lockout_minutes', 1, 1440),
             'session_timeout': _int(f, 'session_timeout', 5, 1440), 'pw_require_upper': _flag(f, 'pw_require_upper'),
             'pw_require_number': _flag(f, 'pw_require_number'), 'pw_require_symbol': _flag(f, 'pw_require_symbol')})
    db.session.commit()
    _log(user, 'Updated password and session policy.', 'settings:security')
    return 'Security policy saved.'


@action('revoke_session')
def h_revoke(user, f):
    row = db.session.get(AdminSession, int(f.get('session_id') or 0))
    if not row:
        raise Fail('Session not found.')
    row.revoked = True
    db.session.commit()
    _log(user, f'Signed out session of {row.username}.', 'account:revoke_session')
    return 'Session signed out.'


# ---- 6. notifications --------------------------------------------------
@action('save_notifications')
def h_notifications(user, f):
    smtp_user, chat = f.get('smtp_user', '').strip(), f.get('telegram_chat_id', '').strip()
    pw = re.sub(r'\s+', '', f.get('smtp_password', ''))
    token = f.get('bot_token', '').strip()
    recipients = [r.strip() for r in f.get('recipients', '').splitlines() if r.strip()]
    if smtp_user and not EMAIL_RE.match(smtp_user):
        raise Fail('Enter a valid Gmail address.')
    if pw and len(pw) < 12:
        raise Fail('Paste the 16-letter Google App Password.')
    if token and not NS['TELEGRAM_TOKEN_PATTERN'].match(token):
        raise Fail('That does not look like a Telegram bot token.')
    if chat and not NS['TELEGRAM_TARGET_PATTERN'].match(chat):
        raise Fail('Use a numeric chat ID or @channel name.')
    bad = [r for r in recipients if not EMAIL_RE.match(r)]
    if bad:
        raise Fail(f'Invalid recipient: {bad[0]}')
    env = {}
    if smtp_user:
        env.update({'SMTP_HOST': 'smtp.gmail.com', 'SMTP_PORT': '587', 'SMTP_USER': smtp_user})
    if pw:
        env['SMTP_PASSWORD'] = pw
    if token:
        env['TELEGRAM_BOT_TOKEN'] = token
    for k, v in env.items():
        os.environ[k] = v
    saved = NS['_write_env_values'](env) if env else True
    set_cfg({'channel_email': _flag(f, 'channel_email'), 'channel_telegram': _flag(f, 'channel_telegram'),
             'smtp_user': smtp_user, 'telegram_chat_id': chat, 'recipients': '\n'.join(recipients)})
    db.session.commit()
    _log(user, 'Updated notification settings.', 'settings:notifications')
    extra = '' if saved else ' (Secrets could not be written to .env; on Vercel set them as environment variables.)'
    return 'Notification settings saved.' + extra


@action('test_email')
def h_test_email(user, f):
    host, usr, pw = os.getenv('SMTP_HOST'), os.getenv('SMTP_USER'), os.getenv('SMTP_PASSWORD')
    to = get_cfg()['notification_email']
    if not (host and usr and pw):
        raise Fail('Gmail is not configured yet. Save the Gmail address and App Password first.')
    if not to:
        raise Fail('Set a System Notification Email in General settings first.')
    msg = EmailMessage()
    msg['Subject'], msg['From'], msg['To'] = 'Feedback system - test message', usr, to
    msg.set_content('This is a test message from the Federal Police feedback system.')
    try:
        with smtplib.SMTP(host, int(os.getenv('SMTP_PORT', '587')), timeout=20) as s:
            s.starttls(context=ssl.create_default_context())
            s.login(usr, pw)
            s.send_message(msg)
    except Exception as e:
        raise Fail(f'Email test failed: {type(e).__name__}')
    _log(user, 'Sent a test email.', 'settings:test_email')
    return f'Test email sent to {to}.'


@action('test_telegram')
def h_test_telegram(user, f):
    token = os.getenv('TELEGRAM_BOT_TOKEN')
    chat = get_cfg()['telegram_chat_id'] or os.getenv('TELEGRAM_DEFAULT_CHAT_ID', '')
    if not token:
        raise Fail('Telegram is not configured yet. Save the bot token first.')
    httpx = NS['httpx']
    try:
        me = httpx.get(f'https://api.telegram.org/bot{token}/getMe', timeout=20).json()
        if not me.get('ok'):
            raise Fail('Telegram rejected the bot token.')
        if chat:
            r = httpx.post(f'https://api.telegram.org/bot{token}/sendMessage',
                           data={'chat_id': chat, 'text': 'Feedback system - test message'}, timeout=20).json()
            if not r.get('ok'):
                raise Fail('Bot is valid, but sending failed: ' + r.get('description', 'unknown error'))
    except Fail:
        raise
    except Exception as e:
        raise Fail(f'Could not reach Telegram: {type(e).__name__}')
    return 'Telegram connection works.' + ('' if chat else ' (Add a default chat ID to test sending.)')


# ---- 7. feedback settings ----------------------------------------------
@action('save_feedback_settings')
def h_feedback_settings(user, f):
    cats, stats = parse_lines(f.get('categories', ''), 2), parse_lines(f.get('statuses', ''), 2)
    rates = parse_lines(f.get('ratings', ''), 3)
    if not cats or not rates:
        raise Fail('Categories and rating options cannot be empty.')
    for k, _ in cats + stats:
        if not KEY_RE.match(k):
            raise Fail(f"Invalid key '{k}'. Use lowercase letters, numbers, underscore or hyphen.")
    keys = {k for k, _ in stats}
    if not {'unresolved', 'resolved'} <= keys:
        raise Fail("Statuses must include 'unresolved' and 'resolved'.")
    set_cfg({'categories': f['categories'].strip(), 'statuses': f['statuses'].strip(), 'ratings': f['ratings'].strip(),
             'require_resolution_note': _flag(f, 'require_resolution_note'),
             'min_note_length': _int(f, 'min_note_length', 0, 200), 'auto_close_days': _int(f, 'auto_close_days', 0, 3650),
             'retention_enabled': _flag(f, 'retention_enabled'), 'retention_days': _int(f, 'retention_days', 30, 36500),
             'retention_action': 'delete' if f.get('retention_action') == 'delete' else 'archive'})
    db.session.commit()
    _log(user, 'Updated feedback settings.', 'settings:feedback')
    return 'Feedback settings saved. (Retention rules are stored only; nothing is deleted automatically.)'


# ---- 8. database -------------------------------------------------------
def _ser(v):
    return v.isoformat() if isinstance(v, datetime) else v


def _rows(model, skip=()):
    cols = [c.name for c in model.__table__.columns
            if not isinstance(c.type, db.LargeBinary) and c.name not in skip]
    return [{c: _ser(getattr(r, c)) for c in cols} for r in model.query.all()]


def _download(data, name, mime):
    return Response(data, mimetype=mime, headers={'Content-Disposition': f'attachment; filename="{name}"'})


def _snapshot(scope):
    out = {'created_at': datetime.utcnow().isoformat(), 'scope': scope}
    if scope in ('settings', 'all'):
        out.update(settings=_rows(AppSetting), services=_rows(NS['Service']), sub_services=_rows(NS['SubService']),
                   languages=_rows(Language), translations=_rows(Translation),
                   admins=_rows(AdminAccount, skip=('password_hash',)))
    if scope in ('feedback', 'all'):
        out['feedback'] = _rows(NS['Feedback'])      # audio clips are not included
    return out


@action('create_backup')
def h_backup(user, f):
    snap = json.dumps(_snapshot('all'), ensure_ascii=False, indent=1)
    set_cfg({'last_backup': datetime.utcnow().isoformat()})
    db.session.commit()
    _log(user, 'Created a data backup (JSON).', 'backup:create')
    return _download(snap, f"backup_{datetime.utcnow():%Y%m%d_%H%M}.json", 'application/json')


@action('export_data')
def h_export(user, f):
    scope, fmt = f.get('export_scope', 'feedback'), f.get('export_data_format', 'json')
    if scope not in ('feedback', 'settings', 'all'):
        raise Fail('Unknown export scope.')
    stamp = f"{datetime.utcnow():%Y%m%d_%H%M}"
    _log(user, f'Exported {scope} data as {fmt}.', 'backup:export')
    if fmt == 'json':
        return _download(json.dumps(_snapshot(scope), ensure_ascii=False, indent=1), f'export_{scope}_{stamp}.json', 'application/json')
    if fmt == 'csv' and scope == 'feedback':
        rows = _rows(NS['Feedback'])
        buf = io.StringIO()
        w = csv.DictWriter(buf, fieldnames=list(rows[0].keys()) if rows else ['id'])
        w.writeheader()
        w.writerows(rows)
        return _download('\ufeff' + buf.getvalue(), f'feedback_{stamp}.csv', 'text/csv; charset=utf-8')
    raise Fail('CSV is available for feedback only; SQL dumps need pg_dump on the server.')


@action('restore_data')
def h_restore(user, f):
    _log(user, 'Restore attempted (not enabled).', 'backup:restore_blocked')
    raise Fail('Restore is not enabled yet. It needs file validation and a verified safety backup first.')


# ======================================================================
# PAGE VIEW
# ======================================================================
def _fmt(dt):
    return (dt + timedelta(hours=3)).strftime('%b %d, %Y %I:%M %p') if dt else ''


def _log_type(a):
    a = a or ''
    return a.split(':')[0] if ':' in a else 'other'


def _context(user, is_general):
    cfg = get_cfg()
    ctx = {'cfg': cfg, 'export_format': cfg['export_format'], 'notification_email': cfg['notification_email'],
           'alert_new_feedback': cfg['alert_new_feedback']}
    if not is_general:
        return ctx
    Service, SubService, Feedback = NS['Service'], NS['SubService'], NS['Feedback']
    counts = {name: total for name, total in
              db.session.query(func.lower(Feedback.service_name), func.count(Feedback.id))
              .group_by(func.lower(Feedback.service_name)).all()}
    svcs = Service.query.filter(~Service.service_key.in_(list(NS['HIDDEN_CATEGORY_KEYS']))).order_by(Service.service_name).all()
    ctx['services'] = [{'key': s.service_key, 'name_en': s.service_name, 'name_am': s.amharic_name, 'name_om': s.oromo_name,
                        'active': s.active, 'show_on_kiosk': s.show_on_kiosk,
                        'feedback_count': counts.get(s.service_key.lower(), 0)} for s in svcs]
    ctx['service_map'] = {s.service_key: s.service_name for s in svcs}
    subs = {}
    for r in SubService.query.order_by(SubService.service_key, SubService.sub_service_name).all():
        subs.setdefault(r.service_key, {})[r.sub_service_key] = r.sub_service_name + ('' if r.active else ' (inactive)')
    ctx['sub_service_map'] = subs
    ctx['languages'] = Language.query.order_by(Language.id).all()

    ctx['admins'] = [{'id': a.id, 'username': a.username, 'full_name': a.full_name, 'email': a.email, 'role': a.role,
                      'assigned_service': a.assigned_service, 'permissions': _perms(a), 'active': a.active,
                      'last_login': _fmt(a.last_login)} for a in AdminAccount.query.order_by(AdminAccount.username).all()]

    timeout = cfg['session_timeout'] or 1440
    live = AdminSession.query.filter(AdminSession.revoked == False,  # noqa: E712
                                     AdminSession.last_seen > datetime.utcnow() - timedelta(minutes=timeout)) \
        .order_by(AdminSession.last_seen.desc()).limit(50).all()
    ctx['admin_sessions'] = [{'id': s.id, 'username': s.username, 'ip': s.ip, 'started': _fmt(s.started),
                              'last_seen': _fmt(s.last_seen)} for s in live]
    ctx['login_attempts'] = [{'time': _fmt(a.created_at), 'username': a.username, 'ip': a.ip, 'success': a.success}
                             for a in LoginAttempt.query.order_by(LoginAttempt.created_at.desc()).limit(20).all()]

    AuditLog = NS['AuditLog']
    q = AuditLog.query
    term, typ = request.args.get('log_q', '').strip(), request.args.get('log_type', '').strip()
    if term:
        like = f'%{term}%'
        q = q.filter(db.or_(AuditLog.admin_user.ilike(like), AuditLog.action_description.ilike(like)))
    if typ:
        q = q.filter(AuditLog.action.like(f'{typ}:%'))
    for arg, op in (('log_from', 1), ('log_to', 2)):
        try:
            d = datetime.strptime(request.args.get(arg, ''), '%Y-%m-%d')
            q = q.filter(AuditLog.timestamp >= d) if op == 1 else q.filter(AuditLog.timestamp < d + timedelta(days=1))
        except ValueError:
            pass
    ctx['activity_logs'] = [{'time': _fmt(l.timestamp), 'admin': l.admin_user, 'type': _log_type(l.action),
                             'action': l.action, 'details': l.action_description}
                            for l in q.order_by(AuditLog.timestamp.desc()).limit(200).all()]

    try:
        db.session.execute(sql_text('SELECT 1'))
        connected = True
    except Exception:
        db.session.rollback()
        connected = False
    errs = AuditLog.query.filter(AuditLog.action == 'db:error',
                                 AuditLog.timestamp > datetime.utcnow() - timedelta(hours=24)) \
        .order_by(AuditLog.timestamp.desc()).limit(10).all()
    last = cfg.get('last_backup')
    ctx['db_info'] = {'connected': connected, 'error_count': len(errs),
                      'last_backup': _fmt(datetime.fromisoformat(last)) if last else 'Never',
                      'errors': [{'time': _fmt(e.timestamp), 'message': e.action_description} for e in errs]}
    try:
        mtime = datetime.utcfromtimestamp(os.path.getmtime(os.path.join(NS['BASE_DIR'], 'app.py')))
    except OSError:
        mtime = None
    ctx['sys_info'] = {'version': APP_VERSION, 'db_type': db.engine.dialect.name, 'db_ok': connected,
                       'environment': 'Vercel (production)' if NS.get('ON_VERCEL') else 'Local / development',
                       'app_ok': True, 'last_update': _fmt(mtime)}
    return ctx


def admin_settings_view():
    user = session.get('admin_user')
    creds = NS['get_admin_credentials']()
    if not user or user not in creds:
        return redirect(url_for('admin_login'))
    is_general = creds[user]['type'] == 'general'
    message = error = None
    tab = request.values.get('tab') or 'general'

    try:
        _seed()
    except Exception:
        db.session.rollback()

    if request.method == 'POST':
        name = request.form.get('action', '').strip()
        entry = ACTIONS.get(name)
        if not entry:
            error = 'Unknown action.'
        elif entry[1] and not is_general:
            error = 'Only the Super Admin can do this.'
            _log(user, f'Blocked attempt to run {name} without permission.', 'settings:denied')
        else:
            try:
                result = entry[0](user, request.form)
                if isinstance(result, Response):
                    return result
                message = result
            except Fail as e:
                db.session.rollback()
                error = str(e)
            except Exception as e:
                db.session.rollback()
                _log(user, f'{name} failed: {e!r}'[:500], 'db:error')
                error = 'An error occurred. Nothing was changed.'

    try:
        ctx = _context(user, is_general)
    except Exception as e:
        db.session.rollback()
        _log(user, f'Settings page load failed: {e!r}'[:500], 'db:error')
        ctx = {'cfg': get_cfg()}
        error = error or 'Some sections could not be loaded. Check the server log.'
    return render_template('admin_settings.html', is_general=is_general, message=message, error=error,
                           active_tab=tab, **ctx)


# ======================================================================
# DASHBOARD: classify + history routes, filters
# ======================================================================
def _in_scope(fb, info):
    if info['type'] == 'general':
        return True
    smap = NS['get_service_map'](include_additional=True)
    by_name = {str(n).strip().lower(): k for k, n in smap.items()}
    raw = str(fb.service_name).strip().lower()
    if by_name.get(raw, raw) != str(info['service']).strip().lower():
        return False
    return info['type'] != 'sub_service' or str(fb.sub_service).strip().lower() == str(info['sub_service']).strip().lower()


def classify_view(fb_id):
    user = session.get('admin_user')
    creds = NS['get_admin_credentials']()

    # 1. Check administrator login.
    if not user or user not in creds:
        return jsonify(
            success=False,
            error='Please log in again.'
        ), 401

    # 2. Check classification permission.
    account = AdminAccount.query.filter_by(username=user).first()

    if account and account.role != 'super_admin':
        if 'classify' not in _perms(account):
            return jsonify(
                success=False,
                error='You do not have permission to classify feedback.'
            ), 403

    # 3. Find the feedback record.
    fb = db.session.get(NS['Feedback'], fb_id)

    if not fb:
        return jsonify(
            success=False,
            error='Feedback not found.'
        ), 404

    # 4. Check whether this administrator can access the record.
    if not _in_scope(fb, creds[user]):
        return jsonify(
            success=False,
            error='This record is outside your access.'
        ), 403

    # 5. Read and validate submitted information.
    data = request.get_json(silent=True) or {}
    cfg = get_cfg()

    cats = {
        k for k, _ in parse_lines(cfg['categories'], 2)
    }

    stats = {
        k for k, _ in parse_lines(cfg['statuses'], 2)
    }

    category = str(data.get('category', '')).strip()
    status = str(data.get('status', '')).strip()
    note = str(data.get('note', '')).strip()[:2000]

    if category not in cats or status not in stats:
        return jsonify(
            success=False,
            error='Invalid category or status.'
        ), 400

    if (
        status == 'resolved'
        and cfg['require_resolution_note']
        and len(note) < max(cfg['min_note_length'], 1)
    ):
        return jsonify(
            success=False,
            error='Enter a resolution note before resolving.'
        ), 400

    # 6. Save classification and history.
    try:
        fb.category = category
        fb.status = status
        fb.resolution_note = note or None

        if status == 'resolved':
            fb.resolved_by = user
            fb.resolved_at = datetime.utcnow()
        else:
            fb.resolved_by = None
            fb.resolved_at = None

        history = new(
            FeedbackHistory,
            feedback_id=fb.id,
            category=category,
            status=status,
            note=note or None,
            changed_by=user
        )

        db.session.add(history)
        db.session.commit()

    except Exception:
        db.session.rollback()

        return jsonify(
            success=False,
            error='Could not save changes.'
        ), 500

    # 7. Record administrator activity.
    try:
        _log(
            user,
            f'Feedback #{fb.id}: {category} / {status}.',
            'feedback:classify'
        )
    except Exception:
        # Classification was already saved successfully.
        pass

    return jsonify(success=True)


def history_view(fb_id):
    user, creds = session.get('admin_user'), NS['get_admin_credentials']()
    if not user or user not in creds:
        return jsonify(error='Please log in again.'), 401
    fb = db.session.get(NS['Feedback'], fb_id)
    if not fb or not _in_scope(fb, creds[user]):
        return jsonify(error='Feedback not found.'), 404
    rows = FeedbackHistory.query.filter_by(feedback_id=fb_id).order_by(FeedbackHistory.changed_at.desc()).limit(50).all()
    return jsonify(history=[{'changed_at': _fmt(r.changed_at), 'category': r.category, 'status': r.status,
                             'changed_by': r.changed_by, 'note': r.note} for r in rows])


# ======================================================================
# INSTALL
# ======================================================================
def finish(ns):
    NS.update(ns)
    app = ns['app']

    # accounts: database + legacy
    NS['_orig_creds'] = ns['get_admin_credentials']
    ns['get_admin_credentials'] = merged_credentials

    # dashboard filters (also used by the exports)
    orig_filtered = ns['get_filtered_feedbacks']

    def filtered(admin_type, assigned_service, assigned_sub):
        rows = orig_filtered(admin_type, assigned_service, assigned_sub)
        cat, st = request.args.get('category', '').strip(), request.args.get('status', '').strip()
        if cat:
            rows = [r for r in rows if (getattr(r, 'category', None) or '') == cat]
        if st:
            rows = [r for r in rows if (getattr(r, 'status', None) or 'unresolved') == st]
        return rows
    ns['get_filtered_feedbacks'] = filtered

    # kiosk: hide inactive / hidden services from the citizen service list
    orig_map = ns['get_service_map']

    def service_map(lang='en', include_additional=False):
        result = orig_map(lang, include_additional)
        if include_additional:
            return result
        try:
            S = ns['Service']
            hidden = {s.service_key for s in S.query.filter(db.or_(S.active == False, S.show_on_kiosk == False)).all()}  # noqa: E712
            return {k: v for k, v in result.items() if k not in hidden}
        except Exception:
            db.session.rollback()
            return result
    ns['get_service_map'] = service_map

    # routes
    app.before_request(_admin_guard)
    app.view_functions['admin_settings'] = admin_settings_view
    app.view_functions['admin_login'] = admin_login_view
    orig_logout = app.view_functions['admin_logout']

    def logout_view():
        _revoke_current_session()
        return orig_logout()
    app.view_functions['admin_logout'] = logout_view
    app.add_url_rule('/admin/feedback/<int:fb_id>/classify', 'classify_feedback', classify_view, methods=['POST'])
    app.add_url_rule('/admin/feedback/<int:fb_id>/history', 'feedback_history', history_view, methods=['GET'])
    print('[startup] settings_extras installed (settings, accounts, sessions, classification).')
