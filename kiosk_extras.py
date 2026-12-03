"""kiosk_extras.py  - put next to app.py.
app.py calls prepare(globals()) before `def init_db` and finish(globals()) before `if __name__`."""
import base64, hashlib, hmac, json, os, re, time
from datetime import date, datetime, timedelta
from flask import request, session, jsonify, redirect, url_for, render_template
from sqlalchemy import inspect, text as sql
from extensions import db

# ====================== 1. ETHIOPIAN CALENDAR ======================
# 12 months of 30 days + Pagume: 5 days, or 6 when the E.C. year % 4 == 3 (leap year).
ERA = 1723856          # JDN of 1 Meskerem 1 E.C.
GREG_ORD = 1721425     # JDN - GREG_ORD = Python date ordinal

def ec_is_leap(y): return y % 4 == 3
def ec_month_days(y, m): return 30 if m <= 12 else (6 if ec_is_leap(y) else 5)
def ec_valid(y, m, d): return 1 <= m <= 13 and 1 <= d <= ec_month_days(y, m)

def ec_to_gregorian(y, m, d):
    if not ec_valid(y, m, d):
        raise ValueError(f"Invalid Ethiopian date: Pagume has {ec_month_days(y, 13)} days in {y}")
    return date.fromordinal(ERA + 365 * y + y // 4 + 30 * m + d - 31 - GREG_ORD)

def gregorian_to_ec(dt):
    jdn = dt.toordinal() + GREG_ORD
    r = (jdn - ERA) % 1461
    n = r % 365 + 365 * (r // 1460)
    return 4 * ((jdn - ERA) // 1461) + r // 365 - r // 1460, n // 30 + 1, n % 30 + 1

def ec_today():
    return gregorian_to_ec((datetime.utcnow() + timedelta(hours=3)).date())   # Ethiopia = UTC+3

# ====================== 2. AUDIT (IP + device) ======================
def parse_device(ua):
    browser = next((n for p, n in [('Edg/', 'Edge'), ('OPR/', 'Opera'), ('Chrome/', 'Chrome'), ('Firefox/', 'Firefox'), ('Safari/', 'Safari')] if p in ua), 'Unknown browser')
    os_ = next((n for p, n in [('Windows', 'Windows'), ('Android', 'Android'), ('iPhone', 'iOS'), ('iPad', 'iOS'), ('Mac OS', 'macOS'), ('Linux', 'Linux')] if p in ua), 'Unknown OS')
    return f"{'Mobile' if re.search('Mobi|Android|iPhone', ua) else 'Desktop'} / {os_} / {browser}"

_ready = {'ok': False}
def ensure_schema():
    """Creates new tables and adds new columns to old ones (safe to run many times)."""
    if _ready['ok']: return
    db.create_all()
    insp = inspect(db.engine)
    want = {'audit_logs': {'ip_address': 'VARCHAR(64)', 'device': 'VARCHAR(200)', 'user_agent': 'TEXT', 'path': 'VARCHAR(300)', 'status': 'VARCHAR(20)'},
            'feedbacks': {'tags': 'VARCHAR(300)'},
            'services': {}}
    for table, cols in want.items():
        have = {c['name'] for c in insp.get_columns(table)} if table in insp.get_table_names() else set()
        for col, typ in cols.items():
            if col not in have:
                db.session.execute(sql(f"ALTER TABLE {table} ADD COLUMN {col} {typ}"))
    db.session.commit()
    _ready['ok'] = True

def audit(user, description, status='success'):
    try:
        ensure_schema()
        ua = request.headers.get('User-Agent', '')[:500]
        db.session.execute(sql(
            "INSERT INTO audit_logs (admin_user, action_description, timestamp, ip_address, device, user_agent, path, status) "
            "VALUES (:u, :d, :t, :ip, :dev, :ua, :p, :s)"),
            dict(u=str(user)[:100], d=str(description), t=datetime.utcnow(), ip=(request.remote_addr or '')[:64],
                 dev=parse_device(ua), ua=ua, p=f"{request.method} {request.path}"[:300], s=status))
        db.session.commit()
    except Exception as e:
        db.session.rollback(); print("AUDIT ERROR:", repr(e))

# ====================== 3. HELP DESK INTEGRATION ======================
class Language(db.Model):
    __tablename__ = 'languages'
    code = db.Column(db.String(10), primary_key=True)
    name = db.Column(db.String(60), nullable=False)
    enabled = db.Column(db.Boolean, default=True)

class NameTranslation(db.Model):
    __tablename__ = 'name_translations'
    id = db.Column(db.Integer, primary_key=True)
    kind = db.Column(db.String(20), nullable=False)      # 'service' or 'sub_service'
    key = db.Column(db.String(120), nullable=False, index=True)   # service_key  or  service_key/sub_key
    lang = db.Column(db.String(10), nullable=False)
    name = db.Column(db.String(150), nullable=False)

BUILTIN = [('en', 'English', 'Default Language'), ('am', 'አማርኛ', 'Amharic'), ('om', 'Afaan Oromoo', 'Afan Oromo')]
_key = lambda s: re.sub(r'[^a-z0-9_]', '', str(s).strip().lower().replace(' ', '_'))[:50]

def refresh_languages(g):
    codes = [c for c, _, _ in BUILTIN]
    try:
        codes += [l.code for l in Language.query.filter_by(enabled=True).all() if l.code not in codes]
    except Exception:
        db.session.rollback()
    g['SUPPORTED_LANGS'] = tuple(codes)
    for c in codes:   # a new language starts with English texts until translated
        g['UI_TEXT'].setdefault(c, dict(g['UI_TEXT']['en'])); g['MESSAGES'].setdefault(c, dict(g['MESSAGES']['en']))

def _names(kind, key, names):
    for lang, name in (names or {}).items():
        if not name: continue
        row = NameTranslation.query.filter_by(kind=kind, key=key, lang=lang).first()
        if row is None:
            row = NameTranslation()
            row.kind = kind
            row.key = key
            row.lang = lang
        row.name = str(name)[:150]; db.session.add(row)

def apply_payload(g, data):
    """data = {"languages":[{code,name}], "services":[{key,names:{en,am,..},deleted?,sub_services:[{key,names}]}]}"""
    Service, SubService = g['Service'], g['SubService']
    count = dict(languages=0, services=0, sub_services=0)
    ensure_schema()
    for l in data.get('languages', []):
        code = re.sub(r'[^a-z]', '', str(l.get('code', '')).lower())[:8]
        if len(code) < 2: continue
        row = db.session.get(Language, code)
        if row is None:
            row = Language(); row.code = code
        row.name = str(l.get('name') or code)[:60]; row.enabled = bool(l.get('enabled', True)); db.session.add(row); count['languages'] += 1
    for s in data.get('services', []):
        names = s.get('names') or {}
        key = _key(s.get('key') or names.get('en') or '')
        if not key or key in g['HIDDEN_CATEGORY_KEYS']: continue
        svc = Service.query.filter_by(service_key=key).first()
        if s.get('deleted'):
            if svc: db.session.delete(svc)
            continue
        if not svc:
            svc = Service(); svc.service_key = key; db.session.add(svc)
        svc.service_name = str(names.get('en') or s.get('name') or key.replace('_', ' ').title())[:100]
        _names('service', key, names); count['services'] += 1
        for sub in s.get('sub_services', []):
            sn = sub.get('names') or {}; sk = _key(sub.get('key') or sn.get('en') or '')
            if not sk: continue
            row = SubService.query.filter_by(service_key=key, sub_service_key=sk).first()
            if sub.get('deleted'):
                if row: db.session.delete(row)
                continue
            if not row:
                row = SubService(); row.service_key = key; row.sub_service_key = sk; db.session.add(row)
            row.sub_service_name = str(sn.get('en') or sk.replace('_', ' ').title())[:100]
            row.amharic_name = (sn.get('am') or row.amharic_name or None)
            _names('sub_service', f"{key}/{sk}", sn); count['sub_services'] += 1
    db.session.commit(); refresh_languages(g)
    return count

_last_sync: dict[str, float] = {'t': 0.0}
def pull_from_helpdesk(g, force=False):
    url, token = os.getenv('HELPDESK_API_URL'), os.getenv('HELPDESK_API_TOKEN', '')
    if not url or (not force and time.time() - _last_sync['t'] < int(os.getenv('HELPDESK_SYNC_SECONDS', '300'))): return None
    _last_sync['t'] = time.time()
    try:
        r = g['httpx'].get(url, headers={'Authorization': f'Bearer {token}'}, timeout=8); r.raise_for_status()
        return apply_payload(g, r.json())
    except Exception as e:
        db.session.rollback(); print("HELPDESK SYNC ERROR:", repr(e)); return None

# ====================== WIRING ======================
def prepare(g):
    """Runs before init_db: new services (Transport, Cafeteria) + admins, so they are seeded like the others."""
    g['DEFAULT_SERVICES'] += [("transport", "Transport Service"), ("cafeteria", "Cafeteria")]
    g['DEFAULT_SUB_SERVICES'].update({
        "transport": [("staff_shuttle", "Staff Shuttle", "የሰራተኞች ሰርቪስ"), ("vehicle_request", "Vehicle Request", "የተሽከርካሪ ጥያቄ"),
                      ("driver_service", "Driver Service", "የሹፌር አገልግሎት"), ("fuel_service", "Fuel Service", "የነዳጅ አገልግሎት")],
        "cafeteria": [("food_quality", "Food Quality", "የምግብ ጥራት"), ("cleanliness", "Cleanliness", "ንጽህና"),
                      ("service_speed", "Service Speed", "የአገልግሎት ፍጥነት"), ("pricing", "Pricing", "ዋጋ")]})
    g['SERVICE_NAMES_AM'].update(transport='የትራንስፖርት አገልግሎት', cafeteria='ካፍቴሪያ')
    g['SERVICE_NAMES_OM'].update(transport='Tajaajila Geejjibaa', cafeteria='Kafeetariyaa')

def finish(g):
    app = g['app']
    old_admins = g['get_admin_credentials']
    def admins():
        a = old_admins()
        a["admin trans"] = {"password": "1234", "type": "service", "service": "transport", "sub_service": "all", "title": "Transport Admin"}
        a["admin cafe"] = {"password": "1234", "type": "service", "service": "cafeteria", "sub_service": "all", "title": "Cafeteria Admin"}
        return a
    g['get_admin_credentials'] = admins
    g['log_admin_action'] = audit                      # every existing log call now stores IP + device
    try:
        with app.app_context(): ensure_schema(); refresh_languages(g)
    except Exception as e:
        print("[extras] schema will be prepared on first request:", repr(e))

    # --- translated names (help desk) on top of the existing helpers ---
    old_map = g['get_service_map']
    def get_service_map(lang='en', include_additional=False):
        m = old_map(lang, include_additional)
        try:
            tr = {r.key: r.name for r in NameTranslation.query.filter_by(kind='service', lang=lang)}
            for k in m:
                if k in tr: m[k] = tr[k]
        except Exception: db.session.rollback()
        return m
    g['get_service_map'] = get_service_map

    old_dep = app.view_functions['get_departments']
    meta = {'transport': ('Transport Service', 'የትራንስፖርት አገልግሎት', 'fa-bus'), 'cafeteria': ('Cafeteria', 'ካፍቴሪያ', 'fa-utensils')}
    def departments():
        resp = old_dep()
        if isinstance(resp, tuple): return resp
        data = resp.get_json() or {}
        try:
            for k, (en, am, icon) in meta.items():
                if k in data: data[k]['title'] = {'en': en, 'am': am}; data[k]['icon'] = icon
            for r in NameTranslation.query.all():
                if r.kind == 'service' and r.key in data: data[r.key]['title'][r.lang] = r.name
                elif r.kind == 'sub_service':
                    s, _, sub = r.key.partition('/')
                    for item in data.get(s, {}).get('items', []):
                        if item['id'] == sub: item['name'][r.lang] = r.name
        except Exception: db.session.rollback()
        return jsonify(data)
    app.view_functions['get_departments'] = departments

    @app.context_processor
    def langs():
        extra = []
        try: extra = [{'code': l.code, 'name': l.name, 'sub': l.code} for l in Language.query.filter_by(enabled=True) if l.code not in ('en', 'am', 'om')]
        except Exception: db.session.rollback()
        return {'languages': [{'code': c, 'name': n, 'sub': s} for c, n, s in BUILTIN] + extra}

    # --- gates, audit hooks, sync ---
    GATED = {'welcome_page', 'services', 'feedback', 'submit_unlisted'}
    @app.before_request
    def gate():
        p = request.path
        try: ensure_schema()
        except Exception: db.session.rollback()
        if p == '/api/fingerprint/scan': return jsonify(status='error', message='Disabled: real fingerprint only'), 410
        if request.method == 'POST' and p in ('/api/fingerprint/authenticate', '/api/fingerprint/register'):
            try:   # the browser must say it signed for THIS website
                raw = (request.get_json(silent=True) or {}).get('clientDataJSON', '')
                origin = json.loads(base64.urlsafe_b64decode(raw + '=' * (-len(raw) % 4))).get('origin')
                if origin != request.host_url.rstrip('/'): raise ValueError
            except Exception:
                return jsonify(status='error', message='Fingerprint check failed'), 400
        if request.endpoint in GATED:
            cred = session.get('fingerprint_credential_id')
            if not cred: return redirect(url_for('fingerprint'))
            try:
                if g['_has_submitted_today'](cred): return redirect(url_for('thank_you_page', message='limit', lang=g['get_lang']()))
            except Exception: db.session.rollback()
        if request.endpoint == 'services': pull_from_helpdesk(g)

    @app.after_request
    def audit_requests(resp):
        ep = request.endpoint or ''
        if ep == 'admin_login' and request.method == 'POST' and not session.get('admin_user'):
            audit(request.form.get('username', '?'), 'FAILED login attempt', 'failed')
        elif request.path.startswith('/admin') and ep not in ('admin_login', 'admin_logout', 'static') and session.get('admin_user'):
            audit(session['admin_user'], f"{request.method} {request.full_path.rstrip('?')} -> {resp.status_code}", 'success' if resp.status_code < 400 else 'failed')
        return resp

    @app.route('/api/integration/helpdesk', methods=['POST'])
    def helpdesk_webhook():
        """Help desk calls this when it adds/changes a language or service. Header X-Signature = HMAC-SHA256(body, HELPDESK_SECRET)."""
        secret = os.getenv('HELPDESK_SECRET', '')
        if not secret: return jsonify(error='HELPDESK_SECRET is not set'), 503
        good = hmac.new(secret.encode(), request.get_data(), hashlib.sha256).hexdigest()
        if not hmac.compare_digest(good, request.headers.get('X-Signature', '')): return jsonify(error='bad signature'), 401
        try: return jsonify(ok=True, applied=apply_payload(g, request.get_json(force=True) or {}))
        except Exception as e:
            db.session.rollback(); return jsonify(error=str(e)), 400

    @app.route('/admin/integration/sync', methods=['POST'])
    def helpdesk_sync_now():
        a = g['get_admin_credentials']().get(session.get('admin_user'))
        if not a or a['type'] != 'general': return jsonify(error='General admin only'), 403
        r = pull_from_helpdesk(g, force=True)
        return jsonify(ok=r is not None, applied=r)

    # --- comment tags ---
    @app.route('/admin/tag/<int:fb_id>', methods=['POST'])
    def tag_feedback(fb_id):
        a = g['get_admin_credentials']().get(session.get('admin_user'))
        if not a: return jsonify(error='Please log in'), 401
        if fb_id not in {f.id for f in g['get_filtered_feedbacks'](a['type'], a['service'], a['sub_service'])}: return jsonify(error='Not allowed'), 403
        tag = re.sub(r'[^\w\- ]', '', request.form.get('tag', '')).strip().lower()[:30]
        if not tag: return jsonify(error='Empty tag'), 400
        ensure_schema()
        cur = [t for t in (db.session.execute(sql("SELECT tags FROM feedbacks WHERE id=:i"), {'i': fb_id}).scalar() or '').split(',') if t]
        cur = [t for t in cur if t != tag] + ([] if request.form.get('action') == 'remove' else [tag])
        db.session.execute(sql("UPDATE feedbacks SET tags=:t WHERE id=:i"), {'t': ','.join(cur), 'i': fb_id}); db.session.commit()
        audit(session['admin_user'], f"{request.form.get('action', 'add')} tag '{tag}' on feedback #{fb_id}")
        return jsonify(ok=True, tags=cur)

    # --- calendar API ---
    @app.route('/api/calendar/today')
    def cal_today():
        y, m, d = ec_today()
        months = g['ETHIOPIAN_MONTHS_AM']
        return jsonify(year=y, month=m, day=d, month_name_am=months[m - 1], leap=ec_is_leap(y), pagume_days=ec_month_days(y, 13))

    @app.route('/api/calendar/convert')
    def cal_convert():
        try:
            y, m, d = map(int, request.args.get('ec', '').split('-'))
            return jsonify(gregorian=ec_to_gregorian(y, m, d).isoformat())
        except Exception as e: return jsonify(error=str(e)), 400

    # --- audit page: own view so the new columns show without touching the model ---
    @app.route('/admin/audit-logs-v2')
    def audit_page():
        creds = g['get_admin_credentials'](); me = session.get('admin_user')
        if me not in creds: return redirect(url_for('admin_login'))
        ensure_schema(); general = creds[me]['type'] == 'general'
        q = "SELECT * FROM audit_logs" + ("" if general else " WHERE admin_user=:u") + " ORDER BY timestamp DESC LIMIT 1000"
        rows = [dict(r._mapping) for r in db.session.execute(sql(q), {} if general else {'u': me})]
        fmt = g['format_dual_datetime_text']
        for r in rows: r['when'] = fmt(r['timestamp'], sep=' | ')
        return render_template('admin_audit_logs.html', admin_user=me, admin_title=creds[me]['title'], is_general_admin=general, logs=rows, log_count=len(rows))
    app.view_functions['admin_audit_logs'] = audit_page