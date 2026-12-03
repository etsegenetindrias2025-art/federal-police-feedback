"""Run from your project folder (where app.py is):   python apply_patches.py
Makes a .bak copy of every file it changes. Safe to run twice."""
import os, re, shutil, sys

ROOT = sys.argv[1] if len(sys.argv) > 1 else '.'
P = lambda *a: os.path.join(ROOT, *a)

def load(path):
    with open(path, encoding='utf-8') as f: return f.read()

def save(path, text):
    if not os.path.exists(path + '.bak'): shutil.copy(path, path + '.bak')
    with open(path, 'w', encoding='utf-8', newline='\n') as f: f.write(text)

def rep(s, old, new, name, count=1):
    if old not in s: sys.exit(f"STOP - could not find the text for: {name}. Nothing was written for this file.")
    return s.replace(old, new, count if count else -1)

# ------------------------------------------------ fingerprint.html: real fingerprint only
path = P('templates', 'fingerprint.html'); s = load(path)
if 'simulateFingerprint' in s:
    s = re.sub(r"[ \t]*// true when the server runs with FINGERPRINT_DEMO_MODE.*?\n[ \t]*const DEMO_MODE = [^\n]*\n\n?", "", s, flags=re.S)
    s = re.sub(r"[ \t]*// DEMO: simulates.*?(?=[ \t]*async function scanFingerprint)", "", s, flags=re.S)
    s = re.sub(r"[ \t]*if \(DEMO_MODE\) return simulateFingerprint\(\);[^\n]*\n", "", s)
    assert 'DEMO' not in s and 'simulateFingerprint' not in s and 'fingerprint/demo' not in s, "demo code still present"
    save(path, s); print('fingerprint.html: demo removed')
else:
    print('fingerprint.html: already clean')

# ------------------------------------------------ admin_dashboard.html: comment tags
path = P('templates', 'admin_dashboard.html'); s = load(path)
if 'tag-box' not in s:
    css = """<style>
        .tag-box { margin-top: 8px; display: flex; flex-wrap: wrap; gap: 6px; align-items: center; }
        .tag-chip { background: rgba(99,102,241,.18); border: 1px solid rgba(99,102,241,.45); color: #c7d2fe; border-radius: 20px; padding: 2px 4px 2px 10px; font-size: 12px; font-weight: 600; }
        .tag-chip[data-tag="urgent"] { background: rgba(239,68,68,.18); border-color: rgba(239,68,68,.5); color: #fca5a5; }
        .tag-chip[data-tag="resolved"], .tag-chip[data-tag="praise"] { background: rgba(16,185,129,.16); border-color: rgba(16,185,129,.45); color: #6ee7b7; }
        .tag-x { background: none; border: 0; color: inherit; cursor: pointer; font-size: 14px; padding: 0 6px; }
        .tag-add, .tag-filter { background: #030712; color: #e5e7eb; border: 1px dashed #475569; border-radius: 20px; font-size: 12px; padding: 3px 8px; }
        .tag-filter { border-style: solid; border-radius: 10px; padding: 8px 12px; }
        @media print { .tag-add, .tag-x, .tag-filter { display: none !important; } .tag-chip { color: #000 !important; background: none !important; border: 1px solid #999 !important; } }
    </style>
</head>"""
    s = rep(s, "</head>", css, "dashboard </head>")
    s = rep(s, "<div class=\"comment-text\">{{ fb.comment if fb.comment else 'No comment provided.' }}</div>",
"""<div class="comment-text">{{ fb.comment if fb.comment else 'No comment provided.' }}</div>
                                    <div class="tag-box" data-id="{{ fb.id }}" data-tags="{{ fb.tags or '' }}">
                                        {% for tg in (fb.tags or '').split(',') if tg %}<span class="tag-chip" data-tag="{{ tg }}">{{ tg }}<button type="button" class="tag-x" title="Remove tag">&times;</button></span>{% endfor %}
                                        <select class="tag-add" aria-label="Add tag"><option value="">+ Tag</option>{% for o in ['urgent','complaint','praise','suggestion','follow-up','resolved'] %}<option value="{{ o }}">{{ o }}</option>{% endfor %}<option value="__new">Other...</option></select>
                                    </div>""", "dashboard comment cell")
    s = rep(s, "<table>", """<div style="margin-bottom:14px">
                    <select id="tagFilter" class="tag-filter" aria-label="Filter by tag">
                        <option value="">All tags</option><option value="__none">Untagged</option>
                        {% for o in ['urgent','complaint','praise','suggestion','follow-up','resolved'] %}<option value="{{ o }}">{{ o }}</option>{% endfor %}
                    </select>
                </div>
                <table>""", "dashboard <table>")
    js = """<script>
    // ===== Comment tags =====
    (function () {
        function render(box, tags) {
            box.querySelectorAll('.tag-chip').forEach(e => e.remove());
            const sel = box.querySelector('.tag-add');
            tags.forEach(t => {
                const chip = document.createElement('span'); chip.className = 'tag-chip'; chip.dataset.tag = t; chip.textContent = t;
                const x = document.createElement('button'); x.type = 'button'; x.className = 'tag-x'; x.title = 'Remove tag'; x.textContent = '\\u00d7';
                chip.appendChild(x); box.insertBefore(chip, sel);
            });
            box.dataset.tags = tags.join(',');
            applyFilter();
        }
        async function send(box, tag, action) {
            const fd = new FormData(); fd.append('tag', tag); fd.append('action', action);
            try {
                const r = await fetch('/admin/tag/' + box.dataset.id, { method: 'POST', body: fd, credentials: 'same-origin' });
                const d = await r.json().catch(() => ({}));
                if (!r.ok || !d.ok) throw new Error(d.error || 'Could not save the tag.');
                render(box, d.tags);
            } catch (err) { alert(err.message); }
        }
        function applyFilter() {
            const f = document.getElementById('tagFilter').value;
            document.querySelectorAll('#report-table-body tr').forEach(row => {
                const box = row.querySelector('.tag-box'); if (!box) return;
                const tags = (box.dataset.tags || '').split(',').filter(Boolean);
                row.style.display = !f || (f === '__none' ? tags.length === 0 : tags.includes(f)) ? '' : 'none';
            });
        }
        document.addEventListener('click', e => {
            if (!e.target.classList.contains('tag-x')) return;
            const chip = e.target.closest('.tag-chip'); send(chip.closest('.tag-box'), chip.dataset.tag, 'remove');
        });
        document.addEventListener('change', e => {
            if (e.target.id === 'tagFilter') return applyFilter();
            if (!e.target.classList.contains('tag-add')) return;
            let tag = e.target.value; e.target.value = '';
            if (tag === '__new') tag = (prompt('Tag name (max 30 letters):') || '').trim();
            if (tag) send(e.target.closest('.tag-box'), tag, 'add');
        });
    })();
    </script>
</body>"""
    s = rep(s, "</body>", js, "dashboard </body>")
    save(path, s); print('admin_dashboard.html: comment tags added')
else:
    print('admin_dashboard.html: already patched')

# ------------------------------------------------ app.py
path = P('app.py'); s = load(path)
if 'kiosk_extras' not in s:
    s = rep(s, "def init_db():", "import kiosk_extras\nkiosk_extras.prepare(globals())   # new services (Transport, Cafeteria)\n\n\ndef init_db():", "app.py init_db")
    s = rep(s, "if __name__ == '__main__':", "kiosk_extras.finish(globals())   # fingerprint gate, audit IP/device, tags, help desk sync\n\n\nif __name__ == '__main__':", "app.py __main__")
    s = rep(s, "    fingerprint_credential_id = db.Column(db.String(255), nullable=True, index=True)\n",
            "    fingerprint_credential_id = db.Column(db.String(255), nullable=True, index=True)\n    tags = db.Column(db.String(300), nullable=True)   # comma-separated comment tags\n", "app.py Feedback.tags")
    s = rep(s, "@app.route('/api/fingerprint/scan', methods=['POST'])  # legacy path, kept working\n", "", "app.py legacy scan route")
    # reports: header date in Ethiopian + European calendar instead of plain Gregorian
    s = rep(s, "datetime.now().strftime('%Y-%m-%d %H:%M')", "format_dual_datetime_text(datetime.utcnow(), sep=' | ')", "app.py report dates", count=0)
    save(path, s); print('app.py: patched')
else:
    print('app.py: already patched')
print('Done. Restart the app.')