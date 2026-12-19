from flask import Flask, render_template, render_template_string, request, redirect, url_for, session, send_file, abort, flash, jsonify
from werkzeug.utils import secure_filename
from werkzeug.security import check_password_hash, generate_password_hash
from werkzeug.middleware.proxy_fix import ProxyFix
from pathlib import Path
from datetime import datetime, timezone
from functools import wraps
import sqlite3, secrets, os, hashlib, base64, io, json, smtplib, ssl
from email.message import EmailMessage
import keyring, time, re
import html as html_lib
from urllib.parse import urlsplit
from decimal import Decimal, InvalidOperation
from pypdf import PdfReader, PdfWriter
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase.pdfmetrics import stringWidth

BASE = Path(__file__).resolve().parent
DATA = Path(os.environ['SAR_DATA_DIR']) if os.environ.get('SAR_DATA_DIR') else BASE / 'data'   # le lanceur Windows range les données dans le profil de l'utilisateur
UPLOADS = DATA / 'uploads'
SIGNED = DATA / 'signed'
for p in (DATA, UPLOADS, SIGNED): p.mkdir(parents=True, exist_ok=True)
DB = DATA / 'signatures.db'
CONFIG = DATA / 'config.json'
app = Flask(__name__)
# Cloudflare Tunnel transmet le protocole public via X-Forwarded-Proto.
# On fait confiance à un seul proxy (cloudflared) pour reconstruire les URL en HTTPS.
app.wsgi_app = ProxyFix(app.wsgi_app, x_proto=1)
app.config['MAX_CONTENT_LENGTH'] = 60 * 1024 * 1024
app.config['SESSION_COOKIE_HTTPONLY'] = True
app.config['SESSION_COOKIE_SAMESITE'] = 'Lax'
# Activé lors de la mise en ligne HTTPS, sans casser l'accès local HTTP.
app.config['SESSION_COOKIE_SECURE'] = os.environ.get('PUBLIC_HTTPS') == '1'
LOGIN_FAILURES = {}
LOGIN_LOCK_SECONDS = 300

if not CONFIG.exists():
    cfg = {'flask_secret': secrets.token_hex(32)}
    CONFIG.write_text(json.dumps(cfg, indent=2), encoding='utf-8')
else:
    cfg = json.loads(CONFIG.read_text(encoding='utf-8'))
# Migration de sécurité : ne plus conserver le mot de passe admin en clair.
if 'admin_password' in cfg:
    cfg['admin_password_hash'] = generate_password_hash(cfg.pop('admin_password'))
    CONFIG.write_text(json.dumps(cfg, indent=2), encoding='utf-8')
    # Le fichier de récupération existant reste disponible jusqu'au changement
    # volontaire du mot de passe depuis l'interface d'administration.
app.secret_key = cfg['flask_secret']
# Jeton interne : l'interface le récupère toute seule une fois connectée (aucune saisie).
if not cfg.get('excel_api_token'):
    cfg['excel_api_token'] = secrets.token_urlsafe(32)
    CONFIG.write_text(json.dumps(cfg, indent=2), encoding='utf-8')
EXCEL_API_TOKEN = cfg['excel_api_token']
cfg.setdefault('public_base_url', '')
ADMIN_HASH = cfg.get('admin_password_hash')  # vide tant que le mot de passe n'est pas créé (premier lancement)
MAIL_SERVICE = 'signature-devis-smtp'
MAIL_CONFIG_DEFAULTS = {'smtp_host': 'smtp.gmail.com', 'smtp_port': 587, 'smtp_user': '', 'notify_email': '', 'mail_enabled': False}
for k, v in MAIL_CONFIG_DEFAULTS.items():
    cfg.setdefault(k, v)

def _cle(s):
    import unicodedata
    s = unicodedata.normalize('NFD', str(s or ''))
    s = ''.join(ch for ch in s if unicodedata.category(ch) != 'Mn')
    return re.sub(r'[^a-z0-9]+', ' ', s.lower()).strip()


def email_client(c, nom):
    """E-mail du client déjà enregistré dans SAR Gestion Artisan (nom identique, ou unique et proche). '' sinon."""
    k = _cle(nom)
    if not k:
        return ''
    try:
        st = c.execute('SELECT payload FROM gestion_state WHERE id=1').fetchone()
        cls = ((json.loads(st['payload']).get('db') or {}).get('clients') or []) if st else []
    except Exception:
        return ''
    cls = [x for x in cls if isinstance(x, dict) and str(x.get('email') or '').strip()]
    for x in cls:
        if _cle(x.get('name')) == k:
            return str(x['email']).strip()
    part = [x for x in cls if len(k) >= 5 and len(_cle(x.get('name'))) >= 5 and (k in _cle(x.get('name')) or _cle(x.get('name')) in k)]
    return str(part[0]['email']).strip() if len(part) == 1 else ''



def send_notice(subject, body):
    if not cfg.get('mail_enabled') or not cfg.get('smtp_user') or not cfg.get('notify_email'):
        return False, 'Notifications e-mail non configurées.'
    password = keyring.get_password(MAIL_SERVICE, cfg['smtp_user'])
    if not password:
        return False, 'Mot de passe SMTP absent du coffre sécurisé Windows.'
    msg = EmailMessage()
    msg['Subject'] = subject
    msg['From'] = cfg['smtp_user']
    msg['To'] = cfg['notify_email']
    msg.set_content(body)
    try:
        context = ssl.create_default_context()
        with smtplib.SMTP(cfg.get('smtp_host', 'smtp.gmail.com'), int(cfg.get('smtp_port', 587)), timeout=20) as server:
            server.ehlo(); server.starttls(context=context); server.ehlo()
            server.login(cfg['smtp_user'], password)
            server.send_message(msg)
        return True, 'E-mail envoyé.'
    except Exception as exc:
        return False, str(exc)[:240]



def send_action_notice(subject, intro, button_label, link, plain_body, outro, review_url=None):
    """Envoie une notification HTML avec un bouton d'action cliquable."""
    if not cfg.get('mail_enabled') or not cfg.get('smtp_user') or not cfg.get('notify_email'):
        return False, 'Notifications e-mail non configurées.'
    password = keyring.get_password(MAIL_SERVICE, cfg['smtp_user'])
    if not password:
        return False, 'Mot de passe SMTP absent du coffre sécurisé Windows.'

    safe_intro = '<br><br>'.join(html_lib.escape(part) for part in intro.split('\n\n'))
    safe_outro = '<br><br>'.join(html_lib.escape(part) for part in outro.split('\n\n'))
    safe_button = html_lib.escape(button_label)
    safe_link = html_lib.escape(link, quote=True)
    safe_review_url = html_lib.escape(review_url, quote=True) if review_url else None
    review_html = (
        '<p style="font-size:15px;line-height:1.6;">'
        "Si vous êtes satisfait du travail effectué, n'hésitez pas à nous laisser un "
        f'<a href="{safe_review_url}" style="color:#1769d2;text-decoration:underline;">avis Google</a> !'
        '</p>'
        '<p style="font-size:15px;line-height:1.6;">'
        "Cela m'aide énormément et me permet de continuer à améliorer mes services."
        '</p>'
    ) if safe_review_url else ''
    msg = EmailMessage()
    msg['Subject'] = subject
    msg['From'] = cfg['smtp_user']
    msg['To'] = cfg['notify_email']
    msg.set_content(plain_body)
    msg.add_alternative(f"""\
<!doctype html>
<html lang="fr">
  <body style="margin:0;padding:24px;font-family:Arial,Helvetica,sans-serif;color:#202124;">
    <p style="font-size:16px;line-height:1.6;">Bonjour,<br><br>{safe_intro}</p>
    <p style="margin:28px 0;">
      <a href="{safe_link}" style="display:inline-block;background-color:#1769d2;color:#ffffff;text-decoration:none;font-weight:bold;font-size:15px;padding:14px 22px;border-radius:6px;">
        {safe_button}
      </a>
    </p>
    {review_html}
    <p style="font-size:15px;line-height:1.6;">{safe_outro}</p>
  </body>
</html>
""", subtype='html')

    try:
        context = ssl.create_default_context()
        with smtplib.SMTP(cfg.get('smtp_host', 'smtp.gmail.com'), int(cfg.get('smtp_port', 587)), timeout=20) as server:
            server.ehlo(); server.starttls(context=context); server.ehlo()
            server.login(cfg['smtp_user'], password)
            server.send_message(msg)
        return True, 'E-mail envoyé.'
    except Exception as exc:
        return False, str(exc)[:240]


@app.context_processor
def inject_csrf():
    if '_csrf' not in session:
        session['_csrf'] = secrets.token_urlsafe(32)
    return {'csrf_token': session['_csrf']}

@app.before_request
def protect_post_requests():
    if request.method == 'POST' and (request.path == '/api/excel-upload' or (request.path.startswith('/api/gestion/document/') and (request.path.endswith('/manual-status') or request.path.endswith('/non-validated') or request.path.endswith('/supprimer')))):
        return
    if request.method == 'POST':
        supplied = request.form.get('_csrf', '')
        expected = session.get('_csrf', '')
        if not expected or not secrets.compare_digest(supplied, expected):
            abort(400, description='Formulaire expiré ou jeton de sécurité invalide. Recharge la page et réessaie.')

def db():
    c = sqlite3.connect(DB)
    c.row_factory = sqlite3.Row
    return c

with db() as c:
    c.execute('''CREATE TABLE IF NOT EXISTS quotes (
        id INTEGER PRIMARY KEY AUTOINCREMENT, token TEXT UNIQUE NOT NULL,
        filename TEXT NOT NULL, stored_name TEXT NOT NULL, created_at TEXT NOT NULL,
        status TEXT NOT NULL DEFAULT 'envoye', opened_at TEXT, signed_at TEXT,
        signer_name TEXT, original_sha256 TEXT, signed_name TEXT
    )''')
    c.execute('''CREATE TABLE IF NOT EXISTS events (
        id INTEGER PRIMARY KEY AUTOINCREMENT, quote_id INTEGER NOT NULL,
        event TEXT NOT NULL, at TEXT NOT NULL, user_agent TEXT
    )''')
    c.execute('''CREATE TABLE IF NOT EXISTS invoices (
        id INTEGER PRIMARY KEY AUTOINCREMENT, token TEXT UNIQUE NOT NULL,
        filename TEXT NOT NULL, stored_name TEXT NOT NULL, created_at TEXT NOT NULL,
        status TEXT NOT NULL DEFAULT 'en_attente', opened_at TEXT, paid_at TEXT,
        amount TEXT, invoice_number TEXT, original_sha256 TEXT
    )''')
    c.execute('''CREATE TABLE IF NOT EXISTS invoice_events (
        id INTEGER PRIMARY KEY AUTOINCREMENT, invoice_id INTEGER NOT NULL,
        event TEXT NOT NULL, at TEXT NOT NULL, user_agent TEXT
    )''')

    # Ajout non destructif des coordonnées client pour les imports Excel.
    for table in ('quotes', 'invoices'):
        existing = {row['name'] for row in c.execute(f'PRAGMA table_info({table})').fetchall()}
        for column in ('client_name', 'client_address', 'client_postal_city', 'document_lines', 'manual_acceptance_method', 'manual_acceptance_note', 'manually_accepted_at'):
            if column not in existing:
                c.execute(f'ALTER TABLE {table} ADD COLUMN {column} TEXT')
    # Déclaration de règlement faite par le client (à vérifier par l'administrateur).
    existing_inv = {row['name'] for row in c.execute('PRAGMA table_info(invoices)').fetchall()}
    for column in ('payment_declared_at', 'payment_declared_method', 'payment_declared_date'):
        if column not in existing_inv:
            c.execute(f'ALTER TABLE invoices ADD COLUMN {column} TEXT')
    # Données SAR Gestion Artisan centralisées sur le PC (clients, chantiers, recettes, dépenses).
    c.execute('''CREATE TABLE IF NOT EXISTS gestion_state (
        id INTEGER PRIMARY KEY CHECK (id = 1),
        payload TEXT NOT NULL,
        updated_at TEXT NOT NULL
    )''')

def now(): return datetime.now(timezone.utc).isoformat(timespec='seconds')
def sha256(path):
    h=hashlib.sha256()
    with open(path,'rb') as f:
        for chunk in iter(lambda:f.read(1024*1024),b''): h.update(chunk)
    return h.hexdigest()
def log_event(qid, event):
    with db() as c:
        c.execute('INSERT INTO events(quote_id,event,at,user_agent) VALUES(?,?,?,?)',
                  (qid,event,now(),request.headers.get('User-Agent','')[:300]))
def log_invoice_event(iid, event):
    with db() as c:
        c.execute('INSERT INTO invoice_events(invoice_id,event,at,user_agent) VALUES(?,?,?,?)',
                  (iid,event,now(),request.headers.get('User-Agent','')[:300]))


def remove_document_file(folder, stored_name):
    """Supprime uniquement un fichier situé directement dans le dossier prévu."""
    if not stored_name:
        return
    candidate = (folder / Path(stored_name).name).resolve()
    if candidate.parent == folder.resolve() and candidate.is_file():
        candidate.unlink(missing_ok=True)

def clean_pdf_filename(value, fallback='document.pdf'):
    name = secure_filename((value or '').strip())
    if not name:
        name = fallback
    if not name.lower().endswith('.pdf'):
        name += '.pdf'
    return name[:180]

def public_url(endpoint, **values):
    base=(cfg.get('public_base_url') or request.host_url).rstrip('/')
    return base + url_for(endpoint, **values)
def admin_required(fn):
    @wraps(fn)
    def wrapper(*a, **kw):
        if not session.get('admin'): return redirect(url_for('login', next=request.full_path if request.query_string else request.path))
        return fn(*a, **kw)
    return wrapper

@app.route('/login', methods=['GET','POST'])
def login():
    global ADMIN_HASH
    ip = request.remote_addr or 'inconnu'
    if not ADMIN_HASH:   # premier lancement : le client choisit son mot de passe
        if request.method == 'POST':
            pw1 = request.form.get('password', ''); pw2 = request.form.get('password2', '')
            if len(pw1) < 8:
                flash('Le mot de passe doit contenir au moins 8 caractères.')
            elif pw1 != pw2:
                flash('Les deux mots de passe ne sont pas identiques.')
            else:
                ADMIN_HASH = generate_password_hash(pw1)
                cfg['admin_password_hash'] = ADMIN_HASH
                CONFIG.write_text(json.dumps(cfg, indent=2), encoding='utf-8')
                session.clear(); session['admin'] = True
                return redirect('/gestion')
        return render_template('login.html', premier=True)
    if request.method == 'POST':
        locked_until = LOGIN_FAILURES.get(ip, (0, 0))[0]
        if time.time() < locked_until:
            flash('Trop de tentatives. Attends quelques minutes avant de réessayer.')
            return render_template('login.html'), 429
        if check_password_hash(ADMIN_HASH, request.form.get('password','')):
            LOGIN_FAILURES.pop(ip, None)
            session.clear()
            session['admin']=True
            target = request.args.get('next', '')
            parsed = urlsplit(target)
            if target.startswith('/') and not target.startswith('//') and not parsed.netloc:
                return redirect(target)
            return redirect('/gestion')
        count = LOGIN_FAILURES.get(ip, (0, 0))[1] + 1
        LOGIN_FAILURES[ip] = (time.time() + LOGIN_LOCK_SECONDS if count >= 5 else 0, count)
        flash('Mot de passe incorrect.')
    return render_template('login.html')

@app.route('/mot-de-passe', methods=['GET','POST'])
@admin_required
def change_password():
    global cfg, ADMIN_HASH
    if request.method == 'POST':
        current = request.form.get('current_password', '')
        new = request.form.get('new_password', '')
        confirm = request.form.get('confirm_password', '')
        if not check_password_hash(ADMIN_HASH, current):
            flash('Le mot de passe actuel est incorrect.')
        elif len(new) < 8:
            flash('Le nouveau mot de passe doit contenir au moins 8 caractères.')
        elif new != confirm:
            flash('La confirmation ne correspond pas au nouveau mot de passe.')
        elif new == current:
            flash('Choisis un mot de passe différent de l’ancien.')
        else:
            ADMIN_HASH = generate_password_hash(new)
            cfg.pop('admin_password', None)
            cfg['admin_password_hash'] = ADMIN_HASH
            CONFIG.write_text(json.dumps(cfg, indent=2), encoding='utf-8')
            (DATA / 'MOT_DE_PASSE_ADMIN.txt').unlink(missing_ok=True)
            flash('Mot de passe modifié avec succès.')
            return redirect(url_for('change_password'))
    return render_template('change_password.html')

@app.route('/notifications', methods=['GET','POST'])
@admin_required
def notifications():
    if request.method == 'POST':
        action = request.form.get('action', 'save')
        cfg['smtp_host'] = request.form.get('smtp_host', 'smtp.gmail.com').strip() or 'smtp.gmail.com'
        try: cfg['smtp_port'] = int(request.form.get('smtp_port', '587'))
        except ValueError: cfg['smtp_port'] = 587
        cfg['smtp_user'] = request.form.get('smtp_user', '').strip()
        cfg['notify_email'] = request.form.get('notify_email', '').strip()
        cfg['mail_enabled'] = request.form.get('mail_enabled') == 'yes'
        password = request.form.get('smtp_password', '')
        if password and cfg['smtp_user']:
            keyring.set_password(MAIL_SERVICE, cfg['smtp_user'], password)
        CONFIG.write_text(json.dumps(cfg, indent=2), encoding='utf-8')
        if action == 'test':
            ok, detail = send_notice('Test notifications - Signature des devis', 'Le test des notifications e-mail fonctionne. Tu recevras ici les alertes d’ouverture et de signature.')
            flash('E-mail de test envoyé. Vérifie ta boîte de réception.' if ok else 'Échec de l’envoi : ' + detail)
        else:
            flash('Paramètres e-mail enregistrés.')
        return redirect(url_for('notifications'))
    return render_template('notifications.html', cfg=cfg, has_mail_password=bool(keyring.get_password(MAIL_SERVICE, cfg.get('smtp_user','')) if cfg.get('smtp_user') else False))

@app.route('/logout')
def logout():
    session.clear(); return redirect(url_for('login'))

@app.route('/gestion')
@admin_required
def gestion_app():
    # Interface de gestion servie par le même serveur que la signature.
    return redirect('/gestion2')

@app.route('/api/gestion/state', methods=['GET', 'PUT'])
@admin_required
def gestion_state_api():
    # API privée : session administrateur requise. Les données restent dans SQLite sur le PC.
    if request.method == 'GET':
        with db() as c:
            row = c.execute('SELECT payload, updated_at FROM gestion_state WHERE id=1').fetchone()
        if not row:
            return {'initialized': False, 'state': None, 'updated_at': None}
        try:
            payload = json.loads(row['payload'])
        except Exception:
            return {'error': 'La base de données de gestion contient un état illisible.'}, 500
        return {'initialized': True, 'state': payload, 'updated_at': row['updated_at']}

    payload = request.get_json(silent=True)
    if not isinstance(payload, dict) or not isinstance(payload.get('db'), dict):
        return {'error': 'Données de gestion invalides.'}, 400
    managed = payload['db']
    for key in ('clients', 'jobs', 'income', 'expenses'):
        if not isinstance(managed.get(key), list):
            return {'error': f'Le champ {key} doit être une liste.'}, 400
    if len(request.get_data()) > 55 * 1024 * 1024:
        return {'error': 'Sauvegarde trop volumineuse (limite 55 Mo).'}, 413
    serialized = json.dumps(payload, ensure_ascii=False, separators=(',', ':'))
    updated = now()
    with db() as c:
        c.execute('''INSERT INTO gestion_state(id,payload,updated_at) VALUES(1,?,?)
                     ON CONFLICT(id) DO UPDATE SET payload=excluded.payload, updated_at=excluded.updated_at''',
                  (serialized, updated))
    return {'ok': True, 'updated_at': updated}


@app.route('/')
@admin_required
def index():
    return redirect('/gestion')

@app.route('/devis/<int:qid>')
@admin_required
def detail(qid):
    with db() as c:
        q=c.execute('SELECT * FROM quotes WHERE id=?',(qid,)).fetchone()
        events=c.execute('SELECT * FROM events WHERE quote_id=? ORDER BY id',(qid,)).fetchall()
    if not q: abort(404)
    return render_template('detail.html', q=q, events=events, link=request.host_url.rstrip('/')+url_for('client',token=q['token']))

@app.route('/devis/<int:qid>/modifier', methods=['GET','POST'])
@admin_required
def edit_quote(qid):
    with db() as c:
        q = c.execute('SELECT * FROM quotes WHERE id=?', (qid,)).fetchone()
    if not q:
        abort(404)
    if request.method == 'POST':
        filename = clean_pdf_filename(request.form.get('filename'), q['filename'])
        with db() as c:
            c.execute('UPDATE quotes SET filename=? WHERE id=?', (filename, qid))
        flash('Nom du devis modifié. Le contenu du PDF original n’a pas été modifié.')
        return redirect(url_for('index'))
    return render_template('edit_document.html', kind='devis', document=q, back_url=url_for('index'))

@app.route('/devis/<int:qid>/supprimer', methods=['POST'])
@admin_required
def delete_quote(qid):
    with db() as c:
        q = c.execute('SELECT * FROM quotes WHERE id=?', (qid,)).fetchone()
        if not q:
            abort(404)
        c.execute('DELETE FROM events WHERE quote_id=?', (qid,))
        c.execute('DELETE FROM quotes WHERE id=?', (qid,))
    remove_document_file(UPLOADS, q['stored_name'])
    remove_document_file(SIGNED, q['signed_name'])
    flash('Devis supprimé, avec son historique et ses PDF associés.')
    return redirect(url_for('index'))

@app.route('/pdf/<token>')
def client_pdf(token):
    with db() as c: q=c.execute('SELECT * FROM quotes WHERE token=?',(token,)).fetchone()
    if not q: abort(404)
    return send_file(UPLOADS/q['stored_name'], mimetype='application/pdf', as_attachment=False, download_name=q['filename'])

@app.route('/telecharger-devis/<token>')
def download_client_quote(token):
    with db() as c: q=c.execute('SELECT * FROM quotes WHERE token=?',(token,)).fetchone()
    if not q: abort(404)
    return send_file(UPLOADS/q['stored_name'], mimetype='application/pdf', as_attachment=True, download_name=q['filename'])

@app.route('/signer/<token>', methods=['GET','POST'])
def client(token):
    with db() as c: q=c.execute('SELECT * FROM quotes WHERE token=?',(token,)).fetchone()
    if not q: abort(404)
    if q['status']=='signe': return render_template('signed.html', q=q)
    if request.method=='GET' and not q['opened_at'] and not session.get('admin'):
        with db() as c: c.execute("UPDATE quotes SET opened_at=? WHERE id=?",(now(),q['id']))
        log_event(q['id'],'devis ouvert')
        ok, detail = send_notice('Devis ouvert : ' + q['filename'], 'Le lien de signature du devis « ' + q['filename'] + ' » vient d’être consulté.\n\nAttention : les aperçus automatiques peuvent parfois déclencher cette alerte.')
        if not ok and cfg.get('mail_enabled'):
            log_event(q['id'], 'notification ouverture non envoyée : ' + detail)
    if request.method=='POST':
        name=request.form.get('name','').strip()
        accepted=request.form.get('accepted')=='yes'
        data=request.form.get('signature','')
        if not name or not accepted or not data.startswith('data:image/png;base64,'):
            flash('Merci de renseigner ton nom, cocher l’accord et signer dans le cadre.')
            return render_template('client.html', q=q)
        try:
            raw=base64.b64decode(data.split(',',1)[1], validate=True)
            if len(raw)>2_000_000: raise ValueError()
            sig=ImageReader(io.BytesIO(raw))
        except Exception:
            flash('Signature illisible. Recommence.'); return render_template('client.html', q=q)
        original=UPLOADS/q['stored_name']
        packet=io.BytesIO(); c=canvas.Canvas(packet,pagesize=A4)
        c.setFont('Helvetica-Bold',16); c.drawString(48,790,'ACCORD ET SIGNATURE DU CLIENT')
        c.setFont('Helvetica',10)
        c.drawString(48,755,'Document : '+q['filename'][:90])
        c.drawString(48,735,'Nom du signataire : '+name[:100])
        c.drawString(48,715,'Mention : Bon pour accord')
        c.drawString(48,695,'Date et heure UTC : '+now())
        c.drawString(48,655,'Signature :')
        c.drawImage(sig,48,520,width=250,height=110,preserveAspectRatio=True,anchor='sw',mask='auto')
        c.setFont('Helvetica',8)
        c.drawString(48,480,'Empreinte SHA-256 du devis original :')
        c.drawString(48,465,q['original_sha256'] or '')
        c.drawString(48,435,'Cette page consigne une acceptation manuscrite recueillie par cette application.')
        c.save(); packet.seek(0)
        try:
            reader=PdfReader(str(original)); writer=PdfWriter()
            for page in reader.pages: writer.add_page(page)
            extra=PdfReader(packet)
            writer.add_page(extra.pages[0])
            writer.add_metadata({'/Title':'Devis signé - '+q['filename'], '/Subject':'Acceptation recueillie via application locale'})
            out=SIGNED/(q['token']+'.pdf')
            with open(out,'wb') as fp: writer.write(fp)
        except Exception:
            flash('Impossible de produire le PDF signé. Contacte l’administrateur.'); return render_template('client.html',q=q)
        with db() as c:
            c.execute("UPDATE quotes SET status='signe',signed_at=?,signer_name=?,signed_name=? WHERE id=?",
                      (now(),name,out.name,q['id']))
        log_event(q['id'],'devis signé')
        ok, detail = send_notice('Devis signé : ' + q['filename'], 'Le devis « ' + q['filename'] + ' » vient d’être signé par ' + name + '.\n\nConnecte-toi à ton espace administrateur pour télécharger le PDF signé.')
        if not ok and cfg.get('mail_enabled'):
            log_event(q['id'], 'notification signature non envoyée : ' + detail)
        return render_template('signed.html',q={'filename':q['filename']})
    return render_template('client.html', q=q)

@app.route('/telecharger/<int:qid>')
@admin_required
def download_signed(qid):
    with db() as c: q=c.execute('SELECT * FROM quotes WHERE id=?',(qid,)).fetchone()
    if not q or not q['signed_name']: abort(404)
    return send_file(SIGNED/q['signed_name'],as_attachment=True,download_name='Signe_'+q['filename'])

def decode_client_header(header_name):
    """Décode un champ client UTF-8 transmis en Base64 par le module VBA."""
    encoded = request.headers.get(header_name, '').strip()
    if not encoded:
        return ''
    try:
        value = base64.b64decode(encoded, validate=True).decode('utf-8').strip()
    except (ValueError, UnicodeDecodeError):
        raise ValueError('Coordonnées client invalides dans la requête Excel.')
    return value[:250]



@app.route('/api/gestion/clients', methods=['GET', 'OPTIONS'])
def gestion_clients_api():
    """Expose uniquement les coordonnées clients des devis/factures, protégées par le jeton Excel."""
    if request.method == 'OPTIONS':
        response = app.make_response(('', 204))
        response.headers['Access-Control-Allow-Origin'] = '*'
        response.headers['Access-Control-Allow-Methods'] = 'GET, OPTIONS'
        response.headers['Access-Control-Allow-Headers'] = 'X-Excel-Token'
        response.headers['Access-Control-Max-Age'] = '600'
        return response

    supplied = request.headers.get('X-Excel-Token', '')
    if not supplied or not secrets.compare_digest(supplied, EXCEL_API_TOKEN):
        response = app.make_response(({'error': 'Jeton Excel invalide.'}, 401))
        response.headers['Access-Control-Allow-Origin'] = '*'
        response.headers['Access-Control-Allow-Headers'] = 'X-Excel-Token'
        return response

    with db() as c:
        quote_rows = c.execute("""
            SELECT id, client_name, client_address, client_postal_city, created_at, 'devis' AS source
            FROM quotes
            WHERE COALESCE(TRIM(client_name), '') <> ''
            ORDER BY created_at DESC
        """).fetchall()
        invoice_rows = c.execute("""
            SELECT id, client_name, client_address, client_postal_city, created_at, 'facture' AS source
            FROM invoices
            WHERE COALESCE(TRIM(client_name), '') <> ''
            ORDER BY created_at DESC
        """).fetchall()

    # Regroupe les documents d'un même client, en conservant les coordonnées les plus récentes.
    merged = {}
    for row in sorted(list(quote_rows) + list(invoice_rows),
                      key=lambda x: x['created_at'] or '', reverse=True):
        name = (row['client_name'] or '').strip()
        address = (row['client_address'] or '').strip()
        postal_city = (row['client_postal_city'] or '').strip()
        key = (name.casefold(), address.casefold(), postal_city.casefold())
        if key not in merged:
            merged[key] = {
                'name': name,
                'address': address,
                'postal_city': postal_city,
                'last_document_at': row['created_at'],
                'sources': [row['source']],
                'document_ids': [row['id']]
            }
        else:
            merged[key]['sources'].append(row['source'])
            merged[key]['document_ids'].append(row['id'])

    response = app.make_response(({
        'ok': True,
        'clients': list(merged.values()),
        'documents_count': len(quote_rows) + len(invoice_rows)
    }, 200))
    response.headers['Access-Control-Allow-Origin'] = '*'
    response.headers['Access-Control-Allow-Headers'] = 'X-Excel-Token'
    response.headers['Cache-Control'] = 'no-store'
    return response

def decode_document_lines_header():
    """Décode et valide les lignes des prestations transmises par Excel."""
    encoded = request.headers.get('X-Document-Lines-B64', '').strip()
    if not encoded:
        return []
    try:
        raw = base64.b64decode(encoded, validate=True).decode('utf-8')
        value = json.loads(raw)
    except (ValueError, UnicodeDecodeError, json.JSONDecodeError):
        raise ValueError('Les lignes du document transmises par Excel sont invalides.')
    if not isinstance(value, list) or len(value) > 40:
        raise ValueError('Le document doit contenir au maximum 40 lignes de prestations.')
    cleaned = []
    for item in value:
        if not isinstance(item, dict):
            raise ValueError('Format de ligne de prestation invalide.')
        description = str(item.get('description', '')).strip()[:1000]
        if not description:
            continue
        def number(key):
            try:
                n = Decimal(str(item.get(key, '0')).replace(',', '.'))
                if not n.is_finite() or n < 0:
                    raise InvalidOperation()
                return str(n.quantize(Decimal('0.01')))
            except (InvalidOperation, ValueError):
                raise ValueError('Un prix ou une quantité de prestation est invalide.')
        cleaned.append({
            'reference': str(item.get('reference', '')).strip()[:80],
            'description': description,
            'unit_price': number('unit_price'),
            'quantity': number('quantity'),
            'total': number('total')
        })
    return cleaned


@app.route('/api/gestion/documents', methods=['GET', 'OPTIONS'])
def gestion_documents_api():
    """Expose les devis signés et factures avec leurs lignes, protégé par le jeton Excel."""
    if request.method == 'OPTIONS':
        response = app.make_response(('', 204))
        response.headers['Access-Control-Allow-Origin'] = '*'
        response.headers['Access-Control-Allow-Methods'] = 'GET, OPTIONS'
        response.headers['Access-Control-Allow-Headers'] = 'X-Excel-Token'
        response.headers['Access-Control-Max-Age'] = '600'
        return response

    supplied = request.headers.get('X-Excel-Token', '')
    if not supplied or not secrets.compare_digest(supplied, EXCEL_API_TOKEN):
        response = app.make_response(({'error': 'Jeton Excel invalide.'}, 401))
        response.headers['Access-Control-Allow-Origin'] = '*'
        response.headers['Access-Control-Allow-Headers'] = 'X-Excel-Token'
        return response

    with db() as c:
        quotes = c.execute("""
            SELECT id, filename, client_name, client_address, client_postal_city,
                   created_at, signed_at, signer_name, status, document_lines,
                   manual_acceptance_method, manual_acceptance_note, manually_accepted_at
            FROM quotes WHERE status IN ('signe','accepte_manuellement') ORDER BY COALESCE(manually_accepted_at, signed_at) DESC, id DESC
        """).fetchall()
        pending_quotes = c.execute("""
            SELECT id, filename, client_name, client_address, client_postal_city,
                   created_at, signed_at, signer_name, status, document_lines,
                   manual_acceptance_method, manual_acceptance_note, manually_accepted_at
            FROM quotes WHERE status IS NULL OR status NOT IN ('signe','accepte_manuellement','non_valide')
            ORDER BY created_at DESC, id DESC
        """).fetchall()
        invoices = c.execute("""
            SELECT id, filename, invoice_number, amount, client_name, client_address,
                   client_postal_city, created_at, document_lines, status, paid_at
            FROM invoices ORDER BY created_at DESC, id DESC
        """).fetchall()

    def pack(row, kind):
        try:
            lines = json.loads(row['document_lines'] or '[]')
            if not isinstance(lines, list):
                lines = []
        except (ValueError, TypeError):
            lines = []
        return {
            'id': row['id'],
            'type': kind,
            'filename': row['filename'],
            'number': (row['invoice_number'] if kind == 'facture' else ''),
            'client_name': row['client_name'] or '',
            'client_address': row['client_address'] or '',
            'client_postal_city': row['client_postal_city'] or '',
            'created_at': row['created_at'] or '',
            'signed_at': (row['signed_at'] or '') if kind == 'devis' else '',
            'signer_name': (row['signer_name'] or '') if kind == 'devis' else '',
            'manual_acceptance_method': (row['manual_acceptance_method'] or '') if kind == 'devis' else '',
            'manual_acceptance_note': (row['manual_acceptance_note'] or '') if kind == 'devis' else '',
            'manually_accepted_at': (row['manually_accepted_at'] or '') if kind == 'devis' else '',
            'amount': (row['amount'] or '') if kind == 'facture' else '',
            'status': row['status'] or '',
            'paid_at': (row['paid_at'] or '') if kind == 'facture' else '',
            'lines': lines
        }

    response = app.make_response(({
        'ok': True,
        'signed_quotes': [pack(r, 'devis') for r in quotes],
        'pending_quotes': [pack(r, 'devis') for r in pending_quotes],
        'invoices': [pack(r, 'facture') for r in invoices]
    }, 200))
    response.headers['Access-Control-Allow-Origin'] = '*'
    response.headers['Access-Control-Allow-Headers'] = 'X-Excel-Token'
    response.headers['Cache-Control'] = 'no-store'
    return response




@app.route('/api/gestion/document/<kind>/<int:doc_id>/manual-status', methods=['POST', 'OPTIONS'])
def gestion_document_manual_status_api(kind, doc_id):
    """Enregistre un accord verbal/email ou un paiement déclaré manuellement par l'artisan."""
    if request.method == 'OPTIONS':
        response = app.make_response(('', 204))
        response.headers['Access-Control-Allow-Origin'] = '*'
        response.headers['Access-Control-Allow-Methods'] = 'POST, OPTIONS'
        response.headers['Access-Control-Allow-Headers'] = 'X-Excel-Token, Content-Type'
        return response
    supplied = request.headers.get('X-Excel-Token', '')
    if not supplied or not secrets.compare_digest(supplied, EXCEL_API_TOKEN):
        response = app.make_response(({'error': 'Jeton Excel invalide.'}, 401))
        response.headers['Access-Control-Allow-Origin'] = '*'
        response.headers['Access-Control-Allow-Headers'] = 'X-Excel-Token, Content-Type'
        return response
    payload = request.get_json(silent=True) or {}
    method = str(payload.get('method') or '').strip()[:40]
    note = str(payload.get('note') or '').strip()[:1000]
    timestamp = now()
    try:
        with db() as c:
            if kind == 'devis':
                row = c.execute('SELECT id, status FROM quotes WHERE id=?', (doc_id,)).fetchone()
                if not row:
                    return {'ok': False, 'error': 'Devis introuvable.'}, 404
                if row['status'] == 'signe':
                    return {'ok': False, 'error': 'Ce devis est déjà signé électroniquement.'}, 409
                c.execute("UPDATE quotes SET status='accepte_manuellement', manual_acceptance_method=?, manual_acceptance_note=?, manually_accepted_at=? WHERE id=?",
                          (method or 'Accord client', note, timestamp, doc_id))
                c.execute("INSERT INTO events (quote_id,event,at,user_agent) VALUES (?,?,?,?)",
                          (doc_id, 'accepte_manuellement', timestamp, request.headers.get('User-Agent','')[:250]))
            elif kind == 'facture':
                row = c.execute('SELECT id, status, paid_at FROM invoices WHERE id=?', (doc_id,)).fetchone()
                if not row:
                    return {'ok': False, 'error': 'Facture introuvable.'}, 404
                if row['paid_at'] or row['status'] == 'payee':
                    return {'ok': False, 'error': 'Cette facture est déjà marquée comme payée.'}, 409
                c.execute("UPDATE invoices SET status='payee', paid_at=? WHERE id=?", (timestamp, doc_id))
                c.execute("INSERT INTO invoice_events (invoice_id,event,at,user_agent) VALUES (?,?,?,?)",
                          (doc_id, 'paiement_enregistre_manuellement' + ((' - '+method) if method else ''), timestamp, request.headers.get('User-Agent','')[:250]))
            else:
                return {'ok': False, 'error': 'Type de document inconnu.'}, 400
        response = app.make_response(({'ok': True, 'status': 'accepte_manuellement' if kind == 'devis' else 'payee', 'updated_at': timestamp}, 200))
    except sqlite3.Error as exc:
        response = app.make_response(({'ok': False, 'error': 'Erreur de base de données : ' + str(exc)}, 500))
    response.headers['Access-Control-Allow-Origin'] = '*'
    response.headers['Access-Control-Allow-Headers'] = 'X-Excel-Token, Content-Type'
    response.headers['Cache-Control'] = 'no-store'
    return response


@app.route('/api/gestion/document/devis/<int:doc_id>/non-validated', methods=['POST', 'OPTIONS'])
def gestion_quote_non_validated_api(doc_id):
    """Marque un devis comme non validé sans supprimer son PDF ni son historique."""
    if request.method == 'OPTIONS':
        response = app.make_response(('', 204))
        response.headers['Access-Control-Allow-Origin'] = '*'
        response.headers['Access-Control-Allow-Methods'] = 'POST, OPTIONS'
        response.headers['Access-Control-Allow-Headers'] = 'X-Excel-Token, Content-Type'
        return response
    supplied = request.headers.get('X-Excel-Token', '')
    if not supplied or not secrets.compare_digest(supplied, EXCEL_API_TOKEN):
        response = app.make_response(({'error': 'Jeton Excel invalide.'}, 401))
        response.headers['Access-Control-Allow-Origin'] = '*'
        response.headers['Access-Control-Allow-Headers'] = 'X-Excel-Token, Content-Type'
        return response
    payload = request.get_json(silent=True) or {}
    note = str(payload.get('note') or '').strip()[:1000]
    timestamp = now()
    try:
        with db() as c:
            row = c.execute('SELECT id, status FROM quotes WHERE id=?', (doc_id,)).fetchone()
            if not row:
                return {'ok': False, 'error': 'Devis introuvable.'}, 404
            if row['status'] in ('signe', 'accepte_manuellement'):
                return {'ok': False, 'error': 'Ce devis est déjà accepté ; son statut ne peut pas être remplacé.'}, 409
            c.execute("UPDATE quotes SET status='non_valide' WHERE id=?", (doc_id,))
            c.execute("INSERT INTO events (quote_id,event,at,user_agent) VALUES (?,?,?,?)",
                      (doc_id, 'non_valide' + ((' - ' + note) if note else ''), timestamp, request.headers.get('User-Agent','')[:250]))
        response = app.make_response(({'ok': True, 'status': 'non_valide', 'updated_at': timestamp}, 200))
    except sqlite3.Error as exc:
        response = app.make_response(({'ok': False, 'error': 'Erreur de base de données : ' + str(exc)}, 500))
    response.headers['Access-Control-Allow-Origin'] = '*'
    response.headers['Access-Control-Allow-Headers'] = 'X-Excel-Token, Content-Type'
    response.headers['Cache-Control'] = 'no-store'
    return response



@app.route('/api/gestion/document/devis/<int:doc_id>/supprimer', methods=['POST', 'OPTIONS'])
def gestion_quote_delete_api(doc_id):
    """Supprime un devis non accepté, ses PDF et son historique, via le jeton Excel."""
    if request.method == 'OPTIONS':
        response = app.make_response(('', 204))
        response.headers['Access-Control-Allow-Origin'] = '*'
        response.headers['Access-Control-Allow-Methods'] = 'POST, OPTIONS'
        response.headers['Access-Control-Allow-Headers'] = 'X-Excel-Token, Content-Type'
        return response
    supplied = request.headers.get('X-Excel-Token', '')
    if not supplied or not secrets.compare_digest(supplied, EXCEL_API_TOKEN):
        response = app.make_response(({'ok': False, 'error': 'Jeton Excel invalide.'}, 401))
        response.headers['Access-Control-Allow-Origin'] = '*'
        response.headers['Access-Control-Allow-Headers'] = 'X-Excel-Token, Content-Type'
        return response
    try:
        with db() as c:
            row = c.execute('SELECT id, stored_name, signed_name, status FROM quotes WHERE id=?', (doc_id,)).fetchone()
            if not row:
                return {'ok': False, 'error': 'Devis introuvable.'}, 404
            if row['status'] in ('signe', 'accepte_manuellement'):
                return {'ok': False, 'error': 'Impossible de supprimer ici un devis déjà accepté.'}, 409
            c.execute('DELETE FROM events WHERE quote_id=?', (doc_id,))
            c.execute('DELETE FROM quotes WHERE id=?', (doc_id,))
        remove_document_file(UPLOADS, row['stored_name'])
        remove_document_file(SIGNED, row['signed_name'])
        response = app.make_response(({'ok': True, 'deleted': doc_id}, 200))
    except sqlite3.Error as exc:
        response = app.make_response(({'ok': False, 'error': 'Erreur de base de données : ' + str(exc)}, 500))
    response.headers['Access-Control-Allow-Origin'] = '*'
    response.headers['Access-Control-Allow-Headers'] = 'X-Excel-Token, Content-Type'
    response.headers['Cache-Control'] = 'no-store'
    return response

@app.route('/api/gestion/document/<kind>/<int:doc_id>/pdf', methods=['GET', 'OPTIONS'])
def gestion_document_pdf_api(kind, doc_id):
    """Retourne le PDF original d'un devis ou d'une facture, protégé par le jeton Excel."""
    if request.method == 'OPTIONS':
        response = app.make_response(('', 204))
        response.headers['Access-Control-Allow-Origin'] = '*'
        response.headers['Access-Control-Allow-Methods'] = 'GET, OPTIONS'
        response.headers['Access-Control-Allow-Headers'] = 'X-Excel-Token'
        return response
    supplied = request.headers.get('X-Excel-Token', '')
    if not supplied or not secrets.compare_digest(supplied, EXCEL_API_TOKEN):
        response = app.make_response(({'error': 'Jeton Excel invalide.'}, 401))
        response.headers['Access-Control-Allow-Origin'] = '*'
        response.headers['Access-Control-Allow-Headers'] = 'X-Excel-Token'
        return response
    if kind == 'devis':
        table = 'quotes'
    elif kind == 'facture':
        table = 'invoices'
    else:
        abort(404)
    with db() as c:
        row = c.execute(f'SELECT filename, stored_name FROM {table} WHERE id=?', (doc_id,)).fetchone()
    if not row:
        abort(404)
    filename = Path(row['stored_name']).name
    path = (UPLOADS / filename).resolve()
    if path.parent != UPLOADS.resolve() or not path.is_file():
        abort(404)
    response = send_file(path, mimetype='application/pdf', as_attachment=False, download_name=row['filename'])
    response.headers['Access-Control-Allow-Origin'] = '*'
    response.headers['Cache-Control'] = 'no-store'
    return response

@app.route('/factures')
@admin_required
def invoices_index():
    return redirect('/gestion')

@app.route('/facture/<int:iid>', methods=['GET','POST'])
@admin_required
def invoice_detail(iid):
    with db() as c:
        inv=c.execute('SELECT * FROM invoices WHERE id=?',(iid,)).fetchone()
        events=c.execute('SELECT * FROM invoice_events WHERE invoice_id=? ORDER BY id',(iid,)).fetchall()
    if not inv: abort(404)
    if request.method=='POST':
        with db() as c: c.execute("UPDATE invoices SET status='payee',paid_at=? WHERE id=?",(now(),iid))
        log_invoice_event(iid,'facture marquée comme payée manuellement')
        send_notice('Facture marquée payée : '+inv['filename'],
                    'La facture « '+inv['filename']+' » a été marquée comme payée dans ton espace administrateur.')
        flash('Facture marquée comme payée.')
        return redirect(url_for('invoice_detail',iid=iid))
    link=public_url('invoice_payment',token=inv['token'])
    return render_template('invoice_detail.html', inv=inv, events=events, link=link)

@app.route('/regler/<token>')
def invoice_payment(token):
    with db() as c: inv=c.execute('SELECT * FROM invoices WHERE token=?',(token,)).fetchone()
    if not inv: abort(404)
    if request.method=='GET' and not inv['opened_at'] and not session.get('admin'):
        with db() as c: c.execute('UPDATE invoices SET opened_at=? WHERE id=?',(now(),inv['id']))
        log_invoice_event(inv['id'],'page de règlement consultée')
        send_notice('Facture consultée : '+inv['filename'],
                    'Le lien de règlement de la facture « '+inv['filename']+' » vient d’être consulté.\nLes aperçus automatiques peuvent parfois déclencher cette alerte.')
    return render_template('invoice_payment.html', inv=inv, today=datetime.now().strftime('%Y-%m-%d'))

@app.route('/regler/<token>/declarer', methods=['POST'])
def invoice_declare_payment(token):
    """Le client indique qu'il a réglé : simple déclaration, la facture reste « non payée » tant que l'administrateur ne la valide pas."""
    with db() as c: inv=c.execute('SELECT * FROM invoices WHERE token=?',(token,)).fetchone()
    if not inv: abort(404)
    if inv['status']=='payee' or inv['paid_at'] or inv['payment_declared_at']:
        return redirect(url_for('invoice_payment',token=token))
    method=(request.form.get('mode') or '').strip()
    if method not in ('Virement','Chèque posté','Espèces'): method='Virement'
    d=(request.form.get('date') or '').strip()[:10]
    try: datetime.strptime(d,'%Y-%m-%d')
    except ValueError: d=''
    ts=now()
    with db() as c:
        c.execute('UPDATE invoices SET payment_declared_at=?, payment_declared_method=?, payment_declared_date=? WHERE id=?',(ts,method,d,inv['id']))
    log_invoice_event(inv['id'],'règlement déclaré par le client : '+method+((' le '+d) if d else ''))
    num=inv['invoice_number'] or inv['filename']
    send_notice('Règlement déclaré par le client : '+str(num),
                'Le client '+(inv['client_name'] or '')+' indique avoir réglé la facture '+str(num)
                +((' de '+str(inv['amount']).replace('.',',')+' €') if inv['amount'] else '')+'.\n'
                +'Mode : '+method+((' · date indiquée : '+d) if d else '')+'.\n\n'
                +'Ce n’est qu’une déclaration du client : vérifie la réception sur ton compte, puis marque la facture « Payée » dans SAR Gestion Artisan.')
    return redirect(url_for('invoice_payment',token=token))

@app.route('/facture/<int:iid>/modifier', methods=['GET','POST'])
@admin_required
def edit_invoice(iid):
    with db() as c:
        inv = c.execute('SELECT * FROM invoices WHERE id=?', (iid,)).fetchone()
    if not inv:
        abort(404)
    if request.method == 'POST':
        filename = clean_pdf_filename(request.form.get('filename'), inv['filename'])
        invoice_number = (request.form.get('invoice_number') or '').strip()[:80]
        amount_raw = (request.form.get('amount') or '').strip().replace(' ', '').replace(',', '.')
        amount = ''
        if amount_raw:
            try:
                amount_value = Decimal(amount_raw)
                if not amount_value.is_finite() or amount_value < 0:
                    raise InvalidOperation()
                amount = f'{amount_value:.2f}'
            except (InvalidOperation, ValueError):
                flash('Montant invalide. Saisis un montant positif, par exemple 125,50.')
                return render_template('edit_document.html', kind='facture', document=inv, back_url=url_for('invoices_index'))
        with db() as c:
            c.execute('UPDATE invoices SET filename=?, invoice_number=?, amount=? WHERE id=?',
                      (filename, invoice_number, amount, iid))
        flash('Informations de la facture modifiées. Le contenu du PDF original n’a pas été modifié.')
        return redirect(url_for('invoices_index'))
    return render_template('edit_document.html', kind='facture', document=inv, back_url=url_for('invoices_index'))

@app.route('/facture/<int:iid>/supprimer', methods=['POST'])
@admin_required
def delete_invoice(iid):
    with db() as c:
        inv = c.execute('SELECT * FROM invoices WHERE id=?', (iid,)).fetchone()
        if not inv:
            abort(404)
        c.execute('DELETE FROM invoice_events WHERE invoice_id=?', (iid,))
        c.execute('DELETE FROM invoices WHERE id=?', (iid,))
    remove_document_file(UPLOADS, inv['stored_name'])
    flash('Facture supprimée, avec son historique et son PDF associé.')
    return redirect(url_for('invoices_index'))

@app.route('/facture-pdf/<token>')
def invoice_pdf(token):
    with db() as c: inv=c.execute('SELECT * FROM invoices WHERE token=?',(token,)).fetchone()
    if not inv: abort(404)
    return send_file(UPLOADS/inv['stored_name'],mimetype='application/pdf',as_attachment=False,download_name=inv['filename'])

# URSSAF_AJOUT
import urssaf_api
# ---------- essai gratuit + licence ----------
import licence as _licence_mod
LIC = _licence_mod.Licence(DATA)
def _lic_recheck():
    try:
        if LIC.statut().get('recheck'):
            LIC.reverifier()
    except Exception:
        pass
import threading as _th
_th.Thread(target=_lic_recheck, daemon=True).start()

@app.before_request
def _licence_gate():
    if LIC.autorise():
        return None
    p = request.path
    libre = p.startswith('/static/') or p in ('/health', '/licence', '/licence/activer', '/login', '/logout', '/api/licence') \
        or (p == '/api/gestion/state' and request.method == 'GET')
    if libre:
        return None
    if p.startswith('/api/'):
        return jsonify({'ok': False, 'error': 'Essai terminé : entre ta clé de licence (menu Réglages, ou /licence).'}), 402
    return redirect('/licence')

@app.route('/licence')
def licence_page():
    return render_template('licence.html', st=LIC.statut(), achat=_licence_mod.URL_ACHAT, jours_essai=_licence_mod.TRIAL_DAYS)

@app.route('/licence/activer', methods=['POST'])
def licence_activer():
    r = LIC.activer(request.form.get('cle', ''))
    if r.get('ok'):
        flash('Licence activée. Merci !')
        return redirect('/gestion')
    flash(r.get('erreur') or 'Clé refusée.')
    return redirect('/licence')

@app.route('/api/licence')
@admin_required
def licence_api():
    r = jsonify(dict(LIC.statut(), achat=_licence_mod.URL_ACHAT)); r.headers['Cache-Control'] = 'no-store'; return r

urssaf_api.register(app, db, lambda: EXCEL_API_TOKEN, admin_required)
try:
    import documents_api
    documents_api.register(app, db, lambda: EXCEL_API_TOKEN, admin_required, dict(UPLOADS=UPLOADS, DATA=DATA, cfg=cfg, public_url=public_url, now=now, keyring=keyring, MAIL_SERVICE=MAIL_SERVICE))
except Exception as _exc:
    print('Module documents_api non charge (le reste du logiciel fonctionne) :', _exc)

@app.route('/api/gestion/jeton')
@admin_required
def gestion_jeton():
    r = jsonify({'t': EXCEL_API_TOKEN}); r.headers['Cache-Control'] = 'no-store'; return r

@app.route('/health')
def health(): return {'status':'ok','app':'sar-gestion-artisan'}

if __name__ == '__main__':
    from waitress import serve
    PORT = int(os.environ.get('SAR_PORT', '8766'))
    print('SAR Gestion Artisan : http://127.0.0.1:%d/gestion' % PORT)
    print('Laisse cette fenêtre ouverte pendant que tu travailles. Ferme-la pour arrêter le logiciel.')
    serve(app, host='127.0.0.1', port=PORT, threads=8)
