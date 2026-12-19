# -*- coding: utf-8 -*-
"""SAR Gestion Artisan - editeur de devis / factures (ajout : ne modifie aucune table existante).

Cree le PDF (meme mise en page que le classeur Excel), l'enregistre exactement comme le fait
l'envoi Excel (tables quotes / invoices, liens clients, suivi lu / signe / paye),
alimente la repartition URSSAF et peut envoyer le lien au client par e-mail.
Routes en PUT / GET : session administrateur requise (comme le reste de Gestion).
"""
import base64
import html as html_lib
import json
import os
import re
import secrets
import hashlib
import smtplib
import ssl
import sys
from datetime import datetime, date, timedelta
from decimal import Decimal, InvalidOperation
from email.message import EmailMessage
from pathlib import Path

from flask import request, jsonify, Response, send_file
from werkzeug.utils import secure_filename

HERE = Path(__file__).resolve().parent
PDF_DIR = HERE / 'generateur_pdf'
if str(PDF_DIR) not in sys.path:
    sys.path.insert(0, str(PDF_DIR))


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



def _num(x, default=0.0):
    try:
        return round(float(str(x).replace('\u00a0', '').replace(' ', '').replace(',', '.')), 2)
    except Exception:
        return default


def _txt(x, n=1000):
    return str(x or '').replace('\r', '').strip()[:n]


def _fr(d):
    return datetime.strptime(d, '%Y-%m-%d').strftime('%d/%m/%Y')


def register(app, db, get_token, admin_required, ctx):
    UPLOADS = ctx['UPLOADS']; cfg = ctx['cfg']; public_url = ctx['public_url']; now = ctx['now']
    keyring = ctx.get('keyring'); MAIL_SERVICE = ctx.get('MAIL_SERVICE', 'signature-devis-smtp')
    CATALOGUE = Path(ctx['DATA']) / 'catalogue_prestations.json'
    ENT_FILE = Path(ctx['DATA']) / 'entreprise.json'
    ENT_CHAMPS = {'nom': 120, 'dirigeant': 120, 'adresse': 160, 'cp_ville': 80, 'tel': 40, 'email': 160, 'siret': 30, 'forme': 80,
                  'tva_mention': 200, 'iban': 50, 'bic': 20, 'assurance': 300, 'mentions': 400, 'conditions': 300, 'couleur': 9, 'avis_google': 300}

    def entreprise():
        e = {k: '' for k in ENT_CHAMPS}
        e['forme'] = 'Micro-entrepreneur'; e['tva_mention'] = 'TVA non applicable, art. 293 B du CGI'; e['couleur'] = '#1F3A5F'
        try:
            e.update({k: str(v) for k, v in json.loads(ENT_FILE.read_text(encoding='utf-8')).items() if k in ENT_CHAMPS})
        except Exception:
            pass
        return e

    def logo_path():
        for ext in ('png', 'jpg'):
            f = Path(ctx['DATA']) / ('logo.' + ext)
            if f.is_file():
                return str(f)
        return None

    @app.route('/api/gestion/entreprise', methods=['GET'])
    @admin_required
    def entreprise_get():
        e = entreprise()
        return {'entreprise': e, 'complet': bool(e['nom'].strip()), 'logo': bool(logo_path())}

    @app.route('/api/gestion/entreprise', methods=['PUT'])
    @admin_required
    def entreprise_put():
        p = request.get_json(silent=True) or {}
        e = entreprise()
        for k, n in ENT_CHAMPS.items():
            if k in p:
                e[k] = _txt(p.get(k), n)
        if not re.match(r'^#[0-9a-fA-F]{6}$', e['couleur'] or ''):
            e['couleur'] = '#1F3A5F'
        if not e['nom'].strip():
            return {'error': 'Indique le nom de ton entreprise.'}, 400
        ENT_FILE.write_text(json.dumps(e, ensure_ascii=False, indent=1), encoding='utf-8')
        return {'ok': True, 'entreprise': e}

    @app.route('/api/gestion/entreprise/logo', methods=['PUT'])
    @admin_required
    def entreprise_logo():
        p = request.get_json(silent=True) or {}
        if p.get('supprimer'):
            for ext in ('png', 'jpg'):
                f = Path(ctx['DATA']) / ('logo.' + ext)
                if f.is_file(): f.unlink()
            return {'ok': True}
        try:
            raw = base64.b64decode(str(p.get('data', '')).split(',', 1)[-1], validate=False)
        except Exception:
            return {'error': 'Image illisible.'}, 400
        if len(raw) > 3 * 1024 * 1024:
            return {'error': 'Image trop lourde (3 Mo maximum).'}, 400
        ext = 'png' if raw[:8] == b'\x89PNG\r\n\x1a\n' else 'jpg' if raw[:3] == b'\xff\xd8\xff' else None
        if not ext:
            return {'error': 'Le logo doit être une image PNG ou JPG.'}, 400
        for e2 in ('png', 'jpg'):
            f = Path(ctx['DATA']) / ('logo.' + e2)
            if f.is_file(): f.unlink()
        (Path(ctx['DATA']) / ('logo.' + ext)).write_bytes(raw)
        return {'ok': True}

    @app.route('/api/gestion/entreprise/logo', methods=['GET'])
    @admin_required
    def entreprise_logo_get():
        lp = logo_path()
        if not lp:
            return '', 404
        return send_file(lp)

    with db() as c:
        c.execute('''CREATE TABLE IF NOT EXISTS editeur_docs (
            kind TEXT NOT NULL, doc_id INTEGER NOT NULL, numero TEXT, payload TEXT NOT NULL, updated_at TEXT NOT NULL,
            PRIMARY KEY(kind, doc_id))''')
        c.execute('CREATE TABLE IF NOT EXISTS doc_copro (kind TEXT NOT NULL, doc_id INTEGER NOT NULL, copro TEXT, adresse TEXT, os TEXT, PRIMARY KEY(kind, doc_id))')

    def catalogue():
        try:
            data = json.loads(CATALOGUE.read_text(encoding='utf-8'))
            return data if isinstance(data, list) else []
        except Exception:
            return []

    # ---------- numerotation ----------
    def prochain(kind):
        an = date.today().year
        if kind == 'facture':
            motif = re.compile(r'FC-%d-(\d+)' % an, re.I)
            largeur = 3
        else:
            motif = re.compile(r'DEV-%d-(\d+)' % an, re.I)
            largeur = 4
        vus = []
        with db() as c:
            if kind == 'facture':
                textes = [r[0] for r in c.execute('SELECT invoice_number FROM invoices').fetchall()]
                try:
                    textes += [r[0] for r in c.execute('SELECT name FROM urssaf_factures').fetchall()]
                except Exception:
                    pass
            else:
                textes = [r[0] for r in c.execute('SELECT filename FROM quotes').fetchall()]
            textes += [r[0] for r in c.execute('SELECT numero FROM editeur_docs WHERE kind=?', (kind,)).fetchall()]
        for t in textes:
            m = motif.search(str(t or ''))
            if m:
                vus.append(int(m.group(1)))
        n = (max(vus) + 1) if vus else 1
        return ('FC-%d-%0*d' if kind == 'facture' else 'DEV-%d-%0*d') % (an, largeur, n)

    # ---------- validation ----------
    def nettoyer(p):
        if not isinstance(p, dict):
            raise ValueError('Document invalide.')
        kind = p.get('kind')
        if kind not in ('devis', 'facture'):
            raise ValueError('Type de document inconnu.')
        d = _txt(p.get('date'), 10) or date.today().isoformat()
        datetime.strptime(d, '%Y-%m-%d')
        out = {'kind': kind, 'numero': _txt(p.get('numero'), 40) or prochain(kind), 'date': d}
        cl = p.get('client') or {}
        out['client'] = {'nom': _txt(cl.get('nom'), 120), 'adresse': _txt(cl.get('adresse'), 160),
                         'cp_ville': _txt(cl.get('cp_ville'), 80), 'email': _txt(cl.get('email'), 160)}
        if not out['client']['nom']:
            raise ValueError('Indique le nom du client.')
        cp = p.get('copro') or {}
        out['copro'] = {'nom': _txt(cp.get('nom'), 100), 'adresse': _txt(cp.get('adresse'), 140), 'os': _txt(cp.get('os'), 40)}
        out['jobId'] = _txt(p.get('jobId'), 60)
        out['aere'] = bool(p.get('aere'))
        if kind == 'devis':
            v = _txt(p.get('validite'), 10)
            if not v:
                v = (datetime.strptime(d, '%Y-%m-%d') + timedelta(days=31)).strftime('%Y-%m-%d')
            datetime.strptime(v, '%Y-%m-%d')
            out['validite'] = v
            out['objet'] = _txt(p.get('objet'), 300)
            out['acompte_pct'] = max(0, min(100, int(_num(p.get('acompte_pct'), 30))))
        else:
            out['intervention'] = _txt(p.get('intervention'), 200)
            out['acompte'] = max(0.0, _num(p.get('acompte'), 0.0))
        lignes = []
        for l in (p.get('lignes') or [])[:120]:
            if not isinstance(l, dict):
                continue
            t = l.get('type') if l.get('type') in ('section', 'titre') else 'ligne'
            label = _txt(l.get('label'), 1000)
            if not label:
                continue
            if t == 'ligne':
                pu = _num(l.get('pu')); q = _num(l.get('qte'), 1.0)
                if pu < 0 or q < 0 or pu > 1e7 or q > 1e5:
                    raise ValueError('Un prix ou une quantité est invalide.')
                lignes.append({'type': 'ligne', 'ref': _txt(l.get('ref'), 40), 'label': label, 'pu': pu, 'qte': q})
            else:
                lignes.append({'type': t, 'label': label})
        if not any(x['type'] == 'ligne' for x in lignes):
            raise ValueError('Ajoute au moins une ligne avec un prix.')
        out['lignes'] = lignes
        return out

    def fabriquer_pdf(doc):
        import sar_pdf
        d = dict(doc)
        d['date'] = _fr(doc['date'])
        if doc['kind'] == 'devis':
            d['validite'] = _fr(doc['validite'])
        return sar_pdf.build_pdf(d, entreprise(), logo_path())

    def total_ht(doc):
        return round(sum(l['pu'] * l['qte'] for l in doc['lignes'] if l['type'] == 'ligne'), 2)

    def repartition(doc):
        cat = {x.get('ref'): x for x in catalogue() if x.get('ref')}
        mo = mat = nr = 0.0
        for l in doc['lignes']:
            if l['type'] != 'ligne':
                continue
            tot = round(l['pu'] * l['qte'], 2)
            e = cat.get(l.get('ref'))
            if not e or e.get('mat') in (None, ''):
                nr += tot
            else:
                m = min(tot, round(l['qte'] * _num(e['mat']), 2))
                mat += m; mo += tot - m
        return round(mo, 2), round(mat, 2), round(nr, 2)

    # ---------- copie du PDF dans le dossier clients du PC ----------
    DOSSIER_DEFAUT = str(Path.home() / 'Documents' / 'SAR Gestion Artisan')

    def _propre(nom, defaut='document'):
        n = re.sub(r'[\\/:*?"<>|\r\n\t]+', '-', str(nom or '')).strip(' .-')
        n = re.sub(r'\s+', ' ', n)
        return (n or defaut)[:120]

    def _canon(t):
        import unicodedata
        t = unicodedata.normalize('NFD', str(t or '')).encode('ascii', 'ignore').decode().lower()
        return re.sub(r'[^a-z0-9]+', '', t)

    def _mots(t):
        import unicodedata
        t = unicodedata.normalize('NFD', str(t or '')).encode('ascii', 'ignore').decode().lower()
        return ' ' + re.sub(r'[^a-z0-9]+', ' ', t).strip() + ' '

    MOTS_SYNDIC = (' syndic ', ' copropriete ', ' copro ', ' sdc ', ' residence ', ' residences ', ' foncia ', ' nexity ', ' citya ')
    MOTS_SOCIETE = (' sarl ', ' sas ', ' sasu ', ' eurl ', ' sci ', ' sa ', ' snc ', ' societe ', ' entreprise ', ' ets ', ' etablissements ', ' cie ')
    MOTS_PARTICULIER = (' m ', ' mr ', ' mme ', ' mlle ', ' monsieur ', ' madame ', ' mademoiselle ')
    CATEGORIES = (('particulier', 'Particulier'), ('syndic', 'Syndic'), ('societe', 'Société'))

    def _dossier_cat(racine, cle, nom_defaut):
        """Dossier de catégorie (Particulier / Syndic / Société) : exact, sinon qui commence pareil (ex. « SYNDIC AGENCE »)."""
        try:
            sous = [d for d in racine.iterdir() if d.is_dir()]
        except Exception:
            sous = []
        for d in sous:
            if _canon(d.name) == cle:
                return d
        for d in sous:
            if _canon(d.name).startswith(cle):
                return d
        return racine / nom_defaut

    def _sous_nomme(parent, noms, defaut):
        try:
            for d in parent.iterdir():
                if d.is_dir() and _canon(d.name) in noms:
                    return d
        except Exception:
            pass
        return parent / defaut

    def _dossier_classe(racine, client, kind):
        """<catégorie>/<année>/<client>/Devis|Facture, comme dans Excel."""
        from datetime import date
        an = str(date.today().year)
        noms = ('devis',) if kind == 'devis' else ('facture', 'factures')
        defaut = 'Devis' if kind == 'devis' else 'Facture'
        want = _canon(client)

        def _client_dans(annee):
            try:
                for d in annee.iterdir():
                    if d.is_dir():
                        c = _canon(d.name)
                        if c == want or (len(c) >= 5 and len(want) >= 5 and (want.startswith(c) or c.startswith(want))):
                            return d
            except Exception:
                pass
            return None

        cat = None
        # 1. client déjà rangé cette année dans une catégorie : on y reste
        for cle, nom in CATEGORIES:
            annee = _sous_nomme(_dossier_cat(racine, cle, nom), (an,), an)
            if annee.is_dir() and _client_dans(annee) is not None:
                cat = (cle, nom); break
        # 2. sinon d'après le nom ; en cas de doute : Particulier
        if cat is None:
            m = _mots(client)
            if any(w in m for w in MOTS_SYNDIC):
                cat = CATEGORIES[1]
            elif any(w in m for w in MOTS_SOCIETE):
                cat = CATEGORIES[2]
            else:
                cat = CATEGORIES[0]
        annee = _sous_nomme(_dossier_cat(racine, cat[0], cat[1]), (an,), an)
        dossier_client = _client_dans(annee) if annee.is_dir() else None
        if dossier_client is None:
            dossier_client = annee / client
        return _sous_nomme(dossier_client, noms, defaut)

    def sauver_sur_pc(doc, pdf, nom_fichier, xlsx=None):
        """Range le PDF dans <dossier clients>/<Particulier|Syndic|Société>/<Devis|Facture>/<année>/."""
        racine = Path(cfg.get('dossier_documents') or DOSSIER_DEFAUT)
        try:
            racine.mkdir(parents=True, exist_ok=True)
        except Exception:
            return {'ok': False, 'erreur': 'Dossier introuvable : %s' % racine}
        client = _propre(doc['client']['nom'], 'client')
        kind = doc.get('kind', 'facture')
        cible = _dossier_classe(racine, client, kind)
        cible.mkdir(parents=True, exist_ok=True)
        base = _propre(nom_fichier.rsplit('.pdf', 1)[0])
        try:  # même PDF déjà rangé (ex. bouton cliqué deux fois) : on ne le recopie pas
            import glob as _glob
            for g in cible.glob(_glob.escape(base) + '*.pdf'):
                if g.is_file() and g.read_bytes() == pdf:
                    return {'ok': True, 'chemin': str(g), 'dossier': str(cible), 'excel': False, 'deja': True}
        except Exception:
            pass
        f = cible / (base + '.pdf'); k = 2
        while f.exists():
            f = cible / ('%s (%d).pdf' % (base, k)); k += 1
        if f.resolve().parent != cible.resolve():
            return {'ok': False, 'erreur': 'Chemin refusé.'}
        f.write_bytes(pdf)
        res = {'ok': True, 'chemin': str(f), 'dossier': str(cible), 'excel': False}
        if xlsx is not None:
            try:
                fx = f.with_suffix('.xlsx')
                fx.write_bytes(xlsx); res['excel'] = True
            except Exception as e:
                res['excel_erreur'] = str(e)[:120]
        return res

    app.config['SAUVER_SUR_PC'] = sauver_sur_pc

    # ---------- routes ----------
    @app.route('/api/gestion/editeur/init', methods=['GET'])
    @admin_required
    def editeur_init():
        return jsonify({'ok': True, 'catalogue': catalogue(),
                        'numeros': {'devis': prochain('devis'), 'facture': prochain('facture')},
                        'mail_ok': bool(cfg.get('smtp_user')) and bool(keyring and keyring.get_password(MAIL_SERVICE, cfg.get('smtp_user', '')))})

    @app.route('/api/gestion/editeur/apercu', methods=['PUT'])
    @admin_required
    def editeur_apercu():
        try:
            doc = nettoyer(request.get_json(silent=True))
            pdf = fabriquer_pdf(doc)
        except (ValueError, InvalidOperation) as e:
            return {'error': str(e)}, 400
        r = Response(pdf, mimetype='application/pdf')
        r.headers['Content-Disposition'] = 'inline; filename="apercu.pdf"'
        r.headers['Cache-Control'] = 'no-store'
        return r

    @app.route('/api/gestion/editeur/creer', methods=['PUT'])
    @admin_required
    def editeur_creer():
        try:
            doc = nettoyer(request.get_json(silent=True))
            pdf = fabriquer_pdf(doc)
        except (ValueError, InvalidOperation) as e:
            return {'error': str(e)}, 400
        kind = doc['kind']
        # numero deja utilise ?
        with db() as c:
            if kind == 'facture':
                dej = c.execute('SELECT 1 FROM invoices WHERE invoice_number=?', (doc['numero'],)).fetchone()
            else:
                dej = c.execute('SELECT 1 FROM editeur_docs WHERE kind=? AND numero=?', (kind, doc['numero'])).fetchone()
        if dej:
            return {'error': 'Le numéro %s existe déjà. Prends le numéro suivant.' % doc['numero']}, 409
        nom = doc['client']['nom']
        cp = doc['copro']
        if cp['nom']:   # meme nom de fichier que la macro Excel : « OS - Copropriété - Numéro »
            base_nom = ((cp['os'] + ' - ') if cp['os'] else '') + cp['nom'] + ' - ' + doc['numero']
        else:
            base_nom = ('Devis ' if kind == 'devis' else 'Facture ') + doc['numero'] + ' ' + nom
        filename = secure_filename(base_nom) or 'document'
        filename += '.pdf'
        stored = secrets.token_hex(12) + '.pdf'
        (UPLOADS / stored).write_bytes(pdf)
        token = secrets.token_urlsafe(32)
        lignes = [{'reference': l['ref'], 'description': l['label'], 'unit_price': '%.2f' % l['pu'],
                   'quantity': '%.2f' % l['qte'], 'total': '%.2f' % (l['pu'] * l['qte'])} for l in doc['lignes'] if l['type'] == 'ligne']
        cl = doc['client']; total = total_ht(doc)
        sha = hashlib.sha256(pdf).hexdigest()
        with db() as c:
            if kind == 'devis':
                c.execute('''INSERT INTO quotes (token,filename,stored_name,created_at,original_sha256,client_name,client_address,client_postal_city,document_lines)
                             VALUES(?,?,?,?,?,?,?,?,?)''', (token, filename, stored, now(), sha, cl['nom'], cl['adresse'], cl['cp_ville'], json.dumps(lignes, ensure_ascii=False)))
            else:
                c.execute('''INSERT INTO invoices (token,filename,stored_name,created_at,amount,invoice_number,original_sha256,client_name,client_address,client_postal_city,document_lines)
                             VALUES(?,?,?,?,?,?,?,?,?,?,?)''', (token, filename, stored, now(), '%.2f' % total, doc['numero'], sha, cl['nom'], cl['adresse'], cl['cp_ville'], json.dumps(lignes, ensure_ascii=False)))
            did = c.execute('SELECT last_insert_rowid()').fetchone()[0]
            c.execute('INSERT OR REPLACE INTO editeur_docs(kind,doc_id,numero,payload,updated_at) VALUES(?,?,?,?,?)',
                      (kind, did, doc['numero'], json.dumps(doc, ensure_ascii=False), now()))
            cp = doc['copro']
            if cp['nom'] or cp['adresse'] or cp['os']:
                c.execute('INSERT OR REPLACE INTO doc_copro(kind,doc_id,copro,adresse,os) VALUES(?,?,?,?,?)', (kind, did, cp['nom'], cp['adresse'], cp['os']))
            if kind == 'facture':
                mo, mat, nr = repartition(doc)
                c.execute('''INSERT INTO urssaf_factures(name,date,client,mo,mat,nr,source,updated_at) VALUES(?,?,?,?,?,?,?,?)
                             ON CONFLICT(name) DO UPDATE SET date=excluded.date, client=excluded.client, mo=excluded.mo, mat=excluded.mat,
                             nr=excluded.nr, source=excluded.source, updated_at=excluded.updated_at''',
                          (doc['numero'], doc['date'], cl['nom'][:120], mo, mat, nr, 'logiciel', now()))
        try:
            xlsx = None
            copie = sauver_sur_pc(doc, pdf, base_nom, xlsx)
        except Exception as e:
            copie = {'ok': False, 'erreur': str(e)[:160]}
        lien = public_url('client' if kind == 'devis' else 'invoice_payment', token=token)
        return {'ok': True, 'kind': kind, 'id': did, 'numero': doc['numero'], 'lien': lien, 'montant': total, 'copie_pc': copie,
                'pdf': ('/pdf/' if kind == 'devis' else '/facture-pdf/') + token,
                'copier': '/excel-result/' + token}

    @app.route('/api/gestion/editeur/source/<kind>/<int:did>', methods=['GET'])
    @admin_required
    def editeur_source(kind, did):
        """Contenu d'un devis / d'une facture, pour dupliquer ou transformer un devis en facture."""
        if kind not in ('devis', 'facture'):
            return {'error': 'Type inconnu.'}, 400
        with db() as c:
            r = c.execute('SELECT payload FROM editeur_docs WHERE kind=? AND doc_id=?', (kind, did)).fetchone()
            if r:
                return {'ok': True, 'doc': json.loads(r['payload']), 'origine': 'logiciel'}
            t = 'quotes' if kind == 'devis' else 'invoices'
            q = c.execute('SELECT client_name, client_address, client_postal_city, document_lines FROM %s WHERE id=?' % t, (did,)).fetchone()
            cp = c.execute('SELECT copro, adresse, os FROM doc_copro WHERE kind=? AND doc_id=?', (kind, did)).fetchone()
            em = email_client(c, q['client_name']) if q else ''
        if not q:
            return {'error': 'Document introuvable.'}, 404
        try:
            ls = json.loads(q['document_lines'] or '[]')
        except Exception:
            ls = []
        lignes = [{'type': 'ligne', 'ref': l.get('reference', ''), 'label': l.get('description', ''),
                   'pu': _num(l.get('unit_price')), 'qte': _num(l.get('quantity'), 1.0)} for l in ls if isinstance(l, dict)]
        return {'ok': True, 'origine': 'excel', 'doc': {
            'aere': True, 'kind': kind, 'client': {'nom': q['client_name'] or '', 'adresse': q['client_address'] or '', 'cp_ville': q['client_postal_city'] or '', 'email': em},
            'copro': {'nom': (cp['copro'] if cp else '') or '', 'adresse': (cp['adresse'] if cp else '') or '', 'os': (cp['os'] if cp else '') or ''},
            'lignes': lignes}}

    # ---- Matériel à commander : recettes par prestation + liste calculée pour un devis / une facture ----
    RECETTES = Path(ctx['DATA']) / 'recettes_materiel.json'

    def _lire_recettes():
        try:
            d = json.loads(RECETTES.read_text(encoding='utf-8'))
            return d if isinstance(d, dict) else {'version': 1, 'recettes': []}
        except Exception:
            return {'version': 1, 'recettes': []}

    # ---- Catalogue matériel (références, marques, prix indicatifs) : consultable sans ouvrir de devis ----
    CATALOGUE = Path(ctx['DATA']) / 'catalogue_materiel.json'

    def _lire_catalogue():
        try:
            c = json.loads(CATALOGUE.read_text(encoding='utf-8'))
            return c if isinstance(c, dict) else {'version': 1, 'items': []}
        except Exception:
            return {'version': 1, 'items': []}

    @app.route('/api/gestion/catalogue', methods=['GET'])
    @admin_required
    def catalogue_get():
        return jsonify(_lire_catalogue())

    @app.route('/api/gestion/catalogue', methods=['PUT'])
    @admin_required
    def catalogue_put():
        p = request.get_json(silent=True) or {}
        its = p.get('items')
        if not isinstance(its, list) or len(its) > 2000:
            return {'error': 'Catalogue invalide.'}, 400
        propres = []
        for x in its:
            if not isinstance(x, dict):
                continue
            n = _txt(x.get('n'), 200)
            if not n:
                continue
            e = {'id': _txt(x.get('id'), 40) or secrets.token_hex(4), 'cat': _txt(x.get('cat'), 100) or 'Divers', 'n': n,
                 'm': _txt(x.get('m'), 60), 'ref': _txt(x.get('ref'), 60), 'ref123': _txt(x.get('ref123'), 60),
                 'note': _txt(x.get('note'), 400)}
            if x.get('prix') not in (None, ''):
                e['prix'] = _num(x.get('prix'), 0.0)
                e['prix_note'] = _txt(x.get('prix_note'), 120)
            ps = x.get('prix_sites')
            if isinstance(ps, dict):
                e['prix_sites'] = {_txt(k, 40): _num(v, 0.0) for k, v in list(ps.items())[:10] if _txt(k, 40) and v not in (None, '')}
            propres.append(e)
        data = {'version': 1, 'note': _txt(p.get('note'), 400), 'date_prix': _txt(p.get('date_prix'), 20), 'items': propres}
        try:
            if CATALOGUE.exists():
                CATALOGUE.with_suffix('.json.bak').write_bytes(CATALOGUE.read_bytes())
            tmp = CATALOGUE.with_suffix('.json.tmp')
            tmp.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding='utf-8')
            os.replace(tmp, CATALOGUE)
        except Exception:
            return {'error': "Impossible d'enregistrer."}, 500
        return {'ok': True, 'n': len(propres)}

    @app.route('/api/gestion/recettes', methods=['GET'])
    @admin_required
    def recettes_get():
        return jsonify(_lire_recettes())

    @app.route('/api/gestion/recettes', methods=['PUT'])
    @admin_required
    def recettes_put():
        p = request.get_json(silent=True) or {}
        rs = p.get('recettes')
        if not isinstance(rs, list) or len(rs) > 500:
            return {'error': 'Recettes invalides.'}, 400
        propres = []
        for r in rs:
            if not isinstance(r, dict):
                continue
            nom = _txt(r.get('nom'), 160)
            if not nom:
                continue
            items = []
            for i in (r.get('items') or [])[:80]:
                if not isinstance(i, dict):
                    continue
                n = _txt(i.get('n'), 160)
                if n:
                    items.append({'n': n, 'q': _num(i.get('q'), 1.0), 'u': 'm' if i.get('u') == 'm' else 'u',
                                  'm': _txt(i.get('m'), 80), 'ref': _txt(i.get('ref'), 60)})
            refs = [_txt(x, 30) for x in (r.get('refs') or []) if _txt(x, 30)][:60]
            labels = [_txt(x, 200) for x in (r.get('labels') or []) if _txt(x, 200)][:60]
            propres.append({'id': _txt(r.get('id'), 40) or secrets.token_hex(4), 'nom': nom, 'refs': refs,
                            'labels': labels, 'items': items, 'note': _txt(r.get('note'), 300)})
        data = {'version': 1, 'recettes': propres}
        try:
            if RECETTES.exists():
                RECETTES.with_suffix('.json.bak').write_bytes(RECETTES.read_bytes())
            tmp = RECETTES.with_suffix('.json.tmp')
            tmp.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding='utf-8')
            os.replace(tmp, RECETTES)
        except Exception as e:
            return {'error': 'Enregistrement impossible : %s' % e}, 500
        return {'ok': True, 'n': len(propres)}

    @app.route('/api/gestion/materiel/<kind>/<int:did>', methods=['GET'])
    @admin_required
    def materiel_doc(kind, did):
        if kind not in ('devis', 'facture'):
            return {'error': 'Type inconnu.'}, 400
        with db() as c:
            if kind == 'devis':
                q = c.execute('SELECT client_name, filename, document_lines FROM quotes WHERE id=?', (did,)).fetchone()
            else:
                q = c.execute('SELECT client_name, filename, document_lines, invoice_number FROM invoices WHERE id=?', (did,)).fetchone()
            e = c.execute('SELECT payload FROM editeur_docs WHERE kind=? AND doc_id=?', (kind, did)).fetchone()
        if not q:
            return {'error': 'Document introuvable.'}, 404
        lignes = []
        client = q['client_name'] or ''
        numero = re.sub(r'\.pdf$', '', (q['invoice_number'] if kind == 'facture' and q['invoice_number'] else q['filename']) or '', flags=re.I)
        if e:
            try:
                doc = json.loads(e['payload'])
            except Exception:
                doc = {}
            client = (doc.get('client') or {}).get('nom') or client
            numero = doc.get('numero') or numero
            for l in doc.get('lignes') or []:
                if isinstance(l, dict) and l.get('type', 'ligne') == 'ligne':
                    lignes.append({'ref': _txt(l.get('ref'), 30), 'label': _txt(l.get('label'), 400), 'qte': _num(l.get('qte'), 1.0)})
        else:
            try:
                ls = json.loads(q['document_lines'] or '[]')
            except Exception:
                ls = []
            for l in ls:
                if isinstance(l, dict):
                    lignes.append({'ref': _txt(l.get('reference'), 30), 'label': _txt(l.get('description'), 400),
                                   'qte': _num(l.get('quantity'), 1.0)})
        par_ref, par_label = {}, {}
        for r in (_lire_recettes().get('recettes') or []):
            for x in r.get('refs') or []:
                par_ref[_cle(x)] = r
            for x in r.get('labels') or []:
                par_label[_cle(x)] = r
        agg, sans = {}, []
        for l in lignes:
            if l['qte'] <= 0 or not (l['label'] or l['ref']):
                continue
            r = par_ref.get(_cle(l['ref'])) if l['ref'] else None
            if r is None:
                r = par_label.get(_cle(l['label'])) or par_label.get(_cle(l['label'].split('\n')[0]))
            if r is None:
                sans.append({'ref': l['ref'], 'label': l['label'].split('\n')[0][:120], 'qte': l['qte']})
                continue
            court = (l['label'].split('\n')[0] or r.get('nom', ''))[:70]
            for it in r.get('items') or []:
                k = (it.get('n'), it.get('u'), it.get('m'), it.get('ref'))
                a = agg.setdefault(k, {'n': it.get('n'), 'u': it.get('u'), 'm': it.get('m', ''), 'ref': it.get('ref', ''), 'q': 0.0, 'de': []})
                a['q'] += _num(it.get('q'), 1.0) * l['qte']
                if court not in a['de']:
                    a['de'].append(court)
        liste = sorted(agg.values(), key=lambda a: (a['u'] == 'm', _cle(a['n'])))
        for a in liste:
            a['q'] = round(a['q'], 2)
        return {'ok': True, 'client': client, 'numero': numero, 'liste': liste, 'sans_recette': sans}

    @app.route('/api/gestion/editeur/envoyer', methods=['PUT'])
    @admin_required
    def editeur_envoyer():
        p = request.get_json(silent=True) or {}
        kind = p.get('kind'); did = p.get('id')
        a = _txt(p.get('to'), 200)
        if kind not in ('devis', 'facture') or not isinstance(did, int):
            return {'error': 'Document inconnu.'}, 400
        if not re.match(r'^[^@\s,;]+@[^@\s,;]+\.[^@\s,;]+$', a):
            return {'error': 'Adresse e-mail du client invalide.'}, 400
        if not cfg.get('smtp_user') or not keyring:
            return {'error': 'L’envoi e-mail n’est pas configuré (page Notifications). Utilise « Copier le bouton ».'}, 503
        pw = keyring.get_password(MAIL_SERVICE, cfg['smtp_user'])
        if not pw:
            return {'error': 'Mot de passe e-mail absent du coffre Windows. Utilise « Copier le bouton ».'}, 503
        with db() as c:
            t = 'quotes' if kind == 'devis' else 'invoices'
            r = c.execute('SELECT token, filename, stored_name FROM %s WHERE id=?' % t, (did,)).fetchone()
        if not r:
            return {'error': 'Document introuvable.'}, 404
        e = entreprise()
        nom_ent = e['nom'] or 'Mon entreprise'
        sujet = _txt(p.get('subject'), 200) or (('Votre devis' if kind == 'devis' else 'Votre facture') + ' – ' + nom_ent)
        corps = _txt(p.get('body'), 3000) or ('Bonjour,\n\nVeuillez trouver ci-joint votre %s.' % ('devis' if kind == 'devis' else 'facture'))
        corps = re.sub(r'\n?[ \t]*\[BOUTON\][ \t]*\n?', '\n\n', corps, flags=re.I).strip()
        ferme = '' if re.search('cordialement', corps, re.I) else 'Cordialement,\n' + (e['dirigeant'] or nom_ent) + ('\n' + nom_ent if e['dirigeant'] else '')
        contact = ' - '.join(z for z in [e['tel'], e['email']] if z)
        esc = lambda t: '<br><br>'.join(html_lib.escape(x).replace('\n', '<br>') for x in t.split('\n\n'))
        avis = ''
        if kind == 'facture' and e['avis_google'].startswith('https://'):
            avis = ('<p style="font-size:15px;line-height:1.6;">Si vous êtes satisfait du travail effectué, n\'hésitez pas à nous laisser un '
                    '<a href="%s">avis Google</a> !</p>' % html_lib.escape(e['avis_google'], quote=True))
        msg = EmailMessage()
        msg['Subject'] = sujet; msg['From'] = '%s <%s>' % (nom_ent, cfg['smtp_user']); msg['To'] = a
        msg['Reply-To'] = e['email'] or cfg['smtp_user']
        if cfg.get('notify_email'):
            msg['Bcc'] = cfg['notify_email']
        msg.set_content(corps + ('\n\n' + ferme if ferme else '') + ('\n\n' + nom_ent + (' - ' + contact if contact else '')))
        p_ = lambda t: '<p style="font-size:16px;line-height:1.6;margin:0 0 18px 0;">%s</p>' % esc(t) if t else ''
        msg.add_alternative('<!doctype html><html lang="fr"><body style="margin:0;padding:24px;font-family:Arial,Helvetica,sans-serif;color:#202124;">'
                            + p_(corps) + avis + p_(ferme) +
                            '<p style="font-size:14px;color:#5f6368;margin-top:28px;">%s%s</p></body></html>'
                            % (html_lib.escape(nom_ent), ('<br>' + html_lib.escape(contact)) if contact else ''), subtype='html')
        try:
            f = UPLOADS / Path(r['stored_name']).name
            if f.is_file():
                msg.add_attachment(f.read_bytes(), maintype='application', subtype='pdf', filename=r['filename'] or 'document.pdf')
            ctxs = ssl.create_default_context()
            with smtplib.SMTP(cfg.get('smtp_host', 'smtp.gmail.com'), int(cfg.get('smtp_port', 587)), timeout=25) as s:
                s.ehlo(); s.starttls(context=ctxs); s.ehlo(); s.login(cfg['smtp_user'], pw); s.send_message(msg)
        except Exception as e:
            return {'error': 'Envoi impossible : %s' % str(e)[:200]}, 502
        return {'ok': True}

    @app.route('/api/gestion/editeur/non-lu/<kind>/<int:did>', methods=['PUT'])
    @admin_required
    def editeur_non_lu(kind, did):
        """Remet un document en « pas encore lu » (ouverture faite par toi, pas par le client)."""
        if kind not in ('devis', 'facture'):
            return {'error': 'Document inconnu.'}, 400
        with db() as c:
            if kind == 'devis':
                r = c.execute('SELECT status, signed_at FROM quotes WHERE id=?', (did,)).fetchone()
                if not r: return {'error': 'Document introuvable.'}, 404
                if r['signed_at'] or r['status'] in ('signe', 'accepte_manuellement'):
                    return {'error': 'Ce devis est déjà signé ou accepté.'}, 409
                c.execute('UPDATE quotes SET opened_at=NULL WHERE id=?', (did,))
            else:
                r = c.execute('SELECT status, paid_at FROM invoices WHERE id=?', (did,)).fetchone()
                if not r: return {'error': 'Document introuvable.'}, 404
                if r['paid_at'] or r['status'] == 'payee':
                    return {'error': 'Cette facture est déjà payée.'}, 409
                c.execute('UPDATE invoices SET opened_at=NULL WHERE id=?', (did,))
        return {'ok': True}

    @app.route('/api/gestion/editeur/supprimer/<kind>/<int:did>', methods=['PUT'])
    @admin_required
    def editeur_supprimer(kind, did):
        """Supprime un devis non accepte / une facture non payee (PDF, lien, historique, repartition URSSAF)."""
        if kind not in ('devis', 'facture'):
            return {'error': 'Type inconnu.'}, 400
        with db() as c:
            if kind == 'devis':
                r = c.execute('SELECT id, stored_name, status FROM quotes WHERE id=?', (did,)).fetchone()
                if not r:
                    return {'error': 'Devis introuvable.'}, 404
                if r['status'] in ('signe', 'accepte_manuellement'):
                    return {'error': 'Ce devis est déjà accepté ou signé : il ne peut pas être supprimé ici.'}, 409
                c.execute('DELETE FROM events WHERE quote_id=?', (did,))
                c.execute('DELETE FROM quotes WHERE id=?', (did,))
            else:
                r = c.execute('SELECT id, stored_name, status, paid_at, invoice_number FROM invoices WHERE id=?', (did,)).fetchone()
                if not r:
                    return {'error': 'Facture introuvable.'}, 404
                if r['status'] == 'payee' or r['paid_at']:
                    return {'error': 'Cette facture est déjà payée : elle ne peut pas être supprimée ici.'}, 409
                c.execute('DELETE FROM invoice_events WHERE invoice_id=?', (did,))
                c.execute('DELETE FROM invoices WHERE id=?', (did,))
                if r['invoice_number']:
                    c.execute("DELETE FROM urssaf_factures WHERE name=? AND COALESCE(source,'')='logiciel'", (r['invoice_number'],))
            c.execute('DELETE FROM editeur_docs WHERE kind=? AND doc_id=?', (kind, did))
            c.execute('DELETE FROM doc_copro WHERE kind=? AND doc_id=?', (kind, did))
        try:
            f = UPLOADS / Path(r['stored_name'] or '').name
            if r['stored_name'] and f.is_file():
                f.unlink()
        except Exception:
            pass
        return {'ok': True}
