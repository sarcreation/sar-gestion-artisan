# -*- coding: utf-8 -*-
"""SAR Gestion Artisan - module URSSAF (ajout, ne modifie aucune table existante).

Excel envoie la repartition main-d'oeuvre / materiel de chaque facture (jeton Excel),
la page Gestion > URSSAF la lit (session administrateur).
"""
import json
import re
import secrets
import sqlite3
from datetime import datetime, timezone, timedelta
from flask import request, jsonify

REGLAGES_DEFAUT = {
    'taux_services': 21.2,        # % prestations de services (a verifier)
    'taux_marchandises': 12.3,    # % vente de marchandises (a verifier)
    'plafond_services': 83600,
    'plafond_global': 203100,
    'taux_cfp': 0.3,              # % contribution formation professionnelle (artisan), sur le CA total
    'marge_materiel': 30,         # % de marge ajoutee au cout d'achat du materiel relie a un chantier
    'taux_cma': 0.37,             # % taxe CMA (calculee globalement, ~28 EUR pour 7613 EUR de CA)
}


def register(app, db, get_token, admin_required):
    # --- Anciennes pages Devis / Factures : validation a la main (accord client, paiement recu) ---
    from flask import redirect, url_for, flash

    def _now_iso():
        return datetime.now(timezone.utc).isoformat(timespec='seconds')

    @app.route('/devis/<int:qid>/valider', methods=['POST'], endpoint='valider_devis_manuel')
    @admin_required
    def valider_devis_manuel(qid):
        with db() as c:
            row = c.execute('SELECT id, status FROM quotes WHERE id=?', (qid,)).fetchone()
            if not row:
                flash('Devis introuvable.')
            elif row['status'] in ('signe', 'accepte_manuellement'):
                flash('Ce devis est déjà validé.')
            else:
                t = _now_iso()
                c.execute("UPDATE quotes SET status='accepte_manuellement', manual_acceptance_method=?, manual_acceptance_note=?, manually_accepted_at=? WHERE id=?",
                          ('Validé à la main', '', t, qid))
                c.execute('INSERT INTO events (quote_id,event,at,user_agent) VALUES (?,?,?,?)',
                          (qid, 'accepte_manuellement', t, request.headers.get('User-Agent', '')[:250]))
                flash('Devis marqué comme accepté.')
        return redirect(url_for('index'))

    @app.route('/facture/<int:iid>/payer', methods=['POST'], endpoint='payer_facture_manuel')
    @admin_required
    def payer_facture_manuel(iid):
        with db() as c:
            row = c.execute('SELECT id, status, paid_at FROM invoices WHERE id=?', (iid,)).fetchone()
            if not row:
                flash('Facture introuvable.')
            elif row['paid_at'] or row['status'] == 'payee':
                flash('Cette facture est déjà marquée comme payée.')
            else:
                t = _now_iso()
                c.execute("UPDATE invoices SET status='payee', paid_at=? WHERE id=?", (t, iid))
                c.execute('INSERT INTO invoice_events (invoice_id,event,at,user_agent) VALUES (?,?,?,?)',
                          (iid, 'paiement_enregistre_manuellement - Validé à la main', t, request.headers.get('User-Agent', '')[:250]))
                flash('Facture marquée comme payée.')
        return redirect(url_for('invoices_index'))

    # --- Copropriete / ordre de service envoyes par Excel (en-tetes X-Copro-*, X-Order-Number-B64) ---
    def _copro_table():
        c = db()
        try:
            c.execute('CREATE TABLE IF NOT EXISTS doc_copro (kind TEXT NOT NULL, doc_id INTEGER NOT NULL, copro TEXT, adresse TEXT, os TEXT, PRIMARY KEY(kind, doc_id))')
            c.commit()
        finally:
            c.close()
    try:
        _copro_table()
    except Exception:
        pass

    def _b64h(nom):
        import base64
        v = request.headers.get(nom, '')
        if not v:
            return ''
        try:
            return base64.b64decode(v).decode('utf-8', 'replace').strip()[:300]
        except Exception:
            return ''

    @app.after_request
    def _copro_capture(rep):
        try:
            if request.method == 'POST' and request.path == '/api/excel-upload' and rep.status_code == 200:
                data = json.loads(rep.get_data(as_text=True))
                copro, adr, os_ = _b64h('X-Copro-Name-B64'), _b64h('X-Copro-Address-B64'), _b64h('X-Order-Number-B64')
                if data.get('ok') and data.get('id') and (copro or adr or os_):
                    c = db()
                    try:
                        c.execute('INSERT OR REPLACE INTO doc_copro(kind, doc_id, copro, adresse, os) VALUES(?,?,?,?,?)',
                                  (data.get('type'), int(data['id']), copro, adr, os_))
                        c.commit()
                    finally:
                        c.close()
        except Exception:
            pass
        return rep

    @app.after_request
    def _static_no_cache(rep):
        # fichiers du site (hors bibliothèque pdfjs) : le navigateur doit revérifier à chaque fois
        try:
            if request.path.startswith('/static/') and not request.path.startswith('/static/pdfjs/'):
                rep.headers['Cache-Control'] = 'no-cache'
        except Exception:
            pass
        return rep

    import os
    from flask import send_file


    @app.route('/api/gestion/pdf-analyse', methods=['PUT'])
    @admin_required
    def pdf_analyse():
        """Lit un PDF (data URL base64) : texte, total TTC probable, numero de facture. Aide a la saisie, a verifier."""
        d = (request.get_json(silent=True) or {}).get('data') or ''
        out = {'ok': True, 'texte': '', 'montant': 0.0, 'numero': ''}
        try:
            from pypdf import PdfReader
            import base64
            import io
            raw = base64.b64decode(str(d).split(',', 1)[-1])
            txt = '\n'.join((pg.extract_text() or '') for pg in PdfReader(io.BytesIO(raw)).pages[:4])
        except Exception:
            return jsonify(out)
        out['texte'] = txt[:8000]

        def nb(s):
            s = re.sub(r'\s', '', s).rstrip('.,')
            if ',' in s and '.' in s:
                s = s.replace('.', '').replace(',', '.') if s.rfind(',') > s.rfind('.') else s.replace(',', '')
            else:
                s = s.replace(',', '.')
            try:
                return float(s)
            except Exception:
                return 0.0
        vals = [nb(m.group(1)) for m in re.finditer(
            r'(?:TOTAL\s*(?:G[EE]N[EE]RAL\s*)?TTC|NET\s*[A\u00c0]\s*PAYER|RESTE\s*[A\u00c0]\s*PAYER|MONTANT\s*TTC)[^0-9\-]{0,40}([0-9][0-9\s.,]*)', txt, re.I)]
        vals = [v for v in vals if v > 0]
        out['montant'] = max(vals) if vals else 0.0
        m = re.search(r'N\s*[\u00b0o\u00ba]\s*:?\s*([A-Za-z]{1,4}[\s\-]?\d{2,4}[\s\-/.]\d{1,6})', txt)
        out['numero'] = m.group(1).strip() if m else ''
        return jsonify(out)


    @app.route('/api/gestion/signature/suivi', methods=['GET'])
    @admin_required
    def signature_suivi():
        """Suivi des devis et factures du logiciel de signature : envoye / lu / signe / paye (page Signature de la V2)."""
        def somme(raw):
            try:
                lines = json.loads(raw or '[]')
            except Exception:
                return 0.0
            t = 0.0
            for l in (lines if isinstance(lines, list) else []):
                try:
                    t += float(re.sub(r'[^0-9.\-]', '', str((l or {}).get('total', '0')).replace(',', '.')) or 0)
                except Exception:
                    pass
            return round(t, 2)

        def lignes(raw):
            try:
                x = json.loads(raw or '[]')
                return x if isinstance(x, list) else []
            except Exception:
                return []

        def nombre(v):
            try:
                return round(float(re.sub(r'[^0-9.\-]', '', str(v or '0').replace(',', '.')) or 0), 2)
            except Exception:
                return 0.0
        with db() as c:
            qs = c.execute('SELECT id, token, filename, client_name, client_address, client_postal_city, created_at, opened_at, signed_at, signer_name, signed_name, status, document_lines, manually_accepted_at, manual_acceptance_method, manual_acceptance_note FROM quotes ORDER BY id DESC').fetchall()
            ivs = c.execute('SELECT id, token, filename, invoice_number, amount, client_name, client_address, client_postal_city, created_at, opened_at, paid_at, status, document_lines, payment_declared_at, payment_declared_method, payment_declared_date FROM invoices ORDER BY id DESC').fetchall()
        devis = []
        for r in qs:
            st = (r['status'] or '')
            if st == 'signe':
                etat = 'signe'
            elif st == 'accepte_manuellement':
                etat = 'accepte'
            elif st == 'non_valide':
                etat = 'refuse'
            elif r['opened_at']:
                etat = 'lu'
            else:
                etat = 'attente'
            devis.append({'id': r['id'], 'client': r['client_name'] or '', 'fichier': r['filename'] or '', 'cree': r['created_at'] or '',
                          'lu': r['opened_at'] or '', 'signe': r['signed_at'] or r['manually_accepted_at'] or '',
                          'signataire': r['signer_name'] or '', 'methode': r['manual_acceptance_method'] or '',
                          'etat': etat, 'montant': somme(r['document_lines']),
                          'adresse': ' '.join(x for x in (r['client_address'], r['client_postal_city']) if x), 'lignes': lignes(r['document_lines']), 'note': r['manual_acceptance_note'] or '',
                          'lien': '/signer/' + (r['token'] or ''), 'pdf': '/pdf/' + (r['token'] or ''), 'pdf_signe': ('/telecharger/%s' % r['id']) if r['signed_name'] else '', 'admin': '/devis/%s' % r['id']})
        factures = []
        for r in ivs:
            paye = (r['status'] == 'payee') or bool(r['paid_at'])
            etat = 'paye' if paye else ('declare' if r['payment_declared_at'] else ('lu' if r['opened_at'] else 'attente'))
            factures.append({'id': r['id'], 'client': r['client_name'] or '', 'fichier': r['filename'] or '', 'numero': r['invoice_number'] or '',
                             'cree': r['created_at'] or '', 'lu': r['opened_at'] or '', 'paye': r['paid_at'] or '', 'etat': etat,
                             'declare': r['payment_declared_at'] or '', 'declare_mode': r['payment_declared_method'] or '', 'declare_date': r['payment_declared_date'] or '',
                             'montant': nombre(r['amount']) or somme(r['document_lines']),
                             'adresse': ' '.join(x for x in (r['client_address'], r['client_postal_city']) if x), 'lignes': lignes(r['document_lines']),
                             'lien': '/regler/' + (r['token'] or ''), 'pdf': '/facture-pdf/' + (r['token'] or ''), 'admin': '/facture/%s' % r['id']})
        try:
            c2 = db()
            try:
                cop = {(r['kind'], r['doc_id']): r for r in c2.execute('SELECT kind, doc_id, copro, adresse, os FROM doc_copro').fetchall()}
            finally:
                c2.close()
        except Exception:
            cop = {}
        for kind_, liste_ in (('devis', devis), ('facture', factures)):
            for d_ in liste_:
                r_ = cop.get((kind_, d_['id']))
                d_['copro'] = (r_['copro'] or '') if r_ else ''
                d_['copro_adresse'] = (r_['adresse'] or '') if r_ else ''
                d_['os'] = (r_['os'] or '') if r_ else ''
        rep = jsonify({'ok': True, 'devis': devis, 'factures': factures})
        rep.headers['Cache-Control'] = 'no-store'
        return rep

    @app.route('/api/gestion/import-anciens/<nom>')
    @admin_required
    def gestion_import_anciens(nom):
        # Sert un fichier d'import prepare a cote de l'application : import_anciens_<nom>.json
        if not re.fullmatch(r'[a-z0-9_]{1,60}', nom):
            return jsonify({'ok': False, 'error': 'nom invalide'}), 400
        chemin = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'import_anciens_' + nom + '.json')
        if not os.path.exists(chemin):
            return jsonify({'ok': False, 'error': 'introuvable'}), 404
        rep = send_file(chemin, mimetype='application/json', max_age=0, conditional=False)
        rep.headers['Cache-Control'] = 'no-store'
        return rep

    @app.route('/gestion2')
    @admin_required
    def gestion_v2_page():
        # Nouvelle interface d'essai (lecture seule), a cote de l'ancienne /gestion
        chemin = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'sar_gestion.html')
        if not os.path.exists(chemin):
            return 'Fichier sar_gestion.html introuvable.', 404
        rep = send_file(chemin, mimetype='text/html', max_age=0, conditional=False)
        rep.headers['Cache-Control'] = 'no-store, no-cache, must-revalidate, max-age=0'
        return rep

    @app.before_request
    def _gestion_par_defaut():
        if request.method == 'GET' and request.path in ('/gestion', '/gestion/'):
            v2 = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'sar_gestion.html')
            if os.path.exists(v2):
                return gestion_v2_page()

    with db() as c:
        c.execute('''CREATE TABLE IF NOT EXISTS urssaf_factures (
            name TEXT PRIMARY KEY,
            date TEXT NOT NULL,
            client TEXT,
            mo REAL NOT NULL DEFAULT 0,
            mat REAL NOT NULL DEFAULT 0,
            nr REAL NOT NULL DEFAULT 0,
            source TEXT,
            updated_at TEXT NOT NULL
        )''')
        cols = {r['name'] for r in c.execute('PRAGMA table_info(urssaf_factures)').fetchall()}
        if 'encaisse_le' not in cols:
            c.execute('ALTER TABLE urssaf_factures ADD COLUMN encaisse_le TEXT')
        c.execute('''CREATE TABLE IF NOT EXISTS urssaf_repartition (
            cle TEXT PRIMARY KEY, mat REAL NOT NULL
        )''')
        c.execute('''CREATE TABLE IF NOT EXISTS urssaf_reglages (
            key TEXT PRIMARY KEY, value TEXT NOT NULL
        )''')

    def now():
        return datetime.now(timezone.utc).isoformat(timespec='seconds')

    def num(x):
        try:
            return round(float(str(x).replace(',', '.')), 2)
        except Exception:
            return 0.0

    def reglages():
        r = dict(REGLAGES_DEFAUT)
        with db() as c:
            for row in c.execute('SELECT key,value FROM urssaf_reglages').fetchall():
                if row['key'] in r:
                    try:
                        r[row['key']] = float(row['value'])
                    except Exception:
                        pass
        return r

    # --- Excel -> serveur (methode PUT : pas de formulaire CSRF, jeton Excel obligatoire) ---
    @app.route('/api/gestion/urssaf/sync', methods=['PUT'])
    def urssaf_sync():
        supplied = request.headers.get('X-Excel-Token', '')
        token = get_token()
        if not supplied or not token or not secrets.compare_digest(supplied, token):
            return {'error': 'Jeton Excel invalide.'}, 401
        payload = request.get_json(silent=True)
        if not isinstance(payload, dict) or not isinstance(payload.get('factures'), list):
            return {'error': 'Donnees invalides.'}, 400
        rows = []
        for f in payload['factures']:
            if not isinstance(f, dict):
                continue
            name = str(f.get('name', '')).strip()[:60]
            date = str(f.get('date', '')).strip()[:10]
            try:
                datetime.strptime(date, '%Y-%m-%d')
            except Exception:
                continue
            if not name:
                continue
            rows.append((name, date, str(f.get('client', ''))[:120], num(f.get('mo')), num(f.get('mat')),
                         num(f.get('nr')), str(f.get('source', ''))[:30], now()))
        if len(rows) > 2000:
            return {'error': 'Trop de factures.'}, 413
        with db() as c:
            for r in rows:
                c.execute('''INSERT INTO urssaf_factures(name,date,client,mo,mat,nr,source,updated_at)
                             VALUES(?,?,?,?,?,?,?,?)
                             ON CONFLICT(name) DO UPDATE SET date=excluded.date, client=excluded.client,
                             mo=excluded.mo, mat=excluded.mat, nr=excluded.nr, source=excluded.source,
                             updated_at=excluded.updated_at''', r)
            if payload.get('replace') and rows:
                # Excel est la reference : une ligne supprimee du Registre disparait aussi ici
                noms = [r[0] for r in rows]
                marks = ','.join('?' * len(noms))
                c.execute(f"DELETE FROM urssaf_factures WHERE name NOT IN ({marks}) AND COALESCE(source,'')<>'logiciel'", noms)
        return {'ok': True, 'count': len(rows)}

    # --- helpers de rapprochement avec les factures du logiciel de signature ---
    def norm(s):
        return re.sub(r'\s+', '', str(s or '')).upper()

    def montant(txt):
        s = re.sub(r'[^0-9,.\-]', '', str(txt or ''))
        if ',' in s and '.' in s:
            s = s.replace('.', '').replace(',', '.')
        else:
            s = s.replace(',', '.')
        try:
            return round(float(s), 2)
        except Exception:
            return 0.0

    def date_paris(iso):
        """Date locale (Europe/Paris) d'un horodatage UTC ISO."""
        try:
            d = datetime.fromisoformat(str(iso).replace('Z', '+00:00'))
            if d.tzinfo is None:
                d = d.replace(tzinfo=timezone.utc)
            try:
                from zoneinfo import ZoneInfo
                d = d.astimezone(ZoneInfo('Europe/Paris'))
            except Exception:
                d = d.astimezone(timezone(timedelta(hours=1)))
            return d.strftime('%Y-%m-%d')
        except Exception:
            return str(iso or '')[:10]

    # --- page Gestion (session administrateur) ---
    _pdf_cache = {}

    def canon(num):
        """'FC-2026-012' et 'FC26/0012' -> ('FC', 26, 12) : meme facture, ecritures differentes."""
        m = re.search(r'([A-Za-z]{1,4})[\s\-]?(\d{2,4})[\s\-/.](\d{1,6})', str(num or ''))
        if not m:
            return None
        return (m.group(1).upper(), int(m.group(2)) % 100, int(m.group(3)))

    def numeros_pdf(inv_id, data_url):
        """Numeros de facture lus dans le PDF importe (cache par facture)."""
        key = (inv_id, len(data_url or ''))
        if key in _pdf_cache:
            return _pdf_cache[key]
        res = []
        try:
            from pypdf import PdfReader
            import base64
            import io
            raw = base64.b64decode(str(data_url).split(',', 1)[-1])
            txt = '\n'.join((pg.extract_text() or '') for pg in PdfReader(io.BytesIO(raw)).pages[:3])
            for m in re.finditer(r'N\s*[\u00b0o\u00ba]\s*:?\s*([A-Za-z]{1,4}[\s\-]?\d{2,4}[\s\-/.]\d{1,6})', txt):
                c = canon(m.group(1))
                if c and c not in res:
                    res.append(c)
        except Exception:
            pass
        _pdf_cache[key] = res
        return res

    # --- page Gestion (session administrateur) ---
    @app.route('/api/gestion/urssaf', methods=['GET'])
    @admin_required
    def urssaf_list():
        with db() as c:
            splits = [dict(r) for r in c.execute('SELECT * FROM urssaf_factures ORDER BY date, name').fetchall()]
            invoices = [dict(r) for r in c.execute(
                'SELECT id, invoice_number, filename, amount, client_name, created_at, status, paid_at FROM invoices ORDER BY id').fetchall()]
            overrides = {r['cle']: r['mat'] for r in c.execute('SELECT cle, mat FROM urssaf_repartition').fetchall()}
            st = c.execute('SELECT payload FROM gestion_state WHERE id=1').fetchone()
        try:
            gdb = (json.loads(st['payload']).get('db') or {}) if st else {}
        except Exception:
            gdb = {}
        exclus = set(str(x) for x in (gdb.get('urssafExcludedExpenseIds') or []))
        achats = {}
        for e in (gdb.get('expenses') or []):
            if not isinstance(e, dict) or not e.get('jobId') or str(e.get('id')) in exclus:
                continue
            cat = str(e.get('category') or '').lower().replace('é', 'e')
            if not cat.startswith('materiel'):
                continue
            achats[str(e['jobId'])] = achats.get(str(e['jobId']), 0.0) + montant(e.get('amount'))
        marge = float(reglages().get('marge_materiel') or 0)
        clients = {str(x.get('id')): x.get('name', '') for x in (gdb.get('clients') or []) if isinstance(x, dict)}

        # 1) toutes les factures connues, du logiciel de signature ET importees a la main
        docs = []
        for inv in invoices:
            paye = (inv.get('status') == 'payee') or bool(inv.get('paid_at'))
            docs.append({'cle': 'inv:%s' % inv['id'], 'numero': (inv.get('invoice_number') or '').strip(),
                         'filename': inv.get('filename') or '', 'amount': montant(inv.get('amount')),
                         'client': inv.get('client_name') or '', 'paye': paye,
                         'date_paiement': date_paris(inv.get('paid_at')) if paye else '',
                         'emission': (inv.get('created_at') or '')[:10], 'canons': [canon(inv.get('invoice_number'))]})
        for m in (gdb.get('manualInvoices') or []):
            if not isinstance(m, dict):
                continue
            paye = m.get('status') == 'paid'
            docs.append({'cle': 'manual:%s' % m.get('id'), 'numero': '', 'filename': str(m.get('filename') or 'Facture PDF'),
                         'amount': montant(m.get('amount')), 'client': clients.get(str(m.get('clientId')), ''),
                         'paye': paye, 'date_paiement': str(m.get('paidAt') or '')[:10],
                         'emission': str(m.get('date') or '')[:10], 'pdf': m.get('attachmentData'), 'mid': m.get('id'), 'jobId': str(m.get('jobId') or ''),
                         'canons': None})

        # 2) rapprochement avec la repartition envoyee par Excel
        by_norm = {norm(s['name']): s for s in splits}
        by_canon = {}
        for s in splits:
            cs = canon(s['name'])
            if cs:
                by_canon.setdefault(cs, s)
        used = set()
        for d in docs:
            d['s'] = None
            k = norm(d['numero'])
            if k and k in by_norm:
                d['s'] = by_norm[k]
            else:
                fn = norm(d['filename'])
                for nk, s in by_norm.items():
                    if nk and nk in fn:
                        d['s'] = s
                        break
            if d['s'] is None:
                cans = d['canons']
                if cans is None:
                    cans = numeros_pdf(d.get('mid'), d.get('pdf')) if d.get('pdf') else []
                cans = [x for x in cans if x]
                cans += [canon(d['filename'])] if canon(d['filename']) else []
                for cx in cans:
                    if cx in by_canon:
                        d['s'] = by_canon[cx]
                        break
            if d['s'] is not None:
                used.add(d['s']['name'])
        # meme montant total, et un seul candidat : on rapproche aussi
        for d in docs:
            if d['s'] is not None or d['amount'] <= 0:
                continue
            cand = [s for s in splits if s['name'] not in used and abs(s['mo'] + s['mat'] + s['nr'] - d['amount']) < 0.011]
            autres = [x for x in docs if x is not d and x['s'] is None and abs(x['amount'] - d['amount']) < 0.011]
            if len(cand) == 1 and not autres:
                d['s'] = cand[0]
                used.add(cand[0]['name'])

        comptees, en_attente = [], []

        def ligne(d):
            s = d['s']
            row = {'cle': d['cle'], 'name': (s['name'] if s else (d['numero'] or d['filename'])),
                   'date': d['date_paiement'], 'emission': d['emission'], 'client': d['client']}
            total = d['amount']
            ach = achats.get(d.get('jobId') or '', 0.0)
            if d['cle'] in overrides:
                m = min(max(round(overrides[d['cle']], 2), 0.0), total)
                row.update({'mo': round(total - m, 2), 'mat': m, 'nr': 0.0, 'source': 'saisie manuelle', 'excel': False})
            elif ach > 0:
                m = min(round(ach * (1 + marge / 100.0), 2), total)
                row.update({'mo': round(total - m, 2), 'mat': m, 'nr': 0.0, 'excel': False,
                            'source': 'achats du chantier (%.2f EUR + %g %%)' % (ach, marge), 'achats': round(ach, 2)})
            elif s:
                row.update({'client': s.get('client') or d['client'], 'mo': s['mo'], 'mat': s['mat'], 'nr': s['nr'],
                            'source': s.get('source') or '', 'excel': True})
            else:
                row.update({'mo': 0.0, 'mat': 0.0, 'nr': total, 'source': 'a repartir', 'excel': False})
            return row

        for d in docs:
            if d['paye']:
                comptees.append(ligne(d))
            else:
                s = d['s']
                en_attente.append({'name': s['name'] if s else (d['numero'] or d['filename']), 'emission': d['emission'],
                                   'client': (s.get('client') if s else '') or d['client'],
                                   'total': round((s['mo'] + s['mat'] + s['nr']) if s else d['amount'], 2),
                                   'type': 'logiciel'})
        for s in splits:
            if s['name'] in used:
                continue
            if s.get('encaisse_le'):
                comptees.append({'cle': 'excel:%s' % s['name'], 'name': s['name'], 'date': s['encaisse_le'],
                                 'emission': s['date'], 'client': s.get('client') or '', 'mo': s['mo'], 'mat': s['mat'],
                                 'nr': s['nr'], 'origine': 'manuel', 'source': s.get('source') or '', 'excel': True})
            else:
                en_attente.append({'name': s['name'], 'emission': s['date'], 'client': s.get('client') or '',
                                   'total': round(s['mo'] + s['mat'] + s['nr'], 2), 'type': 'hors_logiciel'})
        for f in comptees:
            f.setdefault('origine', 'logiciel')
        comptees.sort(key=lambda f: (f['date'], f['name']))
        en_attente.sort(key=lambda f: (f['emission'], f['name']))
        last = max([s['updated_at'] for s in splits], default=None)
        return jsonify({'ok': True, 'factures': comptees, 'en_attente': en_attente,
                        'reglages': reglages(), 'last_sync': last})

    # Repartition saisie a la main (factures sans repartition Excel) : part MATERIEL revendu
    @app.route('/api/gestion/urssaf/repartition', methods=['PUT'])
    @admin_required
    def urssaf_repartition():
        p = request.get_json(silent=True)
        if not isinstance(p, dict) or not p.get('cle'):
            return {'error': 'Donnees invalides.'}, 400
        cle = str(p['cle'])[:120]
        with db() as c:
            if p.get('mat') in (None, ''):
                c.execute('DELETE FROM urssaf_repartition WHERE cle=?', (cle,))
            else:
                m = num(p['mat'])
                if m < 0 or m > 10000000:
                    return {'error': 'Montant invalide.'}, 400
                c.execute('INSERT INTO urssaf_repartition(cle,mat) VALUES(?,?) ON CONFLICT(cle) DO UPDATE SET mat=excluded.mat', (cle, m))
        return {'ok': True}

    # Annuler un paiement enregistre par erreur (factures du logiciel de signature)
    @app.route('/api/gestion/facture/<int:iid>/annuler-paiement', methods=['PUT'])
    @admin_required
    def facture_annuler_paiement(iid):
        with db() as c:
            row = c.execute('SELECT id FROM invoices WHERE id=?', (iid,)).fetchone()
            if not row:
                return {'error': 'Facture introuvable.'}, 404
            c.execute("UPDATE invoices SET status='en_attente', paid_at=NULL WHERE id=?", (iid,))
            c.execute('INSERT INTO invoice_events(invoice_id,event,at,user_agent) VALUES(?,?,?,?)',
                      (iid, 'paiement annule (marque payee par erreur)', now(), request.headers.get('User-Agent', '')[:250]))
        return {'ok': True}

    # Corriger la date de paiement d'une facture payee (ex. ancienne facture reglee le mois dernier)
    @app.route('/api/gestion/facture/<int:iid>/date-paiement', methods=['PUT'])
    @admin_required
    def facture_date_paiement(iid):
        p = request.get_json(silent=True)
        d = p.get('date') if isinstance(p, dict) else None
        try:
            datetime.strptime(str(d), '%Y-%m-%d')
        except Exception:
            return {'ok': False, 'error': 'Date invalide.'}, 400
        with db() as c:
            row = c.execute('SELECT id, status, paid_at FROM invoices WHERE id=?', (iid,)).fetchone()
            if not row:
                return {'ok': False, 'error': 'Facture introuvable.'}, 404
            if not (row['paid_at'] or row['status'] == 'payee'):
                return {'ok': False, 'error': "Cette facture n'est pas marquee payee."}, 409
            c.execute('UPDATE invoices SET paid_at=? WHERE id=?', (str(d) + 'T12:00:00+00:00', iid))
            c.execute('INSERT INTO invoice_events(invoice_id,event,at,user_agent) VALUES(?,?,?,?)',
                      (iid, 'date de paiement corrigee : ' + str(d), now(), request.headers.get('User-Agent', '')[:250]))
        return {'ok': True}

    # Corriger la date d'acceptation d'un devis accepte A LA MAIN (jamais un devis signe electroniquement)
    @app.route('/api/gestion/devis/<int:qid>/date-acceptation', methods=['PUT'])
    @admin_required
    def devis_date_acceptation(qid):
        p = request.get_json(silent=True)
        d = p.get('date') if isinstance(p, dict) else None
        try:
            datetime.strptime(str(d), '%Y-%m-%d')
        except Exception:
            return {'ok': False, 'error': 'Date invalide.'}, 400
        with db() as c:
            row = c.execute('SELECT id, status FROM quotes WHERE id=?', (qid,)).fetchone()
            if not row:
                return {'ok': False, 'error': 'Devis introuvable.'}, 404
            if row['status'] != 'accepte_manuellement':
                return {'ok': False, 'error': 'Seuls les devis acceptes a la main peuvent changer de date (la date de signature electronique ne se modifie pas).'}, 409
            c.execute('UPDATE quotes SET manually_accepted_at=? WHERE id=?', (str(d) + 'T12:00:00+00:00', qid))
            c.execute('INSERT INTO events(quote_id,event,at,user_agent) VALUES(?,?,?,?)',
                      (qid, 'date d acceptation corrigee : ' + str(d), now(), request.headers.get('User-Agent', '')[:250]))
        return {'ok': True}

    # --- Correction ponctuelle (17/12/2026) : vraies dates de paiement d'apres le releve Revolut ---
    # Une seule fois (drapeau en base), avec sauvegarde de la base avant. Sans effet si deja faite.
    def _corriger_dates_releve_revolut():
        FLAG = 'migr_releve_revolut_20261217'
        CORR = [('FC26/0894', 2250.0, '2026-10-26'), ('FC26/0522', 198.0, '2026-11-04'),
                ('FC26/0578', 280.0, '2026-11-05'), ('FC26/0922', 1220.0, '2026-11-17'),
                ('BL26/01024', 1570.0, '2026-11-20'), ('BL26/0729', 1300.0, '2026-11-24'),
                ('BL26/01047', 864.0, '2026-11-25')]
        try:
            with db() as c:
                if c.execute('SELECT 1 FROM urssaf_reglages WHERE key=?', (FLAG,)).fetchone():
                    return
                dbfile = c.execute('PRAGMA database_list').fetchone()[2]
            sauv = os.path.join(os.path.dirname(dbfile), 'signatures_avant_releve_20261217.db')
            if not os.path.exists(sauv):
                src = sqlite3.connect(dbfile)
                dst = sqlite3.connect(sauv)
                src.backup(dst)
                dst.close()
                src.close()
            with db() as c:
                ids = {}
                for num_, mont, d in CORR:
                    r = c.execute('SELECT id, amount, status, paid_at FROM invoices WHERE invoice_number=?', (num_,)).fetchone()
                    if r and abs(float(r['amount'] or 0) - mont) < 0.011 and (r['status'] == 'payee' or r['paid_at']):
                        c.execute('UPDATE invoices SET paid_at=? WHERE id=?', (d + 'T12:00:00+00:00', r['id']))
                        c.execute('INSERT INTO invoice_events(invoice_id,event,at,user_agent) VALUES(?,?,?,?)',
                                  (r['id'], 'date de paiement corrigee (releve Revolut) : ' + d, now(), 'migration'))
                        ids[r['id']] = d
                row = c.execute('SELECT payload FROM gestion_state WHERE id=1').fetchone()
                if row:
                    st = json.loads(row['payload'])
                    g = st.get('db', {})
                    banques = g.setdefault('banques', {})
                    for i in ids:
                        banques['s:%s' % i] = 'Revolut'
                        for x in g.get('income', []):
                            if str(x.get('sourceInvoiceId') or '') == str(i):
                                x['date'] = ids[i]
                    for m in g.get('manualInvoices', []):
                        if str(m.get('filename') or '') == 'Facture MR ARBEILLE Chauffage.pdf' and m.get('status') == 'paid' and abs(float(m.get('amount') or 0) - 295.0) < 0.011:
                            m['paidAt'] = '2026-12-08'
                            banques['m:%s' % m.get('id')] = 'Revolut'
                            for x in g.get('income', []):
                                if str(x.get('manualInvoiceId') or '') == str(m.get('id')) or ('Facture MR ARBEILLE Chauffage' in str(x.get('note') or '') and abs(float(x.get('amount') or 0) - 295.0) < 0.011):
                                    x['date'] = '2026-12-08'
                    c.execute('UPDATE gestion_state SET payload=?, updated_at=? WHERE id=1',
                              (json.dumps(st, ensure_ascii=False, separators=(',', ':')), now()))
                c.execute('INSERT INTO urssaf_reglages(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value', (FLAG, '1'))
        except Exception as e:
            print('[migration releve Revolut] non appliquee :', e)

    _corriger_dates_releve_revolut()

    # Telechargement reel du PDF d'une facture par le client (comme pour les devis) :
    # meme PDF que /facture-pdf/<token>, mais envoye en piece jointe pour forcer le telechargement.
    @app.route('/telecharger-facture/<token>')
    def telecharger_facture(token):
        rep = app.make_response(app.view_functions['invoice_pdf'](token))
        cd = rep.headers.get('Content-Disposition', '')
        if cd.startswith('inline'):
            cd = 'attachment' + cd[len('inline'):]
        elif not cd.startswith('attachment'):
            cd = 'attachment; filename="facture.pdf"'
        rep.headers['Content-Disposition'] = cd
        rep.headers['Cache-Control'] = 'no-store'
        return rep

    # Facture hors logiciel (jamais envoyee pour signature) : date d'encaissement saisie a la main
    @app.route('/api/gestion/urssaf/encaissement', methods=['PUT'])
    @admin_required
    def urssaf_encaissement():
        p = request.get_json(silent=True)
        if not isinstance(p, dict) or not p.get('name'):
            return {'error': 'Donnees invalides.'}, 400
        d = p.get('date')
        if d:
            try:
                datetime.strptime(str(d), '%Y-%m-%d')
            except Exception:
                return {'error': 'Date invalide.'}, 400
        with db() as c:
            cur = c.execute('UPDATE urssaf_factures SET encaisse_le=? WHERE name=?', (d or None, str(p['name'])))
        if cur.rowcount == 0:
            return {'error': 'Facture inconnue.'}, 404
        return {'ok': True}

    @app.route('/api/gestion/urssaf/reglages', methods=['PUT'])
    @admin_required
    def urssaf_reglages():
        p = request.get_json(silent=True)
        if not isinstance(p, dict):
            return {'error': 'Donnees invalides.'}, 400
        with db() as c:
            for k in REGLAGES_DEFAUT:
                if k in p:
                    v = num(p[k])
                    if v < 0 or v > 10000000:
                        return {'error': 'Valeur invalide pour ' + k}, 400
                    c.execute('INSERT INTO urssaf_reglages(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value',
                              (k, str(v)))
        return {'ok': True, 'reglages': reglages()}
