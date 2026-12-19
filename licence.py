# -*- coding: utf-8 -*-
"""SAR Gestion Artisan - essai gratuit et licence Gumroad.
A REMPLIR avant de diffuser : PRODUCT_ID (Gumroad > produit > Contenu > module « clé de licence ») et URL_ACHAT."""
import json, os, hmac, hashlib, time, urllib.request, urllib.parse
from datetime import datetime, timezone, timedelta
from pathlib import Path

PRODUCT_ID = 'de3f_QT1NCq22sgiDY-yhg=='
URL_ACHAT = 'https://chacal15.gumroad.com/l/sar-gestion-artisan'
TRIAL_DAYS = 7
RECHECK_DAYS = 7      # on revérifie la clé en ligne au plus une fois par semaine
GRACE_DAYS = 30       # sans internet, la licence reste valable 30 jours après la dernière vérification
_SEL = b'sar-gestion-artisan-licence-v1'


def _now():
    return datetime.now(timezone.utc)


def _sig(d):
    body = json.dumps({k: d[k] for k in sorted(d) if k != 'sig'}, sort_keys=True, ensure_ascii=False).encode()
    return hmac.new(_SEL, body, hashlib.sha256).hexdigest()


def _second_fichier():
    base = os.environ.get('APPDATA') or str(Path.home() / '.config')
    return Path(base) / 'SAR Gestion Artisan' / 'licence.json'


def _lire(f):
    try:
        d = json.loads(Path(f).read_text(encoding='utf-8'))
        if hmac.compare_digest(str(d.get('sig', '')), _sig(d)):
            return d
    except Exception:
        pass
    return None


def _ecrire(f, d):
    d = dict(d); d['sig'] = _sig(d)
    try:
        Path(f).parent.mkdir(parents=True, exist_ok=True)
        Path(f).write_text(json.dumps(d, ensure_ascii=False), encoding='utf-8')
    except Exception:
        pass


class Licence:
    def __init__(self, data_dir):
        self.f1 = Path(data_dir) / 'licence.json'
        self.f2 = _second_fichier()
        self._charger()

    def _charger(self):
        a, b = _lire(self.f1), _lire(self.f2)
        cands = [x for x in (a, b) if x]
        if not cands:
            d = {'debut': _now().isoformat(timespec='seconds')}
        else:
            # on garde la date de début la plus ancienne et la clé la plus récente
            d = dict(min(cands, key=lambda x: x.get('debut', '9')))
            for x in cands:
                if x.get('cle') and (not d.get('cle') or x.get('verifie', '') > d.get('verifie', '')):
                    d['cle'] = x['cle']; d['verifie'] = x.get('verifie', ''); d['invalide'] = x.get('invalide', False)
        self.d = d
        self._sauver()

    def _sauver(self):
        _ecrire(self.f1, self.d); _ecrire(self.f2, self.d)

    # ---- état ----
    def statut(self):
        n = _now()
        debut = datetime.fromisoformat(self.d['debut'])
        if debut > n + timedelta(days=1):      # horloge reculée : on ne rallonge pas l'essai
            debut = n
        reste = TRIAL_DAYS - (n - debut).days
        cle = self.d.get('cle')
        if cle and not self.d.get('invalide'):
            v = self.d.get('verifie')
            try:
                age = (n - datetime.fromisoformat(v)).days if v else 999
            except Exception:
                age = 999
            if age <= GRACE_DAYS:
                return {'etat': 'active', 'cle': cle[:4] + '…' + cle[-4:], 'recheck': age >= RECHECK_DAYS}
            return {'etat': 'verif', 'cle': cle[:4] + '…' + cle[-4:], 'recheck': True}
        if reste > 0:
            return {'etat': 'essai', 'jours': reste, 'expire_invalide': bool(self.d.get('invalide'))}
        return {'etat': 'expire', 'jours': 0, 'invalide': bool(self.d.get('invalide'))}

    def autorise(self):
        return self.statut()['etat'] in ('essai', 'active', 'verif')

    # ---- Gumroad ----
    @staticmethod
    def _verifier_gumroad(cle):
        if PRODUCT_ID == 'A_REMPLIR':
            return {'ok': False, 'erreur': 'Le produit n’est pas encore configuré par l’éditeur.'}
        data = urllib.parse.urlencode({'product_id': PRODUCT_ID, 'license_key': cle, 'increment_uses_count': 'false'}).encode()
        req = urllib.request.Request('https://api.gumroad.com/v2/licenses/verify', data=data, method='POST')
        try:
            with urllib.request.urlopen(req, timeout=15) as r:
                j = json.loads(r.read().decode('utf-8'))
        except urllib.error.HTTPError as e:   # 404 = clé inconnue
            try:
                j = json.loads(e.read().decode('utf-8'))
            except Exception:
                return {'ok': False, 'erreur': 'Clé non reconnue.'}
        except Exception:
            return {'ok': False, 'reseau': True, 'erreur': 'Impossible de joindre le serveur de licences. Vérifie ta connexion internet.'}
        if not j.get('success'):
            return {'ok': False, 'erreur': 'Clé non reconnue.'}
        p = j.get('purchase') or {}
        if p.get('refunded') or p.get('chargebacked'):
            return {'ok': False, 'erreur': 'Cette licence a été remboursée ou contestée.'}
        if p.get('subscription_ended_at') or p.get('subscription_failed_at'):
            return {'ok': False, 'erreur': 'Cet abonnement est terminé ou le paiement a échoué.'}
        return {'ok': True}

    def activer(self, cle):
        cle = (cle or '').strip()
        if len(cle) < 8 or len(cle) > 80:
            return {'ok': False, 'erreur': 'Clé invalide.'}
        r = self._verifier_gumroad(cle)
        if r.get('ok'):
            self.d.update({'cle': cle, 'verifie': _now().isoformat(timespec='seconds'), 'invalide': False}); self._sauver()
        return r

    def reverifier(self):
        cle = self.d.get('cle')
        if not cle:
            return
        r = self._verifier_gumroad(cle)
        if r.get('ok'):
            self.d.update({'verifie': _now().isoformat(timespec='seconds'), 'invalide': False}); self._sauver()
        elif not r.get('reseau') and 'configuré' not in r.get('erreur', ''):
            self.d['invalide'] = True; self._sauver()
