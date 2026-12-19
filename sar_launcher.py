# -*- coding: utf-8 -*-
"""Lanceur de SAR Gestion Artisan : range les données dans le profil de l'utilisateur, démarre le serveur local
et ouvre le navigateur. Utilisé par le programme Windows (SAR-Gestion-Artisan.exe)."""
import os, sys, socket, threading, time, webbrowser
from pathlib import Path


def _dossier_donnees():
    base = os.environ.get('LOCALAPPDATA') or str(Path.home() / '.local' / 'share')
    d = Path(base) / 'SAR Gestion Artisan' / 'data'
    d.mkdir(parents=True, exist_ok=True)
    return d


def _port_libre(pref=8766):
    for p in [pref] + list(range(8767, 8790)):
        with socket.socket() as s:
            s.settimeout(0.3)
            if s.connect_ex(('127.0.0.1', p)) != 0:
                return p
    return pref


def _deja_lance(port=8766):
    try:
        import urllib.request
        with urllib.request.urlopen('http://127.0.0.1:%d/health' % port, timeout=1.5) as r:
            return r.status == 200 and b'sar-gestion-artisan' in r.read()
    except Exception:
        return False


def main():
    if getattr(sys, 'frozen', False):
        os.chdir(getattr(sys, '_MEIPASS', os.path.dirname(sys.executable)))
    if _deja_lance():
        webbrowser.open('http://127.0.0.1:8766/gestion')
        print('SAR Gestion Artisan est déjà ouvert : je rouvre la page.')
        time.sleep(2)
        return
    os.environ['SAR_DATA_DIR'] = str(_dossier_donnees())
    port = _port_libre()
    os.environ['SAR_PORT'] = str(port)
    print('=' * 60)
    print('  SAR Gestion Artisan')
    print('  Le logiciel s\'ouvre dans ton navigateur.')
    print('  Laisse cette fenêtre ouverte pendant que tu travailles.')
    print('  Pour arrêter le logiciel : ferme cette fenêtre.')
    print('  Tes données sont dans : %s' % os.environ['SAR_DATA_DIR'])
    print('=' * 60)
    threading.Thread(target=lambda: (time.sleep(2.5), webbrowser.open('http://127.0.0.1:%d/gestion' % port)), daemon=True).start()
    import runpy
    runpy.run_module('app', run_name='__main__')


if __name__ == '__main__':
    main()
