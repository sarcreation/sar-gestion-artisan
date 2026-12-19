# -*- coding: utf-8 -*-
"""Construit le programme Windows (dossier + zip) avec PyInstaller. Lancé par GitHub Actions ou à la main sous Windows."""
import os, sys, shutil, subprocess, zipfile
SEP = os.pathsep
ici = os.path.dirname(os.path.abspath(__file__))
os.chdir(ici)
datas = [('templates', 'templates'), ('static', 'static'), ('generateur_pdf', 'generateur_pdf'), ('sar_gestion.html', '.')]
cmd = [sys.executable, '-m', 'PyInstaller', '--noconfirm', '--clean', '--onedir', '--name', 'SAR-Gestion-Artisan', '--console']
for a, b in datas:
    cmd += ['--add-data', a + SEP + b]
hid = ['app', 'documents_api', 'urssaf_api', 'licence', 'waitress', 'pypdf', 'reportlab.pdfbase._fontdata']
if os.name == 'nt':
    hid += ['keyring.backends.Windows', 'win32ctypes.core']
for h in hid:
    cmd += ['--hidden-import', h]
cmd += ['--exclude-module', 'pkg_resources', '--exclude-module', 'setuptools', '--collect-submodules', 'reportlab', '--collect-submodules', 'keyring', 'sar_launcher.py']
subprocess.check_call(cmd)
dist = os.path.join('dist', 'SAR-Gestion-Artisan')
open(os.path.join(dist, 'LISEZ-MOI.txt'), 'w', encoding='utf-8').write(
    "SAR Gestion Artisan\r\n\r\n1. Double-clique sur SAR-Gestion-Artisan.exe\r\n"
    "2. Si Windows affiche « Windows a protégé votre ordinateur » : clique sur « Informations complémentaires » puis « Exécuter quand même ».\r\n"
    "3. Le logiciel s'ouvre dans ton navigateur. Au premier lancement, choisis un mot de passe puis remplis « Mon entreprise ».\r\n\r\n"
    "Tes données restent sur ton ordinateur (dossier %LOCALAPPDATA%\\SAR Gestion Artisan).\r\n")
out = 'SAR-Gestion-Artisan-Windows.zip'
with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
    for root, _, files in os.walk(dist):
        for f in files:
            p = os.path.join(root, f)
            z.write(p, os.path.join('SAR-Gestion-Artisan', os.path.relpath(p, dist)))
print('OK ->', out)
