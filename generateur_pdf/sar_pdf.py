# -*- coding: utf-8 -*-
"""SAR Gestion Artisan - génération des devis et factures en PDF.
build_pdf(doc, ent, logo_path=None) -> bytes.  Dépendance : reportlab uniquement."""
import io, os
from reportlab.pdfgen import canvas
from reportlab.lib.utils import ImageReader, simpleSplit
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.colors import HexColor, white, black

HERE = os.path.dirname(os.path.abspath(__file__))
FONTS = os.path.join(HERE, 'fonts')
PW, PH = 595.28, 841.89
M = 36.0
_ok = False

def _fonts():
    global _ok
    if _ok: return
    for n, f in (('C', 'Carlito-Regular'), ('C-B', 'Carlito-Bold'), ('C-I', 'Carlito-Italic'), ('C-BI', 'Carlito-BoldItalic')):
        pdfmetrics.registerFont(TTFont(n, os.path.join(FONTS, f + '.ttf')))
    pdfmetrics.registerFontFamily('C', normal='C', bold='C-B', italic='C-I', boldItalic='C-BI')
    _ok = True

def eur(v):
    s = '{:,.2f}'.format(float(v or 0)).replace(',', ' ').replace('.', ',')
    return s + ' €'

def qte(v):
    v = float(v or 0)
    return str(int(v)) if v == int(v) else ('%g' % v).replace('.', ',')

def _couleur(ent):
    try:
        return HexColor(ent.get('couleur') or '#1F3A5F')
    except Exception:
        return HexColor('#1F3A5F')

def build_pdf(doc, ent, logo_path=None):
    _fonts()
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=(PW, PH))
    kind = doc.get('kind', 'devis')
    titre = 'DEVIS' if kind == 'devis' else 'FACTURE'
    c.setTitle('%s %s' % (titre.capitalize(), doc.get('numero', ''))); c.setAuthor(ent.get('nom') or 'SAR Gestion Artisan')
    col = _couleur(ent)
    state = {'y': PH - M, 'page': 1}

    def txt(x, y, s, size=10, bold=False, italic=False, color=black, align='l'):
        f = 'C-BI' if bold and italic else 'C-B' if bold else 'C-I' if italic else 'C'
        c.setFont(f, size); c.setFillColor(color)
        if align == 'r': c.drawRightString(x, y, s)
        elif align == 'c': c.drawCentredString(x, y, s)
        else: c.drawString(x, y, s)

    def para(x, y, s, w, size=10, bold=False, lead=None, color=black):
        f = 'C-B' if bold else 'C'
        lead = lead or size * 1.25
        n = 0
        for bloc in str(s or '').split('\n'):
            for ln in (simpleSplit(bloc, f, size, w) or ['']):
                txt(x, y - n * lead, ln, size, bold, color=color); n += 1
        return n * lead

    def entete():
        y = PH - M
        x0 = M
        if logo_path and os.path.exists(logo_path):
            try:
                im = ImageReader(logo_path); iw, ih = im.getSize(); h = 56.0; w = min(130.0, h * iw / ih); h = w * ih / iw
                c.drawImage(im, M, y - h, w, h, mask='auto', preserveAspectRatio=True); x0 = M + w + 12
            except Exception:
                pass
        txt(x0, y - 14, ent.get('nom') or 'Mon entreprise', 16, True, color=col)
        yy = y - 29
        for l in [ent.get('dirigeant'), ent.get('adresse'), ent.get('cp_ville'),
                  ' · '.join(z for z in [ent.get('tel'), ent.get('email')] if z)]:
            if l:
                txt(x0, yy, l, 9.5); yy -= 11.5
        # bloc titre à droite
        c.setFillColor(col); c.roundRect(PW - M - 175, y - 58, 175, 58, 6, stroke=0, fill=1)
        txt(PW - M - 87.5, y - 24, titre, 20, True, color=white, align='c')
        txt(PW - M - 87.5, y - 42, 'N° ' + str(doc.get('numero', '')), 11, color=white, align='c')
        c.setStrokeColor(col); c.setLineWidth(1.2); c.line(M, y - 72, PW - M, y - 72)
        return y - 72

    def pied():
        c.setStrokeColor(HexColor('#B0B7C3')); c.setLineWidth(0.5); c.line(M, 62, PW - M, 62)
        mentions = []
        ident = ' – '.join(z for z in [ent.get('nom'), ent.get('forme'), ('SIRET ' + ent['siret']) if ent.get('siret') else ''] if z)
        if ident: mentions.append(ident)
        if ent.get('assurance'): mentions.append(ent['assurance'])
        if ent.get('mentions'): mentions.append(ent['mentions'])
        yy = 52
        for m in mentions:
            for ln in simpleSplit(m, 'C', 7.5, PW - 2 * M)[:2]:
                txt(PW / 2, yy, ln, 7.5, color=HexColor('#555555'), align='c'); yy -= 9
        txt(PW - M, 18, 'Page %d' % state['page'], 8, color=HexColor('#777777'), align='r')

    def nouvelle_page():
        pied(); c.showPage(); state['page'] += 1
        state['y'] = entete() - 18

    state['y'] = entete() - 18
    y = state['y']

    # dates + client
    cl = doc.get('client') or {}
    bx, bw = PW - M - 230, 230
    lignes_cl = [cl.get('nom'), cl.get('adresse'), cl.get('cp_ville'), cl.get('email')]
    lignes_cl = [l for l in lignes_cl if l]
    h = 22 + 13 * len(lignes_cl)
    c.setFillColor(HexColor('#F2F5F9')); c.setStrokeColor(HexColor('#C9D1DC')); c.roundRect(bx, y - h, bw, h, 6, stroke=1, fill=1)
    txt(bx + 10, y - 15, 'CLIENT', 8, True, color=col)
    for i, l in enumerate(lignes_cl):
        txt(bx + 10, y - 29 - i * 13, l, 10.5 if i == 0 else 10, bold=(i == 0))
    d = [('Date', doc.get('date', ''))]
    if kind == 'devis' and doc.get('validite'): d.append(('Valable jusqu’au', doc['validite']))
    for i, (a, b) in enumerate(d):
        txt(M, y - 15 - i * 15, a + ' :', 10, True); txt(M + 92, y - 15 - i * 15, b, 10)
    y -= max(h, 15 * len(d) + 6) + 16

    objet = doc.get('objet') if kind == 'devis' else doc.get('intervention')
    if objet:
        txt(M, y, 'Objet :', 10, True)
        n = para(M + 42, y, objet, PW - 2 * M - 42, 10)
        y -= max(n, 13) + 10

    # tableau
    xs = [M, M + 62, PW - M - 175, PW - M - 120, PW - M - 52, PW - M]
    def tete(y):
        c.setFillColor(col); c.rect(M, y - 18, PW - 2 * M, 18, stroke=0, fill=1)
        txt(M + 6, y - 13, 'Réf.', 9, True, color=white); txt(xs[1] + 4, y - 13, 'Désignation', 9, True, color=white)
        txt(xs[3] - 6, y - 13, 'Qté', 9, True, color=white, align='r'); txt(xs[4] - 6, y - 13, 'Prix unit.', 9, True, color=white, align='r'); txt(xs[5] - 6, y - 13, 'Total HT', 9, True, color=white, align='r')
        return y - 18
    y = tete(y)
    total = 0.0; zebra = False
    for l in doc.get('lignes', []):
        t = l.get('type', 'ligne')
        if t == 'ligne':
            lab = simpleSplit(str(l.get('label', '')), 'C', 9.5, xs[2] - xs[1] - 8) or ['']
            hh = max(15, 4 + 11.5 * len(lab))
        else:
            lab = simpleSplit(str(l.get('label', '')), 'C-B', 10, PW - 2 * M - 12) or ['']
            hh = 6 + 12.5 * len(lab)
        if y - hh < 190:
            nouvelle_page(); y = tete(state['y'])
        if t == 'ligne':
            if zebra:
                c.setFillColor(HexColor('#F6F8FB')); c.rect(M, y - hh, PW - 2 * M, hh, stroke=0, fill=1)
            zebra = not zebra
            tot = round(float(l.get('pu', 0)) * float(l.get('qte', 1)), 2); total += tot
            txt(M + 6, y - 12, str(l.get('ref') or ''), 8.5, color=HexColor('#666666'))
            for i, s in enumerate(lab): txt(xs[1] + 4, y - 12 - i * 11.5, s, 9.5)
            txt(xs[3] - 6, y - 12, qte(l.get('qte')), 9.5, align='r'); txt(xs[4] - 6, y - 12, eur(l.get('pu')), 9.5, align='r'); txt(xs[5] - 6, y - 12, eur(tot), 9.5, True, align='r')
        else:
            c.setFillColor(HexColor('#DCE6F2') if t == 'section' else HexColor('#EEF2F7')); c.rect(M, y - hh, PW - 2 * M, hh, stroke=0, fill=1)
            for i, s in enumerate(lab): txt(M + 6, y - 12 - i * 12.5, s, 10, True, color=col)
        c.setStrokeColor(HexColor('#E1E6ED')); c.setLineWidth(0.4); c.line(M, y - hh, PW - M, y - hh)
        y -= hh
    total = round(total, 2)

    # totaux
    if y < 230: nouvelle_page(); y = state['y']
    y -= 14
    tx = PW - M - 200
    def ligne_tot(lbl, val, gras=False, fond=None):
        nonlocal y
        if fond:
            c.setFillColor(fond); c.rect(tx, y - 18, 200, 20, stroke=0, fill=1)
        txt(tx + 8, y - 12, lbl, 10.5, gras, color=white if fond else black); txt(PW - M - 8, y - 12, val, 10.5, gras, color=white if fond else black, align='r'); y -= 21
    ligne_tot('Total HT', eur(total), True)
    txt(tx + 8, y - 8, ent.get('tva_mention') or 'TVA non applicable, art. 293 B du CGI', 8, italic=True, color=HexColor('#555555')); y -= 16
    if kind == 'facture':
        ac = float(doc.get('acompte') or 0)
        if ac: ligne_tot('Acompte déjà versé', '- ' + eur(ac))
        ligne_tot('NET À PAYER', eur(total - ac), True, col)
    else:
        pct = int(doc.get('acompte_pct') or 0)
        ligne_tot('TOTAL À PAYER', eur(total), True, col)
        if pct: txt(tx + 8, y - 8, 'Acompte à la commande (%d %%) : %s' % (pct, eur(total * pct / 100.0)), 9.5, True); y -= 14

    # conditions + banque + signature
    yb = min(y - 10, 300)
    gauche = []
    cp = ent.get('conditions') or ('Paiement à réception de facture.' if kind == 'facture' else '')
    if cp: gauche.append(cp)
    if ent.get('iban'): gauche.append('Règlement par virement :\nIBAN : %s%s' % (ent['iban'], ('\nBIC : ' + ent['bic']) if ent.get('bic') else ''))
    yy = yb
    for g in gauche:
        n = para(M, yy, g, 270, 9.5); yy -= n + 8
    if kind == 'devis':
        sx = PW - M - 230
        c.setStrokeColor(HexColor('#9AA5B5')); c.setLineWidth(0.8); c.roundRect(sx, yb - 92, 230, 98, 6, stroke=1, fill=0)
        txt(sx + 10, yb - 6, 'Bon pour accord', 10.5, True, color=col)
        txt(sx + 10, yb - 20, 'Date et signature précédées de « Bon pour accord »', 8, color=HexColor('#555555'))
    pied(); c.showPage(); c.save()
    return buf.getvalue()
