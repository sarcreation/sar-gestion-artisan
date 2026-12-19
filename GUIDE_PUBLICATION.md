# SAR Gestion Artisan – guide de publication

## Ce qui est prêt
- Le logiciel nettoyé (aucune de tes données, aucun nom, aucun IBAN, aucune adresse à toi).
- Premier lancement : le client crée son mot de passe, puis remplit « Mon entreprise » (nom, logo, SIRET, IBAN, mentions).
- Devis et factures en PDF avec un modèle neutre, envoi par e-mail avec le PDF en pièce jointe.
- Essai de 7 jours, puis clé de licence Gumroad (vérifiée en ligne, revérifiée toutes les semaines, 30 jours de tolérance sans internet).
- Programme Windows construit automatiquement par GitHub (gratuit), zip à télécharger.
- Modèle de page de téléchargement : `docs/index.html` (GitHub Pages).

## Ce que tu dois faire (je ne peux pas le faire à ta place : ce sont tes comptes)
1. **Gumroad** : crée un produit « abonnement annuel 10 € », active « Générer une clé de licence unique par vente ». Copie l'identifiant du produit (module clé de licence) et le lien de la page produit.
2. **licence.py** : remplace `PRODUCT_ID = 'A_REMPLIR'` et `URL_ACHAT = 'https://A_REMPLIR…'` par les tiens.
3. **GitHub** : crée un dépôt (public ou privé), envoie-y tout le contenu de ce dossier. Onglet *Actions* → « Construire le programme Windows » → *Run workflow*. Au bout de quelques minutes, télécharge `SAR-Gestion-Artisan-Windows.zip` (Artifacts). Pour une version publique : crée une *Release* avec ce zip.
4. **GitHub Pages** : active Pages sur le dossier `docs`, remplace les deux `A_REMPLIR` de `docs/index.html` par le lien du zip (Release) et le lien Gumroad.
5. **TikTok** : lien de la page dans la bio.
6. **Avant de vendre : teste toi-même** le zip sur un autre PC Windows (premier lancement, mot de passe, entreprise, un devis, un envoi d'e-mail, une activation avec une vraie clé d'essai Gumroad).

## Limites actuelles (à dire clairement aux clients)
- **Windows uniquement**, un ordinateur par client. Pas de téléphone pour l'instant.
- **Pas de signature en ligne ni de lien de paiement pour le client final** (il faudrait un serveur). Le client reçoit le PDF par e-mail et le renvoie signé avec « Bon pour accord » ; tu marques « accepté / payée » à la main.
- **Envoi d'e-mail** : le client doit renseigner son compte e-mail (page « Notifications », mot de passe d'application Gmail ou équivalent). Le mot de passe est rangé dans le coffre Windows.
- **Suivi URSSAF** pensé pour un micro-entrepreneur du bâtiment (taux modifiables dans Réglages).
- Programme **non signé** : Windows affichera un avertissement au premier lancement (expliqué dans le LISEZ-MOI et sur la page).
- Les prix du plan sont vides : le client les renseigne (« Mes références »).
- La protection de l'essai est simple (suffisante pour 10 €/an, pas inviolable).
- **Je n'ai pas pu tester sous Windows** : le programme a été construit et lancé sous Linux ; le premier test Windows est à faire avant de vendre.

## À vérifier avant de vendre (je ne suis ni juriste ni comptable)
- **Facturation électronique** (sources : service-public.gouv.fr, economie.gouv.fr) : depuis le 1er septembre 2026 toutes les entreprises doivent pouvoir *recevoir* des factures électroniques via une plateforme agréée ; l'*émission* devient obligatoire pour les micro-entreprises, TPE et PME au 1er septembre 2027. Une facture PDF par e-mail reste valable pour les clients particuliers ; pour les clients professionnels (syndics, sociétés), il faudra des factures Factur-X / UBL / CII transmises par une plateforme agréée. **Ce logiciel produit des PDF simples : il n'est pas une plateforme agréée.** Il faut le dire dans la présentation et prévoir une évolution avant septembre 2027.
- **Mention de TVA** : « TVA non applicable, art. 293 B du CGI » doit évoluer au 1er janvier 2027 vers une référence au CIBS ; l'ancienne mention reste tolérée pendant une période transitoire. Les sources que j'ai trouvées se contredisent sur le numéro d'article (L. 233-3 ou L. 223-3) : **vérifie sur impots.gouv.fr**. Le champ « Mention de TVA » est modifiable dans « Mon entreprise » (et ta propre version utilise encore l'ancienne mention).
- **Tes propres ventes** : micro-entrepreneur, déclare les abonnements dans ton chiffre d'affaires ; vérifie avec ta CMA / l'Urssaf que ton activité (artisan électricien) peut inclure la vente de logiciel (activité différente, éventuellement un code d'activité à ajouter) et la TVA sur tes ventes (Gumroad peut gérer la TVA des ventes à l'étranger, pas ta situation en France).
- **Conditions d'utilisation / de vente, mentions légales, politique de confidentialité** : à rédiger (modèles gratuits possibles, à faire relire). Les données restant chez le client, le risque RGPD est faible, mais précise-le.
- **Responsabilité** : précise que le logiciel aide à établir des documents et que le client reste responsable de leur contenu légal et fiscal.

## Script TikTok (30 à 45 s)
1. **0-3 s** (texte à l'écran) : « Artisan ? Fais tes devis en 2 minutes. »
2. **3-10 s** : capture de l'ouverture du logiciel, écran « Mon entreprise » : tu tapes le nom, tu glisses le logo.
3. **10-22 s** : nouveau devis : client, deux ou trois lignes, l'aperçu PDF se remplit en direct.
4. **22-30 s** : bouton « Envoyer au client » puis tableau de bord (encaissé, à encaisser).
5. **30-38 s** : le plan : tu poses des prises, le devis se remplit tout seul.
6. **38-45 s** : « Essai gratuit 7 jours, puis 10 €/an. Lien dans ma bio. »
Utilise uniquement des données fictives (Mme Martin, Dupont Électricité…). Je peux préparer les captures d'écran de démonstration avec ces données.
