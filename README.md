# ADAR : rapports Addax automatiques

## Chaque jour ouvré (heure du Cameroun)
1. **05 h** : la plateforme envoie les 6 rapports bruts de la veille (Excel) à la boîte Gmail.
2. **06 h 30** : GitHub Actions récupère les bruts, génère les 3 rapports et envoie un e-mail « [ADAR] Validation ».
   Si un brut manque, le programme réessaie toutes les 30 min et envoie une alerte à partir de 9 h.
3. **Réponse « OK »** à l'e-mail de validation.
4. **À partir de 8 h** (ou dès le « OK » s'il arrive plus tard) : réponse dans le fil « Driving behavior Report », avec les 3 rapports validés.
Le lundi, c'est le rapport du vendredi qui est traité.

## Réglages
- `config.json` : heure d'envoi, préfixe d'objet des bruts.
- Secrets GitHub : `GMAIL_USER`, `GMAIL_APP_PASSWORD` (mot de passe d'application Google) et `ADAR_PRIVATE` (JSON : `to`, `cc`, `addax_thread_subject`, `greeting_name`, `signature`). Aucune adresse n'est stockée dans le dépôt.
- Variable GitHub `DRY_RUN=1` : mode test, l'e-mail final part vers GMAIL_USER seulement.
- Lancement manuel : onglet Actions → « Rapports Addax » → Run workflow (date facultative).

## App de téléversement (sur le PC)
Double-cliquer sur `lancer-app.bat` (ou `npm run app`) : la page http://localhost:3000 s'ouvre.
1. Glisser les 6 bruts : 5 Excel (Vehicle daily use, Driver trips, Acceleration/Deceleration, Trips with start location, Idling and stops) et le `report.csv` des excès de vitesse. Chaque fichier est reconnu à son contenu, pas à son nom.
2. Cliquer « Générer les 3 rapports », puis télécharger les 2 Excel et le PDF avec l'en-tête Addax.

Chrome est nécessaire pour le PDF (chemin lu dans `reglages.json` → `CHROME_PATH`, sinon emplacement Windows habituel). L'app n'est accessible que depuis ce PC.

## Générer à la main
`node src/generate.js <dossier_bruts> <dossier_sortie>` : accepte les .xlsx (export manuel), les .xls (export programmé) et report.csv.

Prérequis locaux : Node 18+, `npm install`, Google Chrome, LibreOffice (pour les .xls).
