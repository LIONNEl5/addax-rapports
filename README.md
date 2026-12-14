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

## Générer à la main
`node src/generate.js <dossier_bruts> <dossier_sortie>` : accepte les .xlsx (export manuel), les .xls (export programmé) et report.csv.

Prérequis locaux : Node 18+, `npm install`, Google Chrome, LibreOffice (pour les .xls).
