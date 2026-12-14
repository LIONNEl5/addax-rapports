// Version PC (Windows ou autre) sans GitHub : lit les réglages dans
// reglages.json (à côté de ce dossier), puis enchaîne préparation et envoi.
// Lancé toutes les 30 min par le Planificateur de tâches.
'use strict';
const fs = require('fs');
const path = require('path');
const { execFileSync } = require('child_process');

const root = path.join(__dirname, '..');
const file = path.join(root, 'reglages.json');
if (!fs.existsSync(file)) { console.error('Fichier manquant : ' + file); process.exit(1); }
const r = JSON.parse(fs.readFileSync(file, 'utf8'));
const env = Object.assign({}, process.env, {
  GMAIL_USER: r.GMAIL_USER,
  GMAIL_APP_PASSWORD: String(r.GMAIL_APP_PASSWORD || '').replace(/\s/g, ''),
  ADAR_PRIVATE: JSON.stringify(r.ADAR_PRIVATE),
  DRY_RUN: r.DRY_RUN ? '1' : '',
  CHROME_PATH: r.CHROME_PATH || '',
  SOFFICE_PATH: r.SOFFICE_PATH || '',
  TARGET_DATE: r.TARGET_DATE || '',  // essai : JJ/MM/AAAA
  ANY_PERIOD: r.ANY_PERIOD ? '1' : '' // essai : bruts couvrant plusieurs jours
});

// Uniquement du lundi au vendredi, de 6 h 30 à 12 h 30 (heure du PC).
const now = new Date();
const day = now.getDay(), mins = now.getHours() * 60 + now.getMinutes();
const manual = process.argv.includes('--maintenant');
if (!manual && (day === 0 || day === 6 || mins < 6 * 60 + 25 || mins > 12 * 60 + 35)) process.exit(0);

const log = path.join(root, 'journal.txt');
const run = step => {
  try {
    const out = execFileSync(process.execPath, [path.join(__dirname, 'run.js'), step], { env, encoding: 'utf8' });
    fs.appendFileSync(log, `${now.toISOString()} ${step}: ${out}`);
    if (manual) console.log(`[${step}] ${out}`);
  } catch (e) {
    const msg = `${e.stdout || ''}${e.stderr || e.message}`;
    fs.appendFileSync(log, `${now.toISOString()} ${step} ERREUR: ${msg}\n`);
    if (manual) console.log(`[${step}] ERREUR : ${msg}`);
  }
};
run(manual ? 'prepare' : 'auto');
run('send');
