// Diagnostic : node src\diag.js
// Teste la connexion Gmail et les recherches, et affiche les erreurs complètes.
'use strict';
const fs = require('fs');
const path = require('path');
const { ImapFlow } = require('imapflow');

const r = JSON.parse(fs.readFileSync(path.join(__dirname, '..', 'reglages.json'), 'utf8'));
const show = e => console.log('  ERREUR :', e.message, '|', e.responseText || '', '|', e.serverResponseCode || '', '|', e.code || '');

(async () => {
  console.log('1. Utilisateur :', r.GMAIL_USER, '| mot de passe :', String(r.GMAIL_APP_PASSWORD || '').replace(/\s/g, '').length, 'caractères');
  const c = new ImapFlow({ host: 'imap.gmail.com', port: 993, secure: true, logger: false,
    auth: { user: r.GMAIL_USER, pass: String(r.GMAIL_APP_PASSWORD || '').replace(/\s/g, '') } });
  try { await c.connect(); console.log('2. Connexion Gmail : OK'); }
  catch (e) { console.log('2. Connexion Gmail : ÉCHEC'); show(e); return; }
  try {
    const boxes = await c.list();
    const all = boxes.find(b => b.specialUse === '\\All');
    console.log('3. Dossier « Tous les messages » :', all ? all.path : 'introuvable');
    await c.mailboxOpen(all ? all.path : 'INBOX');
    for (const q of ['subject:ADAR has:attachment newer_than:30d', 'subject:"Driving behavior Report"']) {
      try { const u = await c.search({ gmailRaw: q }, { uid: true }); console.log(`4. Recherche « ${q} » :`, u.length, 'messages'); }
      catch (e) { console.log(`4. Recherche « ${q} » : ÉCHEC`); show(e); }
    }
  } catch (e) { show(e); }
  await c.logout().catch(() => {});
})();
