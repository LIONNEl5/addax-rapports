// Chaîne quotidienne.
//   node src/run.js prepare : récupère les bruts dans Gmail, génère les 3
//                             rapports et envoie l'e-mail de validation.
//   node src/run.js send    : si la validation a reçu « OK » et qu'il est
//                             8 h passées, répond à tous dans le fil Addax.
// Variables d'environnement : GMAIL_USER, GMAIL_APP_PASSWORD,
//   DRY_RUN=1 (facultatif : tout est envoyé à GMAIL_USER seulement),
//   TARGET_DATE=JJ/MM/AAAA (facultatif : forcer la journée traitée).
'use strict';
const fs = require('fs');
const os = require('os');
const path = require('path');
const { ImapFlow } = require('imapflow');
const nodemailer = require('nodemailer');
const { simpleParser } = require('mailparser');
const ExcelJS = require('exceljs');
const config = require('./config');
const { generate, KINDS, toXlsx } = require('./generate');
const { bodyHtml, bodyText } = require('./message');

const USER = process.env.GMAIL_USER;
const PASS = process.env.GMAIL_APP_PASSWORD;
const DRY = process.env.DRY_RUN === '1' || process.env.DRY_RUN === 'true';
const VALIDATION_TAG = '[ADAR] Validation';
const SENT_LABEL = 'ADAR-envoye';
const pad = n => String(n).padStart(2, '0');

// ---------- Dates (heure du Cameroun) ----------
function localNow() { return new Date(Date.now() + config.timezone_offset_hours * 3600e3); }
function targetDate() {
  if (process.env.TARGET_DATE) {
    const [d, m, y] = process.env.TARGET_DATE.split('/').map(Number);
    return { y, m, d };
  }
  const now = localNow();
  const back = now.getUTCDay() === 1 ? 3 : 1; // lundi -> vendredi
  const t = new Date(now.getTime() - back * 86400e3);
  return { y: t.getUTCFullYear(), m: t.getUTCMonth() + 1, d: t.getUTCDate() };
}
const fmt = t => `${pad(t.d)}/${pad(t.m)}/${t.y}`;
const sameDay = (s, t) => {
  const m = String(s || '').match(/(\d{2})\/(\d{2})\/(\d{4}|\d{2})/);
  if (!m) return false;
  const y = m[3].length === 2 ? 2000 + Number(m[3]) : Number(m[3]);
  return Number(m[1]) === t.d && Number(m[2]) === t.m && y === t.y;
};

// Mode essai : accepte un brut dont la période contient la journée visée.
const ANY_PERIOD = process.env.ANY_PERIOD === 'true' || process.env.ANY_PERIOD === '1';
const toNum = s => {
  const m = String(s || '').match(/(\d{2})\/(\d{2})\/(\d{4}|\d{2})/);
  if (!m) return null;
  const y = m[3].length === 2 ? 2000 + Number(m[3]) : Number(m[3]);
  return y * 10000 + Number(m[2]) * 100 + Number(m[1]);
};
const inRange = (from, to, t) => {
  const v = t.y * 10000 + t.m * 100 + t.d, a = toNum(from), b = toNum(to);
  return a !== null && b !== null && a <= v && v <= b;
};

// ---------- Gmail ----------
async function imap() {
  const client = new ImapFlow({ host: 'imap.gmail.com', port: 993, secure: true, auth: { user: USER, pass: PASS }, logger: false });
  try {
    await client.connect();
  } catch (e) {
    const detail = [e.responseText, e.serverResponseCode, e.code].filter(Boolean).join(' | ');
    if (e.authenticationFailed || /AUTHENTICATIONFAILED|Invalid credentials/i.test(detail)) {
      throw new Error('Connexion Gmail refusée : vérifie GMAIL_USER, le mot de passe d\'application (16 lettres, sans espaces) ' +
        'et que l\'accès IMAP est autorisé. Détail : ' + detail);
    }
    throw new Error('Connexion Gmail impossible : ' + (detail || e.message));
  }
  const boxes = await client.list();
  const all = boxes.find(b => b.specialUse === '\\All');
  await client.mailboxOpen(all ? all.path : 'INBOX');
  return client;
}
async function search(client, raw) {
  let uids;
  try {
    uids = await client.search({ gmailRaw: raw }, { uid: true });
  } catch (e) {
    throw new Error(`Recherche Gmail refusée (${raw}) : ${e.responseText || e.message}`);
  }
  return (uids || []).sort((a, b) => b - a); // plus récents d'abord
}
async function fetchParsed(client, uid) {
  const msg = await client.fetchOne(uid, { source: true, labels: true }, { uid: true });
  const parsed = await simpleParser(msg.source);
  parsed.uid = uid;
  parsed.gmLabels = [...(msg.labels || [])];
  return parsed;
}
function smtp() {
  return nodemailer.createTransport({ host: 'smtp.gmail.com', port: 465, secure: true, auth: { user: USER, pass: PASS } });
}
const validationSubject = t => `${VALIDATION_TAG} - rapports Addax du ${fmt(t)}`;

// ---------- prepare ----------
async function inspect(file) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(file);
  const title = String(wb.worksheets[0].getCell(1, 1).value || '').trim();
  const kind = KINDS.find(([, re]) => re.test(title));
  let range = '';
  for (let r = 1; r <= 10 && !range; r++) {
    const v = String(wb.worksheets[0].getCell(r, 1).value || '');
    if (v.includes('From date:')) range = v;
  }
  const m = range.match(/From date:\s*(\S+)\s+To date:\s*(\S+)/);
  return { kind: kind && kind[0], from: m && m[1], to: m && m[2] };
}

async function prepare({ quietMissing = false } = {}) {
  config.require();
  const t = targetDate();
  const client = await imap();
  try {
    if ((await search(client, `subject:"${validationSubject(t)}"`)).length) {
      console.log('Validation déjà envoyée pour', fmt(t)); return;
    }
    const work = fs.mkdtempSync(path.join(os.tmpdir(), 'adar-run-'));
    const cand = path.join(work, 'candidats'), inDir = path.join(work, 'bruts'), outDir = path.join(work, 'finaux');
    [cand, inDir, outDir].forEach(d => fs.mkdirSync(d));

    const uids = await search(client, `subject:"${config.platform_subject_prefix}" has:attachment -from:me -subject:"[ADAR] Validation" newer_than:${ANY_PERIOD ? 30 : 6}d`);
    const chosen = {};
    for (const uid of uids) {
      const mail = await fetchParsed(client, uid);
      for (const a of mail.attachments || []) {
        if (!/\.(xlsx?|csv)$/i.test(a.filename || '')) continue;
        const raw = path.join(cand, `${uid}-${a.filename}`);
        fs.writeFileSync(raw, a.content);
        const xlsx = /\.csv$/i.test(raw) ? null : toXlsx(raw, cand);
        if (!xlsx) continue;
        const info = await inspect(xlsx);
        if (!info.kind || chosen[info.kind]) continue;
        const ok = ANY_PERIOD ? inRange(info.from, info.to, t) : (sameDay(info.from, t) && sameDay(info.to, t));
        if (ok) {
          chosen[info.kind] = xlsx; // le plus récent l'emporte
          fs.copyFileSync(xlsx, path.join(inDir, `${info.kind}.xlsx`));
        }
      }
    }
    const missing = KINDS.map(k => k[0]).filter(k => !chosen[k]);
    if (missing.length) {
      const alertSubject = `[ADAR] Rapports bruts manquants pour le ${fmt(t)}`;
      if (quietMissing && (localNow().getUTCHours() < 9 ||
          (await search(client, `subject:"${alertSubject}"`)).length)) {
        console.log('Bruts manquants (nouvel essai plus tard) :', missing.join(', '));
        return;
      }
      await smtp().sendMail({
        from: USER, to: USER,
        subject: alertSubject,
        text: `Je n'ai pas trouvé dans ta boîte les rapports bruts suivants pour le ${fmt(t)} :\n- ${missing.join('\n- ')}\n\n` +
          'Vérifie la programmation sur la plateforme. Je réessaie toutes les 30 minutes jusqu\'à 12 h 30. ' +
          'Tu peux aussi relancer « prepare » depuis GitHub (onglet Actions).'
      });
      console.log('Alerte envoyée, bruts manquants :', missing.join(', '));
      return;
    }

    const s = await generate(inDir, outDir);
    const del = s.idlingDeleted.length
      ? s.idlingDeleted.map(x => `  - ${x.name} (${x.km} km)`).join('\n') : '  (aucune)';
    await smtp().sendMail({
      from: USER, to: USER,
      subject: validationSubject(t),
      text:
        `Rapports Addax du ${fmt(t)} prêts.\n\n` +
        `Réponds « OK » à cet e-mail pour les envoyer ` +
        `${DRY ? '(MODE TEST : envoi vers toi seulement)' : 'dans le fil « ' + config.addax_thread_subject + ' »'} ` +
        `à ${config.send_hour} h (ou dès ta réponse si elle arrive après ${config.send_hour} h).\n` +
        `Sans réponse, rien n'est envoyé.\n\n` +
        `Destinataires : ${config.to.join(', ')}\nCopie : ${(config.cc || []).join(', ')}\n\n` +
        `Contrôle :\n  - Driving behavior : ${s.vehicles} véhicules\n  - Idling and stops : ${s.idlingKept} chauffeurs\n` +
        `  - Feuilles supprimées (< 0,2 km) :\n${del}\n  - Over speeding : ${s.overspeedEvents} événements\n`,
      attachments: s.files.map(f => ({ filename: f, path: path.join(outDir, f) }))
    });
    console.log('Validation envoyée pour', fmt(t), s);
  } finally {
    await client.logout().catch(() => {});
  }
}

// Indique au workflow s'il faut installer LibreOffice et lancer la préparation.
async function needsPrepare() {
  const t = targetDate();
  const client = await imap();
  try {
    const done = (await search(client, `subject:"${validationSubject(t)}"`)).length > 0;
    const out = process.env.GITHUB_OUTPUT;
    if (out) fs.appendFileSync(out, `needed=${done ? 'no' : 'yes'}\n`);
    console.log('Préparation nécessaire :', !done);
  } finally {
    await client.logout().catch(() => {});
  }
}

// ---------- send ----------
async function send() {
  config.require();
  const t = targetDate();
  const now = localNow();
  const client = await imap();
  try {
    const vUids = await search(client, `subject:"${validationSubject(t)}" from:${USER}`);
    const validations = [];
    for (const uid of vUids) {
      const m = await fetchParsed(client, uid);
      if (m.subject === validationSubject(t)) validations.push(m);
    }
    const validation = validations[validations.length - 1]; // le 1er envoyé
    if (!validation) { console.log('Aucune validation préparée pour', fmt(t)); return; }
    if (validations.some(v => v.gmLabels.includes(SENT_LABEL))) { console.log('Déjà envoyé pour', fmt(t)); return; }

    // Validé = une réponse de Lionnel à l'e-mail de validation qui commence par « OK ».
    let approved = false;
    const ids = new Set(validations.map(v => v.messageId));
    for (const uid of await search(client, `subject:"${validationSubject(t)}" newer_than:4d`)) {
      const r = await fetchParsed(client, uid);
      if (ids.has(r.messageId)) continue;
      const refs = [].concat(r.inReplyTo || [], r.references || []);
      if (!refs.some(x => ids.has(x))) continue;
      const from = (r.from && r.from.value[0] && r.from.value[0].address || '').toLowerCase();
      if (from !== USER.toLowerCase()) continue;
      const first = String(r.text || '').trim().split(/\r?\n/)[0].trim().toUpperCase();
      if (config.validation_reply_words.some(w => first.startsWith(w))) { approved = true; break; }
    }
    if (!approved) { console.log('Pas encore de « OK » pour', fmt(t)); return; }
    if (now.getUTCHours() < config.send_hour) { console.log('Validé, envoi prévu à', config.send_hour, 'h'); return; }

    // Dernier message du fil Addax, pour y répondre.
    const thread = await search(client, `subject:"${config.addax_thread_subject}" -subject:"[ADAR]"`);
    let parent = null;
    for (const uid of thread) {
      const m = await fetchParsed(client, uid);
      if (!parent || (m.date && parent.date && m.date > parent.date)) parent = m;
      if (parent && thread.indexOf(uid) >= 5) break;
    }
    const baseSubject = parent ? parent.subject : config.addax_thread_subject;
    const subject = /^re:/i.test(baseSubject) ? baseSubject : `Re: ${baseSubject}`;
    const references = parent ? [].concat(parent.references || [], parent.messageId).filter(Boolean) : undefined;

    await smtp().sendMail({
      from: USER,
      to: DRY ? USER : config.to,
      cc: DRY ? undefined : (config.cc || []),
      subject: DRY ? `[TEST] ${subject}` : subject,
      inReplyTo: parent ? parent.messageId : undefined,
      references,
      html: bodyHtml(config.greeting_name, t, config.signature),
      text: bodyText(config.greeting_name, t, config.signature),
      attachments: validation.attachments.map(a => ({ filename: a.filename, content: a.content, contentType: a.contentType }))
    });
    await client.messageFlagsAdd(String(validation.uid), [SENT_LABEL], { uid: true, useLabels: true });
    console.log('Envoyé', DRY ? '(test)' : '', 'pour', fmt(t));
  } finally {
    await client.logout().catch(() => {});
  }
}

if (!USER || !PASS) { console.error('GMAIL_USER et GMAIL_APP_PASSWORD sont requis'); process.exit(1); }
const cmd = process.argv[2];
({ prepare: () => prepare(), auto: () => prepare({ quietMissing: true }), send, 'needs-prepare': needsPrepare })[cmd]?.().catch(e => { console.error(e.message + (e.responseText ? ' | ' + e.responseText : '')); process.exit(1); })
  ?? (console.error('Usage : node src/run.js prepare|auto|send|needs-prepare'), process.exit(1));
