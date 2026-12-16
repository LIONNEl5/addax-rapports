// App web locale : on téléverse les rapports bruts (5 Excel + report.csv des
// excès de vitesse), le programme produit les 3 rapports finaux avec l'en-tête
// Addax, et on les télécharge.
// Lancement : node src/app.js  puis ouvrir http://localhost:3000
'use strict';
const http = require('http');
const fs = require('fs');
const os = require('os');
const path = require('path');
const { execFile } = require('child_process');
const ExcelJS = require('exceljs');
const { generate, KINDS, toXlsx } = require('./generate');

const ROOT = path.join(__dirname, '..');
const PORT = Number(process.env.PORT) || 3000;
const MAX_BODY = 80 * 1024 * 1024;

// Chrome (pour le PDF) et LibreOffice (pour les .xls) : réglages.json, puis
// variables d'environnement, puis emplacements Windows habituels.
function setupPaths() {
  const file = path.join(ROOT, 'reglages.json');
  let r = {};
  try { r = JSON.parse(fs.readFileSync(file, 'utf8')); } catch (_) { /* facultatif */ }
  const first = list => list.find(p => p && fs.existsSync(p));
  process.env.CHROME_PATH = process.env.CHROME_PATH || r.CHROME_PATH || first([
    'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe',
    'C:\\Program Files (x86)\\Google\\Chrome\\Application\\chrome.exe',
    path.join(process.env.LOCALAPPDATA || '', 'Google\\Chrome\\Application\\chrome.exe'),
    '/usr/bin/google-chrome', '/usr/bin/chromium',
    '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'
  ]) || '';
  process.env.SOFFICE_PATH = process.env.SOFFICE_PATH || r.SOFFICE_PATH || first([
    'C:\\Program Files\\LibreOffice\\program\\soffice.exe'
  ]) || 'soffice';
}

function send(res, code, type, body) {
  res.writeHead(code, { 'Content-Type': type, 'Cache-Control': 'no-store' });
  res.end(body);
}

function readBody(req) {
  return new Promise((resolve, reject) => {
    const chunks = []; let size = 0;
    req.on('data', c => {
      size += c.length;
      if (size > MAX_BODY) { reject(new Error('Fichiers trop volumineux')); req.destroy(); return; }
      chunks.push(c);
    });
    req.on('end', () => resolve(Buffer.concat(chunks)));
    req.on('error', reject);
  });
}

// Une seule génération à la fois (Chrome et les dossiers temporaires).
let busy = Promise.resolve();

async function handleGenerate(req, res) {
  const { files } = JSON.parse((await readBody(req)).toString('utf8'));
  if (!Array.isArray(files) || !files.length) throw new Error('Aucun fichier reçu');
  const work = fs.mkdtempSync(path.join(os.tmpdir(), 'adar-app-'));
  const inDir = path.join(work, 'bruts');
  const outDir = path.join(work, 'finaux');
  fs.mkdirSync(inDir);
  try {
    files.forEach((f, i) => {
      const ext = (String(f.name).match(/\.(xlsx|xls|csv)$/i) || [''])[0].toLowerCase();
      if (!ext) throw new Error('Format non pris en charge : ' + f.name + ' (attendu .xlsx, .xls ou .csv)');
      fs.writeFileSync(path.join(inDir, `brut${i + 1}${ext}`), Buffer.from(f.data, 'base64'));
    });
    if (files.filter(f => /\.csv$/i.test(f.name)).length > 1) throw new Error('Un seul fichier CSV (excès de vitesse) est attendu');
    const run = busy.then(() => generate(inDir, outDir));
    busy = run.catch(() => {});
    const summary = await run;
    const out = summary.files.map(name => ({
      name, data: fs.readFileSync(path.join(outDir, name)).toString('base64')
    }));
    send(res, 200, 'application/json', JSON.stringify({ summary, files: out }));
  } finally {
    fs.rmSync(work, { recursive: true, force: true });
  }
}

// Reconnaît un fichier à son titre (cellule A1), comme le générateur.
async function handleIdentify(req, res) {
  const { name, data } = JSON.parse((await readBody(req)).toString('utf8'));
  const buf = Buffer.from(data, 'base64');
  if (/\.csv$/i.test(name)) {
    const head = buf.toString('utf8', 0, 2000).replace(/^\uFEFF/, '');
    const ok = /EVENT_START_DAY_TIME/.test(head) && /DT_BB_DRIVER_ID/.test(head);
    return send(res, 200, 'application/json', JSON.stringify(ok ? { kind: 'overspeedCsv' } : { error: 'CSV non reconnu (colonnes EVENT_START_DAY_TIME… attendues)' }));
  }
  if (!/\.xlsx?$/i.test(name)) return send(res, 200, 'application/json', JSON.stringify({ error: 'Format non pris en charge' }));
  const work = fs.mkdtempSync(path.join(os.tmpdir(), 'adar-id-'));
  try {
    let p = path.join(work, /\.xls$/i.test(name) ? 'f.xls' : 'f.xlsx');
    fs.writeFileSync(p, buf);
    p = toXlsx(p, work);
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(p);
    const title = String(wb.worksheets[0].getCell(1, 1).value || '').trim();
    const kind = KINDS.find(([, re]) => re.test(title));
    send(res, 200, 'application/json', JSON.stringify(kind ? { kind: kind[0], title } : { error: 'Rapport non reconnu : « ' + title + ' »' }));
  } finally {
    fs.rmSync(work, { recursive: true, force: true });
  }
}

const server = http.createServer(async (req, res) => {
  try {
    if (req.method === 'GET' && (req.url === '/' || req.url === '/index.html')) {
      return send(res, 200, 'text/html; charset=utf-8', fs.readFileSync(path.join(ROOT, 'app', 'index.html')));
    }
    if (req.method === 'GET' && req.url === '/logo.png') {
      return send(res, 200, 'image/png', fs.readFileSync(path.join(ROOT, 'assets', 'logo_addax.png')));
    }
    if (req.method === 'POST' && req.url === '/api/identify') return await handleIdentify(req, res);
    if (req.method === 'POST' && req.url === '/api/generate') return await handleGenerate(req, res);
    send(res, 404, 'text/plain; charset=utf-8', 'Introuvable');
  } catch (e) {
    console.error(e);
    send(res, 400, 'application/json', JSON.stringify({ error: e.message }));
  }
});

setupPaths();
// 127.0.0.1 : l'app n'est accessible que depuis ce PC.
server.listen(PORT, '127.0.0.1', () => {
  const url = `http://localhost:${PORT}`;
  console.log(`App ADAR prête : ${url}  (Ctrl+C pour arrêter)`);
  if (!process.env.CHROME_PATH) console.warn('Attention : Chrome introuvable, le PDF ne pourra pas être produit. Renseignez CHROME_PATH dans reglages.json.');
  if (process.argv.includes('--ouvrir')) {
    const cmd = process.platform === 'win32' ? ['cmd', ['/c', 'start', '', url]]
      : process.platform === 'darwin' ? ['open', [url]] : ['xdg-open', [url]];
    execFile(cmd[0], cmd[1], () => {});
  }
});
