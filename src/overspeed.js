// Rapport 3 : Over speeding with duration (detailed) en PDF.
// On ouvre la page ADDAX_REPORT.html de Lionnel dans Chrome sans interface,
// on lui passe les lignes (même format que report.csv) via sa propre
// fonction renderReport(), puis on imprime en PDF : le rendu est identique
// à celui obtenu avec le bouton "Imprimer / Exporter en PDF".
'use strict';
const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');
const { DATE_RE, flatColumns, toDDMMYY } = require('./common');

const TEMPLATE = path.join(__dirname, '..', 'templates', 'ADDAX_REPORT.html');
const pad = n => String(n).padStart(2, '0');

// Les heures lues par ExcelJS sont des dates "UTC" qui portent l'heure locale.
function fmtDateTime(dateCellText, v) {
  const d4 = String(dateCellText).trim().split(' ')[0];
  const [dd, mm, yy] = d4.split('/');
  const date = `${dd}/${mm}/${yy.length === 2 ? '20' + yy : yy}`;
  if (v instanceof Date) return `${date} ${pad(v.getUTCHours())}:${pad(v.getUTCMinutes())}:${pad(v.getUTCSeconds())}`;
  if (typeof v === 'number') { // numéro de série Excel
    const s = Math.round((v % 1) * 86400);
    return `${date} ${pad(Math.floor(s / 3600))}:${pad(Math.floor(s / 60) % 60)}:${pad(s % 60)}`;
  }
  const t = String(v || '').trim().split(' ').pop();
  return `${date} ${t}`;
}

function durationToSec(v) {
  if (typeof v === 'number') return String(Math.round(v < 1 ? v * 86400 : v));
  const p = String(v || '').trim().split(':').map(Number);
  if (p.length === 3) return String(p[0] * 3600 + p[1] * 60 + p[2]);
  return String(v || '');
}

// Lit l'export Excel des excès de vitesse et produit des lignes au format CSV.
async function rowsFromXlsx(p) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(p);
  const ws = wb.worksheets[0];
  const c = flatColumns(ws);
  if (!c) throw new Error('En-têtes introuvables dans le rapport Over speeding');
  const rows = [];
  ws.eachRow({ includeEmpty: false }, (row, n) => {
    if (n <= c.hdrRow) return;
    const a = row.getCell(1).value;
    if (!a || !DATE_RE.test(String(a).trim())) return;
    const g = k => (c[k] ? row.getCell(c[k]).value : '');
    rows.push({
      EVENT_START_DAY_TIME: fmtDateTime(a, g('start')),
      EVENT_END_DAY_TIME: fmtDateTime(a, g('end')),
      EVENT_DURATION_SEC: durationToSec(g('duration')),
      EVENT_DISTANCE: String(g('distance') ?? ''),
      G_BB_VEHICLE_ID: String(g('vehicleId') || ''),
      V_NICK_NAME: String(g('nickname') || ''),
      VEHICLE_GROUP: String(g('group') || ''),
      DT_BB_DRIVER_ID: String(g('driverId') || ''),
      DRIVER_NAME: String(g('driver') || ''),
      DRIVE_TYPE: String(g('tripType') || ''),
      ADDRESS: String(g('address') || ''),
      TOP_SPEED: String(g('topSpeed') ?? '')
    });
  });
  return rows;
}

// Lecteur CSV repris de l'app (report.csv exporté de la plateforme).
function rowsFromCsv(p) {
  const text = fs.readFileSync(p, 'utf8').replace(/^﻿/, '');
  const rows = []; let row = [], field = '', q = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (q) { if (ch === '"') { if (text[i + 1] === '"') { field += '"'; i++; } else q = false; } else field += ch; }
    else if (ch === '"') q = true;
    else if (ch === ',') { row.push(field); field = ''; }
    else if (ch === '\n') { row.push(field); rows.push(row); row = []; field = ''; }
    else if (ch !== '\r') field += ch;
  }
  if (field.length || row.length) { row.push(field); rows.push(row); }
  while (rows.length && rows[rows.length - 1].every(v => v === '')) rows.pop();
  const h = rows[0].map(x => x.trim());
  return rows.slice(1).map(r => Object.fromEntries(h.map((k, i) => [k, r[i] ?? ''])));
}

async function buildOverspeedPdf(srcPath, outDir, { chromePath, reportDate } = {}) {
  const rows = srcPath.toLowerCase().endsWith('.csv') ? rowsFromCsv(srcPath) : await rowsFromXlsx(srcPath);
  const puppeteer = require('puppeteer-core');
  const browser = await puppeteer.launch({
    executablePath: chromePath || process.env.CHROME_PATH || '/usr/bin/google-chrome',
    args: ['--no-sandbox', '--disable-gpu']
  });
  try {
    const page = await browser.newPage();
    await page.goto(require('url').pathToFileURL(TEMPLATE).href, { waitUntil: 'load' });
    await page.evaluate(r => renderReport(r), rows); // fonction de l'app
    // Aucun événement : la page affiche quand même l'en-tête et un tableau vide.
    if (!rows.length) {
      await page.evaluate(() => {
        document.getElementById('uploadWrap').style.display = 'none';
        document.getElementById('pageShell').style.display = 'block';
        document.getElementById('tableBody').innerHTML =
          '<tr><td colspan="12">Aucun excès de vitesse sur la période.</td></tr>';
      });
    }
    await page.emulateMediaType('print');
    const ddmmyy = reportDate || (rows[0] ? toDDMMYY(rows[0].EVENT_START_DAY_TIME.split(' ')[0]) : '');
    const name = `Over speeding with duration (detailed) ${ddmmyy}`.trim() + '.pdf';
    await page.pdf({ path: path.join(outDir, name), preferCSSPageSize: true, printBackground: true });
    return { name, events: rows.length };
  } finally {
    await browser.close();
  }
}

module.exports = { buildOverspeedPdf, rowsFromXlsx, rowsFromCsv };
