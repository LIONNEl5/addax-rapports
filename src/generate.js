// Usage : node src/generate.js <dossier_bruts> <dossier_sortie>
// Reconnaît chaque rapport brut à son titre (cellule A1), quel que soit le nom
// du fichier, convertit les .xls en .xlsx avec LibreOffice, puis produit les
// 3 rapports finaux.
'use strict';
const fs = require('fs');
const path = require('path');
const { execFileSync } = require('child_process');
const ExcelJS = require('exceljs');
const { buildBehavior } = require('./behavior');
const { buildIdling } = require('./idling');
const { buildOverspeedPdf } = require('./overspeed');
const { reportDateFromWorkbook } = require('./common');

const KINDS = [
  ['usage', /^vehicle daily use - by driver/i],
  ['tripsD', /^driver trips \(detailed\)/i],
  ['accel', /^acceleration \/ deceleration events/i],
  ['overspeed', /^over speeding with duration/i],
  ['tripsStart', /^trips with start location/i],
  ['idling', /^idling and stops by vehicle and trip/i]
];

// Convertit un .xls en .xlsx (renvoie le chemin .xlsx). Un .xlsx est renvoyé tel quel.
function toXlsx(file, tmpDir) {
  if (/\.xlsx$/i.test(file)) return file;
  execFileSync(process.env.SOFFICE_PATH || 'soffice', ['--headless', '--convert-to', 'xlsx', '--outdir', tmpDir, file], { stdio: 'ignore' });
  const out = path.join(tmpDir, path.basename(file).replace(/\.xls$/i, '.xlsx'));
  if (!fs.existsSync(out)) throw new Error('Conversion impossible : ' + file);
  return out;
}

async function classify(inDir) {
  const tmpDir = fs.mkdtempSync(path.join(require('os').tmpdir(), 'adar-'));
  const found = {};
  let date = null;
  for (const f of fs.readdirSync(inDir)) {
    let p = path.join(inDir, f);
    if (/\.csv$/i.test(f)) { found.overspeedCsv = p; continue; }
    if (/\.xls$/i.test(f)) p = toXlsx(p, tmpDir);
    else if (!/\.xlsx$/i.test(f)) continue;
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(p);
    const title = String(wb.worksheets[0].getCell(1, 1).value || '').trim();
    const kind = KINDS.find(([, re]) => re.test(title));
    if (!kind) { console.warn('Ignoré (titre inconnu) :', f, '→', title); continue; }
    found[kind[0]] = p;
    date = date || reportDateFromWorkbook(wb);
  }
  return { found, date };
}

async function generate(inDir, outDir) {
  fs.mkdirSync(outDir, { recursive: true });
  const { found, date } = await classify(inDir);
  // L'excès de vitesse peut venir de l'Excel ou du report.csv.
  const missing = KINDS.map(k => k[0])
    .filter(k => !found[k] && !(k === 'overspeed' && found.overspeedCsv));
  if (missing.length) throw new Error('Rapports bruts manquants : ' + missing.join(', '));

  const behavior = await buildBehavior(found);
  await behavior.workbook.xlsx.writeFile(path.join(outDir, behavior.name));

  const idling = await buildIdling(found.idling);
  await idling.workbook.xlsx.writeFile(path.join(outDir, idling.name));

  const pdf = await buildOverspeedPdf(found.overspeedCsv || found.overspeed, outDir,
    { reportDate: date && date.ddmmyy });

  const summary = {
    date: date && date.raw,
    files: [behavior.name, idling.name, pdf.name],
    vehicles: behavior.vehicles,
    idlingKept: idling.kept.length,
    idlingDeleted: idling.deleted,
    overspeedEvents: pdf.events
  };
  fs.writeFileSync(path.join(outDir, 'summary.json'), JSON.stringify(summary, null, 2));
  return summary;
}

module.exports = { generate, KINDS, toXlsx };

if (require.main === module) {
  const [inDir, outDir] = process.argv.slice(2);
  generate(inDir, outDir || 'out')
    .then(s => console.log(JSON.stringify(s, null, 2)))
    .catch(e => { console.error(e.message); process.exit(1); });
}
