// Rapport 2 : Idling and stops by vehicle and trip (daily)
// Logique reprise de ADDAX_REPORT.html (onglet "Idling & Stops (XLSX)") :
// une feuille par chauffeur, feuilles < 0,2 km supprimées, thème gris/rouge.
// Ajout : l'en-tête Addax (logos + titre) sur la première feuille.
'use strict';
const ExcelJS = require('exceljs');
const { reportDateFromWorkbook } = require('./common');
const { addHeader } = require('./header');

const XLSX_RED = 'FF595959';   // nom repris de l'app (couleur réelle : gris foncé)
const XLSX_BLACK = 'FFE2231A'; // nom repris de l'app (couleur réelle : rouge Addax)
const XLSX_GRAY = 'FFF5F5F5';
const XLSX_BLUE_ORIG = 'FF6495ED';
const XLSX_GRAYS = 'FFEEECE1';
const XLSX_GOLD_ORIG = 'FFDAA520';
const HEADER_ROWS = 8; // le bloc "Driver:" commence ligne 9 sur la 1re feuille

function sanitizeSheetName(name, existingNames) {
  let clean = (name || 'Feuille')
    .replace(/[\/\\?*\[\]:]/g, m => (m === '[' ? '(' : m === ']' ? ')' : '-'))
    .replace(/\s+/g, ' ')
    .trim();
  if (!clean) clean = 'Feuille';
  clean = clean.slice(0, 31);
  let finalName = clean;
  let i = 2;
  while (existingNames.has(finalName)) {
    const suffix = ` (${i})`;
    finalName = clean.slice(0, 31 - suffix.length) + suffix;
    i++;
  }
  existingNames.add(finalName);
  return finalName;
}

function cleanFont(cell, rowNumber, src) {
  const base = cell.font || {};
  const text = (cell.value !== null && cell.value !== undefined) ? String(cell.value).trim() : '';
  const boldPrefixes = ['Driver:', 'Vehicle:', 'Group:', 'Nickname:', 'Summary:', 'Daily total:', 'Visits:', 'Duration:'];
  let bold = boldPrefixes.some(p => text.startsWith(p)) || rowNumber === 1;
  if (!bold && rowNumber > 1) {
    const aboveText = src.getCell(rowNumber - 1, 1).value;
    if (aboveText && String(aboveText).trim().startsWith('Summary:')) bold = true;
  }
  return {
    name: base.name || 'Tahoma', size: base.size || 8,
    color: base.color || { argb: 'FF000000' },
    bold, italic: false, strike: false, underline: 'none'
  };
}

function applyXlsxTheme(ws, skipTitleRow) {
  if (!skipTitleRow) {
    const a1 = ws.getCell(1, 1);
    a1.font = Object.assign({}, a1.font, { bold: true, color: { argb: XLSX_BLACK } });
    ws.getRow(1).eachCell(cell => {
      if (cell.value === 'ADDAX PETROLEUM') {
        cell.font = Object.assign({}, cell.font, { bold: true, color: { argb: XLSX_BLACK } });
      }
      const b = cell.border || {};
      cell.border = Object.assign({}, b, { bottom: { style: 'medium', color: { argb: XLSX_BLACK } } });
    });
  }
  ws.eachRow(row => {
    row.eachCell(cell => {
      const fill = cell.fill;
      if (fill && fill.fgColor && fill.fgColor.argb === XLSX_BLUE_ORIG) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: XLSX_RED } };
        cell.font = Object.assign({}, cell.font, { bold: true, color: { argb: 'FFFFFFFF' } });
      } else if (fill && fill.fgColor && fill.fgColor.argb === XLSX_GOLD_ORIG) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: XLSX_GRAY } };
        cell.font = Object.assign({}, cell.font, { bold: true, color: { argb: 'FF1A1A1A' } });
      }
    });
  });
  // Cellules vides restées aux couleurs d'origine (bleu au-dessus de "Max
  // speed", doré en fin de "Daily total") : on les aligne sur le thème.
  ws.eachRow(row => {
    row.eachCell({ includeEmpty: true }, cell => {
      const f = cell.fill;
      const empty = cell.value === null || cell.value === '';
      if (empty && f && f.fgColor && f.fgColor.argb === XLSX_BLUE_ORIG) {
        cell.fill = { type: 'pattern', pattern: 'none' };
      } else if (empty && f && f.fgColor && f.fgColor.argb === XLSX_GOLD_ORIG) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: XLSX_GRAY } };
      }
    });
  });
  ws.properties = ws.properties || {};
  ws.properties.tabColor = { argb: XLSX_GRAYS };
}

async function buildIdling(srcPath) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(srcPath);
  const date = reportDateFromWorkbook(wb);

  const infos = [];
  wb.worksheets.forEach(ws => {
    let driverName = null, driverRow = null;
    for (let r = 1; r <= 12; r++) {
      const v = ws.getCell(r, 1).value;
      if (v && String(v).startsWith('Driver:')) {
        driverName = String(v).replace('Driver:', '').trim();
        driverRow = r;
        break;
      }
    }
    let totalKm = null;
    for (let r = ws.rowCount; r >= Math.max(ws.rowCount - 6, 1); r--) {
      const v = ws.getCell(r, 1).value;
      if (v && String(v).startsWith('Summary')) {
        const fv = ws.getCell(r + 1, 6).value;
        totalKm = (typeof fv === 'number') ? fv : null;
        break;
      }
    }
    infos.push({ sheet: ws, driverName, driverRow, totalKm });
  });

  const kept = infos.filter(x => x.totalKm !== null && x.totalKm >= 0.2);
  const deleted = infos.filter(x => !(x.totalKm !== null && x.totalKm >= 0.2));

  const existingNames = new Set();
  kept.forEach(x => { x.finalName = sanitizeSheetName(x.driverName || x.sheet.name, existingNames); });

  const outWb = new ExcelJS.Workbook();
  kept.forEach((x, idx) => {
    const src = x.sheet;
    const dst = outWb.addWorksheet(x.finalName);
    const withHeader = idx === 0 && x.driverRow;
    // 1re feuille : on retire le titre d'origine (lignes avant "Driver:") et on
    // décale le contenu pour laisser la place à l'en-tête Addax.
    const off = withHeader ? (HEADER_ROWS + 1 - x.driverRow) : 0;
    const firstKept = withHeader ? x.driverRow : 1;

    if (src.columns) dst.columns = src.columns.map(c => ({ width: c ? c.width : undefined }));

    src.eachRow({ includeEmpty: true }, (row, rowNumber) => {
      if (rowNumber < firstKept) return;
      const dstRow = dst.getRow(rowNumber + off);
      row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
        const dstCell = dstRow.getCell(colNumber);
        dstCell.value = cell.value;
        dstCell.font = cleanFont(cell, rowNumber, src);
        if (cell.fill) dstCell.fill = cell.fill;
        if (cell.border) dstCell.border = cell.border;
        if (cell.alignment) dstCell.alignment = cell.alignment;
        if (cell.numFmt) dstCell.numFmt = cell.numFmt;
      });
      if (row.height) dstRow.height = row.height;
      dstRow.commit();
    });

    (src.model.merges || []).forEach(range => {
      const m = range.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
      if (!m) return;
      const r1 = +m[2], r2 = +m[4];
      if (r1 < firstKept) return;
      try { dst.mergeCells(`${m[1]}${r1 + off}:${m[3]}${r2 + off}`); } catch (e) { /* ignorable */ }
    });

    applyXlsxTheme(dst, withHeader);

    if (withHeader) {
      const heights = [19.05, 2.55, 7.2, 7.2, 7.2, 7.2, 7.2, 7.2];
      heights.forEach((h, i) => { dst.getRow(i + 1).height = h; });
      addHeader(outWb, dst, {
        title: 'Idling and stops by vehicle and trip (daily)',
        lastCol: 15, lastRow: HEADER_ROWS,
        logo: { tl: { col: 0.1, row: 0.2 }, ext: { width: 170, height: 48 } },
        banner: { tl: { col: 8.3, row: 2.3 }, ext: { width: 250, height: 23 } }
      });
    }
  });

  const name = date
    ? `Idling and stops by vehicle and trip (daily) ${date.ddmmyy}.xlsx`
    : 'Idling and stops by vehicle and trip (daily).xlsx';
  return {
    workbook: outWb, name,
    kept: kept.map(x => ({ name: x.finalName, km: x.totalKm })),
    deleted: deleted.map(x => ({ name: x.driverName || x.sheet.name, km: x.totalKm }))
  };
}

module.exports = { buildIdling };
