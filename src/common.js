// Fonctions partagées, reprises des apps ADDAX_REPORT.html et app(30).html.
'use strict';

// Accepte les dates "11/12/26" (export manuel) et "13/12/2026" (export programmé).
const DATE_RE = /^\d{2}\/\d{2}\/(\d{4}|\d{2})\b/;

function toDDMMYY(dateStr) {
  if (!dateStr) return '';
  const parts = String(dateStr).trim().split('/');
  if (parts.length !== 3) return '';
  const [d, m, yFull] = parts;
  const y = yFull.length === 4 ? yFull.slice(2) : yFull;
  return d.padStart(2, '0') + m.padStart(2, '0') + y.padStart(2, '0');
}

function headerCell(ws, text, maxRow) {
  for (let r = 1; r <= maxRow; r++) {
    const v = ws.getCell(r, 1).value;
    if (v && String(v).trim().startsWith(text)) return { row: r, value: String(v).trim() };
  }
  return null;
}

// "From date: 11/12/26  To date: 11/12/26" -> "111226"
function reportDateFromWorkbook(wb) {
  for (const ws of wb.worksheets) {
    for (let r = 1; r <= 10; r++) {
      const v = ws.getCell(r, 1).value;
      const m = v && String(v).match(/From date:\s*(\d{2}\/\d{2}\/(?:\d{4}|\d{2}))/);
      if (m) return { ddmmyy: toDDMMYY(m[1]), raw: m[1] };
    }
  }
  return null;
}

// Lit la ligne d'en-têtes d'un rapport "plat" (ligne dont la colonne A vaut
// "Date") et renvoie l'index de colonne de chaque libellé. Fonctionne pour
// l'export manuel (.xlsx) et l'export programmé (.xls converti), dont les
// colonnes ne tombent pas au même endroit à cause des cellules fusionnées.
function flatColumns(ws) {
  let hdrRow = null;
  ws.eachRow({ includeEmpty: false }, (row, n) => {
    if (hdrRow) return;
    if (String(row.getCell(1).value || '').trim() === 'Date') hdrRow = n;
  });
  if (!hdrRow) return null;
  const row = ws.getRow(hdrRow);
  const labels = [];
  for (let c = 1; c <= Math.max(row.cellCount, 30); c++) {
    labels.push({ c, label: String(row.getCell(c).value || '').trim() });
  }
  const first = (label, after = 0) => {
    const hit = labels.find(x => x.c > after && x.label === label);
    return hit ? hit.c : null;
  };
  const group = first('Group');
  return {
    hdrRow,
    date: 1,
    start: first('Start'),
    end: first('End'),
    duration: first('Duration'),
    distance: first('Distance'),
    vehicleId: first('ID'),
    nickname: first('Nickname'),
    group,
    driverId: first('ID', group || 0),
    driver: first('Driver'),
    tripType: first('Trip type'),
    topSpeed: first('Top speed'),
    address: first('Address')
  };
}

module.exports = { DATE_RE, toDDMMYY, headerCell, reportDateFromWorkbook, flatColumns };
