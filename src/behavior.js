// Rapport 1 : Driving behavior enhanced - by vehicle (detail chauffeur)
// Logique reprise de app(30).html (onglet "Driving Behavior") à partir de 5
// rapports bruts. Ajout : l'en-tête Addax (logos + titre) en lignes 1 à 4.
'use strict';
const ExcelJS = require('exceljs');
const { DATE_RE, headerCell, reportDateFromWorkbook, flatColumns } = require('./common');
const { addHeader } = require('./header');

const XLSX_RED = 'FFE2231A';
const XLSX_GRAY = 'FFF5F5F5';
const O = 1; // décalage d'une ligne : l'en-tête occupe A1:J4

async function load(p) { const wb = new ExcelJS.Workbook(); await wb.xlsx.readFile(p); return wb; }

// 1. Vehicle daily usage - by driver : distance par conducteur + véhicule
function parseUsageFile(wb) {
  const base = [];
  wb.worksheets.forEach(ws => {
    const vHdr = headerCell(ws, 'Vehicle:', 8);
    if (!vHdr) return;
    const vehicleId = vHdr.value.replace('Vehicle:', '').trim();
    const nickCell = ws.getCell(vHdr.row, 3).value;
    const nickname = nickCell ? String(nickCell).replace('Nickname:', '').trim() : '';
    for (let r = vHdr.row + 2; r <= ws.rowCount; r++) {
      const a = ws.getCell(r, 1).value;
      if (!a || String(a).trim() === 'Total') break;
      if (!DATE_RE.test(String(a).trim())) continue;
      const driverId = String(ws.getCell(r, 2).value || '').trim();
      const driverName = String(ws.getCell(r, 3).value || '').trim();
      const idleDuration = ws.getCell(r, 5).value;
      const distance = ws.getCell(r, 6).value;
      if (!driverId) continue;
      // Export sur plusieurs jours : une seule ligne par chauffeur et véhicule
      const prev = base.find(b => b.vehicleId === vehicleId && b.driverId === driverId);
      if (prev) {
        if (typeof distance === 'number') prev.distance = Math.round(((prev.distance || 0) + distance) * 10) / 10;
        continue;
      }
      base.push({
        vehicleId, nickname, driverId, driverName,
        distance: typeof distance === 'number' ? distance : null,
        idleDuration: idleDuration || ''
      });
    }
  });
  return base;
}

// 2. Acceleration / Deceleration events : compte par conducteur + véhicule
function parseAccelFile(wb) {
  const map = {};
  const vehiclesCovered = new Set();
  wb.worksheets.forEach(ws => {
    const vHdr = headerCell(ws, 'Vehicle:', 8);
    if (!vHdr) return;
    const vehicleId = vHdr.value.replace('Vehicle:', '').trim();
    vehiclesCovered.add(vehicleId);
    for (let r = vHdr.row + 2; r <= ws.rowCount; r++) {
      const a = ws.getCell(r, 1).value;
      if (!a || !DATE_RE.test(String(a).trim())) continue;
      const driverId = String(ws.getCell(r, 2).value || '').trim();
      const event = String(ws.getCell(r, 4).value || '').trim().toLowerCase();
      if (!driverId) continue;
      const key = vehicleId + '|' + driverId;
      if (!map[key]) map[key] = { accel: 0, decel: 0 };
      if (event.startsWith('acceleration')) map[key].accel++;
      else if (event.startsWith('deceleration')) map[key].decel++;
    }
  });
  return { map, vehiclesCovered };
}

// 3. Over speeding (detailed) : compte par conducteur + véhicule
function parseOverspeedFile(wb) {
  const map = {};
  const ws = wb.worksheets[0];
  const cols = flatColumns(ws) || { vehicleId: 6, driverId: 9 };
  ws.eachRow({ includeEmpty: false }, row => {
    const a = row.getCell(1).value;
    if (!a || !DATE_RE.test(String(a).trim())) return;
    const vehicleId = String(row.getCell(cols.vehicleId).value || '').trim();
    const driverId = String(row.getCell(cols.driverId).value || '').trim();
    if (!vehicleId || !driverId) return;
    const key = vehicleId + '|' + driverId;
    map[key] = (map[key] || 0) + 1;
  });
  return map;
}

// 4. Driver trips (detailed) : nombre d'événements de ralenti
function parseTripsDFile(wb) {
  const map = {};
  wb.worksheets.forEach(ws => {
    const dHdr = headerCell(ws, 'Driver:', 6);
    if (!dHdr) return;
    const driverId = dHdr.value.replace('Driver:', '').trim();
    const byVehicle = {};
    for (let r = dHdr.row + 2; r <= ws.rowCount; r++) {
      const a = ws.getCell(r, 1).value;
      if (!a || String(a).trim() === 'Total') break;
      if (!DATE_RE.test(String(a).trim())) continue;
      const vehicleId = String(ws.getCell(r, 5).value || '').trim();
      if (!vehicleId) continue;
      const idleCount = ws.getCell(r, 13).value;
      if (!byVehicle[vehicleId]) byVehicle[vehicleId] = [];
      byVehicle[vehicleId].push({ idleCount: typeof idleCount === 'number' ? idleCount : 0 });
    }
    Object.keys(byVehicle).forEach(vehicleId => {
      map[vehicleId + '|' + driverId] = {
        idleCount: byVehicle[vehicleId].reduce((s, t) => s + t.idleCount, 0)
      };
    });
  });
  return map;
}

// 5. Trips with start location (detailed) : Avg (pondérée par la distance) et Max
function parseTripsStartLocationFile(wb) {
  const map = {};
  const ws = wb.worksheets[0];
  let currentVehicleId = null;
  let byDriver = {};
  function flush() {
    if (!currentVehicleId) return;
    Object.keys(byDriver).forEach(driverId => {
      const trips = byDriver[driverId];
      const distSum = trips.reduce((s, t) => s + t.distance, 0);
      const avgSpeed = distSum > 0
        ? trips.reduce((s, t) => s + t.avg * t.distance, 0) / distSum
        : trips.reduce((s, t) => s + t.avg, 0) / trips.length;
      map[currentVehicleId + '|' + driverId] = {
        avg: Math.round(avgSpeed * 10) / 10,
        max: Math.max(...trips.map(t => t.max))
      };
    });
  }
  ws.eachRow({ includeEmpty: false }, row => {
    const a = row.getCell(1).value;
    if (a && typeof a === 'string' && a.trim().startsWith('Vehicle:')) {
      flush();
      currentVehicleId = a.replace('Vehicle:', '').trim();
      byDriver = {};
      return;
    }
    if (!currentVehicleId) return;
    if (!a || typeof a !== 'string' || !DATE_RE.test(a.trim())) return;
    const driverId = String(row.getCell(14).value || '').trim(); // N
    if (!driverId) return;
    const max = row.getCell(26).value;      // Z
    const avg = row.getCell(27).value;      // AA
    const distance = row.getCell(20).value; // T
    if (!byDriver[driverId]) byDriver[driverId] = [];
    byDriver[driverId].push({
      max: typeof max === 'number' ? max : 0,
      avg: typeof avg === 'number' ? avg : 0,
      distance: typeof distance === 'number' ? distance : 0
    });
  });
  flush();
  return map;
}

function buildSheet(outWb, ws, vehicleRows, dateRange) {
  ws.columns = [
    { width: 14 }, { width: 14 }, { width: 24 }, { width: 10 }, { width: 9 },
    { width: 15 }, { width: 12 }, { width: 15 }, { width: 8 }, { width: 8 }
  ];

  addHeader(outWb, ws, {
    title: 'Driving behavior enhanced - by vehicle (detail chauffeur)',
    lastCol: 10, lastRow: 4,
    logo: { tl: { col: 0.1, row: 0.35 }, ext: { width: 180, height: 50 } },
    banner: { tl: { col: 6.75, row: 1.9 }, ext: { width: 240, height: 22 } }
  });
  ws.getRow(4).height = 15;

  const R = n => n + O;
  ws.mergeCells(`A${R(4)}:J${R(4)}`);
  ws.getCell(`A${R(4)}`).value = dateRange || '';
  ws.getCell(`A${R(4)}`).font = { name: 'Tahoma', size: 9, bold: true, color: { argb: 'FF1A1A1A' } };
  ws.getCell(`A${R(4)}`).alignment = { horizontal: 'center' };
  ws.getRow(R(4)).border = { bottom: { style: 'thin', color: { argb: 'FF1A1A1A' } } };

  ws.mergeCells(`A${R(6)}:B${R(6)}`);
  ws.mergeCells(`C${R(6)}:C${R(7)}`);
  ws.mergeCells(`D${R(6)}:D${R(7)}`);
  ws.mergeCells(`E${R(6)}:H${R(6)}`);
  ws.mergeCells(`I${R(6)}:J${R(6)}`);
  const superHeaders = { A: 'Vehicle', C: 'Driver', D: 'Distance', E: 'Occurrences', I: 'Speed (Km/H)' };
  Object.keys(superHeaders).forEach(col => {
    const c = ws.getCell(`${col}${R(6)}`);
    c.value = superHeaders[col];
    c.font = { bold: true, color: { argb: 'FFFFFFFF' }, name: 'Tahoma', size: 8 };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: XLSX_RED } };
    c.alignment = { horizontal: 'center', vertical: 'middle' };
  });

  const subHeaders = ['ID', 'Nickname', 'Nickname', '(Km)', 'Idle time', 'Curve acceleration',
    'Deceleration', 'Over speeding', 'Avg.', 'Max.'];
  subHeaders.forEach((text, i) => {
    if (i === 2 || i === 3) return;
    const c = ws.getRow(R(7)).getCell(i + 1);
    c.value = text;
    c.font = { bold: true, color: { argb: 'FFFFFFFF' }, name: 'Tahoma', size: 8 };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: XLSX_RED } };
    c.alignment = { horizontal: 'center' };
  });

  const totals = { km: 0, idle: 0, curve: 0, decel: 0, overspeed: 0 };
  let avgWeighted = 0, avgWeight = 0, maxSpeed = 0;
  let r = R(8);
  vehicleRows.forEach(v => {
    const startRow = r;
    v.drivers.forEach((d, di) => {
      const row = ws.getRow(r);
      if (di === 0) { row.getCell(1).value = v.vehicleId; row.getCell(2).value = v.nickname; }
      row.getCell(3).value = d.driverName;
      row.getCell(4).value = d.distance;
      row.getCell(5).value = d.idleCount;
      row.getCell(6).value = d.curveAcc;
      row.getCell(7).value = d.decel;
      row.getCell(8).value = d.overspeed;
      row.getCell(9).value = d.avg;
      row.getCell(10).value = d.max;
      for (let c = 1; c <= 10; c++) {
        row.getCell(c).font = { name: 'Tahoma', size: 8, color: { argb: 'FF1A1A1A' } };
        row.getCell(c).alignment = { horizontal: c === 3 ? 'left' : 'center', wrapText: c === 3, vertical: 'middle' };
      }
      if (typeof d.distance === 'number') totals.km += d.distance;
      if (typeof d.idleCount === 'number') totals.idle += d.idleCount;
      if (typeof d.curveAcc === 'number') totals.curve += d.curveAcc;
      if (typeof d.decel === 'number') totals.decel += d.decel;
      if (typeof d.overspeed === 'number') totals.overspeed += d.overspeed;
      if (typeof d.max === 'number') maxSpeed = Math.max(maxSpeed, d.max);
      if (typeof d.avg === 'number' && typeof d.distance === 'number') {
        avgWeighted += d.avg * d.distance; avgWeight += d.distance;
      }
      r++;
    });
    const endRow = r - 1;
    if (endRow > startRow) {
      ws.mergeCells(`A${startRow}:A${endRow}`);
      ws.mergeCells(`B${startRow}:B${endRow}`);
    }
  });

  const totalRow = ws.getRow(r);
  totalRow.getCell(1).value = 'Total';
  ws.mergeCells(`A${r}:C${r}`);
  totalRow.getCell(4).value = Math.round(totals.km * 10) / 10;
  totalRow.getCell(5).value = totals.idle;
  totalRow.getCell(6).value = totals.curve;
  totalRow.getCell(7).value = totals.decel;
  totalRow.getCell(8).value = totals.overspeed;
  totalRow.getCell(9).value = avgWeight > 0 ? Math.round((avgWeighted / avgWeight) * 10) / 10 : 0;
  totalRow.getCell(10).value = maxSpeed;
  for (let c = 1; c <= 10; c++) {
    totalRow.getCell(c).font = { bold: true, name: 'Tahoma', size: 8, color: { argb: 'FF1A1A1A' } };
    totalRow.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: XLSX_GRAY } };
    totalRow.getCell(c).alignment = { horizontal: c === 1 ? 'left' : 'center' };
  }
  ws.autoFilter = { from: `A${R(7)}`, to: `J${r - 1}` };
  ws.views = [{ state: 'frozen', ySplit: R(7) }];
  ws.properties.tabColor = { argb: XLSX_RED };
}

// Même comptage à partir des lignes du report.csv (excès de vitesse en CSV).
function overspeedMapFromRows(rows) {
  const map = {};
  rows.forEach(r => {
    const vehicleId = String(r.G_BB_VEHICLE_ID || '').trim();
    const driverId = String(r.DT_BB_DRIVER_ID || '').trim();
    if (!vehicleId || !driverId) return;
    const key = vehicleId + '|' + driverId;
    map[key] = (map[key] || 0) + 1;
  });
  return map;
}

async function buildBehavior(paths) {
  const useCsv = !paths.overspeed && paths.overspeedCsv;
  const [usageWb, tripsWb, accelWb, overspeedWb, startWb] = await Promise.all([
    load(paths.usage), load(paths.tripsD), load(paths.accel),
    useCsv ? null : load(paths.overspeed), load(paths.tripsStart)
  ]);
  const base = parseUsageFile(usageWb);
  const { map: accelMap, vehiclesCovered: accelVehicles } = parseAccelFile(accelWb);
  const overspeedMap = useCsv
    ? overspeedMapFromRows(require('./overspeed').rowsFromCsv(paths.overspeedCsv))
    : parseOverspeedFile(overspeedWb);
  const tripsMap = parseTripsDFile(tripsWb);
  const speedMap = parseTripsStartLocationFile(startWb);
  const dateHdr = headerCell(usageWb.worksheets[0], 'From date:', 6);

  const vehicleOrder = [];
  const byVehicle = {};
  base.forEach(b => {
    if (!byVehicle[b.vehicleId]) { byVehicle[b.vehicleId] = []; vehicleOrder.push(b.vehicleId); }
    byVehicle[b.vehicleId].push(b);
  });
  const nz = v => (v === 'N/D' || v === null || v === undefined) ? 0 : v;

  const vehicleRows = vehicleOrder.map(vehicleId => {
    const drivers = byVehicle[vehicleId];
    const driverRows = drivers.map(d => {
      const key = vehicleId + '|' + d.driverId;
      const trip = tripsMap[key];
      const accelVehicleKnown = accelVehicles.has(vehicleId);
      const acc = accelMap[key];
      const speed = speedMap[key];
      return {
        driverName: d.driverName,
        distance: nz(d.distance !== null ? d.distance : 'N/D'),
        idleCount: nz(trip ? trip.idleCount : 0),
        curveAcc: nz(acc ? acc.accel : (accelVehicleKnown ? 0 : 'N/D')),
        decel: nz(acc ? acc.decel : (accelVehicleKnown ? 0 : 'N/D')),
        overspeed: nz(overspeedMap[key] !== undefined ? overspeedMap[key] : 0),
        avg: nz(speed ? speed.avg : 'N/D'),
        max: nz(speed ? speed.max : 'N/D')
      };
    }).filter(d => d.distance > 0.3);
    return { vehicleId, nickname: drivers[0].nickname, drivers: driverRows };
  }).filter(v => v.drivers.length > 0);

  const outWb = new ExcelJS.Workbook();
  const ws = outWb.addWorksheet('Driving behavior');
  buildSheet(outWb, ws, vehicleRows, dateHdr ? dateHdr.value : '');

  const date = reportDateFromWorkbook(startWb) || reportDateFromWorkbook(usageWb);
  const name = date
    ? `Driving behavior enhanced - by vehicle (summary) ${date.ddmmyy}.xlsx`
    : 'Driving behavior enhanced - by vehicle (summary).xlsx';
  return { workbook: outWb, name, vehicles: vehicleRows.length };
}

module.exports = { buildBehavior };
