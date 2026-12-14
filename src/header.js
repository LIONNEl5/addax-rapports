// En-tête Addax ajouté à la main jusqu'ici : logo Addax à gauche, titre rouge
// aligné en haut à droite, bandeau "Flotte Addax Petroleum — Cameroun" dessous.
'use strict';
const path = require('path');
const fs = require('fs');

const ASSETS = path.join(__dirname, '..', 'assets');
const RED = 'FFE2231A';

function addHeader(wb, ws, { title, lastCol, lastRow, logo, banner }) {
  ws.mergeCells(1, 1, lastRow, lastCol);
  const c = ws.getCell(1, 1);
  c.value = title;
  c.font = { name: 'Tahoma', size: 18, bold: true, color: { argb: RED } };
  c.alignment = { horizontal: 'right', vertical: 'top' };
  // Filet rouge sous tout le bloc d'en-tête
  const rule = { bottom: { style: 'medium', color: { argb: RED } } };
  c.border = rule;
  for (let col = 1; col <= lastCol; col++) ws.getCell(lastRow, col).border = rule;
  const logoId = wb.addImage({ buffer: fs.readFileSync(path.join(ASSETS, 'logo_addax.png')), extension: 'png' });
  const bannerId = wb.addImage({ buffer: fs.readFileSync(path.join(ASSETS, 'banniere_cameroun.png')), extension: 'png' });
  ws.addImage(logoId, { tl: logo.tl, ext: logo.ext, editAs: 'oneCell' });
  ws.addImage(bannerId, { tl: banner.tl, ext: banner.ext, editAs: 'oneCell' });
}

module.exports = { addHeader, RED };
