// Texte de l'e-mail envoyé à Addax. La signature vient du secret ADAR_PRIVATE :
// { "first_names", "last_name", "title", "role", "company_a", "company_b",
//   "company_c", "phone", "phone_link", "address", "website", "slogan" }
'use strict';

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July',
  'August', 'September', 'October', 'November', 'December'];

function ordinal(n) {
  const s = n % 100;
  if (s >= 11 && s <= 13) return n + 'th';
  return n + ({ 1: 'st', 2: 'nd', 3: 'rd' }[n % 10] || 'th');
}

function englishDate({ y, m, d }) {
  return `${MONTHS[m - 1]} ${ordinal(d)}, ${y}`;
}

const esc = s => String(s || '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const RED = '#E2231A';

function signatureHtml(g) {
  return `<div style="font-size:13px;line-height:1.7">
<b>${esc(g.first_names)} <span style="color:${RED}">${esc(g.last_name)}</span></b><br>
<b><i>${esc(g.title)}</i></b> – <b><i style="color:${RED}">${esc(g.role)}</i></b><br>
<b>${esc(g.company_a)}<span style="color:${RED}">${esc(g.company_b)}</span>${esc(g.company_c)}</b><br>
&#128222; <a href="tel:${esc(g.phone_link)}">${esc(g.phone)}</a><br>
&#128205; ${esc(g.address)}<br>
&#127760;<a href="${esc(g.website)}">${esc(g.website)}</a><br>
<br>
<b><i style="color:#00838F;font-size:12px">« ${esc(g.slogan)} »</i></b>
</div>`;
}

function bodyHtml(name, date, sig) {
  return `<div style="font-family:Arial,Helvetica,sans-serif;font-size:16px;color:#222">
<p>Hello ${esc(name)},</p>
<p>Please find attached the daily reports for <b>${englishDate(date)}</b>.</p>
<p>Regards</p>
<br>
${signatureHtml(sig)}
</div>`;
}

function bodyText(name, date, g) {
  return `Hello ${name},\n\nPlease find attached the daily reports for ${englishDate(date)}.\n\nRegards\n\n` +
    `${g.first_names} ${g.last_name}\n${g.title} – ${g.role}\n${g.company_a}${g.company_b}${g.company_c}\n` +
    `${g.phone}\n${g.address}\n${g.website}\n\n« ${g.slogan} »`;
}

module.exports = { englishDate, bodyHtml, bodyText };
