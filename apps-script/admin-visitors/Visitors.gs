/**
 * Visitors page for the "EliteMemory.Co Admin" app.
 * Add this file (Visitors.gs) and Visitors.html to the admin project, then add this line
 * at the very top of the admin's doGet(e) function:
 *
 *     if (e && e.parameter && e.parameter.page === 'visitors') return visitorsPage_();
 *
 * Open it at: <your admin app URL>?page=visitors
 */

function visitorsPage_() {
  return HtmlService.createTemplateFromFile('Visitors').evaluate()
    .setTitle('Visitors · EliteMemory.Co')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function adminUrl_() { return ScriptApp.getService().getUrl(); }

function getVisitorStats(days) {
  days = Math.max(1, Math.min(365, Number(days) || 7));
  const files = DriveApp.getFilesByName('EliteMemory.Co Orders');
  let sh = null;
  while (files.hasNext() && !sh) {
    const f = files.next();
    if (f.getMimeType() === MimeType.GOOGLE_SHEETS) sh = SpreadsheetApp.open(f).getSheetByName('Visits');
  }
  const empty = { days: days, views: 0, visitors: 0, newVisitors: 0, byDay: [], sources: [], pages: [], phone: 0, computer: 0 };
  if (!sh || sh.getLastRow() < 2) return empty;

  const tz = 'America/Toronto';
  const start = new Date(); start.setHours(0, 0, 0, 0); start.setDate(start.getDate() - (days - 1));
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues();

  const dayKeys = [], dayMap = {};
  for (let i = 0; i < days; i++) {
    const d = new Date(start); d.setDate(start.getDate() + i);
    const k = Utilities.formatDate(d, tz, 'yyyy-MM-dd');
    dayKeys.push(k); dayMap[k] = { label: Utilities.formatDate(d, tz, 'MMM d'), views: 0, ids: {} };
  }
  const ids = {}, newIds = {}, sources = {}, pages = {};
  let views = 0, phone = 0, computer = 0;

  rows.forEach(r => {
    const when = r[0] instanceof Date ? r[0] : new Date(r[0]);
    if (!(when >= start)) return;
    const k = Utilities.formatDate(when, tz, 'yyyy-MM-dd');
    if (!dayMap[k]) return;
    views++;
    dayMap[k].views++; dayMap[k].ids[r[3]] = 1;
    ids[r[3]] = 1;
    if (r[5] === 'Yes') newIds[r[3]] = 1;
    if (r[2]) sources[r[2]] = (sources[r[2]] || 0) + 1;     // blank = clicking between pages
    pages[r[1]] = (pages[r[1]] || 0) + 1;
    if (r[4] === 'Phone') phone++; else computer++;
  });

  const top = o => Object.keys(o).map(k => ({ name: k, n: o[k] })).sort((a, b) => b.n - a.n).slice(0, 8);
  const pageName = p => p === '/' ? 'Home / order page' : p === '/received' ? 'Magnets arrived (QR card)' : p;
  return {
    days: days, views: views, visitors: Object.keys(ids).length, newVisitors: Object.keys(newIds).length,
    byDay: dayKeys.map(k => ({ label: dayMap[k].label, views: dayMap[k].views, visitors: Object.keys(dayMap[k].ids).length })),
    sources: top(sources).map(s => ({ name: /^(card|qr)$/i.test(s.name) ? 'QR card' : s.name, n: s.n })),
    pages: top(pages).map(p => ({ name: pageName(p.name), n: p.n })),
    phone: phone, computer: computer
  };
}
