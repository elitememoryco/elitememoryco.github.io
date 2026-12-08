/**
 * EliteMemory.Co order receiver (Google Apps Script)
 * -------------------------------------------------
 * What it does, for each order placed on the website:
 *   - creates a folder in Google Drive ("EliteMemory.Co Orders/<order number> - <name>")
 *     and saves every photo in it, numbered 01, 02, 03...
 *   - adds a row to the "EliteMemory.Co Orders" Google Sheet
 *   - emails you the order details with a link to the photos
 *   - emails the customer a confirmation (in English or French)
 *
 * Setup (once):
 *   1. Run the function "setup" (choose it at the top, press Run, allow access).
 *   2. Deploy > New deployment > type "Web app"
 *        Execute as: Me    Who has access: Anyone
 *   3. Copy the web app URL into SCRIPT_URL at the top of index.html.
 *
 * Keep the prices below the same as the ones in index.html.
 */

const OWNER_EMAIL = 'hello.elitememory@gmail.com';
const BUSINESS = 'EliteMemory.Co';
const ROOT_FOLDER = 'EliteMemory.Co Orders';
const SHEET_NAME = 'EliteMemory.Co Orders';

// prices in cents
const PACKAGES = {
  p4:  { count: 4,  price: 2495, shipping: 500, perk: false },
  p8:  { count: 8,  price: 4495, shipping: 0,   perk: true  },
  p12: { count: 12, price: 6495, shipping: 0,   perk: true  },
};
const CODES = { THANKYOU10: 0.10 };   // one use per email address

const HEADERS = ['Date', 'Order', 'Status', 'Name', 'Email', 'Phone', 'Address', 'City', 'Province', 'Postal code',
  'Package', 'Photos', 'Magnets', 'Discount code', 'Discount', 'Shipping', 'Total', 'Photos folder', 'Language', 'Share on social'];

/* ------------------------------------------------------------------ */

function setup() {
  const props = PropertiesService.getScriptProperties();
  let folderId = props.getProperty('FOLDER_ID');
  if (!folderId) folderId = DriveApp.createFolder(ROOT_FOLDER).getId();
  let sheetId = props.getProperty('SHEET_ID');
  if (!sheetId) {
    const ss = SpreadsheetApp.create(SHEET_NAME);
    const sh = ss.getSheets()[0];
    sh.setName('Orders');
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#710014').setFontColor('#ffffff');
    DriveApp.getFileById(ss.getId()).moveTo(DriveApp.getFolderById(folderId));
    sheetId = ss.getId();
  }
  props.setProperties({ FOLDER_ID: folderId, SHEET_ID: sheetId });
  // touch the mail service so its permission is requested now
  MailApp.getRemainingDailyQuota();
  Logger.log('Ready. Orders folder: ' + DriveApp.getFolderById(folderId).getUrl());
  Logger.log('Orders sheet: ' + SpreadsheetApp.openById(sheetId).getUrl());
}

function doGet() {
  return out({ ok: true, service: BUSINESS + ' orders' });
}

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.action === 'checkCode') return out(checkCode(d));
    if (d.action === 'create') return out(createOrder(d));
    if (d.action === 'photo') return out(addPhoto(d));
    if (d.action === 'finish') return out(finishOrder(d));
    throw new Error('Unknown action');
  } catch (err) {
    return out({ ok: false, error: String(err && err.message || err), code: err && err.code });
  }
}

/* ------------------------------------------------------------------ */

function checkCode(d) {
  const code = String(d.code || '').trim().toUpperCase();
  const email = String(d.email || '').trim().toLowerCase();
  if (!CODES[code]) return { ok: true, valid: false, reason: 'bad' };
  if (codeUsed_(email, code, addrKey_(d.address, d.postal))) return { ok: true, valid: false, reason: 'used' };
  return { ok: true, valid: true };
}

function createOrder(d) {
  const p = PACKAGES[d.pkg];
  if (!p) throw new Error('Unknown package');
  const i = d.info || {};
  ['name', 'email', 'address', 'city', 'prov', 'postal'].forEach(k => {
    if (!String(i[k] || '').trim()) throw new Error('Missing ' + k);
  });
  const email = String(i.email).trim().toLowerCase();
  const code = String(d.code || '').trim().toUpperCase();
  let rate = 0;
  if (code) {
    if (!CODES[code]) throw err_('This code is not valid.', 'CODE_BAD');
    if (codeUsed_(email, code, addrKey_(i.address, i.postal))) throw err_('Code already used.', 'CODE_USED');
    rate = CODES[code];
  }
  const discount = Math.round(p.price * rate);
  const total = p.price - discount + p.shipping;

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const props = PropertiesService.getScriptProperties();
    const orderId = 'EM-' + Utilities.formatDate(new Date(), 'America/Toronto', 'yyMMdd') + '-' +
      Math.random().toString(36).slice(2, 6).toUpperCase();
    const folder = DriveApp.getFolderById(props.getProperty('FOLDER_ID')).createFolder(orderId + ' - ' + clean_(i.name));
    const token = Utilities.getUuid();
    const sh = sheet_();
    sh.appendRow([new Date(), orderId, 'Uploading photos', clean_(i.name), email, clean_(i.phone),
      clean_(i.address) + (i.apt ? ', ' + clean_(i.apt) : ''), clean_(i.city), clean_(i.prov), clean_(i.postal).toUpperCase(),
      p.count + ' magnets', 0, p.price / 100, code, discount / 100, p.shipping / 100, total / 100, folder.getUrl(), d.lang === 'fr' ? 'FR' : 'EN', i.consent === 'yes' ? 'Yes' : 'No']);
    if (!sh.getRange(1, 20).getValue()) sh.getRange(1, 20).setValue('Share on social').setFontWeight('bold').setBackground('#710014').setFontColor('#ffffff');
    props.setProperty('ORDER_' + orderId, JSON.stringify({
      token: token, folderId: folder.getId(), row: sh.getLastRow(), count: p.count, uploaded: 0,
      lang: d.lang === 'fr' ? 'fr' : 'en', pkg: d.pkg, code: code, discount: discount, total: total,
      info: { name: clean_(i.name), email: email, phone: clean_(i.phone), address: clean_(i.address), apt: clean_(i.apt),
              city: clean_(i.city), prov: clean_(i.prov), postal: clean_(i.postal).toUpperCase(), consent: i.consent === 'yes' ? 'yes' : 'no' }
    }));
    return { ok: true, orderId: orderId, token: token };
  } finally {
    lock.releaseLock();
  }
}

function addPhoto(d) {
  const o = order_(d);
  const n = parseInt(d.n, 10);
  if (!(n >= 1 && n <= o.count)) throw new Error('Bad photo number');
  const name = d.orderId + '-' + ('0' + n).slice(-2) + (d.orient === 'l' ? '-landscape' : '') + '.jpg';
  const folder = DriveApp.getFolderById(o.folderId);
  const existing = folder.getFilesByName(name);
  while (existing.hasNext()) existing.next().setTrashed(true);   // a retry replaces the earlier copy
  folder.createFile(Utilities.newBlob(Utilities.base64Decode(d.data), 'image/jpeg', name));
  return { ok: true };
}

function finishOrder(d) {
  const o = order_(d);
  const folder = DriveApp.getFolderById(o.folderId);
  let count = 0;
  const it = folder.getFiles();
  while (it.hasNext()) { it.next(); count++; }
  if (count < o.count) throw new Error('Missing photos');
  const sh = sheet_();
  const row = findRow_(sh, d.orderId) || o.row;
  sh.getRange(row, 3).setValue('New - awaiting e-Transfer');
  sh.getRange(row, 12).setValue(count);
  try { notifyOwner_(d.orderId, o, folder.getUrl()); } catch (e) { Logger.log(e); }
  try { confirmCustomer_(d.orderId, o); } catch (e) { Logger.log(e); }
  PropertiesService.getScriptProperties().deleteProperty('ORDER_' + d.orderId);
  return { ok: true };
}

/* ------------------------------------------------------------------ */

function notifyOwner_(id, o, folderUrl) {
  const p = PACKAGES[o.pkg], i = o.info;
  const row = (k, v) => '<tr><td style="padding:9px 0;color:#7a726e;font-size:11px;letter-spacing:1.5px;text-transform:uppercase;border-bottom:1px solid #e4ded5;width:42%">' + k +
    '</td><td style="padding:9px 0;font-size:14px;color:#161616;border-bottom:1px solid #e4ded5">' + v + '</td></tr>';
  const section = t => '<div style="margin:26px 0 6px;font-size:11px;letter-spacing:2.5px;text-transform:uppercase;color:#710014;font-weight:bold">' + t + '</div>';
  const consent = i.consent === 'yes'
    ? '<span style="background:#e4efe7;color:#2f6b46;padding:4px 10px;font-size:12px;font-weight:bold;letter-spacing:1px">YES, OK TO SHARE</span>'
    : '<span style="background:#f6e3e3;color:#a51d24;padding:4px 10px;font-size:12px;font-weight:bold;letter-spacing:1px">NO, KEEP PRIVATE</span>';
  const html =
    '<div style="background:#f2f0ec;padding:24px 10px;font-family:Arial,Helvetica,sans-serif;color:#161616">' +
    '<div style="max-width:560px;margin:0 auto;background:#f7f6f3;border:1px solid #d9d3ca">' +
    '<div style="padding:22px 28px 18px;text-align:center;border-bottom:1px solid #d9d3ca">' +
      '<div style="font-size:18px;letter-spacing:3px;font-weight:bold">ELITEMEMORY.CO</div>' +
      '<div style="margin-top:8px;display:inline-block;background:#710014;color:#fff;font-size:10px;letter-spacing:3px;padding:5px 12px">NEW ORDER</div></div>' +
    '<div style="padding:24px 28px 8px;text-align:center">' +
      '<div style="font-size:12px;letter-spacing:2px;color:#7a726e">ORDER NUMBER</div>' +
      '<div style="font-size:26px;letter-spacing:2px;font-weight:bold;margin-top:4px">' + id + '</div>' +
      '<div style="margin:18px auto 0;background:#710014;color:#fff;padding:16px;max-width:320px">' +
        '<div style="font-size:10px;letter-spacing:3px;opacity:.85">TOTAL TO RECEIVE</div>' +
        '<div style="font-size:30px;font-weight:bold;margin-top:4px">' + money_(o.total) + '</div></div></div>' +
    '<div style="padding:4px 28px 6px">' +
      section('Customer') + '<table width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse">' +
        row('Name', i.name) + row('Email', '<a href="mailto:' + i.email + '" style="color:#710014">' + i.email + '</a>') + row('Phone', i.phone || '—') +
        row('Social media', consent) + row('Language', o.lang === 'fr' ? 'French' : 'English') + '</table>' +
      section('Ship to') + '<div style="font-size:14px;line-height:1.6;padding:6px 0 4px">' + i.name + '<br>' + i.address + (i.apt ? ', ' + i.apt : '') + '<br>' + i.city + ', ' + i.prov + ' ' + i.postal + '</div>' +
      section('Order') + '<table width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse">' +
        row('Package', p.count + ' magnets' + (p.perk ? '<br><span style="color:#710014;font-size:12px">+ complimentary clear acrylic magnet</span>' : '')) +
        row('Magnets', money_(p.price)) + row('Discount', o.discount ? '−' + money_(o.discount) + ' (' + o.code + ')' : '—') +
        row('Shipping', p.shipping ? money_(p.shipping) : 'Free') + row('<b style="color:#161616">Total</b>', '<b>' + money_(o.total) + '</b>') + '</table></div>' +
    '<div style="padding:26px 28px 8px;text-align:center"><a href="' + folderUrl + '" style="display:inline-block;background:#710014;color:#ffffff;text-decoration:none;font-size:12px;letter-spacing:3px;font-weight:bold;padding:15px 30px">OPEN THE PHOTOS</a></div>' +
    '<div style="margin:18px 28px 28px;background:#d8d2c9;padding:14px 16px;font-size:13px;line-height:1.6">' +
      '<b>Next step:</b> watch for an Interac e-Transfer of <b>' + money_(o.total) + '</b> from ' + i.email + ' with <b>' + id + '</b> in the message.</div>' +
    '<div style="background:#710014;color:#fff;text-align:center;padding:12px;font-size:10px;letter-spacing:2px">ELITEMEMORY.CO · ORDER NOTIFICATION</div>' +
    '</div></div>';
  MailApp.sendEmail({ to: OWNER_EMAIL, subject: 'New order ' + id + ' · ' + i.name + ' · ' + money_(o.total), htmlBody: html, replyTo: i.email, name: BUSINESS + ' Website' });
}

function confirmCustomer_(id, o) {
  const p = PACKAGES[o.pkg], i = o.info, fr = o.lang === 'fr';
  const first = i.name.split(' ')[0].toUpperCase();
  const amount = money_(o.total, fr);
  const L = fr ? {
    subj: 'Nous avons reçu votre commande ' + id + ' 🤍',
    title: 'NOUS AVONS<br>BIEN REÇU VOTRE<br>COMMANDE!',
    hi: 'BONJOUR ' + first + '!',
    thanks: 'MERCI POUR VOTRE COMMANDE! NOUS AVONS HÂTE DE DONNER VIE À VOS SOUVENIRS 🤍',
    order: 'COMMANDE', pkg: p.count + ' AIMANTS PHOTO PERSONNALISÉS' + (p.perk ? '<br>+ UN AIMANT ACRYLIQUE TRANSPARENT OFFERT' : ''),
    ship: 'LIVRAISON À',
    start: 'DÈS QUE VOTRE PAIEMENT SERA REÇU, NOUS COMMENCERONS À FABRIQUER VOS AIMANTS ET VOUS ÉCRIRONS LORS DE L\'EXPÉDITION.',
    payT: 'UNE DERNIÈRE<br>ÉTAPE', payD: 'VOTRE TOTAL DE <b>' + amount + '</b> PEUT ÊTRE ENVOYÉ PAR VIREMENT À', msg: 'VEUILLEZ INDIQUER VOTRE NUMÉRO DE COMMANDE :',
    role: 'FONDATRICE'
  } : {
    subj: 'We\'ve received your order ' + id + ' 🤍',
    title: 'WE\'VE RECEIVED<br>YOUR ORDER!',
    hi: 'HI ' + first + '!',
    thanks: 'THANK YOU FOR YOUR ORDER! WE CAN\'T WAIT TO BRING YOUR MEMORIES TO LIFE 🤍',
    order: 'ORDER', pkg: p.count + ' CUSTOM PHOTO MAGNETS' + (p.perk ? '<br>+ A COMPLIMENTARY CLEAR ACRYLIC MAGNET' : ''),
    ship: 'SHIPPING TO',
    start: 'ONCE YOUR PAYMENT IS RECEIVED, WE\'LL START MAKING YOUR MAGNETS AND EMAIL YOU WHEN THEY SHIP.',
    payT: 'ONE LAST<br>STEP', payD: 'YOUR TOTAL OF <b>' + amount + '</b> CAN BE SENT BY E-TRANSFER TO', msg: 'PLEASE INCLUDE YOUR ORDER NUMBER:',
    role: 'FOUNDER'
  };
  const IMG = 'https://elitememoryco.github.io/email/';
  const lg = fr ? 'fr' : 'en';
  const F = "font-family:'Helvetica Neue',Helvetica,Arial,sans-serif;";
  const body = 'font-size:12.5px;line-height:1.8;letter-spacing:2.5px;color:#161616;margin:0 0 20px;text-transform:uppercase';
  const addr = (i.address + (i.apt ? ', ' + i.apt : '') + ', ' + i.city + ', ' + i.prov + ' ' + i.postal).toUpperCase();
  const paper = 'background-color:#f2f0ec;background-image:url(' + IMG + 'paper.jpg)';
  const beige = 'background-color:#d8d2c9;background-image:url(' + IMG + 'beige.jpg)';
  const html =
    '<div style="background:#e9e6e1;padding:20px 8px;' + F + '">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:600px;margin:0 auto;border-collapse:collapse;table-layout:fixed">' +
    '<tr><td style="padding:0;font-size:0;line-height:0"><img src="' + IMG + 'header-' + lg + '.png" width="600" alt="ELITEMEMORY.CO · ' + L.title.replace(/<br>/g, ' ') + '" style="display:block;width:100%;height:auto;border:0"></td></tr>' +
    '<tr><td background="' + IMG + 'paper.jpg" style="' + paper + ';padding:22px 40px 14px">' +
      '<p style="' + body + '">' + L.hi + '</p>' +
      '<p style="' + body + '">' + L.thanks + '</p>' +
      '<p style="' + body + '"><b>' + L.order + ' ' + id + '</b><br>' + L.pkg + '<br>' + L.ship + ': ' + addr + '</p>' +
      '<p style="font-size:12.5px;line-height:1.8;letter-spacing:2.5px;color:#161616;margin:30px 0 26px"><b style="letter-spacing:3px">NIROSHA</b><br>' + L.role + ' | ELITEMEMORY.CO</p>' +
    '</td></tr>' +
    '<tr><td style="padding:0;font-size:0;line-height:0"><img src="' + IMG + 'step-' + lg + '.png" width="600" alt="' + L.payT.replace(/<br>/g, ' ') + '" style="display:block;width:100%;height:auto;border:0"></td></tr>' +
    '<tr><td background="' + IMG + 'beige.jpg" style="' + beige + ';padding:4px 28px 22px;text-align:center">' +
      '<div style="font-size:12px;letter-spacing:2.5px;color:#710014;line-height:1.7">' + L.payD + '</div>' +
      '<div style="font-size:14px;letter-spacing:1.5px;color:#710014;font-weight:bold;margin-top:6px">' + OWNER_EMAIL.toUpperCase() + '</div></td></tr>' +
    '<tr><td background="' + IMG + 'split.jpg" style="background-color:#710014;background-image:url(' + IMG + 'split.jpg);background-position:center center;background-repeat:repeat-x;padding:0 26px">' +
      '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border:1px solid #ffffff;border-collapse:separate"><tr><td style="padding:5px">' +
      '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#f2f0ec"><tr><td style="padding:13px;text-align:center;color:#710014;font-size:11px;letter-spacing:3px">' +
        L.msg + '<br><b style="font-size:15px;letter-spacing:3px;white-space:nowrap">' + id + '</b></td></tr></table></td></tr></table>' +
    '</td></tr><tr><td style="background:#710014;padding:0 26px 30px">' +
      '<div style="margin-top:26px;text-align:center;line-height:2.4">' +
        '<a href="https://www.instagram.com/elitememory.co" style="color:#ffffff;text-decoration:none;font-size:12px;letter-spacing:1px"><img src="' + IMG + 'icon-ig.png" width="20" height="20" alt="" style="vertical-align:middle;border:0;margin-right:10px">ELITEMEMORY.CO</a><br>' +
        '<a href="mailto:' + OWNER_EMAIL + '" style="color:#ffffff;text-decoration:none;font-size:12px;letter-spacing:1px"><img src="' + IMG + 'icon-mail.png" width="20" height="20" alt="" style="vertical-align:middle;border:0;margin-right:10px">' + OWNER_EMAIL.toUpperCase() + '</a></div>' +
    '</td></tr></table></div>';
  MailApp.sendEmail({ to: i.email, subject: L.subj, htmlBody: html, replyTo: OWNER_EMAIL, name: BUSINESS });
}

/* ------------------------------------------------------------------ */

function order_(d) {
  const raw = PropertiesService.getScriptProperties().getProperty('ORDER_' + d.orderId);
  if (!raw) throw new Error('Order not found');
  const o = JSON.parse(raw);
  if (o.token !== d.token) throw new Error('Not allowed');
  return o;
}
function sheet_() { return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID')).getSheets()[0]; }
function findRow_(sh, id) { const f = sh.getRange('B:B').createTextFinder(id).matchEntireCell(true).findNext(); return f ? f.getRow() : 0; }
// street address + postal code, ignoring spaces, dashes, accents and case
function addrKey_(address, postal) {
  const norm = s => String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase().replace(/[^A-Z0-9]/g, '');
  const a = norm(String(address || '').split(',')[0]), p = norm(postal);
  return a && p ? a + '|' + p : '';
}
// one use per customer: blocked if the same email OR the same shipping address already used the code
function codeUsed_(email, code, addrKey) {
  const v = sheet_().getDataRange().getValues();
  for (let r = 1; r < v.length; r++) {
    if (String(v[r][13]).toUpperCase() !== code || /cancel/i.test(v[r][2])) continue;
    if (email && String(v[r][4]).toLowerCase() === email) return true;
    if (addrKey && addrKey_(v[r][6], v[r][9]) === addrKey) return true;
  }
  return false;
}
function money_(c, fr) { const s = (c / 100).toFixed(2); return fr ? s.replace('.', ',') + ' $' : '$' + s; }
function clean_(s) { return String(s || '').replace(/[<>]/g, '').trim().slice(0, 200); }
function err_(m, code) { const e = new Error(m); e.code = code; return e; }
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
