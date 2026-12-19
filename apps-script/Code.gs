/**
 * EliteMemory.Co order receiver (Google Apps Script)
 * -------------------------------------------------
 * What it does, for each order placed on the website:
 *   - creates a folder in Google Drive ("EliteMemory.Co Orders/<order number> - <name>")
 *     and saves every photo in it, numbered 01, 02, 03...
 *   - adds a row to the "EliteMemory.Co Orders" Google Sheet
 *   - emails you the order details with a link to the photos
 *   - emails the customer a confirmation (in English or French)
 * And for each "my magnets arrived" form on /received.html:
 *   - adds a row to the "Reviews" tab of the same Sheet (photo saved in Drive > EliteMemory.Co Orders > Reviews)
 *   - emails you the review, with a button to show it on the website or keep it private
 *     (the website only shows reviews you approved, from people who agreed)
 * And when a customer taps "My magnets arrived" in the review email (/received?order=...):
 *   - writes the date in the "Arrived" column of their order and emails you (first tap only)
 * And for each page view (visits.js on the website):
 *   - adds an anonymous row to the "Visits" tab (page, where they came from, phone/computer)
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
const BUSINESS = 'ELITEMEMORY.CO';
const ROOT_FOLDER = 'EliteMemory.Co Orders';
const SHEET_NAME = 'EliteMemory.Co Orders';

// prices in cents
const PACKAGES = {
  p4:  { count: 4,  price: 2495, shipping: 500, perk: false },
  p8:  { count: 8,  price: 4495, shipping: 0,   perk: true  },
  p12: { count: 12, price: 6495, shipping: 0,   perk: true  },
  // clear acrylic magnets
  a1:  { count: 1,  price: 895,  shipping: 500, perk: false, acrylic: true },
  a6:  { count: 6,  price: 3995, shipping: 500, perk: false, acrylic: true },
  a12: { count: 12, price: 7495, shipping: 500, perk: false, acrylic: true },
};
// From January 1, 2027 (Montréal time): flat shipping on every order. Keep the same as index.html.
const NEW_SHIPPING = { from: Date.parse('2027-01-01T00:00:00-05:00'), price: 695 };
const shipping_ = p => Date.now() < NEW_SHIPPING.from ? p.shipping : NEW_SHIPPING.price;
const packName_ = (p, fr) => fr
  ? p.count + (p.acrylic ? ' aimant' + (p.count > 1 ? 's' : '') + ' acrylique' + (p.count > 1 ? 's' : '') : ' aimants photo personnalisés')
  : p.count + (p.acrylic ? ' acrylic' : '') + ' magnet' + (p.count > 1 ? 's' : '');
const CODES = { THANKYOU10: 0.10, MEMORIES10: 0.10 };   // one use per customer (MEMORIES10 = card in gift/collab packages)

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

function doGet(e) {
  const q = (e && e.parameter) || {};
  if (q.review) return reviewPage_(q.review, q.key);
  return out({ ok: true, service: BUSINESS + ' orders' });
}

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.action === 'checkCode') return out(checkCode(d));
    if (d.action === 'create') return out(createOrder(d));
    if (d.action === 'photo') return out(addPhoto(d));
    if (d.action === 'finish') return out(finishOrder(d));
    if (d.action === 'review') return out(saveReview(d));
    if (d.action === 'reviews') return out(listReviews_());
    if (d.action === 'reviewPhoto') return out(reviewPhoto_(d));
    if (d.action === 'visit') return out(logVisit(d));
    if (d.action === 'arrived') return out(confirmArrival(d));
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
  const ship = shipping_(p);
  const total = p.price - discount + ship;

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
      packName_(p), 0, p.price / 100, code, discount / 100, ship / 100, total / 100, folder.getUrl(), d.lang === 'fr' ? 'FR' : 'EN', i.consent === 'yes' ? 'Yes' : 'No']);
    if (!sh.getRange(1, 20).getValue()) sh.getRange(1, 20).setValue('Share on social').setFontWeight('bold').setBackground('#710014').setFontColor('#ffffff');
    props.setProperty('ORDER_' + orderId, JSON.stringify({
      token: token, folderId: folder.getId(), row: sh.getLastRow(), count: p.count, uploaded: 0,
      lang: d.lang === 'fr' ? 'fr' : 'en', pkg: d.pkg, code: code, discount: discount, shipping: ship, total: total,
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
  const ship = o.shipping === undefined ? p.shipping : o.shipping;
  const IMG = 'https://elitememoryco.github.io/email/';
  const F = "font-family:'Helvetica Neue',Helvetica,Arial,sans-serif;";
  const up = s => String(s).toUpperCase();
  const label = 'font-size:10.5px;letter-spacing:2px;color:#7a726e;padding:8px 8px 8px 0;border-bottom:1px solid #ddd6cc;width:36%;vertical-align:top';
  const val = 'font-size:12.5px;letter-spacing:2px;color:#161616;padding:8px 0;border-bottom:1px solid #ddd6cc;vertical-align:top;word-break:break-word;overflow-wrap:anywhere';
  const row = (k, v) => '<tr><td style="' + label + '">' + k + '</td><td style="' + val + '">' + v + '</td></tr>';
  const section = t => '<div style="margin:26px 0 4px;font-size:11px;letter-spacing:3px;color:#710014;font-weight:bold">' + t + '</div>';
  const consent = i.consent === 'yes'
    ? '<b style="color:#2f6b46">YES, OK TO SHARE</b>' : '<b style="color:#a51d24">NO, KEEP PRIVATE</b>';
  const paper = 'background-color:#f2f0ec;background-image:url(' + IMG + 'paper.jpg)';
  const beige = 'background-color:#d8d2c9;background-image:url(' + IMG + 'beige.jpg)';
  const html =
    '<div style="background:#e9e6e1;padding:20px 8px;' + F + '">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:600px;margin:0 auto;border-collapse:collapse;table-layout:fixed">' +
    '<tr><td style="padding:0;font-size:0;line-height:0"><img src="' + IMG + 'header-owner.png" width="600" alt="ELITEMEMORY.CO · NEW ORDER!" style="display:block;width:100%;height:auto;border:0"></td></tr>' +
    '<tr><td background="' + IMG + 'paper.jpg" style="' + paper + ';padding:6px 40px 30px">' +
      '<div style="text-align:center;font-size:12px;letter-spacing:3px;color:#7a726e">ORDER NUMBER</div>' +
      '<div style="text-align:center;font-size:20px;letter-spacing:3px;font-weight:bold;color:#161616;margin-top:4px">' + id + '</div>' +
      section('CUSTOMER') + '<table width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;table-layout:fixed">' +
        row('NAME', up(i.name)) + row('EMAIL', '<a href="mailto:' + i.email + '" style="color:#710014;text-decoration:none;letter-spacing:.5px">' + up(i.email) + '</a>') +
        row('PHONE', i.phone || '—') + row('SOCIAL MEDIA', consent) + row('LANGUAGE', o.lang === 'fr' ? 'FRENCH' : 'ENGLISH') + '</table>' +
      section('SHIP TO') + '<div style="font-size:12.5px;letter-spacing:2px;line-height:1.8;color:#161616;padding:6px 0">' +
        up(i.name) + '<br>' + up(i.address + (i.apt ? ', ' + i.apt : '')) + '<br>' + up(i.city + ', ' + i.prov + ' ' + i.postal) + '</div>' +
      section('ORDER') + '<table width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;table-layout:fixed">' +
        row('PACKAGE', packName_(p).toUpperCase() + (p.perk ? '<br><span style="color:#710014">+ CLEAR ACRYLIC MAGNET</span>' : '')) +
        row('MAGNETS', money_(p.price)) + row('DISCOUNT', o.discount ? '−' + money_(o.discount) + ' (' + o.code + ')' : '—') +
        row('SHIPPING', ship ? money_(ship) : 'FREE') + row('<b style="color:#161616">TOTAL</b>', '<b>' + money_(o.total) + '</b>') + '</table>' +
    '</td></tr>' +
    '<tr><td style="padding:0;font-size:0;line-height:0"><img src="' + IMG + 'step-owner.png" width="600" alt="TOTAL TO RECEIVE" style="display:block;width:100%;height:auto;border:0"></td></tr>' +
    '<tr><td background="' + IMG + 'beige.jpg" style="' + beige + ';padding:0 28px 22px;text-align:center">' +
      '<div style="font-size:34px;font-weight:bold;color:#710014;letter-spacing:1px">' + money_(o.total) + '</div>' +
      '<div style="font-size:11.5px;letter-spacing:2.5px;color:#710014;line-height:1.7;margin-top:6px">WATCH FOR AN E-TRANSFER FROM<br><b style="letter-spacing:1px;word-break:break-word">' + up(i.email) + '</b></div></td></tr>' +
    '<tr><td background="' + IMG + 'split.jpg" style="background-color:#710014;background-image:url(' + IMG + 'split.jpg);background-position:center center;background-repeat:repeat-x;padding:0 26px">' +
      '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border:1px solid #ffffff;border-collapse:separate"><tr><td style="padding:5px">' +
      '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#f2f0ec"><tr><td style="padding:13px;text-align:center;color:#710014;font-size:11px;letter-spacing:3px">' +
        'WITH THIS ORDER NUMBER IN THE MESSAGE<br><b style="font-size:15px;letter-spacing:3px;white-space:nowrap">' + id + '</b></td></tr></table></td></tr></table>' +
    '</td></tr><tr><td style="background:#710014;padding:28px 26px 30px;text-align:center">' +
      '<a href="' + folderUrl + '" style="display:inline-block;border:1px solid #ffffff;color:#ffffff;text-decoration:none;font-size:12px;letter-spacing:3px;font-weight:bold;padding:14px 28px">OPEN THE PHOTOS</a>' +
      '<div style="margin-top:22px;font-size:10px;letter-spacing:3px;color:#ffffff;opacity:.75">ELITEMEMORY.CO · ORDER NOTIFICATION</div>' +
    '</td></tr></table></div>';
  MailApp.sendEmail({ to: OWNER_EMAIL, subject: 'New order ' + id + ' · ' + i.name + ' · ' + money_(o.total), htmlBody: html, replyTo: i.email, name: BUSINESS + ' WEBSITE' });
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
    order: 'COMMANDE', pkg: packName_(p, true).toUpperCase() + (p.perk ? '<br>+ UN AIMANT ACRYLIQUE TRANSPARENT OFFERT' : ''),
    ship: 'LIVRAISON À',
    start: 'DÈS QUE VOTRE PAIEMENT SERA REÇU, NOUS COMMENCERONS À FABRIQUER VOS AIMANTS ET VOUS ÉCRIRONS LORS DE L\'EXPÉDITION.',
    payT: 'UNE DERNIÈRE<br>ÉTAPE', payD: 'VOTRE TOTAL DE <b>' + amount + '</b> PEUT ÊTRE ENVOYÉ PAR VIREMENT À', msg: 'VEUILLEZ INDIQUER VOTRE NUMÉRO DE COMMANDE :',
    role: 'FONDATRICE'
  } : {
    subj: 'We\'ve received your order ' + id + ' 🤍',
    title: 'WE\'VE RECEIVED<br>YOUR ORDER!',
    hi: 'HI ' + first + '!',
    thanks: 'THANK YOU FOR YOUR ORDER! WE CAN\'T WAIT TO BRING YOUR MEMORIES TO LIFE 🤍',
    order: 'ORDER', pkg: (p.acrylic ? packName_(p).toUpperCase() : p.count + ' CUSTOM PHOTO MAGNETS') + (p.perk ? '<br>+ A COMPLIMENTARY CLEAR ACRYLIC MAGNET' : ''),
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

/* ---------------- "My magnets arrived" + review (received.html) ---------------- */

const REVIEW_HEADERS = ['Date', 'Name', 'Instagram', 'Magnets were', 'Stars', 'Review', 'Photo', 'OK to share', 'Language', 'Website', 'ID', 'Key'];
const SCRIPT_URL = 'https://script.google.com/macros/s/AKfycbyuCLBevc5W6Sylb74DdRyS99O0gO_aZPWgaiMj0r6Gr2GUShtwVVL2CaPf56TqconOYg/exec';

function saveReview(d) {
  const name = clean_(d.name);
  if (!name) throw new Error('Missing name');
  const stars = Math.max(1, Math.min(5, parseInt(d.stars, 10) || 5));
  const review = String(d.review || '').replace(/[<>]/g, '').trim().slice(0, 2000);
  const igRaw = clean_(d.ig).replace(/^@+/, '');
  const ig = igRaw ? '@' + igRaw : '';
  const from = clean_(d.from);
  const consent = d.consent === 'yes';
  const web = consent && d.web === 'yes';   // agreed to the website too (form wording since Dec 15, 2026)
  const id = 'R' + Utilities.getUuid().replace(/-/g, '').slice(0, 10), key = Utilities.getUuid();

  let photoUrl = '';
  if (d.photo && /^data:image\/(jpeg|png|webp);base64,/.test(d.photo)) {
    const b64 = d.photo.split(',')[1];
    if (b64.length > 12000000) throw new Error('Photo too large');
    const blob = Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg',
      Utilities.formatDate(new Date(), 'America/Toronto', 'yyMMdd-HHmm') + ' - ' + name + '.jpg');
    photoUrl = reviewsFolder_().createFile(blob).getUrl();
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    reviewsSheet_().appendRow([new Date(), name, ig, from, stars, review, photoUrl, consent ? 'Yes' : 'No', d.lang === 'fr' ? 'FR' : 'EN',
      web ? 'Waiting' : 'Private', id, key]);
  } finally { lock.releaseLock(); }

  try {
    const starTxt = '★★★★★'.slice(0, stars) + '☆☆☆☆☆'.slice(0, 5 - stars);
    const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;');
    MailApp.sendEmail({
      to: OWNER_EMAIL,
      subject: '🤎 Magnets received: ' + name + ' ' + starTxt,
      htmlBody: '<div style="font-family:Arial,sans-serif;font-size:14px;line-height:1.6;color:#161616">' +
        '<p style="font-size:12px;letter-spacing:2px;text-transform:uppercase;color:#710014;font-weight:bold">Magnets received ✓</p>' +
        '<p><b>' + esc(name) + '</b>' + (ig ? ' · ' + esc(ig) : '') + '<br>' + esc(from) + '</p>' +
        '<p style="font-size:20px;color:#710014">' + starTxt + '</p>' +
        (review ? '<p style="background:#f2f0ec;padding:12px 14px">' + esc(review).replace(/\n/g, '<br>') + '</p>' : '') +
        (photoUrl ? '<p><a href="' + photoUrl + '">See their photo</a></p>' : '') +
        '<p>OK to share on your website and social media: <b>' + (web ? 'Yes' : consent ? 'Social media only' : 'No, keep private') + '</b></p>' +
        (web ? '<p style="margin:22px 0"><a href="' + SCRIPT_URL + '?review=' + id + '&key=' + key + '" style="background:#710014;color:#ffffff;text-decoration:none;padding:14px 24px;font-size:12px;letter-spacing:2px;font-weight:bold;display:inline-block">CHOOSE: SHOW ON WEBSITE OR NOT</a></p>' : '') + '</div>'
    });
  } catch (e) { /* the review is saved even if the email fails */ }
  return { ok: true };
}

// One tap from the review email: no form needed. Column V of the order row.
const ARRIVED_COL = 22;
function confirmArrival(d) {
  const id = clean_(d.order);
  if (!/^(EM|JF)-[A-Z0-9-]{3,40}$/i.test(id)) throw new Error('Order not found');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let name, realId;
  try {
    const sh = sheet_(), row = findRow_(sh, id);
    if (!row) throw new Error('Order not found');
    if (sh.getMaxColumns() < ARRIVED_COL) sh.insertColumnsAfter(sh.getMaxColumns(), ARRIVED_COL - sh.getMaxColumns());
    if (sh.getRange(row, ARRIVED_COL).getValue()) return { ok: true };   // already confirmed, no second email
    if (!sh.getRange(1, ARRIVED_COL).getValue()) sh.getRange(1, ARRIVED_COL).setValue('Arrived').setFontWeight('bold').setBackground('#710014').setFontColor('#ffffff');
    sh.getRange(row, ARRIVED_COL).setValue(new Date());
    realId = String(sh.getRange(row, 2).getValue());
    name = String(sh.getRange(row, 4).getValue());
  } finally { lock.releaseLock(); }
  try {
    const esc = t => String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;');
    MailApp.sendEmail({
      to: OWNER_EMAIL,
      subject: '📬 Delivery confirmed: ' + name,
      htmlBody: '<div style="font-family:Arial,sans-serif;font-size:14px;line-height:1.6;color:#161616">' +
        '<p style="font-size:12px;letter-spacing:2px;text-transform:uppercase;color:#710014;font-weight:bold">Delivery confirmed ✓</p>' +
        '<p><b>' + esc(name) + '</b> tapped "My magnets arrived" in your email.<br>Order ' + esc(realId) + '</p>' +
        '<p>If they also leave a review, you will get a separate email.</p></div>'
    });
  } catch (e) { /* the date is saved even if the email fails */ }
  return { ok: true };
}

function reviewsSheet_() {
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
  let sh = ss.getSheetByName('Reviews');
  if (!sh) {
    sh = ss.insertSheet('Reviews', ss.getSheets().length);   // added at the end so Orders stays the first tab
    sh.appendRow(REVIEW_HEADERS);
    sh.getRange(1, 1, 1, REVIEW_HEADERS.length).setFontWeight('bold').setBackground('#710014').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  if (sh.getRange(1, 10).getValue() !== 'Website') {   // sheet made before website reviews existed
    sh.getRange(1, 1, 1, REVIEW_HEADERS.length).setValues([REVIEW_HEADERS]).setFontWeight('bold').setBackground('#710014').setFontColor('#ffffff');
  }
  return sh;
}

// Website column: Waiting, Approved, Approved no photo, Hidden, or Private (the customer did not agree)
function publicName_(n) {
  const w = String(n || '').trim().split(/\s+/);
  return w.length > 1 ? w[0] + ' ' + w[w.length - 1].charAt(0).toUpperCase() + '.' : w[0];
}
function reviewRow_(id) {
  if (!/^R[0-9a-f]{10}$/.test(String(id))) return null;
  const sh = reviewsSheet_(), v = sh.getDataRange().getValues();
  for (let r = 1; r < v.length; r++) if (v[r][10] === id) return { sh: sh, row: r + 1, v: v[r] };
  return null;
}
function listReviews_() {
  const v = reviewsSheet_().getDataRange().getValues(), list = [];
  for (let r = v.length - 1; r > 0 && list.length < 60; r--) {
    const x = v[r], st = String(x[9]);
    if (st.indexOf('Approved') !== 0 || x[7] !== 'Yes' || !x[10]) continue;
    list.push({ id: x[10], name: publicName_(x[1]), stars: x[4], text: String(x[5]), photo: st === 'Approved' && !!x[6], gift: String(x[3]) !== 'Own order', lang: x[8] === 'FR' ? 'fr' : 'en' });
  }
  return { ok: true, reviews: list };
}
function photoData_(url) {
  const m = String(url).match(/[-\w]{25,}/);
  if (!m) throw new Error('No photo');
  const b = DriveApp.getFileById(m[0]).getBlob();
  return 'data:image/jpeg;base64,' + Utilities.base64Encode(b.getBytes());
}
function reviewPhoto_(d) {
  const x = reviewRow_(d.id);
  if (!x || x.v[9] !== 'Approved' || x.v[7] !== 'Yes' || !x.v[6]) throw new Error('No photo');
  return { ok: true, data: photoData_(x.v[6]) };
}

// Page opened from the review email: nothing changes until a button is pressed
function reviewPage_(id, key) {
  const x = reviewRow_(id), esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
  const wrap = h => HtmlService.createHtmlOutput('<style>body{font:16px/1.6 Arial,sans-serif;background:#f2f0ec;color:#161616;margin:0;padding:24px 20px}main{max-width:440px;margin:auto}h1{font-size:20px;color:#710014}img{width:100%;border:8px solid #fff;box-sizing:border-box}button{display:block;width:100%;padding:15px;margin:10px 0;border:1.5px solid #710014;background:none;color:#710014;font:bold 15px Arial}button.p{background:#710014;color:#fff}button:disabled{opacity:.5}.s{color:#710014;font-size:22px}</style><main>' + h + '</main>')
    .setTitle('EliteMemory.Co review').addMetaTag('viewport', 'width=device-width, initial-scale=1');
  if (!x || !key || x.v[11] !== key) return wrap('<h1>This review link is not valid.</h1>');
  let pic = '';
  if (x.v[6]) { try { pic = '<img alt="Customer photo" src="' + photoData_(x.v[6]) + '">'; } catch (e) {} }
  const n = Number(x.v[4]);
  return wrap('<h1>Show this review on your website?</h1><p class="s">' + '★★★★★'.slice(0, n) + '☆☆☆☆☆'.slice(0, 5 - n) + '</p><p>' + esc(x.v[5] || '(no words, only stars)') + '</p>' + pic +
    '<p><b>Name on the website:</b> ' + esc(publicName_(x.v[1])) + '<br><b>Right now:</b> <span id="st">' + esc(x.v[9]) + '</span></p>' +
    (pic ? '<button class="p" data-c="Approved">Show with photo</button><button data-c="Approved no photo">Show without photo</button>' : '<button class="p" data-c="Approved">Show on website</button>') +
    '<button data-c="Hidden">Do not show</button><p id="m" role="status"></p>' +
    '<script>var b=document.querySelectorAll("button"),m=document.getElementById("m");b.forEach(function(x){x.onclick=function(){b.forEach(function(y){y.disabled=true});m.textContent="Saving...";' +
    'google.script.run.withSuccessHandler(function(s){document.getElementById("st").textContent=s;m.textContent=s==="Hidden"?"Done. It will not show.":"Done! It is on your website now.";b.forEach(function(y){y.disabled=false})})' +
    '.withFailureHandler(function(){m.textContent="That did not save. Please try again.";b.forEach(function(y){y.disabled=false})}).decideReview("' + id + '","' + x.v[11] + '",x.dataset.c)}})<\/script>');
}
function decideReview(id, key, choice) {
  if (['Approved', 'Approved no photo', 'Hidden'].indexOf(choice) < 0) throw new Error('Unknown choice');
  const x = reviewRow_(id);
  if (!x || !key || x.v[11] !== key || x.v[7] !== 'Yes' || x.v[9] === 'Private') throw new Error('Not allowed');
  x.sh.getRange(x.row, 10).setValue(choice);
  return choice;
}

function reviewsFolder_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('REVIEWS_FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.getFolderById(props.getProperty('FOLDER_ID')).createFolder('Reviews');
  props.setProperty('REVIEWS_FOLDER_ID', f.getId());
  return f;
}

/* ---------------- Visitor counter (visits.js) ---------------- */

const VISIT_HEADERS = ['Date', 'Page', 'Came from', 'Visitor', 'Device', 'First visit'];

function logVisit(d) {
  const sh = visitsSheet_();
  sh.appendRow([new Date(), clean_(d.page).slice(0, 60) || '/', clean_(d.source).slice(0, 40),
    clean_(d.vid).slice(0, 12), d.mobile ? 'Phone' : 'Computer', d.isNew ? 'Yes' : 'No']);
  return { ok: true };
}

function visitsSheet_() {
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
  let sh = ss.getSheetByName('Visits');
  if (!sh) {
    sh = ss.insertSheet('Visits', ss.getSheets().length);
    sh.appendRow(VISIT_HEADERS);
    sh.getRange(1, 1, 1, VISIT_HEADERS.length).setFontWeight('bold').setBackground('#710014').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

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
