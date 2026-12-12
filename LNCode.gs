/**
 * Lacquered Nailz — order system backend (Google Apps Script)
 * Lives inside the "Lacquered Nailz Orders" Google Sheet:
 *   Extensions → Apps Script → paste this whole file into Code.gs.
 *
 * First time only: choose "setup" in the function menu and press Run.
 * It creates the tabs (Orders, Prices, Collateral, Expenses) and asks for permissions.
 */

var SHOP = {
  name: 'Lacquered Nailz',
  photoFolder: 'Order Photos',   // must match your Drive folder name
  ownerEmail: '',                // leave empty = the Google account that owns this script
  instagram: ''                  // e.g. '@lacquerednailz' — shown in customer emails
};

var ORDER_HEADERS = [
  'Order ID', 'Submitted', 'Status', 'Source', 'Type', 'Collection', 'Design', 'Tier',
  'Shape', 'Length', 'Fit change?', 'Size method', 'Sizes', 'Notes', 'Original order',
  'Inspo photos', 'Sizing photos', 'Name', 'Email', 'Instagram', 'Phone',
  'Delivery', 'Address', 'Estimate', 'Quote', 'Paid', 'Due date', 'Tracking #', 'Internal notes'
];
var STATUSES = ['New', 'Quoted', 'Invoiced', 'Paid', 'In production', 'Ready', 'Shipped', 'Picked up', 'Cancelled'];

/* ------------------------------------------------------------------ */
/* One-time setup                                                      */
/* ------------------------------------------------------------------ */
function setup() {
  var ss = SpreadsheetApp.getActive();

  var orders = sheet_(ss, 'Orders', ORDER_HEADERS);
  orders.setFrozenRows(1);
  var statusRule = SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).build();
  orders.getRange(2, 3, 1000, 1).setDataValidation(statusRule);
  // Paid column: checkbox rule only (insertCheckboxes would fill empty rows and break new-row numbering)
  orders.getRange(2, 26, 1000, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());

  var prices = sheet_(ss, 'Prices', ['Key', 'What it is', 'Price']);
  if (prices.getLastRow() < 2) {
    prices.getRange(2, 1, 10, 3).setValues([
      ['premade_after_dark', 'Premade · After Dark', ''],
      ['premade_bare_bones', 'Premade · Bare Bones', ''],
      ['premade_sweet_venom', 'Premade · Sweet Venom', ''],
      ['premade_beautiful_chaos', 'Premade · Beautiful Chaos', ''],
      ['tier_1', 'Custom · Tier I Basic (starting)', 25],
      ['tier_2', 'Custom · Tier II Refined (starting)', 35],
      ['tier_3', 'Custom · Tier III Detailed (starting)', 45],
      ['tier_4', 'Custom · Tier IV Luxe (starting)', 60],
      ['sizing_kit', 'Sizing kit', 4],
      ['shipping', 'Shipping (flat)', 5]
    ]);
    prices.getRange('A1:C1').setNote('Change prices in column C. Leave blank to show "Price TBA". Don\'t rename the keys in column A.');
  }

  var col = sheet_(ss, 'Collateral', ['Item', 'Type', 'Where it\'s used', 'Status', 'Where it lives', 'Notes']);
  if (col.getLastRow() < 2) {
    var rows = [
      ['Logo set (wordmark, stacked, monogram, sparkle, tagline)', 'Brand', 'Everywhere', 'Done', 'Figma', ''],
      ['Sizing kit card (front/back)', 'In-package', 'Sizing kit orders', 'Done', 'Figma', ''],
      ['Pricing sheet · all four tiers', 'Social', 'IG post / highlight', 'In progress', 'Figma', ''],
      ['Pricing carousel (7 slides)', 'Social', 'IG post', 'In progress', 'Figma', 'Cover, tiers, finishes, charms, how to order, policies'],
      ['How to Order', 'Social', 'IG highlight', 'In progress', 'Figma', ''],
      ['Custom Order Info', 'Social', 'IG highlight', 'In progress', 'Figma', ''],
      ['Collection highlight covers (After Dark, Bare Bones, Sweet Venom, Beautiful Chaos)', 'Social', 'IG highlights', 'Idea', '', ''],
      ['Policies highlight', 'Social', 'IG highlight', 'Idea', '', ''],
      ['Instagram story template', 'Social', 'IG stories', 'In progress', 'Figma', ''],
      ['Thank-you card + application & removal (back)', 'In-package', 'Every order', 'In progress', 'Figma', 'Application & removal art exists'],
      ['Stickers', 'In-package', 'Every order', 'Idea', '', 'Optional'],
      ['Clear nail case', 'Packaging', 'Every order', 'To buy', '', ''],
      ['Prep kit: buffer, file, cuticle pusher, alcohol pad', 'Packaging', 'Every order', 'To buy', '', ''],
      ['Nail glue + sticky tabs', 'Packaging', 'Every order', 'To buy', '', ''],
      ['Padded mailers', 'Packaging', 'Shipped orders', 'To buy', '', '']
    ];
    col.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
    var cRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(['Idea', 'In progress', 'Done', 'Posted', 'Printed', 'To buy', 'Stocked'], true).build();
    col.getRange(2, 4, 200, 1).setDataValidation(cRule);
  }

  sheet_(ss, 'Expenses', ['Date', 'Item', 'Category', 'Amount', 'Vendor', 'Notes']);

  var des = sheet_(ss, 'Designs', ['Show', 'Set name', 'Collection', 'Price', 'Photo link', 'Shape shown', 'Length shown', 'Notes']);
  des.getRange(2, 1, 500, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
  des.getRange(2, 3, 500, 1).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['After Dark', 'Bare Bones', 'Sweet Venom', 'Beautiful Chaos'], true).build());
  des.getRange(2, 6, 500, 1).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['Square', 'Almond', 'Coffin', 'Stiletto', 'Round'], true).build());
  des.getRange(2, 7, 500, 1).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['Short', 'Medium', 'Long'], true).build());
  des.getRange('E1').setNote('Paste a Google Drive link to the photo. In Drive, set the photo (or its folder) to "Anyone with the link can view".');
  des.getRange('D1').setNote('Leave blank to use the collection price from the Prices tab.');
  folder_(); // makes sure the photo folder exists
  SpreadsheetApp.getUi().alert('Setup done. Next: Deploy → New deployment → Web app.');
}

function sheet_(ss, name, headers) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

/* ------------------------------------------------------------------ */
/* Web app endpoints                                                   */
/* ------------------------------------------------------------------ */
function doGet(e) {
  var action = e && e.parameter && e.parameter.action;
  if (action === 'prices') return json_({ ok: true, prices: prices_() });
  if (action === 'catalog') return json_({ ok: true, prices: prices_(), designs: designs_() });
  return json_({ ok: true, shop: SHOP.name });
}

function doPost(e) {
  try {
    var body = JSON.parse(e.postData.contents);
    if (body.action === 'order') return json_(saveOrder_(body.order || {}));
    if (String(body.action).indexOf('admin_') === 0) return json_(admin_(body));
    return json_({ ok: false, error: 'Unknown action' });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: 'Server error' });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function prices_() {
  var sh = SpreadsheetApp.getActive().getSheetByName('Prices'), out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(function (r) {
    if (r[0]) out[String(r[0]).trim()] = (r[2] === '' || r[2] === null) ? null : Number(r[2]);
  });
  return out;
}

var COL_KEYS = { 'After Dark': 'after_dark', 'Bare Bones': 'bare_bones', 'Sweet Venom': 'sweet_venom', 'Beautiful Chaos': 'beautiful_chaos' };

function designs_() {
  var sh = SpreadsheetApp.getActive().getSheetByName('Designs');
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues().map(function (r, i) {
    if (r[0] !== true || !r[1] || !COL_KEYS[r[2]]) return null;
    return { id: 'd' + (i + 2), name: String(r[1]), collection: COL_KEYS[r[2]],
      price: r[3] === '' ? null : Number(r[3]), img: photoUrl_(r[4]), shape: r[5] || '', length: r[6] || '' };
  }).filter(Boolean);
}

// Turns a Drive share link into a direct image link the form can show
function photoUrl_(link) {
  link = String(link || '').trim();
  var m = /\/d\/([\w-]{20,})/.exec(link) || /[?&]id=([\w-]{20,})/.exec(link);
  return m ? 'https://lh3.googleusercontent.com/d/' + m[1] + '=w800' : link;
}

/* ------------------------------------------------------------------ */
/* Saving an order                                                     */
/* ------------------------------------------------------------------ */
function saveOrder_(o) {
  if (o.hp) return { ok: true, orderId: 'LN-0000' };                 // spam bot filled the hidden field
  var email = String(o.email || '').trim();
  if (!o.name || !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email)) return { ok: false, error: 'Missing name or email' };
  if (['premade', 'custom', 'kit', 'replacement'].indexOf(o.type) < 0) return { ok: false, error: 'Missing order type' };

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName('Orders');
    var id = nextId_(sh);                                             // LN-1001, LN-1002…

    var inspo = savePhotos_(id, 'inspo', o.inspo, 5);
    var sizing = savePhotos_(id, 'sizing', o.sizingPhotos, 4);
    var typeName = { premade: 'Collection set', custom: 'Custom', kit: 'Sizing kit', replacement: 'Replacement' }[o.type];

    var row = [
      id, new Date(), 'New', 'Order form', typeName, o.collection || '', o.design || '', o.tier || '',
      o.shape || '', o.length || '', o.changeFit ? 'Yes' : '', o.sizeMethod || '', o.sizes || '',
      clip_((o.notes || '') + (o.links ? (o.notes ? '\n' : '') + 'Links: ' + o.links : ''), 2000), o.origOrder || '',
      inspo.folderUrl || '', sizing.folderUrl || '',
      clip_(o.name, 120), email, clip_(o.instagram, 60), clip_(o.phone, 40),
      o.delivery || '', clip_(o.address, 400), o.estimate || '', '', false, '', '', ''
    ];
    sh.appendRow(row);
    lock.releaseLock();

    notifyOwner_(id, o, typeName, ss.getUrl(), inspo.folderUrl || sizing.folderUrl);
    confirmCustomer_(id, o, typeName, email);
    return { ok: true, orderId: id };
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function clip_(v, n) { v = String(v == null ? '' : v); return v.length > n ? v.slice(0, n) : v; }

function folder_() {
  var it = DriveApp.getFoldersByName(SHOP.photoFolder);
  return it.hasNext() ? it.next() : DriveApp.createFolder(SHOP.photoFolder);
}

function savePhotos_(id, kind, photos, max) {
  if (!photos || !photos.length) return {};
  var parent = folder_();
  var sub = parent.getFoldersByName(id);
  var f = sub.hasNext() ? sub.next() : parent.createFolder(id);
  photos.slice(0, max).forEach(function (p, i) {
    var m = /^data:(image\/[a-z+]+);base64,(.+)$/.exec(p.data || '');
    if (!m) return;
    var blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], kind + '-' + (i + 1) + '.jpg');
    f.createFile(blob);
  });
  return { folderUrl: f.getUrl() };
}


/* ------------------------------------------------------------------ */
/* Admin dashboard (admin.html) — every call needs the dashboard password */
/* Set it once: Lacquered Nailz menu → Set dashboard password.          */
/* ------------------------------------------------------------------ */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Lacquered Nailz')
    .addItem('Set dashboard password', 'setAdminPassword')
    .addItem('Run setup', 'setup')
    .addToUi();
}

function setAdminPassword() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('Dashboard password', 'Choose a password for your admin dashboard (8+ characters):', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var pw = r.getResponseText().trim();
  if (pw.length < 8) { ui.alert('Use at least 8 characters.'); return; }
  PropertiesService.getScriptProperties().setProperty('ADMIN_PASSWORD', pw);
  ui.alert('Saved. Use this password to sign in to your dashboard.');
}

var EXTRA_HEADERS = ['Invoice link', 'Paid on'];
var DUE_DAYS = { 'Collection set': 14, 'Custom': 14, 'Sizing kit': 3, 'Replacement': 7 };

function nextId_(sh) {
  var n = sh.getLastRow() - 1, max = 1000;
  if (n > 0) sh.getRange(2, 1, n, 1).getValues().forEach(function (r) {
    var m = /^LN-(\d+)$/.exec(String(r[0])); if (m) max = Math.max(max, Number(m[1]));
  });
  return 'LN-' + (max + 1);
}

function ordersSheet_() {
  var sh = SpreadsheetApp.getActive().getSheetByName('Orders');
  var h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  EXTRA_HEADERS.forEach(function (x) {
    if (h.indexOf(x) < 0) { sh.getRange(1, h.length + 1).setValue(x).setFontWeight('bold'); h.push(x); }
  });
  return { sh: sh, h: h };
}

function readOrders_() {
  var o = ordersSheet_(), n = o.sh.getLastRow() - 1;
  if (n < 1) return [];
  return o.sh.getRange(2, 1, n, o.h.length).getValues().map(function (r, i) {
    var x = { _row: i + 2 };
    o.h.forEach(function (k, j) { var v = r[j]; x[k] = v instanceof Date ? v.toISOString() : v; });
    return x;
  }).filter(function (x) { return x['Order ID']; });
}

function findOrder_(id) {
  var list = readOrders_();
  for (var i = 0; i < list.length; i++) if (list[i]['Order ID'] === id) return list[i];
  return null;
}

function writeOrder_(row, set) {
  var o = ordersSheet_();
  Object.keys(set).forEach(function (k) {
    var c = o.h.indexOf(k);
    if (c < 0 || k === 'Order ID') return;
    var v = set[k];
    if ((k === 'Due date' || k === 'Paid on') && v) v = new Date(v);
    if (k === 'Quote' && v !== '' && v != null) v = Number(String(v).replace(/[^0-9.]/g, '')) || '';
    o.sh.getRange(row, c + 1).setValue(v);
  });
}

function addBusinessDays_(d, n) {
  d = new Date(d.getTime());
  while (n > 0) { d.setDate(d.getDate() + 1); if (d.getDay() !== 0 && d.getDay() !== 6) n--; }
  return d;
}

// Fills in Paid, Paid on and Due date when an order becomes paid
function applyPaid_(ord, set) {
  if (['Paid', 'In production'].indexOf(set.Status) < 0 || ord.Paid === true) return set;
  set.Paid = true;
  if (!ord['Paid on']) set['Paid on'] = new Date().toISOString();
  if (!ord['Due date'] && !set['Due date']) set['Due date'] = addBusinessDays_(new Date(), DUE_DAYS[ord.Type] || 14).toISOString();
  return set;
}

function admin_(b) {
  var pw = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  if (!pw) return { ok: false, error: 'no_password', message: 'Set a dashboard password first (Lacquered Nailz menu in the Sheet).' };
  if (b.password !== pw) { Utilities.sleep(800); return { ok: false, error: 'bad_password' }; }
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    switch (b.action) {
      case 'admin_login': return { ok: true };
      case 'admin_list': return { ok: true, orders: readOrders_(), expenses: readExpenses_(), sheetUrl: SpreadsheetApp.getActive().getUrl() };
      case 'admin_update': {
        var ord = findOrder_(b.id); if (!ord) return { ok: false, error: 'Order not found' };
        writeOrder_(ord._row, applyPaid_(ord, b.set || {}));
        return { ok: true, order: findOrder_(b.id) };
      }
      case 'admin_email': {
        var o2 = findOrder_(b.id); if (!o2) return { ok: false, error: 'Order not found' };
        var set = applyPaid_(o2, b.set || {});
        writeOrder_(o2._row, set);
        var fresh = findOrder_(b.id);
        if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(String(fresh.Email || ''))) return { ok: true, order: fresh, emailed: false };
        sendUpdate_(fresh, b.kind);
        return { ok: true, order: fresh, emailed: true };
      }
      case 'admin_add': return addManual_(b.order || {});
      case 'admin_expense': {
        var ex = b.expense || {};
        if (!ex.item || !(Number(ex.amount) > 0)) return { ok: false, error: 'Add an item and amount' };
        var es = SpreadsheetApp.getActive().getSheetByName('Expenses');
        es.appendRow([ex.date ? new Date(ex.date) : new Date(), clip_(ex.item, 200), clip_(ex.category, 60), Number(ex.amount), clip_(ex.vendor, 80), clip_(ex.notes, 300)]);
        return { ok: true, expenses: readExpenses_() };
      }
    }
    return { ok: false, error: 'Unknown action' };
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function readExpenses_() {
  var sh = SpreadsheetApp.getActive().getSheetByName('Expenses');
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues().filter(function (r) { return r[1] || r[3]; }).map(function (r) {
    return { date: r[0] instanceof Date ? r[0].toISOString() : r[0], item: r[1], category: r[2], amount: Number(r[3]) || 0, vendor: r[4], notes: r[5] };
  });
}

function addManual_(m) {
  if (!m.name) return { ok: false, error: 'Add a name' };
  var o = ordersSheet_(), sh = o.sh, id = nextId_(sh);
  var paid = m.paid === true;
  var set = {
    'Order ID': id, 'Submitted': new Date(), 'Status': paid ? 'Paid' : (m.quote ? 'Quoted' : 'New'), 'Source': m.source || 'Instagram DM',
    'Type': m.type || 'Custom', 'Design': clip_(m.design, 400), 'Shape': m.shape || '', 'Length': m.length || '',
    'Sizes': clip_(m.sizes, 200), 'Notes': clip_(m.notes, 2000), 'Name': clip_(m.name, 120), 'Email': clip_(m.email, 120),
    'Instagram': clip_(m.instagram, 60), 'Delivery': m.delivery || '', 'Address': clip_(m.address, 400),
    'Quote': m.quote ? Number(String(m.quote).replace(/[^0-9.]/g, '')) || '' : '', 'Paid': paid
  };
  if (paid) { set['Paid on'] = new Date(); set['Due date'] = m.due ? new Date(m.due) : addBusinessDays_(new Date(), DUE_DAYS[set.Type] || 14); }
  else if (m.due) set['Due date'] = new Date(m.due);
  sh.appendRow(o.h.map(function (k) { return set[k] !== undefined ? set[k] : ''; }));
  return { ok: true, order: findOrder_(id) };
}

/* Customer update emails sent from the dashboard */
function sendUpdate_(o, kind) {
  var first = String(o.Name || '').split(' ')[0] || 'there', id = o['Order ID'];
  var due = o['Due date'] ? Utilities.formatDate(new Date(o['Due date']), Session.getScriptTimeZone(), 'EEEE, MMM d') : '';
  var money = o.Quote !== '' && o.Quote != null ? '$' + Number(o.Quote).toFixed(Number(o.Quote) % 1 ? 2 : 0) : '';
  var T = {
    quote: { subj: 'Your Lacquered Nailz quote (' + id + ')', head: 'YOUR QUOTE',
      h1: 'Your quote is ready, ' + first + ' ♡',
      body: '<p style="margin:0 0 18px;text-align:center;font:15px/1.55 ' + SANS + ';color:' + C.muted + '">Here\'s the total for your order. Your order is confirmed and production starts once it\'s paid in full.</p>' +
        bigBox_('TOTAL', money || 'See invoice') +
        (o['Invoice link'] ? '<div style="text-align:center;margin:0 0 8px">' + button_('Pay invoice', o['Invoice link']) + '</div>' : '<p style="margin:0;text-align:center;font:14px ' + SANS + ';color:' + C.muted + '">Your invoice is on its way in a separate email.</p>') },
    paid: { subj: 'Payment received — your set is in the works (' + id + ')', head: 'PAYMENT RECEIVED',
      h1: 'Thank you, ' + first + ' ♡',
      body: '<p style="margin:0 0 18px;text-align:center;font:15px/1.55 ' + SANS + ';color:' + C.muted + '">Your payment is in and your set is officially in production.</p>' +
        (due ? bigBox_('ESTIMATED READY BY', due) : '') +
        '<p style="margin:0;text-align:center;font:13px ' + SANS + ';color:' + C.muted + '">Processing time doesn\'t include shipping. I\'ll let you know if anything changes.</p>' },
    ready: { subj: 'Your order is ready for pickup (' + id + ')', head: 'READY FOR PICKUP',
      h1: 'Your set is ready, ' + first + ' ♡',
      body: '<p style="margin:0;text-align:center;font:15px/1.55 ' + SANS + ';color:' + C.muted + '">Your order is ready for pickup in the South Bay. I\'ll reach out to set up a time, or reply to this email with what works for you.</p>' },
    shipped: { subj: 'Your Lacquered Nailz order shipped (' + id + ')', head: 'ON ITS WAY',
      h1: 'Your set is on its way, ' + first + ' ♡',
      body: '<p style="margin:0 0 18px;text-align:center;font:15px/1.55 ' + SANS + ';color:' + C.muted + '">Your order is packed and shipped. Follow the application and removal card in your box for the best wear.</p>' +
        (o['Tracking #'] ? bigBox_('TRACKING NUMBER', String(o['Tracking #'])) : '') +
        '<p style="margin:0;text-align:center;font:13px ' + SANS + ';color:' + C.muted + '">If it arrives damaged, defective or incorrect, contact me within 48 hours of delivery with photos.</p>' }
  }[kind];
  if (!T) return;
  var body = '<img src="cid:star" width="84" alt="" style="display:block;width:84px;height:auto;margin:0 auto 10px">' +
    '<h1 style="margin:0 0 10px;text-align:center;font:600 22px ' + "'Cinzel'," + SERIF + ';color:' + C.obsidian + '">' + h_(T.h1).replace('♡', '&#9825;') + '</h1>' + T.body +
    '<p style="margin:22px 0 0;text-align:center;font:13px ' + SANS + ';color:' + C.muted + '">Order ' + h_(id) + ' · Questions? Just reply to this email.</p>';
  MailApp.sendEmail({ to: o.Email, subject: T.subj, htmlBody: shell_(T.h1, T.head, body), body: T.h1 + '\n\nOrder ' + id,
    name: SHOP.name, replyTo: ownerEmail_(), inlineImages: images_() });
}

function bigBox_(label, value) {
  return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:0 0 18px"><tr><td align="center" bgcolor="' + C.porcelain + '" style="padding:16px;border-radius:14px;background:' + C.porcelain + ';border:1px solid ' + C.line + '">' +
    '<div style="font:600 11px ' + SANS + ';letter-spacing:2px;color:' + C.amethyst + '">' + h_(label) + '</div>' +
    '<div style="margin-top:6px;font:600 24px ' + "'Cinzel'," + SERIF + ';letter-spacing:2px;color:' + C.obsidian + '">' + h_(value) + '</div></td></tr></table>';
}

/* ------------------------------------------------------------------ */
/* Emails (branded HTML, with a plain-text fallback)                   */
/* The logo (wordmark with tagline) and sparkle star from the Figma     */
/* file are built in at the bottom of this file and sent as images.    */
/* ------------------------------------------------------------------ */
var C = { obsidian: '#151218', lilac: '#CDB8EF', porcelain: '#F5F1F8', amethyst: '#655375', chrome: '#C3C3CB', muted: '#655375', line: '#E6E1EA' };
var SERIF = "Georgia, 'Times New Roman', serif";
var SANS = "'Helvetica Neue', Helvetica, Arial, sans-serif";

function ownerEmail_() { return SHOP.ownerEmail || Session.getEffectiveUser().getEmail(); }
function h_(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }

function images_() {
  return {
    logo: Utilities.newBlob(Utilities.base64Decode(LOGO_PNG), 'image/png', 'lacquered-nailz.png'),
    star: Utilities.newBlob(Utilities.base64Decode(STAR_PNG), 'image/png', 'star.png')
  };
}

function detailRows_(o, typeName) {
  var r = [['Order', typeName]];
  if (o.collection) r.push(['Collection', o.collection]);
  if (o.design) r.push(['Set', o.design]);
  if (o.tier) r.push(['Tier', o.tier]);
  if (o.shape) r.push(['Shape', o.shape]);
  if (o.length) r.push(['Length', o.length]);
  if (o.changeFit) r.push(['Shape/length change', 'Yes']);
  if (o.sizeMethod) r.push(['Sizing', o.sizeMethod + (o.sizes ? ' · ' + o.sizes : '')]);
  if (o.origOrder) r.push(['Original order', o.origOrder]);
  if (o.links) r.push(['Links', o.links]);
  r.push(['Delivery', o.delivery === 'Ship' ? 'Shipping' : 'Local pickup · South Bay']);
  r.push(['Estimate', o.estimate]);
  return r;
}

function table_(rows) {
  return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse">' +
    rows.map(function (x, i) {
      var b = i < rows.length - 1 ? 'border-bottom:1px solid ' + C.line + ';' : '';
      return '<tr><td style="padding:11px 0;' + b + 'font:14px ' + SANS + ';color:' + C.muted + '">' + h_(x[0]) + '</td>' +
        '<td align="right" style="padding:11px 0 11px 12px;word-break:break-word;' + b + 'font:600 14px ' + SANS + ';color:' + C.obsidian + '">' + h_(x[1]).replace(/\n/g, '<br>') + '</td></tr>';
    }).join('') + '</table>';
}

function sigil_(color) {
  return '<table role="presentation" align="center" cellpadding="0" cellspacing="0"><tr>' +
    '<td style="width:70px;border-bottom:1px solid ' + color + ';font-size:0">&nbsp;</td>' +
    '<td style="padding:0 10px;font:14px ' + SERIF + ';color:' + color + '">&#10022;</td>' +
    '<td style="width:70px;border-bottom:1px solid ' + color + ';font-size:0">&nbsp;</td></tr></table>';
}

function shell_(preheader, header, body) {
  return '<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">' +
    '<link href="https://fonts.googleapis.com/css2?family=UnifrakturMaguntia&family=Cinzel:wght@600&display=swap" rel="stylesheet"></head>' +
    '<body style="margin:0;padding:0;background:' + C.porcelain + '">' +
    '<div style="display:none;max-height:0;overflow:hidden;opacity:0">' + h_(preheader) + '</div>' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" bgcolor="' + C.porcelain + '" style="background:' + C.porcelain + '"><tr><td align="center" bgcolor="' + C.porcelain + '" style="padding:28px 12px">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" bgcolor="#ffffff" style="max-width:560px;background:#ffffff;border-radius:20px;overflow:hidden;border:1px solid ' + C.line + '">' +
    '<tr><td align="center" bgcolor="' + C.obsidian + '" style="background:' + C.obsidian + ';padding:26px 24px 26px">' +
    '<img src="cid:logo" width="320" alt="Lacquered Nailz · Handmade press-ons" style="display:block;width:320px;max-width:90%;height:auto;margin:0 auto 12px;border:0;font:600 24px ' + SERIF + ';color:' + C.lilac + '">' +
    sigil_(C.amethyst) +
    '<div style="margin-top:12px;font:600 12px ' + "'Cinzel'," + SERIF + ';letter-spacing:4px;color:' + C.chrome + '">' + h_(header) + '</div>' +
    '</td></tr>' +
    '<tr><td style="padding:30px 28px 10px">' + body + '</td></tr>' +
    '<tr><td align="center" style="padding:18px 28px 30px">' + sigil_(C.lilac) +
    '<p style="margin:14px 0 0;font:13px ' + SANS + ';color:' + C.muted + '">Made with care, just for you &#9825;</p>' +
    (SHOP.instagram ? '<p style="margin:6px 0 0;font:600 13px ' + SANS + ';color:' + C.amethyst + '">' + h_(SHOP.instagram) + '</p>' : '') +
    '</td></tr></table></td></tr></table></body></html>';
}

function button_(label, url) {
  return '<table role="presentation" cellpadding="0" cellspacing="0" style="display:inline-table;margin:0 8px 10px 0"><tr><td style="background:' + C.obsidian + ';border-radius:999px">' +
    '<a href="' + h_(url) + '" style="display:inline-block;padding:13px 22px;font:600 14px ' + SANS + ';color:' + C.porcelain + ';text-decoration:none">' + h_(label) + '</a></td></tr></table>';
}

function notifyOwner_(id, o, typeName, sheetUrl, photosUrl) {
  var cust = [['Name', o.name], ['Email', o.email]];
  if (o.instagram) cust.push(['Instagram', o.instagram]);
  if (o.phone) cust.push(['Phone', o.phone]);
  if (o.address) cust.push(['Ship to', o.address]);
  var body =
    '<p style="margin:0;font:600 12px ' + SANS + ';letter-spacing:2px;color:' + C.amethyst + '">NEW ORDER REQUEST</p>' +
    '<h1 style="margin:6px 0 4px;font:600 26px ' + "'Cinzel'," + SERIF + ';color:' + C.obsidian + '">' + h_(id) + ' · ' + h_(typeName) + '</h1>' +
    '<p style="margin:0 0 20px;font:15px ' + SANS + ';color:' + C.muted + '">from ' + h_(o.name) + '</p>' +
    table_(detailRows_(o, typeName)) +
    (o.notes ? '<div style="margin:18px 0 0;padding:14px 16px;border-radius:12px;background:' + C.porcelain + ';font:14px/1.5 ' + SANS + ';color:' + C.obsidian + '"><b>Notes</b><br>' + h_(o.notes).replace(/\n/g, '<br>') + '</div>' : '') +
    '<p style="margin:24px 0 6px;font:600 12px ' + SANS + ';letter-spacing:2px;color:' + C.amethyst + '">CUSTOMER</p>' + table_(cust) +
    '<div style="margin-top:22px">' + button_('Open Orders sheet', sheetUrl) + (photosUrl ? button_('View photos', photosUrl) : '') + '</div>' +
    '<p style="margin:8px 0 0;font:13px ' + SANS + ';color:' + C.muted + '">Reply to this email to write to the customer directly.</p>';
  var plain = 'New order ' + id + ' (' + typeName + ') from ' + o.name + ' · ' + o.email + '\nEstimate: ' + o.estimate + '\nSheet: ' + sheetUrl + (photosUrl ? '\nPhotos: ' + photosUrl : '');
  var opts = { to: ownerEmail_(), subject: '♡ New order ' + id + ' — ' + typeName + ' · ' + o.name, body: plain, htmlBody: shell_('New ' + typeName + ' request from ' + o.name, 'NEW ORDER', body), replyTo: o.email, name: SHOP.name, inlineImages: images_() };
  MailApp.sendEmail(opts);
}

function confirmCustomer_(id, o, typeName, email) {
  var first = String(o.name).split(' ')[0];
  var quote = (o.type === 'custom' || o.type === 'replacement');
  var steps = [
    ['I review your request', 'Your design, sizes and photos.'],
    ['You get an invoice', quote ? 'With your final quote, sent to this email.' : 'Sent to this email.'],
    ['Production begins', 'As soon as your invoice is paid in full.']
  ];
  var stepsHtml = '<table role="presentation" width="100%" cellpadding="0" cellspacing="0">' + steps.map(function (s, i) {
    return '<tr><td valign="top" style="width:40px;padding:0 0 14px"><div style="width:28px;height:28px;border-radius:14px;background:' + C.lilac + ';text-align:center;font:600 14px/28px ' + SANS + ';color:' + C.obsidian + '">' + (i + 1) + '</div></td>' +
      '<td style="padding:3px 0 14px;font:14px/1.45 ' + SANS + ';color:' + C.muted + '"><b style="color:' + C.obsidian + '">' + h_(s[0]) + '</b><br>' + h_(s[1]) + '</td></tr>';
  }).join('') + '</table>';
  var good = [
    'Made-to-order and custom sets take about 7–14 business days; ready-to-ship sets about 2–3 (shipping not included).',
    'Every set is handmade, so small variations are part of the charm.',
    'Cancellations are possible within 24 hours of payment if production hasn\'t started.',
    'No returns for change of mind or customer-provided sizing. If your order arrives damaged, defective or incorrect, contact me within 48 hours with photos.'
  ];
  var body =
    '<img src="cid:star" width="84" alt="" style="display:block;width:84px;height:auto;margin:0 auto 10px">' +
    '<h1 style="margin:0 0 10px;text-align:center;font:600 24px ' + "'Cinzel'," + SERIF + ';color:' + C.obsidian + '">Thank you, ' + h_(first) + ' &#9825;</h1>' +
    '<p style="margin:0 0 20px;text-align:center;font:15px/1.55 ' + SANS + ';color:' + C.muted + '">Your order request is in. Nothing has been charged yet.</p>' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:0 0 24px"><tr><td align="center" style="padding:16px;border-radius:14px;background:' + C.porcelain + ';border:1px solid ' + C.line + '">' +
    '<div style="font:600 11px ' + SANS + ';letter-spacing:2px;color:' + C.amethyst + '">YOUR ORDER NUMBER</div>' +
    '<div style="margin-top:6px;font:600 24px ' + "'Cinzel'," + SERIF + ';letter-spacing:3px;color:' + C.obsidian + '">' + h_(id) + '</div></td></tr></table>' +
    '<p style="margin:0 0 6px;font:600 12px ' + SANS + ';letter-spacing:2px;color:' + C.amethyst + '">YOUR REQUEST</p>' + table_(detailRows_(o, typeName)) +
    '<p style="margin:26px 0 12px;font:600 12px ' + SANS + ';letter-spacing:2px;color:' + C.amethyst + '">WHAT HAPPENS NEXT</p>' + stepsHtml +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:10px 0 0"><tr><td bgcolor="' + C.obsidian + '" style="padding:16px 18px;border-radius:14px;background:' + C.obsidian + '">' +
    '<p style="margin:0 0 8px;font:600 12px ' + SANS + ';letter-spacing:2px;color:' + C.lilac + '">GOOD TO KNOW</p>' +
    good.map(function (g) { return '<p style="margin:0 0 8px;font:13px/1.5 ' + SANS + ';color:' + C.porcelain + '">&#10022;&nbsp; ' + h_(g) + '</p>'; }).join('') + '</td></tr></table>' +
    '<p style="margin:20px 0 0;font:14px/1.5 ' + SANS + ';color:' + C.muted + '">Questions? Reply to this email' + (SHOP.instagram ? ' or DM ' + h_(SHOP.instagram) + ' on Instagram' : '') + ' with your order number.</p>';
  var plain = 'Hi ' + first + ',\n\nThank you for your order request with Lacquered Nailz! Your order number is ' + id + '.\n\n' +
    '1. I review your request.\n2. I email you an invoice' + (quote ? ' with your final quote' : '') + '.\n3. Production starts once it\'s paid in full.\n\n' + good.map(function (g) { return '- ' + g; }).join('\n') + '\n\nLacquered Nailz';
  var opts = { to: email, subject: 'Lacquered Nailz — we got your order request (' + id + ')', body: plain, htmlBody: shell_('Order ' + id + ' received. Here\'s what happens next.', 'ORDER REQUEST RECEIVED', body), name: SHOP.name, replyTo: ownerEmail_(), inlineImages: images_() };
  MailApp.sendEmail(opts);
}

/* Run this from the editor to preview both emails in your own inbox */
function testEmails() {
  var o = { type: 'custom', tier: 'Tier II — Refined', shape: 'Almond', length: 'Medium', sizeMethod: 'Sizing kit', sizes: 'L: 3-6-5-7-9 / R: 3-6-5-7-9',
    notes: 'Black chrome with silver crosses on the ring fingers', name: 'Test Customer', email: ownerEmail_(), instagram: '@test', delivery: 'Ship', address: '1 Main St\nTorrance, CA 90501', estimate: 'from $40' };
  notifyOwner_('LN-TEST', o, 'Custom', SpreadsheetApp.getActive().getUrl(), '');
  confirmCustomer_('LN-TEST', o, 'Custom', ownerEmail_());
}

/* Brand images (exported from the Lacquered Nailz Figma file) */
var LOGO_PNG = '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';
var STAR_PNG = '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';
