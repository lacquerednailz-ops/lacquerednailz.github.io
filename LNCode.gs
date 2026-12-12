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
  instagram: '@lacquered.nailz', // shown in customer emails (the Settings tab can override it)
  adminPassword: 'Fuji.Nailz26'  // dashboard password. KEEP THIS FILE PRIVATE: don't upload it to GitHub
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
  settingsSheet_();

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

/* Settings tab: payment handles and Instagram, edited in the Sheet */
function settingsSheet_() {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName('Settings');
  if (!sh) {
    sh = ss.insertSheet('Settings');
    sh.getRange(1, 1, 1, 3).setValues([['Setting', 'Value', 'What it is']]).setFontWeight('bold');
    sh.getRange(2, 1, 3, 3).setValues([
      ['venmo', '', 'Your Venmo username, without the @'],
      ['paypal', '', 'Your PayPal.me name (paypal.me/THIS-PART)'],
      ['instagram', '@lacquered.nailz', 'Your Instagram handle']
    ]);
    sh.setFrozenRows(1);
  }
  return sh;
}
function settings_() {
  var sh = settingsSheet_(), out = {};
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
    if (r[0]) out[String(r[0]).trim().toLowerCase()] = String(r[1]).trim();
  });
  out.venmo = (out.venmo || '').replace(/^@/, '');
  out.paypal = (out.paypal || '').replace(/^https?:\/\/(www\.)?paypal\.me\//i, '').replace(/\/.*$/, '');
  return out;
}
function shopIg_() {
  try { var ig = settings_().instagram; if (ig) return ig.charAt(0) === '@' ? ig : '@' + ig; } catch (e) {}
  return SHOP.instagram;
}
function payLinks_(total, id) {
  var s = settings_(), amt = Number(total).toFixed(2), note = 'Lacquered Nailz ' + id, out = [];
  if (s.venmo) out.push({ name: 'Venmo', url: 'https://venmo.com/' + encodeURIComponent(s.venmo) + '?txn=pay&amount=' + amt + '&note=' + encodeURIComponent(note) });
  if (s.paypal) out.push({ name: 'PayPal', url: 'https://www.paypal.com/paypalme/' + encodeURIComponent(s.paypal) + '/' + amt + 'USD' });
  return out;
}

var EXTRA_HEADERS = ['Invoice link', 'Paid on', 'Invoice items'];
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
  var pw = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD') || SHOP.adminPassword;
  if (!pw) return { ok: false, error: 'no_password', message: 'Set a dashboard password first (Lacquered Nailz menu in the Sheet).' };
  if (b.password !== pw) { Utilities.sleep(800); return { ok: false, error: 'bad_password' }; }
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    switch (b.action) {
      case 'admin_login': return { ok: true };
      case 'admin_list': return { ok: true, orders: readOrders_(), expenses: readExpenses_(), sheetUrl: SpreadsheetApp.getActive().getUrl(),
        settings: settings_(), prices: prices_() };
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
  if (kind === 'invoice') return sendInvoice_(o);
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

/* ---------------- Invoices ---------------- */
function invoiceItems_(o) {
  try { var a = JSON.parse(o['Invoice items'] || '[]'); if (Array.isArray(a) && a.length) return a; } catch (e) {}
  return [{ d: (o.Type || 'Order') + (o.Tier ? ' · ' + o.Tier : o.Design ? ' · ' + o.Design : ''), a: Number(o.Quote) || 0 }];
}
function invoiceTotal_(items) { return items.reduce(function (s, x) { return s + (Number(x.a) || 0); }, 0); }
function fmt$_(n) { n = Number(n) || 0; return '$' + n.toFixed(2); }

function invoiceDoc_(o, items, forPdf) {
  var id = o['Order ID'], total = invoiceTotal_(items), tz = Session.getScriptTimeZone();
  var date = Utilities.formatDate(new Date(), tz, 'MMM d, yyyy');
  var F = forPdf ? 'Helvetica, Arial, sans-serif' : SANS, S2 = forPdf ? 'Georgia, serif' : SERIF;
  var rows = items.map(function (x) {
    return '<tr><td style="padding:10px 0;border-bottom:1px solid ' + C.line + ';font:14px ' + F + ';color:' + C.obsidian + '">' + h_(x.d) + '</td>' +
      '<td align="right" style="padding:10px 0 10px 12px;border-bottom:1px solid ' + C.line + ';font:600 14px ' + F + ';color:' + C.obsidian + ';white-space:nowrap">' + fmt$_(x.a) + '</td></tr>';
  }).join('');
  var addr = o.Delivery === 'Ship' && o.Address ? h_(o.Address).replace(/\n/g, '<br>') : (o.Delivery === 'Pickup' ? 'Local pickup · South Bay, LA' : '');
  return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:0 0 18px"><tr>' +
      '<td valign="top" style="font:13px/1.5 ' + F + ';color:' + C.muted + '"><div style="font:600 11px ' + F + ';letter-spacing:2px;color:' + C.amethyst + '">BILL TO</div>' +
        '<div style="font:600 15px ' + F + ';color:' + C.obsidian + '">' + h_(o.Name) + '</div>' + (o.Email ? h_(o.Email) + '<br>' : '') + (o.Instagram ? h_(o.Instagram) + '<br>' : '') + addr + '</td>' +
      '<td valign="top" align="right" style="font:13px/1.5 ' + F + ';color:' + C.muted + '"><div style="font:600 11px ' + F + ';letter-spacing:2px;color:' + C.amethyst + '">INVOICE</div>' +
        '<div style="font:600 15px ' + F + ';color:' + C.obsidian + '">' + h_(id) + '</div>' + date + '<br>Due on receipt</td></tr></table>' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0">' +
      '<tr><td style="padding:0 0 6px;font:600 11px ' + F + ';letter-spacing:2px;color:' + C.amethyst + '">ITEM</td><td align="right" style="padding:0 0 6px;font:600 11px ' + F + ';letter-spacing:2px;color:' + C.amethyst + '">AMOUNT</td></tr>' +
      rows +
      '<tr><td style="padding:14px 0 0;font:600 15px ' + F + ';color:' + C.obsidian + '">Total due</td><td align="right" style="padding:14px 0 0;font:600 24px ' + S2 + ';color:' + C.obsidian + '">' + fmt$_(total) + '</td></tr>' +
    '</table>';
}

function sendInvoice_(o) {
  var items = invoiceItems_(o), total = invoiceTotal_(items), id = o['Order ID'], first = String(o.Name || '').split(' ')[0] || 'there';
  var links = payLinks_(total, id);
  if (o['Invoice link']) links.push({ name: 'Pay invoice', url: o['Invoice link'] });
  var payHtml = links.length ?
    '<p style="margin:22px 0 10px;text-align:center;font:600 12px ' + SANS + ';letter-spacing:2px;color:' + C.amethyst + '">PAY WITH</p><div style="text-align:center">' +
      links.map(function (l) { return button_(l.name + ' · ' + fmt$_(total), l.url); }).join('') + '</div>' +
      '<p style="margin:6px 0 0;text-align:center;font:13px/1.5 ' + SANS + ';color:' + C.muted + '">Please include <b>' + h_(id) + '</b> in the payment note.</p>' :
    '<p style="margin:22px 0 0;text-align:center;font:14px ' + SANS + ';color:' + C.muted + '">Payment details will follow in a separate message.</p>';
  var body = '<img src="cid:star" width="72" alt="" style="display:block;width:72px;height:auto;margin:0 auto 10px">' +
    '<h1 style="margin:0 0 8px;text-align:center;font:600 22px ' + "'Cinzel'," + SERIF + ';color:' + C.obsidian + '">Your invoice, ' + h_(first) + ' &#9825;</h1>' +
    '<p style="margin:0 0 22px;text-align:center;font:15px/1.55 ' + SANS + ';color:' + C.muted + '">Your order is confirmed and production starts once this is paid in full.</p>' +
    invoiceDoc_(o, items, false) + payHtml +
    '<p style="margin:22px 0 0;text-align:center;font:13px ' + SANS + ';color:' + C.muted + '">A PDF copy is attached. Questions? Just reply to this email.</p>';
  var pdf = invoicePdf_(o, items, links);
  MailApp.sendEmail({ to: o.Email, subject: 'Lacquered Nailz invoice ' + id + ' · ' + fmt$_(total), htmlBody: shell_('Invoice ' + id + ' · ' + fmt$_(total) + ' due', 'INVOICE', body),
    body: 'Invoice ' + id + ': ' + fmt$_(total) + ' due.\n' + links.map(function (l) { return l.name + ': ' + l.url; }).join('\n'),
    name: SHOP.name, replyTo: ownerEmail_(), inlineImages: images_(), attachments: [pdf] });
}

// PDF copy of the invoice, saved in the order's photo folder and attached to the email
function invoicePdf_(o, items, links) {
  var html = '<html><body style="margin:0;padding:36px;font-family:Helvetica,Arial,sans-serif;color:' + C.obsidian + '">' +
    '<div style="padding:6px;text-align:center;border-bottom:1px solid ' + C.line + '"><img src="data:image/png;base64,' + LOGO_PNG + '" style="width:300px"></div>' +
    '<h1 style="font:600 22px Georgia,serif;letter-spacing:4px;text-align:center;margin:26px 0 22px">INVOICE</h1>' +
    invoiceDoc_(o, items, true) +
    (links.length ? '<p style="margin:28px 0 6px;font:600 11px Helvetica,Arial,sans-serif;letter-spacing:2px;color:' + C.amethyst + '">HOW TO PAY</p>' +
      links.map(function (l) { return '<p style="margin:0 0 6px;font:13px Helvetica,Arial,sans-serif">' + h_(l.name) + ': <a href="' + h_(l.url) + '">' + h_(l.url) + '</a></p>'; }).join('') +
      '<p style="margin:6px 0 0;font:13px Helvetica,Arial,sans-serif;color:' + C.muted + '">Please include ' + h_(o['Order ID']) + ' in the payment note.</p>' : '') +
    '<p style="margin:30px 0 0;font:12px/1.5 Helvetica,Arial,sans-serif;color:' + C.muted + '">Production begins once payment is received. Made-to-order and custom sets take about 7–14 business days; ready-to-ship sets about 2–3 (shipping not included). ' +
      'Returns aren\'t accepted for change of mind or customer-provided sizing. Thank you for supporting Lacquered Nailz ♡</p></body></html>';
  var pdf = HtmlService.createHtmlOutput(html).getBlob().getAs('application/pdf').setName('Lacquered-Nailz-Invoice-' + o['Order ID'] + '.pdf');
  try {
    var parent = folder_(), it = parent.getFoldersByName(o['Order ID']);
    (it.hasNext() ? it.next() : parent.createFolder(o['Order ID'])).createFile(pdf);
  } catch (e) {}
  return pdf;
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
    '<tr><td align="center" bgcolor="#ffffff" style="background:#ffffff;padding:22px 24px 22px;border-bottom:1px solid ' + C.line + '">' +
    '<img src="cid:logo" width="320" alt="Lacquered Nailz · Handmade press-ons" style="display:block;width:320px;max-width:90%;height:auto;margin:0 auto 12px;border:0;font:600 24px ' + SERIF + ';color:' + C.obsidian + '">' +
    sigil_(C.lilac) +
    '<div style="margin-top:12px;font:600 12px ' + "'Cinzel'," + SERIF + ';letter-spacing:4px;color:' + C.amethyst + '">' + h_(header) + '</div>' +
    '</td></tr>' +
    '<tr><td style="padding:30px 28px 10px">' + body + '</td></tr>' +
    '<tr><td align="center" style="padding:18px 28px 30px">' + sigil_(C.lilac) +
    '<p style="margin:14px 0 0;font:13px ' + SANS + ';color:' + C.muted + '">Made with care, just for you &#9825;</p>' +
    (shopIg_() ? '<p style="margin:6px 0 0;font:600 13px ' + SANS + ';color:' + C.amethyst + '">' + h_(shopIg_()) + '</p>' : '') +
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
    '<p style="margin:20px 0 0;font:14px/1.5 ' + SANS + ';color:' + C.muted + '">Questions? Reply to this email' + (shopIg_() ? ' or DM ' + h_(shopIg_()) + ' on Instagram' : '') + ' with your order number.</p>';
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
