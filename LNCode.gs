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
    var id = 'LN-' + (1000 + Math.max(1, sh.getLastRow()));          // LN-1001, LN-1002…

    var inspo = savePhotos_(id, 'inspo', o.inspo, 5);
    var sizing = savePhotos_(id, 'sizing', o.sizingPhotos, 4);
    var typeName = { premade: 'Collection set', custom: 'Custom', kit: 'Sizing kit', replacement: 'Replacement' }[o.type];

    var row = [
      id, new Date(), 'New', 'Order form', typeName, o.collection || '', o.design || '', o.tier || '',
      o.shape || '', o.length || '', o.changeFit ? 'Yes' : '', o.sizeMethod || '', o.sizes || '',
      clip_(o.notes, 2000), o.origOrder || '',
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
  r.push(['Delivery', o.delivery === 'Ship' ? 'Shipping' : 'Local pickup · South Bay']);
  r.push(['Estimate', o.estimate]);
  return r;
}

function table_(rows) {
  return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse">' +
    rows.map(function (x, i) {
      var b = i < rows.length - 1 ? 'border-bottom:1px solid ' + C.line + ';' : '';
      return '<tr><td style="padding:11px 0;' + b + 'font:14px ' + SANS + ';color:' + C.muted + '">' + h_(x[0]) + '</td>' +
        '<td align="right" style="padding:11px 0;' + b + 'font:600 14px ' + SANS + ';color:' + C.obsidian + '">' + h_(x[1]).replace(/\n/g, '<br>') + '</td></tr>';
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
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:' + C.porcelain + '"><tr><td align="center" style="padding:28px 12px">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:560px;background:#ffffff;border-radius:20px;overflow:hidden;border:1px solid ' + C.line + '">' +
    '<tr><td align="center" style="background:' + C.obsidian + ';padding:30px 24px 26px">' +
    '<img src="cid:logo" width="300" alt="Lacquered Nailz · Handmade press-ons" style="display:block;width:300px;max-width:86%;height:auto;margin:0 auto 18px;font:600 24px ' + SERIF + ';color:' + C.lilac + '">' +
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
    '<div style="margin:10px 0 0;padding:16px 18px;border-radius:14px;background:' + C.obsidian + '">' +
    '<p style="margin:0 0 8px;font:600 12px ' + SANS + ';letter-spacing:2px;color:' + C.lilac + '">GOOD TO KNOW</p>' +
    good.map(function (g) { return '<p style="margin:0 0 8px;font:13px/1.5 ' + SANS + ';color:' + C.porcelain + '">&#10022;&nbsp; ' + h_(g) + '</p>'; }).join('') + '</div>' +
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
