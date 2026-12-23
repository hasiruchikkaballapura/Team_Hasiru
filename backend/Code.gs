/**
 * Team Hasiru launchpad: backend.
 * Deployed from GitHub (hasiruchikkaballapura/Team_Hasiru, backend/). Do not edit in the Apps Script editor:
 * the next update from GitHub overwrites it.
 *
 * What it does: reads the settings Google Sheet (tabs Menu, Links, App) and sends the tile list to the page,
 * only to a phone that has entered its details and the team's access code (saved in the People tab).
 * Script Properties (Project Settings > Script Properties), set by the owner:
 *   SHEET_ID     the settings sheet's ID (the long part of its link between /d/ and /edit)
 *   TOKEN_SALT   secret words that sign each phone's pass. Changing it signs every phone out.
 *   ACCESS_CODE  the code people enter once on each phone. Changing it does not sign anyone out.
 * To stop one phone: set Allowed = No on its row in the People tab, then run refreshMenu.
 * Functions the owner runs by hand:
 *   setupAll()     once: adds the Menu, Links and App tabs with headers and the starting rows (only into empty tabs)
 *   refreshMenu()  after editing the sheet, to show changes at once (otherwise they show within 5 minutes)
 */
const APP_VERSION = '1.1.1';
const CACHE_SECONDS = 300;

const COLS = {
  Menu: ['Name', 'Inside', 'Icon', 'Description', 'Order', 'Status', 'Layout', 'Vision', 'Animation', 'Show'],
  Links: ['Tile', 'Group', 'Title', 'Icon', 'Description', 'Type', 'Link', 'Status', 'Show', 'Keywords', 'Order'],
  App: ['Key', 'Value'],
  People: ['Person ID', 'Registered On', 'Name', 'Phone', 'Email', 'Allowed']
};

/* ---------------- Web app ---------------- */
// GET answers only "ping": the tile list is never given without a pass.
function doGet() { return json_({ ok: true, version: APP_VERSION }); }

// The page sends plain-text JSON: {action:'register', name, phone, email, code, entryId} or {action:'menu', token}.
function doPost(e) {
  let out;
  try {
    const b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (b.action === 'register') out = { ok: true, data: register_(b) };
    else if (b.action === 'menu') { checkPass_(b.token); out = { ok: true, data: getMenu_() }; }
    else throw fail_('BAD', 'Unknown request.');
  } catch (err) {
    if (err.code) out = { ok: false, code: err.code, error: err.message };
    else { console.error(err && err.stack || err); out = { ok: false, code: 'BUSY', error: 'The app is busy. Please try again.' }; }
  }
  return json_(out);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function fail_(code, message) { const e = new Error(message); e.code = code; return e; }
function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k); }

/* ---------------- People: details and access code, once per phone ---------------- */
const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/;
function clean_(v, max) {
  let t = String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, max);
  if (/^[=+\-@]/.test(t)) t = "'" + t;               // never let a sheet treat it as a formula
  return t;
}

function register_(b) {
  const name = clean_(b.name, 60), email = clean_(b.email, 120).toLowerCase();
  const phone = String(b.phone || '').replace(/[^\d+]/g, '');
  const entryId = String(b.entryId || '').replace(/[^\w-]/g, '').slice(0, 40);
  if (name.length < 2) throw fail_('BAD', 'Please enter your name.');
  if (!/^\+?\d{10,15}$/.test(phone)) throw fail_('BAD', 'Please enter a correct phone number.');
  if (!EMAIL_RE.test(email)) throw fail_('BAD', 'Please enter a correct email address.');
  checkCode_(b.code);

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw fail_('BUSY', 'The app is busy. Please try again.');
  try {
    const cache = CacheService.getScriptCache();
    const before = entryId && cache.get('reg_' + entryId);        // same request sent twice
    if (before) return { token: before };
    const sh = peopleSheet_();
    const ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues() : [];
    let max = 0;
    ids.forEach(function (r) { max = Math.max(max, Number(String(r[0]).replace(/\D/g, '')) || 0); });
    const pid = 'P-' + String(max + 1).padStart(4, '0');
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
    const row = { 'Person ID': pid, 'Registered On': new Date(), 'Name': name, 'Phone': "'" + phone, 'Email': email, 'Allowed': 'Yes' };
    sh.appendRow(head.map(function (h) { return row[h] == null ? '' : row[h]; }));
    cache.remove('people_' + (prop_('MENU_VERSION') || '1'));
    const token = pid + '.' + sign_(pid);
    if (entryId) cache.put('reg_' + entryId, token, 21600);
    return { token: token, menu: getMenu_() };
  } finally { lock.releaseLock(); }
}

function checkCode_(code) {
  const real = String(prop_('ACCESS_CODE') || '').trim();
  if (!real) throw fail_('BAD', 'Team Hasiru is not set up yet (no access code).');
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('code_fails') || 0);
  if (fails >= 10) throw fail_('CODE', 'Too many wrong codes. Please wait 15 minutes and try again.');
  if (!String(code || '').trim()) throw fail_('CODE', 'Please enter the access code.');
  if (String(code).trim() !== real) {
    cache.put('code_fails', String(fails + 1), 900);
    throw fail_('CODE', 'That access code is not correct. Please check with your team.');
  }
}

// Checks the phone's pass. A person set to Allowed = No is signed out.
function checkPass_(token) {
  const parts = String(token || '').split('.');
  if (parts.length !== 2 || parts[1] !== sign_(parts[0])) throw fail_('AUTH', 'Please enter your details and the access code again.');
  const cache = CacheService.getScriptCache();
  const key = 'people_' + (prop_('MENU_VERSION') || '1');
  let people = JSON.parse(cache.get(key) || 'null');
  if (!people || !(parts[0] in people)) {
    people = {};
    const sh = peopleSheet_();
    if (sh.getLastRow() > 1) {
      const v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
      const iId = v[0].indexOf('Person ID'), iOk = v[0].indexOf('Allowed');
      for (let i = 1; i < v.length; i++) people[String(v[i][iId])] = String(v[i][iOk]).trim().toLowerCase() !== 'no';
    }
    try { cache.put(key, JSON.stringify(people), CACHE_SECONDS); } catch (err) { /* too big: read each time */ }
  }
  if (!(parts[0] in people)) throw fail_('AUTH', 'Please enter your details and the access code again.');
  if (!people[parts[0]]) throw fail_('BLOCKED', 'This phone no longer has access. Please contact the office.');
}

function sign_(value) {
  const salt = prop_('TOKEN_SALT');
  if (!salt) throw fail_('BAD', 'Team Hasiru is not set up yet (no TOKEN_SALT).');
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(value, salt)).replace(/=+$/, '');
}

function peopleSheet_() {
  const sh = openSheet_().getSheetByName('People');
  if (!sh) throw fail_('BAD', 'Team Hasiru is not set up yet (run setupAll for the People tab).');
  return sh;
}

/* ---------------- Reading the sheet (remembered for 5 minutes, standard 02) ---------------- */
function getMenu_() {
  const props = PropertiesService.getScriptProperties();
  const v = props.getProperty('MENU_VERSION') || '1';
  const cache = CacheService.getScriptCache();
  const key = 'menu_' + APP_VERSION + '_' + v;
  const hit = cache.get(key);
  if (hit) return JSON.parse(hit);

  const ss = openSheet_();
  const app = {};
  readTab_(ss, 'App').forEach(function (r) { if (r.Key) app[String(r.Key).trim()] = String(r.Value == null ? '' : r.Value).trim(); });
  const out = {
    ok: true,
    version: APP_VERSION,
    updated: new Date().toISOString(),
    app: app,
    menu: readTab_(ss, 'Menu'),
    links: readTab_(ss, 'Links')
  };
  const text = JSON.stringify(out);
  if (text.length < 95000) cache.put(key, text, CACHE_SECONDS);
  return out;
}

function openSheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('SHEET_ID is not set in Script Properties.');
  return SpreadsheetApp.openById(id);
}

// Rows as objects, by header name (columns may be moved or added at the end).
function readTab_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  const values = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getDisplayValues();
  const head = values[0].map(function (h) { return String(h).trim(); });
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (r.every(function (c) { return String(c).trim() === ''; })) continue;
    const o = {};
    head.forEach(function (h, j) { if (h) o[h] = String(r[j]).trim(); });
    rows.push(o);
  }
  return rows;
}

/* ---------------- Run by hand ---------------- */
// After editing the sheet: makes the page show the changes at once.
function refreshMenu() {
  const props = PropertiesService.getScriptProperties();
  const v = Number(props.getProperty('MENU_VERSION') || '1') + 1;
  props.setProperty('MENU_VERSION', String(v));
  Logger.log('Menu refreshed (version ' + v + '). Phones get it the next time the app opens.');
}

// Once (and again after an update that adds a tab), in the settings sheet the owner created and shared: adds the three tabs with headers and starting rows.
// It never overwrites a tab that already has rows.
function setupAll() {
  const ss = openSheet_();
  Object.keys(COLS).forEach(function (name) {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) sh.getRange(1, 1, 1, COLS[name].length).setValues([COLS[name]]);
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
    // Add any missing column at the end, never in the middle.
    COLS[name].forEach(function (c) {
      if (head.indexOf(c) === -1) { sh.getRange(1, sh.getLastColumn() + 1).setValue(c); head.push(c); }
    });
    sh.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#dbe8c8');
    sh.setFrozenRows(1);
    if (sh.getLastRow() < 2 && STARTER[name]) {
      const rows = STARTER[name].map(function (o) { return head.map(function (h) { return o[h] == null ? '' : o[h]; }); });
      if (rows.length) sh.getRange(2, 1, rows.length, head.length).setValues(rows);
    }
    // Dropdowns for Status and Show.
    const status = head.indexOf('Status'), show = head.indexOf(name === 'People' ? 'Allowed' : 'Show');
    if (status > -1) sh.getRange(2, status + 1, 500, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Live', 'Coming soon'], true).setAllowInvalid(false).build());
    if (show > -1) sh.getRange(2, show + 1, 500, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Yes', 'No'], true).setAllowInvalid(true).build());
  });
  refreshMenu();
  Logger.log('Setup done: Menu, Links, App and People tabs are ready.');
}

/* ---------------- Starting rows (used only by setupAll) ---------------- */
const STARTER = {
  App: [
    { Key: 'Name', Value: 'Team Hasiru' },
    { Key: 'Subtitle', Value: 'Hasiru Chikkaballapura · Environmental Outreach, Sadhguru Sannidhi Bengaluru' }
  ],
  Menu: [
    { Name: 'Bills Submission Form', Inside: '', Icon: 'receipt', Description: 'Submit bills with photos', Order: 1, Status: 'Live', Show: 'Yes' },
    { Name: 'Outreach Vehicles', Inside: '', Icon: 'truck', Description: 'Trip logs, documents and fuel indent', Order: 2, Status: 'Live', Show: 'Yes' },
    { Name: 'Hasiru Link Bank', Inside: '', Icon: 'link', Description: 'Key links and quick forms in one place', Order: 3, Status: 'Coming soon', Show: 'Yes' },
    { Name: 'Our Projects', Inside: '', Icon: 'sprout', Description: 'Our four project verticals', Order: 4, Status: 'Live', Layout: 'cards', Show: 'Yes' },
    { Name: 'Garden Department', Inside: '', Icon: 'flower', Description: 'Our new sister department', Order: 5, Status: 'Coming soon', Show: 'Yes' },
    { Name: 'Office Desk', Inside: '', Icon: 'ledger', Description: 'Inventory, trackers and accounts', Order: 6, Status: 'Live', Show: 'Yes' },
    { Name: 'Other Departments', Inside: '', Icon: 'people', Description: 'Requests to Vahanam, Programs and others', Order: 7, Status: 'Coming soon', Show: 'Yes' },
    { Name: 'Reports & Dashboards', Inside: '', Icon: 'chart', Description: 'Automatic summaries, download as PDF', Order: 8, Status: 'Coming soon', Show: 'Yes' },
    { Name: 'Requests', Inside: '', Icon: 'inbox', Description: 'Raise a request; admins review it', Order: 9, Status: 'Coming soon', Show: 'No' },
    { Name: 'Environmental Action', Inside: 'Our Projects', Icon: 'tree', Order: 1, Status: 'Live', Animation: 'school', Show: 'Yes', Description: 'Community plantation: Hasiru Shaale, Parisara Utsava, Roadside Plantation', Vision: 'Greener schools, villages and roads: children, communities and volunteers planting trees and caring for them.' },
    { Name: 'Regenerative Agriculture', Inside: 'Our Projects', Icon: 'wheat', Order: 2, Status: 'Live', Animation: 'farm', Show: 'Yes', Vision: 'Farming that rebuilds living soil and gives farmers a better, steadier income.' },
    { Name: 'Watershed Initiative', Inside: 'Our Projects', Icon: 'waves', Order: 3, Status: 'Live', Animation: 'water', Show: 'Yes', Vision: 'Holding every drop of rain where it falls: recharging wells, tanks and soil.' },
    { Name: 'Ornamental Nursery', Inside: 'Our Projects', Icon: 'sprout', Order: 4, Status: 'Live', Animation: 'nursery', Show: 'Yes', Vision: 'Growing healthy saplings and ornamental plants for our plantations, gardens and campus.' }
  ],
  Links: [
    { Tile: 'Bills Submission Form', Title: 'Bills Submission Form', Icon: 'receipt', Description: 'Submit bills with photos', Type: 'Form', Link: 'https://hasiruchikkaballapura.github.io/bills/', Status: 'Live', Show: 'Yes', Keywords: 'bill reimbursement vendor cash indent receipt', Order: 1 },
    { Tile: 'Outreach Vehicles', Title: 'Outreach Vehicles', Icon: 'truck', Description: 'Trip logs, documents and fuel indent', Type: 'Form', Link: 'https://hasiruchikkaballapura.github.io/Vehicle_Logs/', Status: 'Live', Show: 'Yes', Keywords: 'vehicle trip log km fuel documents rc insurance pollution indent', Order: 1 },
    { Tile: 'Our Projects', Group: 'Environmental Action', Title: 'Hasiru Shaale', Icon: 'school', Description: 'School greening programme', Type: 'Web page', Status: 'Coming soon', Show: 'Yes', Keywords: 'school students progress dashboard events book launch', Order: 1 },
    { Tile: 'Our Projects', Group: 'Environmental Action', Title: 'Parisara Utsava', Icon: 'calendar', Description: 'Plantation festival', Type: 'Sheet', Status: 'Coming soon', Show: 'Yes', Keywords: 'utsava festival community plantation', Order: 2 },
    { Tile: 'Our Projects', Group: 'Environmental Action', Title: 'Roadside Plantation', Icon: 'road', Description: 'Trees along our roads', Type: 'Sheet', Status: 'Coming soon', Show: 'Yes', Keywords: 'road side avenue', Order: 3 },
    { Tile: 'Our Projects', Group: 'Watershed Initiative', Title: 'Aquifer Mapping Study', Icon: 'drop', Description: 'Mapping groundwater in our area', Type: 'Sheet', Status: 'Coming soon', Show: 'Yes', Keywords: 'aquifer groundwater borewell water table study map', Order: 1 },
    { Tile: 'Office Desk', Title: 'Inventory', Icon: 'box', Description: 'What we have and where it is kept', Type: 'Sheet', Status: 'Coming soon', Show: 'Yes', Keywords: 'items store tools location', Order: 1 },
    { Tile: 'Office Desk', Title: 'Drive Folder Structure', Icon: 'folder', Description: 'Where every file belongs', Type: 'Drive folder', Status: 'Coming soon', Show: 'Yes', Order: 2 },
    { Tile: 'Office Desk', Title: 'Bill Tracker', Icon: 'receipt', Description: 'Where every submitted bill stands', Type: 'Sheet', Status: 'Coming soon', Show: 'Yes', Order: 3 },
    { Tile: 'Office Desk', Title: 'Advance', Icon: 'coins', Description: 'Advances given and settled', Type: 'Sheet', Status: 'Coming soon', Show: 'Yes', Order: 4 },
    { Tile: 'Office Desk', Title: 'Accounts Book', Icon: 'book', Description: 'Money in and money out', Type: 'Sheet', Status: 'Coming soon', Show: 'Yes', Order: 5 },
    { Tile: 'Office Desk', Title: 'Expenses Tracker', Icon: 'wallet', Description: 'Spending by project', Type: 'Sheet', Status: 'Coming soon', Show: 'Yes', Order: 6 }
  ]
};
