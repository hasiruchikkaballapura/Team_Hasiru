/**
 * Team Hasiru launchpad: backend.
 * Deployed from GitHub (hasiruchikkaballapura/Team_Hasiru, backend/). Do not edit in the Apps Script editor:
 * the next update from GitHub overwrites it.
 *
 * What it does: reads the settings Google Sheet (tabs Menu, Links, App) and sends the tile list to the page.
 * Script Properties (Project Settings > Script Properties), set by the owner:
 *   SHEET_ID   the settings sheet's ID (the long part of its link between /d/ and /edit)
 * Functions the owner runs by hand:
 *   setupAll()     once: adds the Menu, Links and App tabs with headers and the starting rows (only into empty tabs)
 *   refreshMenu()  after editing the sheet, to show changes at once (otherwise they show within 5 minutes)
 */
const APP_VERSION = '1.0.1';
const CACHE_SECONDS = 300;

const COLS = {
  Menu: ['Name', 'Inside', 'Icon', 'Description', 'Order', 'Status', 'Layout', 'Vision', 'Animation', 'Show'],
  Links: ['Tile', 'Group', 'Title', 'Icon', 'Description', 'Type', 'Link', 'Status', 'Show', 'Keywords', 'Order'],
  App: ['Key', 'Value']
};

/* ---------------- Web app ---------------- */
function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || 'ping';
  try {
    if (action === 'menu') return json_(getMenu_());
    return json_({ ok: true, version: APP_VERSION });
  } catch (err) {
    const msg = String(err && err.message || err);
    return json_({ ok: false, busy: /too many|simultaneous|rate|service invoked/i.test(msg), error: 'Could not read the settings sheet.' });
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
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

// Once, in the settings sheet the owner created and shared: adds the three tabs with headers and starting rows.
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
    if (sh.getLastRow() < 2) {
      const rows = STARTER[name].map(function (o) { return head.map(function (h) { return o[h] == null ? '' : o[h]; }); });
      if (rows.length) sh.getRange(2, 1, rows.length, head.length).setValues(rows);
    }
    // Dropdowns for Status and Show.
    const status = head.indexOf('Status'), show = head.indexOf('Show');
    if (status > -1) sh.getRange(2, status + 1, 500, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Live', 'Coming soon'], true).setAllowInvalid(false).build());
    if (show > -1) sh.getRange(2, show + 1, 500, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Yes', 'No'], true).setAllowInvalid(true).build());
  });
  refreshMenu();
  Logger.log('Setup done: Menu, Links and App tabs are ready.');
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
    { Name: 'Our Projects', Inside: '', Icon: 'sprout', Description: 'Our three project verticals', Order: 4, Status: 'Live', Layout: 'cards', Show: 'Yes' },
    { Name: 'Garden Department', Inside: '', Icon: 'flower', Description: 'Our new sister department', Order: 5, Status: 'Coming soon', Show: 'Yes' },
    { Name: 'Office Desk', Inside: '', Icon: 'ledger', Description: 'Inventory, trackers and accounts', Order: 6, Status: 'Live', Show: 'Yes' },
    { Name: 'Other Departments', Inside: '', Icon: 'people', Description: 'Requests to Vahanam, Programs and others', Order: 7, Status: 'Coming soon', Show: 'Yes' },
    { Name: 'Reports & Dashboards', Inside: '', Icon: 'chart', Description: 'Automatic summaries, download as PDF', Order: 8, Status: 'Coming soon', Show: 'Yes' },
    { Name: 'Requests', Inside: '', Icon: 'inbox', Description: 'Raise a request; admins review it', Order: 9, Status: 'Coming soon', Show: 'No' },
    { Name: 'Environmental Action', Inside: 'Our Projects', Icon: 'tree', Order: 1, Status: 'Live', Animation: 'school', Show: 'Yes', Description: 'Hasiru Shaale, Parisara Utsava, Roadside Plantation', Vision: 'Greener schools, villages and roads: children, communities and volunteers planting trees and caring for them.' },
    { Name: 'Regenerative Agriculture', Inside: 'Our Projects', Icon: 'wheat', Order: 2, Status: 'Live', Animation: 'farm', Show: 'Yes', Vision: 'Farming that rebuilds living soil and gives farmers a better, steadier income.' },
    { Name: 'Watershed Initiative', Inside: 'Our Projects', Icon: 'waves', Order: 3, Status: 'Live', Animation: 'water', Show: 'Yes', Vision: 'Holding every drop of rain where it falls: recharging wells, tanks and soil.' }
  ],
  Links: [
    { Tile: 'Bills Submission Form', Title: 'Bills Submission Form', Icon: 'receipt', Description: 'Submit bills with photos', Type: 'Form', Link: 'https://hasiruchikkaballapura.github.io/bills/', Status: 'Live', Show: 'Yes', Keywords: 'bill reimbursement vendor cash indent receipt', Order: 1 },
    { Tile: 'Outreach Vehicles', Title: 'Outreach Vehicles', Icon: 'truck', Description: 'Trip logs, documents and fuel indent', Type: 'Form', Link: 'https://hasiruchikkaballapura.github.io/Vehicle_Logs/', Status: 'Live', Show: 'Yes', Keywords: 'vehicle trip log km fuel documents rc insurance pollution indent', Order: 1 },
    { Tile: 'Our Projects', Group: 'Environmental Action', Title: 'Hasiru Shaale', Icon: 'school', Description: 'School greening programme', Type: 'Web page', Status: 'Coming soon', Show: 'Yes', Keywords: 'school students progress dashboard events book launch', Order: 1 },
    { Tile: 'Our Projects', Group: 'Environmental Action', Title: 'Parisara Utsava', Icon: 'calendar', Description: 'Plantation festival', Type: 'Sheet', Status: 'Coming soon', Show: 'Yes', Keywords: 'utsava festival community plantation', Order: 2 },
    { Tile: 'Our Projects', Group: 'Environmental Action', Title: 'Roadside Plantation', Icon: 'road', Description: 'Trees along our roads', Type: 'Sheet', Status: 'Coming soon', Show: 'Yes', Keywords: 'road side avenue', Order: 3 },
    { Tile: 'Office Desk', Title: 'Inventory', Icon: 'box', Description: 'What we have and where it is kept', Type: 'Sheet', Status: 'Coming soon', Show: 'Yes', Keywords: 'items store tools location', Order: 1 },
    { Tile: 'Office Desk', Title: 'Drive Folder Structure', Icon: 'folder', Description: 'Where every file belongs', Type: 'Drive folder', Status: 'Coming soon', Show: 'Yes', Order: 2 },
    { Tile: 'Office Desk', Title: 'Bill Tracker', Icon: 'receipt', Description: 'Where every submitted bill stands', Type: 'Sheet', Status: 'Coming soon', Show: 'Yes', Order: 3 },
    { Tile: 'Office Desk', Title: 'Advance', Icon: 'coins', Description: 'Advances given and settled', Type: 'Sheet', Status: 'Coming soon', Show: 'Yes', Order: 4 },
    { Tile: 'Office Desk', Title: 'Accounts Book', Icon: 'book', Description: 'Money in and money out', Type: 'Sheet', Status: 'Coming soon', Show: 'Yes', Order: 5 },
    { Tile: 'Office Desk', Title: 'Expenses Tracker', Icon: 'wallet', Description: 'Spending by project', Type: 'Sheet', Status: 'Coming soon', Show: 'Yes', Order: 6 }
  ]
};
