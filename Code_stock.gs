// Oil shop: one project for Stock, Purchase and Daily sale

// ▼▼▼ PASTE YOUR GOOGLE SHEET LINK BETWEEN THE QUOTES ▼▼▼
const SHEET_LINK = 'https://docs.google.com/spreadsheets/d/1EOAqVMJqOM_KR1j65qVz2pc8PLkkdqCHoKv4Kmb0vhc/edit?gid=0#gid=0';
// ▲▲▲ Example: 'https://docs.google.com/spreadsheets/d/XXXXXXXX/edit' ▲▲▲

const APP_KEY = '8a60ef2bb9554b7c3d159799e1bfae3c'; // must match config.js

// Receives requests from the HTML pages
function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    if (req.key !== APP_KEY) throw new Error('Wrong key. Make config.js and Code.gs match');
    const actions = { getInventory, getSalesData, addSale, addPurchase, updateOil };
    if (!Object.prototype.hasOwnProperty.call(actions, req.fn)) throw new Error('Unknown action');
    out = { ok: true, data: actions[req.fn](req.arg) };
  } catch (err) {
    out = { ok: false, error: err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

const SHEETS = {
  Inventory: ['Oil Type', 'Unit Cost', 'Selling Price', 'Available Units', 'Last Updated'],
  Purchases: ['Date', 'Oil Type', 'Full Price', 'Units Received', 'Unit Price'],
  Sales: ['Date', 'Oil Type', 'Units Sold', 'Selling Price', 'Total', 'Profit']
};

// Opens a tab in your sheet, and creates it if it is missing
function sheet_(name) {
  if (!SHEET_LINK) throw new Error('Paste your Google Sheet link in SHEET_LINK in Code.gs');
  const ss = SpreadsheetApp.openByUrl(SHEET_LINK);
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(SHEETS[name]);
    sh.setFrozenRows(1);
  }
  return sh;
}

const round_ = n => Math.round(n * 100) / 100;

const PLACES = ['Cell Room', 'Glass Store', 'Store', 'Others'];

// Others = total minus the first three, so old stock shows under Others
function places_(total, three) {
  const a = three.map(v => Number(v) || 0);
  return a.concat(round_(total - a[0] - a[1] - a[2]));
}

// Saves total stock and the split between places (columns F to I)
function saveStock_(row, total, places) {
  const sh = sheet_('Inventory');
  sh.getRange(1, 6, 1, 4).setValues([PLACES]);
  sh.getRange(row, 4, 1, 2).setValues([[total, new Date()]]);
  sh.getRange(row, 6, 1, 4).setValues([places]);
}

function place_(v) {
  const i = Number(v);
  if (v === '' || PLACES[i] === undefined) throw new Error('Choose a place');
  return i;
}

function getInventory() {
  return sheet_('Inventory').getDataRange().getValues().slice(1)
    .map((r, i) => ({ row: i + 2, name: String(r[0]), cost: Number(r[1]), price: Number(r[2]), units: Number(r[3]), places: places_(Number(r[3]), [r[5], r[6], r[7]]) }))
    .filter(o => o.name);
}

function find_(name) {
  const key = String(name).trim().toLowerCase();
  return getInventory().find(o => o.name.trim().toLowerCase() === key);
}

function num_(v, label) {
  const n = Number(v);
  if (v === '' || v === null || !isFinite(n) || n < 0) throw new Error('Enter a valid ' + label);
  return n;
}

// One change at a time, so two users cannot overwrite each other
function locked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const result = fn();
    SpreadsheetApp.flush();
    return result;
  } finally {
    lock.releaseLock();
  }
}

// Screen 1: update
function updateOil(d) {
  return locked_(() => {
    const oil = find_(d.name);
    if (!oil) throw new Error('Oil type not found');
    if (Number(d.was) !== oil.units) throw new Error('Stock has changed. Refresh the page and try again');
    const places = PLACES.map((name, i) => num_(d.places[i], name + ' stock'));
    const cost = num_(d.cost, 'cost'), price = num_(d.price, 'selling price');
    sheet_('Inventory').getRange(oil.row, 2, 1, 2).setValues([[cost, price]]);
    saveStock_(oil.row, round_(places.reduce((t, n) => t + n, 0)), places);
    return getInventory();
  });
}

// Screen 2: purchase
function addPurchase(d) {
  return locked_(() => {
    const name = String(d.name).trim();
    if (!name || /^[=+\-@]/.test(name)) throw new Error('Enter a valid oil type');
    const total = num_(d.total, 'full price');
    const units = num_(d.units, 'number of units');
    if (!units) throw new Error('Units must be more than 0');
    const unit = total / units;
    const p = place_(d.place);
    const oil = find_(name);
    const price = d.price === '' ? (oil ? oil.price : 0) : num_(d.price, 'selling price');

    if (oil) {
      const newUnits = oil.units + units;
      // Average cost of old stock and new stock
      const cost = round_((oil.units * oil.cost + total) / newUnits);
      sheet_('Inventory').getRange(oil.row, 2, 1, 2).setValues([[cost, price]]);
      oil.places[p] = round_(oil.places[p] + units);
      saveStock_(oil.row, newUnits, oil.places);
    } else {
      sheet_('Inventory').appendRow([name, round_(unit), price, units, new Date()]);
      const places = [0, 0, 0, 0];
      places[p] = units;
      saveStock_(sheet_('Inventory').getLastRow(), units, places);
    }
    sheet_('Purchases').appendRow([new Date(), oil ? oil.name : name, total, units, round_(unit)]);
    return getInventory();
  });
}

// Screen 3: sale
function addSale(d) {
  return locked_(() => {
    const oil = find_(d.name);
    if (!oil) throw new Error('Choose an oil type');
    const units = num_(d.units, 'number of units');
    const price = num_(d.price, 'selling price');
    if (!units) throw new Error('Units must be more than 0');
    const p = place_(d.place);
    if (units > oil.places[p]) throw new Error('Only ' + oil.places[p] + ' units in ' + PLACES[p]);
    oil.places[p] = round_(oil.places[p] - units);

    saveStock_(oil.row, round_(oil.units - units), oil.places);
    sheet_('Sales').appendRow([new Date(), oil.name, units, price, round_(units * price), round_(units * (price - oil.cost))]);
    return getSalesData();
  });
}

function getSalesData() {
  const tz = Session.getScriptTimeZone();
  const day = d => Utilities.formatDate(new Date(d), tz, 'yyyy-MM-dd');
  const today = day(new Date());
  return {
    stock: getInventory(),
    sales: sheet_('Sales').getDataRange().getValues().slice(1)
      .filter(r => r[0] && day(r[0]) === today)
      .map(r => ({ name: String(r[1]), units: r[2], price: r[3], total: r[4] }))
  };
}
