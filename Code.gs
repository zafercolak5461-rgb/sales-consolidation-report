/**
 * Brew & Co. — Multi-Branch Sales Consolidation (portfolio demo, sample data)
 * 3 messy branch spreadsheets → one clean table → monthly report + email
 *
 * What it does
 *  - Reads the sales sheet of every branch listed in the Sources tab
 *    (each branch keeps its own file, with its own column names and formats).
 *  - Finds the header row and the columns by name (Column Map tab), then cleans
 *    every row: dates in any format, "$4.50" text prices, product typos,
 *    payment names, blank rows and subtotal rows.
 *  - Removes duplicates (rows pasted twice, orders entered twice with
 *    different spelling, weeks exported twice) and lists them in the
 *    Duplicates tab, so nothing disappears without a trace.
 *  - Rows that cannot be used go to the Issues tab with the reason.
 *  - Builds the Monthly Report tab (branch KPIs, change vs. last month,
 *    top products, payment mix, 6-month trend with a chart) and emails it.
 *  - On the 1st of every month it does all of this automatically.
 *
 * Setup: create a new Google Sheet → Extensions → Apps Script → paste this file
 * → Save → choose "setup" in the toolbar → Run → approve permissions.
 * setup() also creates 3 sample branch spreadsheets with messy data in your Drive.
 */

// ───────────────────────── Settings ─────────────────────────

const CONFIG = {
  BUSINESS_NAME: 'Brew & Co.',
  BRAND_COLOR: '#6F4E37',
  BRANCHES: ['Downtown', 'Riverside', 'University'],
  REPORT_HOUR: 7,               // monthly run on day 1 around 7:00
  FOOTER_NOTE: 'This is a portfolio demo with sample data.',
  SAMPLE_START: '2026-06-01',   // sample data range
  SAMPLE_END: '2026-11-27',
  SHEETS: {
    SOURCES: 'Sources', MAP: 'Column Map', PRODUCTS: 'Products', SETTINGS: 'Settings',
    COMBINED: 'Combined', DUPLICATES: 'Duplicates', ISSUES: 'Issues',
    REPORT: 'Monthly Report', LOG: 'Log'
  }
};

// Standard fields and the header names each branch may use for them.
// Editable later in the "Column Map" tab without touching the code.
const DEFAULT_COLUMN_MAP = [
  ['Order ID',   'order id, order #, order no, order number, receipt no, receipt, ticket, transaction id'],
  ['Date',       'date, sale date, order date, transaction date, day'],
  ['Time',       'time, sale time, order time'],
  ['Product',    'product, item, product name, item name, description'],
  ['Category',   'category, product category'],
  ['Quantity',   'qty, quantity, units, count'],
  ['Unit Price', 'unit price, price, price each, unit cost'],
  ['Total',      'total, amount, line total, sales, net sales, revenue'],
  ['Payment',    'payment, payment method, paid by, tender, payment type']
];

// Clean product list. "Also written as" catches typos and short names.
// Upper/lower case and extra spaces are handled automatically.
const DEFAULT_PRODUCTS = [
  ['Espresso', 'Coffee', 3.00, ''],
  ['Americano', 'Coffee', 3.50, ''],
  ['Latte', 'Coffee', 4.50, 'caffe latte'],
  ['Cappuccino', 'Coffee', 4.25, 'cappucino, capuccino'],
  ['Flat White', 'Coffee', 4.50, 'flatwhite'],
  ['Mocha', 'Coffee', 4.75, 'cafe mocha'],
  ['Iced Coffee', 'Coffee', 4.00, 'iced coffe'],
  ['Cold Brew', 'Coffee', 4.50, 'coldbrew'],
  ['Chai Latte', 'Tea & Other', 4.25, 'chai'],
  ['Hot Chocolate', 'Tea & Other', 3.75, 'hot choc'],
  ['Croissant', 'Bakery', 3.25, 'croisant'],
  ['Blueberry Muffin', 'Bakery', 3.50, 'muffin'],
  ['Bagel', 'Bakery', 3.00, ''],
  ['Chocolate Cookie', 'Bakery', 2.50, 'choc cookie, cookie'],
  ['Banana Bread', 'Bakery', 3.75, ''],
  ['Avocado Toast', 'Food', 8.50, 'avo toast'],
  ['Turkey Sandwich', 'Food', 9.00, 'turkey sandwhich'],
  ['Coffee Beans 250g', 'Retail', 14.00, 'beans 250g, coffee beans']
];

// Payment names → standard name (lower case keys)
const PAYMENT_MAP = {
  'card': 'Card', 'credit card': 'Card', 'debit': 'Card', 'debit card': 'Card', 'visa': 'Card', 'mastercard': 'Card',
  'cash': 'Cash',
  'mobile': 'Mobile', 'mobile pay': 'Mobile', 'apple pay': 'Mobile', 'google pay': 'Mobile', 'app': 'Mobile'
};

const COMBINED_HEADERS = ['Date', 'Month', 'Branch', 'Order ID', 'Time', 'Product', 'Category',
  'Qty', 'Unit Price', 'Total', 'Payment', 'Source'];

// ───────────────────────── Menu ─────────────────────────

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Sales Demo')
    .addItem('Run setup (once)', 'setup')
    .addSeparator()
    .addItem('1. Merge & clean branch sheets', 'mergeAndClean')
    .addItem('2. Build monthly report', 'buildMonthlyReport')
    .addItem('3. Email monthly report', 'sendMonthlyReport')
    .addSeparator()
    .addItem('Run all (merge + report + email)', 'monthlyRun')
    .addSeparator()
    .addItem('Rebuild sample branch files', 'rebuildSampleSources')
    .addToUi();
}

// ───────────────────────── Setup ─────────────────────────

function setup() {
  const ss = SpreadsheetApp.getActive();
  if (ss.getSheetByName(CONFIG.SHEETS.SOURCES)) {
    notify_('Setup already done', 'Use the "Sales Demo" menu: 1. Merge & clean.');
    return;
  }
  ss.setSpreadsheetLocale('en_US');

  buildLogSheet_(ss);
  const sources = createSampleSources_();
  buildSourcesSheet_(ss, sources);
  buildColumnMapSheet_(ss);
  buildProductsSheet_(ss);
  buildSettingsSheet_(ss);
  [CONFIG.SHEETS.COMBINED, CONFIG.SHEETS.DUPLICATES, CONFIG.SHEETS.ISSUES, CONFIG.SHEETS.REPORT]
    .forEach(name => ss.getSheetByName(name) || ss.insertSheet(name));
  removeEmptyDefaultSheets_(ss);
  orderSheets_(ss);
  installTriggers_();

  ss.setActiveSheet(ss.getSheetByName(CONFIG.SHEETS.SOURCES));
  log_('Setup', '3 sample branch spreadsheets created');
  notify_('Setup complete',
    '3 sample branch spreadsheets were created in your Drive (links in the Sources tab).\n\n' +
    'Reload this spreadsheet, then use Sales Demo → 1. Merge & clean branch sheets.');
}

function buildSourcesSheet_(ss, sources) {
  const sh = ss.getSheetByName(CONFIG.SHEETS.SOURCES) || ss.insertSheet(CONFIG.SHEETS.SOURCES);
  sh.clear();
  const rows = [['Branch', 'Spreadsheet link', 'Tab name', 'Date order', 'Include', 'Last read', 'Notes']]
    .concat(sources.map(s => [s.branch, s.url, s.tab, s.dateOrder, true, '', s.note]));
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sh.getRange(2, 5, sources.length, 1).insertCheckboxes().setValues(sources.map(() => [true]));
  sh.getRange(2, 4, 50, 1).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['MDY', 'DMY', 'YMD'], true).build());
  styleHeader_(sh, rows[0].length);
  sh.setColumnWidth(2, 360);
  sh.setColumnWidth(6, 140);
  sh.setColumnWidth(7, 420);
  sh.getRange(rows.length + 2, 1).setValue(
    'Date order tells the script how to read dates like 03/06/2026 (MDY = Mar 6, DMY = 3 Jun). ' +
    'Leave Tab name empty to use the first tab.').setFontColor('#777777');
}

function buildColumnMapSheet_(ss) {
  const sh = ss.getSheetByName(CONFIG.SHEETS.MAP) || ss.insertSheet(CONFIG.SHEETS.MAP);
  sh.clear();
  const rows = [['Standard field', 'Accepted header names (comma separated)']].concat(DEFAULT_COLUMN_MAP);
  sh.getRange(1, 1, rows.length, 2).setValues(rows);
  styleHeader_(sh, 2);
  sh.setColumnWidth(1, 140);
  sh.setColumnWidth(2, 620);
  sh.getRange(rows.length + 2, 1).setValue(
    'A new branch uses a different column name? Add it here, no code change needed. ' +
    'Required: Date, Product and either Total or Unit Price.').setFontColor('#777777');
}

function buildProductsSheet_(ss) {
  const sh = ss.getSheetByName(CONFIG.SHEETS.PRODUCTS) || ss.insertSheet(CONFIG.SHEETS.PRODUCTS);
  sh.clear();
  const rows = [['Product', 'Category', 'List price', 'Also written as (comma separated)']].concat(DEFAULT_PRODUCTS);
  sh.getRange(1, 1, rows.length, 4).setValues(rows);
  sh.getRange(2, 3, rows.length - 1, 1).setNumberFormat('$#,##0.00');
  styleHeader_(sh, 4);
  sh.setColumnWidth(1, 170);
  sh.setColumnWidth(2, 110);
  sh.setColumnWidth(4, 320);
}

function buildSettingsSheet_(ss) {
  const sh = ss.getSheetByName(CONFIG.SHEETS.SETTINGS) || ss.insertSheet(CONFIG.SHEETS.SETTINGS);
  sh.clear();
  const rows = [
    ['Setting', 'Value', 'Notes'],
    ['Report email', Session.getEffectiveUser().getEmail(), 'Receives the monthly report (comma separate several addresses)'],
    ['Monthly email', true, 'On the 1st of every month: merge, build the report for last month and email it'],
    ['Report month', '', 'Format yyyy-mm (e.g. 2026-10). Empty = last month']
  ];
  sh.getRange(1, 1, rows.length, 3).setValues(rows);
  sh.getRange('B3').insertCheckboxes().setValue(true);
  sh.getRange('B4').setNumberFormat('@');
  styleHeader_(sh, 3);
  sh.setColumnWidth(1, 150);
  sh.setColumnWidth(2, 300);
  sh.setColumnWidth(3, 480);
}

function buildLogSheet_(ss) {
  const sh = ss.getSheetByName(CONFIG.SHEETS.LOG) || ss.insertSheet(CONFIG.SHEETS.LOG);
  sh.clear();
  sh.getRange('A1:C1').setValues([['Time', 'Type', 'Details']]);
  styleHeader_(sh, 3);
  sh.getRange('A2:A').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  sh.setColumnWidth(1, 150);
  sh.setColumnWidth(3, 620);
}

function removeEmptyDefaultSheets_(ss) {
  const keep = Object.values(CONFIG.SHEETS);
  ss.getSheets().forEach(s => {
    if (keep.indexOf(s.getName()) === -1 && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s);
  });
}

function orderSheets_(ss) {
  const order = [CONFIG.SHEETS.REPORT, CONFIG.SHEETS.COMBINED, CONFIG.SHEETS.DUPLICATES, CONFIG.SHEETS.ISSUES,
    CONFIG.SHEETS.SOURCES, CONFIG.SHEETS.MAP, CONFIG.SHEETS.PRODUCTS, CONFIG.SHEETS.SETTINGS, CONFIG.SHEETS.LOG];
  order.forEach((name, i) => {
    const sh = ss.getSheetByName(name);
    if (sh) { ss.setActiveSheet(sh); ss.moveActiveSheet(i + 1); }
  });
}

function installTriggers_() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'monthlyRun')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('monthlyRun').timeBased().onMonthDay(1).atHour(CONFIG.REPORT_HOUR).create();
}

// ───────────────────────── 1. Merge & clean ─────────────────────────

function mergeAndClean() {
  const res = mergeAndClean_();
  notify_('Merge complete',
    res.kept.length + ' clean rows in the Combined tab.\n' +
    res.dups.length + ' duplicates removed (see Duplicates).\n' +
    res.issues.length + ' rows need attention (see Issues).\n\n' +
    'Next: Sales Demo → 2. Build monthly report.');
}

function mergeAndClean_() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.getActive();
    const ctx = {
      columnMap: readColumnMap_(),
      products: buildProductIndex_(readProducts_())
    };
    const sources = readSources_();
    if (!sources.length) throw new Error('No sources to read. Check the Sources tab.');

    let all = [];
    let issues = [];
    const stats = [];
    sources.forEach(src => {
      const st = { branch: src.branch, read: 0, blank: 0, summary: 0, issues: 0, dups: 0, kept: 0, error: '' };
      try {
        const file = SpreadsheetApp.openByUrl(src.url);
        const sheet = src.tab ? file.getSheetByName(src.tab) : file.getSheets()[0];
        if (!sheet) throw new Error('Tab "' + src.tab + '" not found');
        const values = sheet.getDataRange().getValues();
        const res = processSource_(values, src, ctx, file.getSpreadsheetTimeZone());
        all = all.concat(res.records);
        issues = issues.concat(res.issues);
        Object.assign(st, res.stats);
        setSourceStatus_(src.row, now_() + ' | ' + res.stats.read + ' rows');
      } catch (err) {
        st.error = err.message;
        issues.push({ branch: src.branch, row: '', problem: 'Source could not be read: ' + err.message, action: 'Skipped', raw: src.url });
        setSourceStatus_(src.row, 'ERROR ' + now_());
        log_('Error', src.branch + ': ' + err.message);
      }
      stats.push(st);
    });

    const res = dedupe_(all);
    res.kept.sort((a, b) => (a.date + a.branch + a.time).localeCompare(b.date + b.branch + b.time));
    stats.forEach(st => {
      st.dups = res.dups.filter(d => d.rec.branch === st.branch).length;
      st.kept = res.kept.filter(r => r.branch === st.branch).length;
      st.issues = issues.filter(i => i.branch === st.branch).length;
    });

    writeCombined_(ss, res.kept);
    writeDuplicates_(ss, res.dups);
    writeIssues_(ss, issues);
    PropertiesService.getDocumentProperties().setProperty('lastMerge',
      JSON.stringify({ time: now_(), stats: stats }));
    log_('Merge', stats.map(s => s.branch + ': ' + s.read + ' read, ' + s.kept + ' kept, ' +
      s.dups + ' duplicates, ' + s.issues + ' issues' + (s.error ? ' (ERROR)' : '')).join(' | '));
    return { kept: res.kept, dups: res.dups, issues: issues, stats: stats };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Cleans one branch sheet. Pure function (no Sheets calls), easy to test.
 * values: 2D array from getValues(); src: {branch, dateOrder}; ctx: {columnMap, products}
 */
function processSource_(values, src, ctx, tz) {
  const stats = { read: 0, blank: 0, summary: 0 };
  const records = [];
  const issues = [];

  const head = findHeaderRow_(values, ctx.columnMap);
  if (!head) throw new Error('Header row not found (check the Column Map tab)');
  const col = head.cols;
  if (col['Date'] === undefined || col['Product'] === undefined ||
      (col['Total'] === undefined && col['Unit Price'] === undefined)) {
    throw new Error('Required columns missing. Found: ' + Object.keys(col).join(', '));
  }

  for (let r = head.row + 1; r < values.length; r++) {
    const v = values[r];
    const rowNo = r + 1;
    const get = f => (col[f] === undefined ? '' : v[col[f]]);
    if (v.every(c => String(c).trim() === '')) { stats.blank++; continue; }
    stats.read++;

    const rawProduct = clean_(get('Product'));
    const rawDate = get('Date');
    const raw = v.map(c => (c instanceof Date ? dateToKey_(c, tz) : String(c))).join(' | ');
    const issue = (problem, action) => issues.push({ branch: src.branch, row: rowNo, problem: problem, action: action || 'Skipped', raw: raw });

    // subtotal / total lines that managers add by hand
    if (/\b(sub)?total\b/i.test(rawProduct) && String(rawDate).trim() === '') { stats.summary++; continue; }

    const date = parseDateKey_(rawDate, src.dateOrder, tz);
    if (!date) { issue(String(rawDate).trim() === '' ? 'Missing date' : 'Unreadable date: ' + rawDate); continue; }
    if (!rawProduct) { issue('Missing product'); continue; }

    const prod = matchProduct_(rawProduct, ctx.products);
    let qty = parseNumber_(get('Quantity'));
    let unit = parseNumber_(get('Unit Price'));
    let total = parseNumber_(get('Total'));
    if (qty === null && unit && total) qty = Math.round(total / unit);
    if (qty === null && total && prod && prod.price) {           // e.g. Amount 9.00, Latte list price 4.50 → 2
      const q = total / prod.price;
      if (Math.round(q) > 0 && Math.abs(q - Math.round(q)) < 0.01) {
        qty = Math.round(q);
        issue('Missing quantity, calculated from list price (' + qty + ')', 'Kept');
      }
    }
    if (qty === null && col['Quantity'] === undefined) qty = 1;
    if (qty === null) { issue('Missing quantity'); continue; }
    if (total === null && unit !== null) total = round2_(unit * qty);
    if (unit === null && total !== null && qty) unit = round2_(total / qty);
    if (total === null) { issue('Missing amount'); continue; }
    if (qty <= 0 || total <= 0) { issue('Zero or negative amount (refund?)'); continue; }

    const category = prod ? prod.category : (clean_(get('Category')) || 'Uncategorized');
    if (!prod) issue('Unknown product "' + rawProduct + '" (kept, add it to the Products tab)', 'Kept');

    records.push({
      date: date,
      month: date.slice(0, 7),
      branch: src.branch,
      orderId: normOrderId_(get('Order ID')),
      time: parseTime_(get('Time'), tz),
      product: prod ? prod.name : titleCase_(rawProduct),
      category: category,
      qty: qty,
      unit: unit,
      total: round2_(total),
      payment: normPayment_(get('Payment')),
      source: src.branch + ' row ' + rowNo,
      row: rowNo,
      raw: raw
    });
  }
  return { records: records, issues: issues, stats: stats };
}

// Picks the row (within the first 10) whose cells match the most known header names.
function findHeaderRow_(values, columnMap) {
  const aliasToField = {};
  columnMap.forEach(m => m.aliases.forEach(a => { aliasToField[a] = m.field; }));
  let best = null;
  for (let r = 0; r < Math.min(10, values.length); r++) {
    const cols = {};
    values[r].forEach((cell, c) => {
      const f = aliasToField[normHeader_(cell)];
      if (f && cols[f] === undefined) cols[f] = c;
    });
    const n = Object.keys(cols).length;
    if (n >= 3 && (!best || n > Object.keys(best.cols).length)) best = { row: r, cols: cols };
  }
  return best;
}

/**
 * Removes duplicates, keeping the first occurrence.
 *  - Same order ID + product + quantity in the same branch → duplicate
 *    (catches "RV-2045" vs "#rv-2045" and "latte" vs "Latte ")
 *  - Rows without an order ID: same date + time + product + qty + total → duplicate
 */
function dedupe_(records) {
  const seen = {};
  const kept = [];
  const dups = [];
  records.forEach(rec => {
    const key = rec.orderId
      ? [rec.branch, 'ID', rec.orderId, rec.product, rec.qty].join('|')
      : [rec.branch, 'NOID', rec.date, rec.time, rec.product, rec.qty, rec.total].join('|');
    const first = seen[key];
    if (first) {
      dups.push({
        rec: rec,
        of: first,
        rule: rec.orderId ? 'Same order, product, qty' : 'Same date, time, product, amount'
      });
    } else {
      seen[key] = rec;
      kept.push(rec);
    }
  });
  return { kept: kept, dups: dups };
}

function writeCombined_(ss, recs) {
  const sh = resetSheet_(ss, CONFIG.SHEETS.COMBINED, COMBINED_HEADERS);
  if (!recs.length) return;
  const n = recs.length;
  sh.getRange(2, 2, n, 1).setNumberFormat('@');   // Month stays text (2026-06)
  sh.getRange(2, 4, n, 2).setNumberFormat('@');   // Order ID, Time stay text
  sh.getRange(2, 1, n, COMBINED_HEADERS.length).setValues(recs.map(r =>
    [r.date, r.month, r.branch, r.orderId, r.time, r.product, r.category, r.qty, r.unit, r.total, r.payment, r.source]));
  sh.getRange(2, 1, n, 1).setNumberFormat('yyyy-mm-dd');
  sh.getRange(2, 9, n, 2).setNumberFormat('$#,##0.00');
  sh.getRange(1, 1, n + 1, COMBINED_HEADERS.length).createFilter();
  fitColumns_(sh, COMBINED_HEADERS.length);
}

function writeDuplicates_(ss, dups) {
  const headers = ['Branch', 'Removed row', 'Kept row', 'Removed row as written', 'Kept row as written',
    'Rule', 'Date', 'Order ID', 'Product', 'Qty', 'Total'];
  const sh = resetSheet_(ss, CONFIG.SHEETS.DUPLICATES, headers);
  if (!dups.length) return;
  sh.getRange(2, 8, dups.length, 1).setNumberFormat('@');
  sh.getRange(2, 1, dups.length, headers.length).setValues(dups.map(d =>
    [d.rec.branch, d.rec.row, d.of.row, d.rec.raw, d.of.raw, d.rule,
     d.rec.date, d.rec.orderId, d.rec.product, d.rec.qty, d.rec.total]));
  sh.getRange(2, 7, dups.length, 1).setNumberFormat('yyyy-mm-dd');
  sh.getRange(2, 11, dups.length, 1).setNumberFormat('$#,##0.00');
  fitColumns_(sh, headers.length);
  sh.setColumnWidth(4, 380);
  sh.setColumnWidth(5, 380);
  sh.getRange(2, 4, dups.length, 2).setFontColor('#6F4E37');
}

function writeIssues_(ss, issues) {
  const headers = ['Branch', 'Source row', 'Problem', 'Action', 'Original values'];
  const sh = resetSheet_(ss, CONFIG.SHEETS.ISSUES, headers);
  if (!issues.length) return;
  sh.getRange(2, 1, issues.length, headers.length).setValues(issues.map(i =>
    [i.branch, i.row, i.problem, i.action, i.raw]));
  sh.setColumnWidth(3, 380);
  sh.setColumnWidth(5, 520);
  const actRange = sh.getRange(2, 4, issues.length, 1);
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Skipped').setBackground('#F8D7DA').setRanges([actRange]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Kept').setBackground('#FFF4CC').setRanges([actRange]).build()
  ]);
}

// ───────────────────────── 2. Monthly report ─────────────────────────

function buildMonthlyReport() {
  const month = reportMonth_();
  const data = buildReport_(month);
  notify_('Report ready', 'Monthly Report for ' + monthLabel_(month) + ': ' +
    money_(data.total.revenue) + ' revenue, ' + data.total.orders + ' orders.' +
    (data.total.orders ? '' : '\n\nNo sales found for this month. Did you run "1. Merge & clean" first?'));
}

function buildReport_(month) {
  const records = readCombined_();
  const data = computeReport_(records, month, CONFIG.BRANCHES);
  renderReport_(data);
  log_('Report', monthLabel_(month) + ': ' + money_(data.total.revenue) + ', ' + data.total.orders + ' orders');
  return data;
}

/** Pure: all report numbers for one month. */
function computeReport_(records, month, branches) {
  const prev = prevMonth_(month);
  const blank = () => ({ revenue: 0, orders: {}, items: 0, products: {}, payments: {}, prevRevenue: 0, prevOrders: {} });
  const by = {};
  branches.concat(['Total']).forEach(b => { by[b] = blank(); });
  const products = {};
  const trend = {};

  records.forEach((r, i) => {
    if (!by[r.branch]) return;
    const orderKey = r.branch + '|' + (r.orderId || 'row' + i);
    trend[r.month] = trend[r.month] || {};
    trend[r.month][r.branch] = (trend[r.month][r.branch] || 0) + r.total;

    [r.branch, 'Total'].forEach(b => {
      const x = by[b];
      if (r.month === month) {
        x.revenue += r.total;
        x.orders[orderKey] = 1;
        x.items += r.qty;
        x.products[r.product] = (x.products[r.product] || 0) + r.total;
        x.payments[r.payment] = (x.payments[r.payment] || 0) + r.total;
      } else if (r.month === prev) {
        x.prevRevenue += r.total;
        x.prevOrders[orderKey] = 1;
      }
    });
    if (r.month === month) {
      const p = products[r.product] = products[r.product] || { product: r.product, category: r.category, qty: 0, revenue: 0 };
      p.qty += r.qty;
      p.revenue += r.total;
    }
  });

  const rows = branches.concat(['Total']).map(b => {
    const x = by[b];
    const orders = Object.keys(x.orders).length;
    const top = Object.keys(x.products).sort((a, c) => x.products[c] - x.products[a])[0] || '-';
    return {
      branch: b,
      revenue: round2_(x.revenue),
      prevRevenue: round2_(x.prevRevenue),
      change: x.prevRevenue ? (x.revenue - x.prevRevenue) / x.prevRevenue : null,
      orders: orders,
      prevOrders: Object.keys(x.prevOrders).length,
      aov: orders ? x.revenue / orders : 0,
      items: x.items,
      top: top,
      payments: x.payments
    };
  });

  const totalRev = rows[rows.length - 1].revenue;
  const topProducts = Object.keys(products).map(k => products[k])
    .sort((a, b) => b.revenue - a.revenue).slice(0, 10)
    .map(p => Object.assign(p, { revenue: round2_(p.revenue), share: totalRev ? p.revenue / totalRev : 0 }));

  const months = Object.keys(trend).sort().slice(-12);
  const trendRows = months.map(m => {
    const vals = branches.map(b => round2_(trend[m][b] || 0));
    return [monthShort_(m)].concat(vals, [round2_(vals.reduce((s, v) => s + v, 0))]);
  });

  const paymentTypes = {};
  rows.forEach(r => Object.keys(r.payments).forEach(p => { paymentTypes[p] = 1; }));

  return {
    month: month,
    branches: rows.slice(0, -1),
    total: rows[rows.length - 1],
    topProducts: topProducts,
    trend: trendRows,
    paymentTypes: Object.keys(paymentTypes).sort(),
    branchNames: branches
  };
}

function renderReport_(data) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(CONFIG.SHEETS.REPORT) || ss.insertSheet(CONFIG.SHEETS.REPORT);
  sh.getCharts().forEach(c => sh.removeChart(c));
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
  sh.clear();
  sh.setConditionalFormatRules([]);
  sh.setHiddenGridlines(true);

  const brand = CONFIG.BRAND_COLOR;
  const merge = lastMerge_();
  sh.getRange('A1').setValue(CONFIG.BUSINESS_NAME + ' | Monthly Sales Report | ' + monthLabel_(data.month))
    .setFontSize(16).setFontWeight('bold').setFontColor(brand);
  sh.getRange('A2').setValue('Generated ' + now_() + ' from ' + data.branchNames.length + ' branch sheets' +
    (merge ? ' (last merge ' + merge.time + ')' : '')).setFontColor('#777777');

  let row = 4;

  // KPI tiles
  const t = data.total;
  const tiles = [
    ['Revenue', money_(t.revenue)],
    ['Orders', t.orders],
    ['Avg order value', money2_(t.aov)],
    ['vs last month', t.change === null ? '-' : pctSigned_(t.change)]
  ];
  tiles.forEach((x, i) => {
    const c = 1 + i * 2;
    sh.getRange(row, c, 1, 2).merge().setValue(x[1]).setFontSize(18).setFontWeight('bold')
      .setFontColor(brand).setHorizontalAlignment('center').setBackground('#F6F3EF');
    sh.getRange(row + 1, c, 1, 2).merge().setValue(x[0]).setFontColor('#777777')
      .setHorizontalAlignment('center').setBackground('#F6F3EF');
  });
  row += 3;

  // Branch table
  row = sectionTitle_(sh, row, 'Branches');
  const bHead = ['Branch', 'Revenue', 'vs last month', 'Orders', 'Avg order', 'Items sold', 'Best seller'];
  const bRows = data.branches.concat([data.total]).map(b =>
    [b.branch, b.revenue, b.change === null ? '' : b.change, b.orders, b.aov, b.items, b.top]);
  writeBlock_(sh, row, bHead, bRows, { 2: '$#,##0', 3: '+0.0%;-0.0%', 5: '$#,##0.00', 6: '#,##0' });
  sh.getRange(row + bRows.length, 1, 1, bHead.length).setFontWeight('bold').setBackground('#F3EEE8');
  colorChange_(sh, sh.getRange(row + 1, 3, bRows.length, 1));
  row += bRows.length + 2;

  // Top products
  const chartRow = row;
  row = sectionTitle_(sh, row, 'Top 10 products');
  const pHead = ['Product', 'Category', 'Qty', 'Revenue', 'Share'];
  const pRows = data.topProducts.map(p => [p.product, p.category, p.qty, p.revenue, p.share]);
  writeBlock_(sh, row, pHead, pRows.length ? pRows : [['No sales', '', '', '', '']], { 3: '#,##0', 4: '$#,##0', 5: '0.0%' });
  row += Math.max(pRows.length, 1) + 2;

  // Payment mix
  row = sectionTitle_(sh, row, 'Payment mix (share of revenue)');
  const types = data.paymentTypes;
  const mixHead = ['Branch'].concat(types);
  const mixRows = data.branches.concat([data.total]).map(b =>
    [b.branch].concat(types.map(p => (b.revenue ? (b.payments[p] || 0) / b.revenue : 0))));
  const fmt = {};
  types.forEach((p, i) => { fmt[i + 2] = '0%'; });
  writeBlock_(sh, row, mixHead, mixRows, fmt);
  row += mixRows.length + 2;

  // Monthly trend + chart
  row = sectionTitle_(sh, row, 'Monthly revenue trend');
  const trHead = ['Month'].concat(data.branchNames, ['Total']);
  const trFmt = {};
  trHead.forEach((h, i) => { if (i) trFmt[i + 1] = '$#,##0'; });
  writeBlock_(sh, row, trHead, data.trend.length ? data.trend : [['-'].concat(trHead.slice(1).map(() => 0))], trFmt);
  const trendRange = sh.getRange(row, 1, Math.max(data.trend.length, 1) + 1, data.branchNames.length + 1);
  row += Math.max(data.trend.length, 1) + 2;

  // Data cleaning summary
  if (merge) {
    row = sectionTitle_(sh, row, 'Data cleaning (last merge, all months)');
    const qHead = ['Source', 'Rows read', 'Blank rows', 'Subtotal rows', 'Duplicates', 'Issues', 'Rows kept'];
    const qRows = merge.stats.map(s => [s.branch + (s.error ? ' (ERROR)' : ''), s.read, s.blank, s.summary, s.dups, s.issues, s.kept]);
    writeBlock_(sh, row, qHead, qRows, {});
    row += qRows.length + 2;
  }

  sh.setColumnWidth(1, 150);
  for (let c = 2; c <= 8; c++) sh.setColumnWidth(c, 115);
  sh.setColumnWidth(7, 150);

  const chart = sh.newChart()
    .setChartType(Charts.ChartType.COLUMN)
    .addRange(trendRange)
    .setNumHeaders(1)
    .setPosition(chartRow, 6, 20, 0)
    .setOption('title', 'Revenue by branch')
    .setOption('isStacked', true)
    .setOption('legend', { position: 'bottom' })
    .setOption('colors', ['#6F4E37', '#C69C6D', '#8DA399'])
    .setOption('width', 520).setOption('height', 300)
    .build();
  sh.insertChart(chart);
  ss.setActiveSheet(sh);
}

// ───────────────────────── 3. Email ─────────────────────────

function sendMonthlyReport() {
  const month = reportMonth_();
  const data = computeReport_(readCombined_(), month, CONFIG.BRANCHES);
  const to = sendReportEmail_(data);
  notify_('Email sent', 'The ' + monthLabel_(month) + ' report was sent to ' + to + '.');
}

function sendReportEmail_(data) {
  const settings = getSettings_();
  const to = String(settings['Report email'] || '').trim();
  if (!to) throw new Error('Report email is empty in the Settings tab.');
  const ss = SpreadsheetApp.getActive();
  const t = data.total;
  const merge = lastMerge_();

  let html = kpiRow_([
    ['Revenue', money_(t.revenue)],
    ['Orders', t.orders],
    ['Avg order', money2_(t.aov)],
    ['vs last month', t.change === null ? '-' : pctSigned_(t.change)]
  ]);
  html += '<h3 style="font-size:16px;margin:20px 0 8px">Branches</h3>';
  html += listTable_(data.branches, ['Branch', 'Revenue', 'vs last month', 'Orders', 'Best seller'],
    b => [b.branch, money_(b.revenue), b.change === null ? '-' : pctSigned_(b.change), b.orders, b.top]);
  html += '<h3 style="font-size:16px;margin:20px 0 8px">Top 5 products</h3>';
  html += data.topProducts.length
    ? listTable_(data.topProducts.slice(0, 5), ['Product', 'Qty', 'Revenue', 'Share'],
        p => [p.product, p.qty, money_(p.revenue), pct_(p.share)])
    : '<p style="color:#777">No sales this month.</p>';
  if (merge) {
    const sum = k => merge.stats.reduce((s, x) => s + (x[k] || 0), 0);
    html += '<p style="color:#777;font-size:13px;margin-top:16px">Data cleaning: ' + sum('read') + ' rows read from ' +
      merge.stats.length + ' branch sheets, ' + sum('dups') + ' duplicates removed, ' + sum('issues') +
      ' rows flagged for review.</p>';
  }
  html += button_('Open the full report', ss.getUrl() + '#gid=' + ss.getSheetByName(CONFIG.SHEETS.REPORT).getSheetId());

  MailApp.sendEmail({
    to: to,
    subject: CONFIG.BUSINESS_NAME + ' monthly sales report | ' + monthLabel_(data.month) + ' | ' + money_(t.revenue),
    body: 'Monthly sales report ' + monthLabel_(data.month) + '\nRevenue: ' + money_(t.revenue) + '\nOrders: ' + t.orders +
      '\nAvg order: ' + money2_(t.aov) + '\nvs last month: ' + (t.change === null ? '-' : pctSigned_(t.change)) +
      '\n\n' + data.branches.map(b => b.branch + ': ' + money_(b.revenue)).join('\n') + '\n\n' + ss.getUrl(),
    htmlBody: emailShell_('Monthly sales report: ' + esc_(monthLabel_(data.month)), html),
    name: CONFIG.BUSINESS_NAME + ' Automation'
  });
  log_('Email', 'Report ' + data.month + ' sent to ' + to);
  return to;
}

// ───────────────────────── Monthly trigger ─────────────────────────

// Runs on day 1 of every month (and from the menu "Run all").
function monthlyRun() {
  try {
    mergeAndClean_();
    const month = reportMonth_();
    const data = buildReport_(month);
    if (getSettings_()['Monthly email'] === true) sendReportEmail_(data);
    notify_('Done', 'Merged, built and emailed the ' + monthLabel_(month) + ' report.');
  } catch (err) {
    log_('Error', 'Monthly run: ' + err.message);
    throw err;
  }
}

// ───────────────────────── Sample data ─────────────────────────

// Creates 3 branch spreadsheets, each messy in its own way (like real life).
function createSampleSources_() {
  return CONFIG.BRANCHES.map(branch => {
    const file = SpreadsheetApp.create('Brew & Co. – ' + branch + ' sales (sample)');
    const spec = writeSampleFile_(file, branch);
    return { branch: branch, url: file.getUrl(), tab: spec.tab, dateOrder: spec.dateOrder, note: spec.note };
  });
}

// Menu: rewrites the sample data into the branch files already listed in Sources
// (creates a new file only if a link is missing).
function rebuildSampleSources() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(CONFIG.SHEETS.SOURCES);
  const v = sh.getDataRange().getValues();
  const done = [];
  for (let i = 1; i < v.length; i++) {
    const branch = String(v[i][0]).trim();
    if (CONFIG.BRANCHES.indexOf(branch) === -1) continue;
    const url = String(v[i][1]).trim();
    const file = /^https:\/\/docs\.google\.com\/spreadsheets\//.test(url)
      ? SpreadsheetApp.openByUrl(url)
      : SpreadsheetApp.create('Brew & Co. – ' + branch + ' sales (sample)');
    const spec = writeSampleFile_(file, branch);
    sh.getRange(i + 1, 2, 1, 3).setValues([[file.getUrl(), spec.tab, spec.dateOrder]]);
    done.push(branch + ' (' + spec.rows.length + ' rows)');
  }
  log_('Sample data', 'Rewritten: ' + done.join(', '));
  notify_('Sample files ready', 'Rewritten: ' + done.join(', ') + '\n\nNext: Sales Demo → 1. Merge & clean branch sheets.');
}

// Writes in chunks of 500 rows and flushes after each one: a single huge write
// into a freshly created file can be saved only partly. Verifies the row count.
function writeSampleFile_(file, branch) {
  const spec = generateSampleData_(branch);
  file.setSpreadsheetLocale('en_US');
  const sh = file.getSheets()[0];
  sh.clear();
  sh.setName(spec.tab);
  const width = spec.rows.reduce((m, r) => Math.max(m, r.length), 0);
  const rows = spec.rows.map(r => r.concat(Array(width - r.length).fill('')));
  if (sh.getMaxRows() < rows.length) sh.insertRowsAfter(sh.getMaxRows(), rows.length - sh.getMaxRows());
  spec.textCols.forEach(c => sh.getRange(1, c, rows.length, 1).setNumberFormat('@'));
  SpreadsheetApp.flush();
  const CHUNK = 500;
  for (let start = 0; start < rows.length; start += CHUNK) {
    const part = rows.slice(start, start + CHUNK);
    sh.getRange(start + 1, 1, part.length, width).setValues(part);
    SpreadsheetApp.flush();
  }
  sh.getRange(spec.headerRow, 1, 1, width).setFontWeight('bold');
  SpreadsheetApp.flush();
  const last = sh.getLastRow();
  if (last < rows.length) {
    throw new Error(branch + ': only ' + last + ' of ' + rows.length + ' sample rows were saved. Please run "Rebuild sample files" again.');
  }
  return spec;
}

/** Pure: builds the messy sample sheet of one branch (deterministic). */
function generateSampleData_(branch) {
  const rnd = rng_(branch === 'Downtown' ? 11 : branch === 'Riverside' ? 22 : 33);
  const pick = arr => arr[Math.floor(rnd() * arr.length)];
  const products = DEFAULT_PRODUCTS.map(p => ({ name: p[0], category: p[1], price: p[2], aliases: p[3] ? p[3].split(',').map(s => s.trim()) : [] }));
  const weights = { 'Latte': 14, 'Cappuccino': 10, 'Americano': 9, 'Flat White': 7, 'Espresso': 5, 'Mocha': 5,
    'Iced Coffee': 6, 'Cold Brew': 6, 'Chai Latte': 5, 'Hot Chocolate': 3, 'Croissant': 8, 'Blueberry Muffin': 6,
    'Bagel': 4, 'Chocolate Cookie': 6, 'Banana Bread': 4, 'Avocado Toast': 4, 'Turkey Sandwich': 4, 'Coffee Beans 250g': 1.5 };
  const wSum = products.reduce((s, p) => s + weights[p.name], 0);
  const pickProduct = () => {
    let x = rnd() * wSum;
    for (const p of products) { x -= weights[p.name]; if (x <= 0) return p; }
    return products[0];
  };

  // orders per day: branch base × weekday/season effect
  const base = { Downtown: 11, Riverside: 8, University: 9 }[branch];
  const orders = [];
  let seq = { Downtown: 10001, Riverside: 2001, University: 50001 }[branch];
  for (let d = keyToDate_(CONFIG.SAMPLE_START); dateKeyOf_(d) <= CONFIG.SAMPLE_END; d.setDate(d.getDate() + 1)) {
    const dow = d.getDay();
    const m = d.getMonth() + 1;
    let f = 1;
    if (branch === 'Downtown') f = (dow === 0 || dow === 6) ? 0.6 : 1.15;
    if (branch === 'Riverside') f = (dow === 0 || dow === 6) ? 1.4 : 0.9;
    if (branch === 'University') f = (dow === 0 || dow === 6) ? 0.5 : 1.1;
    if (branch === 'University' && (m === 7 || m === 8)) f *= 0.45;       // summer break
    if (m >= 10) f *= 1.08;                                               // autumn
    const n = Math.max(0, Math.round(base * f + (rnd() - 0.5) * 3));
    for (let i = 0; i < n; i++) {
      const hour = pick([7, 7, 8, 8, 8, 9, 9, 10, 11, 12, 12, 13, 14, 15, 16, 17, 18]);
      const time = { h: hour, m: Math.floor(rnd() * 60) };
      const lines = 1 + (rnd() < 0.45 ? 1 : 0) + (rnd() < 0.15 ? 1 : 0);
      const pay = rnd();
      const payment = branch === 'University'
        ? (pay < 0.45 ? 'Card' : pay < 0.55 ? 'Cash' : 'Mobile')
        : (pay < 0.62 ? 'Card' : pay < 0.8 ? 'Cash' : 'Mobile');
      const items = [];
      for (let k = 0; k < lines; k++) {
        let p = pickProduct();
        if (items.some(it => it.p === p)) continue;
        // seasonal item the Products tab does not know yet (University, Oct-Nov)
        if (branch === 'University' && m >= 10 && rnd() < 0.03) p = { name: 'Pumpkin Spice Latte', category: '', price: 5.25, aliases: [] };
        items.push({ p: p, qty: rnd() < 0.86 ? 1 : 2 });
      }
      orders.push({ id: seq++, date: new Date(d), time: time, payment: payment, items: items });
    }
  }

  const dk = d => dateKeyOf_(d);
  const mdy = d => (d.getMonth() + 1) + '/' + d.getDate() + '/' + d.getFullYear();
  const dmy = d => pad2_(d.getDate()) + '/' + pad2_(d.getMonth() + 1) + '/' + d.getFullYear();
  const dMon = d => d.getDate() + ' ' + MONTHS_[d.getMonth()].slice(0, 3) + ' ' + d.getFullYear();
  const t12 = t => ((t.h + 11) % 12 + 1) + ':' + pad2_(t.m) + (t.h < 12 ? ' AM' : ' PM');
  const t24 = t => pad2_(t.h) + ':' + pad2_(t.m);
  const sloppy = p => {
    const v = rnd();
    if (p.aliases.length && v < 0.12) return pick(p.aliases);
    if (v < 0.3) return p.name.toLowerCase();
    if (v < 0.38) return ' ' + p.name + '  ';
    return p.name;
  };
  const rows = [];

  if (branch === 'Downtown') {
    // Tidy columns, real dates. Mess: rows pasted twice, blank rows between weeks.
    rows.push(['Order ID', 'Date', 'Time', 'Product', 'Category', 'Qty', 'Unit Price', 'Total', 'Payment Method']);
    orders.forEach((o, oi) => {
      o.items.forEach(it => {
        const line = ['DT-' + o.id, mdy(o.date), t12(o.time), it.p.name, it.p.category, it.qty, it.p.price,
          round2_(it.p.price * it.qty), o.payment === 'Mobile' ? 'Mobile Pay' : o.payment];
        rows.push(line);
        if (rnd() < 0.018) rows.push(line.slice());                       // pasted twice
      });
      const next = orders[oi + 1];
      if (next && o.date.getDay() === 0 && next.date.getDay() !== 0) rows.push([]);  // blank row after Sunday
    });
    return { tab: 'Sales', rows: rows, headerRow: 1, textCols: [1, 3], dateOrder: 'MDY',
      note: 'Tidy layout. Problems: some rows pasted twice, blank rows between weeks.' };
  }

  if (branch === 'Riverside') {
    // Different column names and order, everything typed as text.
    rows.push(['date', 'order #', 'item', 'qty', 'price', 'payment']);
    const payText = { Card: ['card', 'Card', 'CARD', 'visa', 'Credit Card'], Cash: ['cash', 'Cash'], Mobile: ['apple pay', 'Apple Pay', 'mobile'] };
    let monthTotal = 0;
    orders.forEach((o, oi) => {
      o.items.forEach(it => {
        const dateText = rnd() < 0.7 ? dk(o.date) : mdy(o.date);
        const idText = pick(['RV-' + o.id, 'RV-' + o.id, '#RV-' + o.id, 'rv-' + o.id]);
        const line = [rnd() < 0.004 ? '' : dateText, idText, sloppy(it.p), String(it.qty), '$' + it.p.price.toFixed(2), pick(payText[o.payment])];
        rows.push(line);
        monthTotal += it.p.price * it.qty;
        if (rnd() < 0.03) {                                                 // same order typed again, different spelling
          rows.push([dk(o.date), pick(['#rv-' + o.id, 'RV ' + o.id, 'rv-' + o.id]), it.p.name.toUpperCase(), String(it.qty),
            it.p.price.toFixed(2), pick(payText[o.payment])]);
        }
      });
      const next = orders[oi + 1];
      if (!next || next.date.getMonth() !== o.date.getMonth()) {           // hand-made monthly subtotal line
        rows.push(['', '', 'TOTAL ' + MONTHS_[o.date.getMonth()].toUpperCase(), '', '$' + monthTotal.toFixed(2), '']);
        monthTotal = 0;
      }
    });
    return { tab: 'Riverside 2026', rows: rows, headerRow: 1, textCols: [1, 2, 3, 4, 5, 6], dateOrder: 'MDY',
      note: 'Own column names, all text, $ prices, typos, monthly TOTAL lines, orders typed twice.' };
  }

  // University: title rows above the header, day-first dates, no time/unit price, a week exported twice.
  rows.push(['University Branch – Daily Sales Log (kept by shift leads)']);
  rows.push([]);
  rows.push(['Receipt No', 'Sale Date', 'Product Name', 'Quantity', 'Amount', 'Paid By']);
  const payText = { Card: ['Credit Card', 'Debit', 'Credit Card'], Cash: ['Cash'], Mobile: ['Google Pay', 'Apple Pay'] };
  const lines = [];
  orders.forEach(o => {
    o.items.forEach(it => {
      lines.push({ date: dk(o.date), row: [String(o.id), rnd() < 0.75 ? dmy(o.date) : dMon(o.date),
        rnd() < 0.08 ? it.p.name.toUpperCase() : it.p.name, rnd() < 0.004 ? '' : it.qty,
        round2_(it.p.price * it.qty), pick(payText[o.payment])] });
    });
  });
  lines.forEach(l => rows.push(l.row));
  lines.filter(l => l.date >= '2026-09-14' && l.date <= '2026-09-20')      // week exported twice
    .forEach(l => rows.push(l.row.slice()));
  return { tab: 'Log', rows: rows, headerRow: 3, textCols: [1, 2, 3, 6], dateOrder: 'DMY',
    note: 'Title rows above the header, day-first dates, no time column, one week pasted twice.' };
}

// ───────────────────────── Readers ─────────────────────────

function readSources_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.SHEETS.SOURCES);
  const v = sh.getDataRange().getValues();
  const out = [];
  for (let i = 1; i < v.length; i++) {
    const r = v[i];
    if (!r[0] || !/^https:\/\/docs\.google\.com\/spreadsheets\//.test(String(r[1]).trim())) continue;
    if (r[4] !== true) continue;
    out.push({ row: i + 1, branch: String(r[0]).trim(), url: String(r[1]).trim(), tab: String(r[2]).trim(),
      dateOrder: String(r[3] || 'MDY').trim().toUpperCase() });
  }
  return out;
}

function setSourceStatus_(row, text) {
  SpreadsheetApp.getActive().getSheetByName(CONFIG.SHEETS.SOURCES).getRange(row, 6).setValue(text);
}

function readColumnMap_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.SHEETS.MAP);
  const v = sh ? sh.getDataRange().getValues().slice(1) : DEFAULT_COLUMN_MAP;
  return parseColumnMap_(v);
}

function parseColumnMap_(rows) {
  return rows.filter(r => r[0] && r[1]).map(r => ({
    field: String(r[0]).trim(),
    aliases: String(r[1]).split(',').map(normHeader_).filter(Boolean).concat([normHeader_(r[0])])
  }));
}

function readProducts_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.SHEETS.PRODUCTS);
  return sh ? sh.getDataRange().getValues().slice(1) : DEFAULT_PRODUCTS;
}

function buildProductIndex_(rows) {
  const idx = {};
  rows.filter(r => r[0]).forEach(r => {
    const p = { name: clean_(r[0]), category: clean_(r[1]) || 'Uncategorized', price: parseNumber_(r[2]) };
    idx[normKey_(r[0])] = p;
    String(r[3] || '').split(',').map(normKey_).filter(Boolean).forEach(a => { idx[a] = p; });
  });
  return idx;
}

function readCombined_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(CONFIG.SHEETS.COMBINED);
  if (!sh || sh.getLastRow() < 2) return [];
  const tz = tz_();
  const map = headerMap_(sh);
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
  const g = (r, h) => r[map[h] - 1];
  return v.map(r => {
    const date = parseDateKey_(g(r, 'Date'), 'YMD', tz);
    return {
      date: date, month: date ? date.slice(0, 7) : '', branch: String(g(r, 'Branch')),
      orderId: String(g(r, 'Order ID')), time: String(g(r, 'Time')), product: String(g(r, 'Product')),
      category: String(g(r, 'Category')), qty: Number(g(r, 'Qty')) || 0, total: Number(g(r, 'Total')) || 0,
      payment: String(g(r, 'Payment'))
    };
  }).filter(r => r.date);
}

function reportMonth_() {
  const s = String(getSettings_()['Report month'] || '').trim();
  if (/^\d{4}-\d{2}$/.test(s)) return s;
  const d = new Date();
  d.setDate(1);
  d.setMonth(d.getMonth() - 1);
  return Utilities.formatDate(d, tz_(), 'yyyy-MM');
}

function lastMerge_() {
  const s = PropertiesService.getDocumentProperties().getProperty('lastMerge');
  return s ? JSON.parse(s) : null;
}

// ───────────────────────── Cleaning helpers (pure) ─────────────────────────

const MONTHS_ = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August',
  'September', 'October', 'November', 'December'];

function clean_(s) { return String(s === null || s === undefined ? '' : s).replace(/\s+/g, ' ').trim(); }
function normKey_(s) { return clean_(s).toLowerCase(); }
function normHeader_(s) { return clean_(s).toLowerCase().replace(/[^a-z0-9#]+/g, ' ').trim(); }
function pad2_(n) { return (n < 10 ? '0' : '') + n; }
function round2_(n) { return Math.round(Number(n) * 100) / 100; }

function titleCase_(s) {
  return clean_(s).toLowerCase().replace(/\b[a-z]/g, c => c.toUpperCase());
}

// "#rv-2045", "RV 2045", "RV-2045" → "RV-2045"
function normOrderId_(v) {
  return clean_(v).toUpperCase().replace(/^#/, '').replace(/[\s_]+/g, '-');
}

function normPayment_(v) {
  const k = normKey_(v);
  if (!k) return 'Unknown';
  return PAYMENT_MAP[k] || titleCase_(k);
}

function matchProduct_(raw, index) {
  return index[normKey_(raw)] || null;
}

// "$1,234.50" → 1234.5 ; "4,50" → 4.5 ; "" → null
function parseNumber_(v) {
  if (typeof v === 'number') return isNaN(v) ? null : v;
  let s = clean_(v).replace(/[$€£\s]/g, '');
  if (!s) return null;
  if (/^-?\d+,\d{1,2}$/.test(s)) s = s.replace(',', '.');
  s = s.replace(/,/g, '');
  const n = Number(s);
  return isNaN(n) ? null : n;
}

function isValidYmd_(y, m, d) {
  if (y < 2000 || y > 2100 || m < 1 || m > 12 || d < 1) return false;
  return d <= new Date(y, m, 0).getDate();
}

function ymd_(y, m, d) { return isValidYmd_(y, m, d) ? y + '-' + pad2_(m) + '-' + pad2_(d) : null; }

/**
 * Any date → "yyyy-mm-dd" (or null).
 * Handles Date objects, Sheets serial numbers, 2026-06-03, 6/3/2026, 03/06/2026 (by dateOrder),
 * 3 Jun 2026, Jun 3, 2026, June 3 2026.
 */
function parseDateKey_(v, dateOrder, tz) {
  if (v instanceof Date) return isNaN(v.getTime()) ? null : dateToKey_(v, tz);
  if (typeof v === 'number') {                                    // Sheets serial date
    if (v < 30000 || v > 80000) return null;
    const d = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 86400000);
    return ymd_(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate());
  }
  const s = clean_(v);
  if (!s) return null;
  let m = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
  if (m) return ymd_(+m[1], +m[2], +m[3]);
  m = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})$/);
  if (m) {
    let y = +m[3];
    if (y < 100) y += 2000;
    return dateOrder === 'DMY' ? ymd_(y, +m[2], +m[1]) : ymd_(y, +m[1], +m[2]);
  }
  const mon = w => MONTHS_.findIndex(x => x.slice(0, 3).toLowerCase() === w.slice(0, 3).toLowerCase()) + 1;
  m = s.match(/^(\d{1,2})[\s-]+([A-Za-z]{3,9})\.?[\s-,]+(\d{4})$/);          // 3 Jun 2026
  if (m && mon(m[2])) return ymd_(+m[3], mon(m[2]), +m[1]);
  m = s.match(/^([A-Za-z]{3,9})\.?\s+(\d{1,2}),?\s+(\d{4})$/);               // Jun 3, 2026
  if (m && mon(m[1])) return ymd_(+m[3], mon(m[1]), +m[2]);
  return null;
}

// "8:05 AM", "14:30", Date (time cell) → "HH:mm" ; otherwise ""
function parseTime_(v, tz) {
  if (v instanceof Date) return timeOf_(v, tz);
  if (typeof v === 'number' && v >= 0 && v < 1) {
    const mins = Math.round(v * 1440);
    return pad2_(Math.floor(mins / 60)) + ':' + pad2_(mins % 60);
  }
  const m = clean_(v).match(/^(\d{1,2}):(\d{2})(?::\d{2})?\s*([AaPp][Mm])?$/);
  if (!m) return '';
  let h = +m[1];
  if (m[3]) {
    const pm = m[3].toLowerCase() === 'pm';
    if (h === 12) h = pm ? 12 : 0; else if (pm) h += 12;
  }
  return h < 24 ? pad2_(h) + ':' + m[2] : '';
}

// Date → "yyyy-mm-dd" in the source spreadsheet's time zone
function dateToKey_(d, tz) {
  if (typeof Utilities !== 'undefined' && tz) return Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  return dateKeyOf_(d);
}

function timeOf_(d, tz) {
  if (typeof Utilities !== 'undefined' && tz) return Utilities.formatDate(d, tz, 'HH:mm');
  return pad2_(d.getHours()) + ':' + pad2_(d.getMinutes());
}

function dateKeyOf_(d) { return d.getFullYear() + '-' + pad2_(d.getMonth() + 1) + '-' + pad2_(d.getDate()); }
function keyToDate_(k) { const p = k.split('-'); return new Date(+p[0], +p[1] - 1, +p[2], 12); }

function prevMonth_(ym) {
  let y = +ym.slice(0, 4), m = +ym.slice(5, 7) - 1;
  if (m === 0) { m = 12; y--; }
  return y + '-' + pad2_(m);
}
function monthLabel_(ym) { return MONTHS_[+ym.slice(5, 7) - 1] + ' ' + ym.slice(0, 4); }
function monthShort_(ym) { return MONTHS_[+ym.slice(5, 7) - 1].slice(0, 3) + ' ' + ym.slice(0, 4); }

// Small seeded random generator, so sample data is the same on every setup
function rng_(seed) {
  let a = seed >>> 0;
  return function () {
    a = (a + 0x6D2B79F5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

// ───────────────────────── Sheet helpers ─────────────────────────

function styleHeader_(sh, width) {
  sh.getRange(1, 1, 1, width).setFontWeight('bold').setBackground(CONFIG.BRAND_COLOR).setFontColor('#FFFFFF');
  sh.setFrozenRows(1);
}

function resetSheet_(ss, name, headers) {
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getFilter()) sh.getFilter().remove();
  sh.clear();
  sh.setConditionalFormatRules([]);
  sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  styleHeader_(sh, headers.length);
  return sh;
}

// Auto-fit, then add room for the filter icon / padding so headers are never cut.
function fitColumns_(sh, width) {
  SpreadsheetApp.flush();
  sh.autoResizeColumns(1, width);
  for (let c = 1; c <= width; c++) sh.setColumnWidth(c, sh.getColumnWidth(c) + 28);
}

function sectionTitle_(sh, row, text) {
  sh.getRange(row, 1).setValue(text).setFontSize(12).setFontWeight('bold').setFontColor('#333333');
  return row + 1;
}

// Writes a header + rows block. formats: {columnNumber: numberFormat}
function writeBlock_(sh, row, headers, rows, formats) {
  sh.getRange(row, 1, 1, headers.length).setValues([headers])
    .setFontWeight('bold').setBackground(CONFIG.BRAND_COLOR).setFontColor('#FFFFFF');
  if (!rows.length) return;
  sh.getRange(row + 1, 1, rows.length, headers.length).setValues(rows)
    .setBorder(null, null, true, null, false, true, '#EEEEEE', SpreadsheetApp.BorderStyle.SOLID);
  Object.keys(formats).forEach(c => sh.getRange(row + 1, +c, rows.length, 1).setNumberFormat(formats[c]));
}

function colorChange_(sh, range) {
  const rules = sh.getConditionalFormatRules();
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0).setFontColor('#1E7B45').setRanges([range]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(0).setFontColor('#B3261E').setRanges([range]).build());
  sh.setConditionalFormatRules(rules);
}

function headerMap_(sheet) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const map = {};
  headers.forEach((h, i) => { if (h !== '') map[String(h).trim()] = i + 1; });
  return map;
}

function getSettings_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.SHEETS.SETTINGS);
  const out = {};
  if (!sh) return out;
  sh.getDataRange().getValues().slice(1).forEach(r => { if (r[0]) out[String(r[0]).trim()] = r[1]; });
  return out;
}

function log_(type, details) {
  console.log(type + ': ' + details);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.SHEETS.LOG);
    if (sh) sh.appendRow([new Date(), type, details]);
  } catch (e) { /* logging must never break the flow */ }
}

function notify_(title, message) {
  console.log(title + ': ' + message);
  try {
    const ui = SpreadsheetApp.getUi();
    ui.alert(title, message, ui.ButtonSet.OK);
  } catch (e) {
    try { SpreadsheetApp.getActive().toast(message, title, 15); } catch (e2) { /* time trigger: no UI */ }
  }
}

// ───────────────────────── Format helpers ─────────────────────────

function tz_() { return SpreadsheetApp.getActive().getSpreadsheetTimeZone(); }
function now_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm'); }

function money_(n) {
  if (n === '' || n === null || isNaN(Number(n))) return '-';
  return '$' + Math.round(Number(n)).toString().replace(/\B(?=(\d{3})+(?!\d))/g, ',');
}
function money2_(n) { return '$' + Number(n || 0).toFixed(2); }
function pct_(x) { return (x * 100).toFixed(1) + '%'; }
function pctSigned_(x) { return (x >= 0 ? '+' : '') + (x * 100).toFixed(1) + '%'; }

function esc_(s) {
  return String(s === null || s === undefined ? '' : s).replace(/[&<>"']/g, c =>
    ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

// ───────────────────────── Email templates ─────────────────────────

function emailShell_(headingHtml, innerHtml) {
  return '' +
    '<div style="font-family:Arial,Helvetica,sans-serif;background:#F6F3EF;padding:24px">' +
      '<div style="max-width:600px;margin:0 auto;background:#FFFFFF;border-radius:8px;overflow:hidden">' +
        '<div style="background:' + CONFIG.BRAND_COLOR + ';color:#FFFFFF;padding:18px 24px;font-size:20px;font-weight:bold">' +
          esc_(CONFIG.BUSINESS_NAME) + '</div>' +
        '<div style="padding:24px;color:#333333;font-size:15px;line-height:1.5">' +
          '<h2 style="margin:0 0 12px;font-size:19px;color:#222222">' + headingHtml + '</h2>' + innerHtml +
        '</div>' +
        '<div style="padding:12px 24px;background:#FAF8F5;color:#999999;font-size:12px">' + esc_(CONFIG.FOOTER_NOTE) + '</div>' +
      '</div>' +
    '</div>';
}

function listTable_(list, headers, rowFn) {
  const th = headers.map(h =>
    '<th style="text-align:left;padding:6px 8px;background:#F3EEE8;font-size:13px">' + esc_(h) + '</th>').join('');
  const trs = list.map(r =>
    '<tr>' + rowFn(r).map(c =>
      '<td style="padding:6px 8px;border-bottom:1px solid #EEE;font-size:13px">' + esc_(c) + '</td>').join('') + '</tr>'
  ).join('');
  return '<table style="border-collapse:collapse;width:100%">' + '<tr>' + th + '</tr>' + trs + '</table>';
}

function kpiRow_(items) {
  return '<table style="width:100%;border-collapse:separate;border-spacing:8px 0"><tr>' +
    items.map(x =>
      '<td style="background:#F6F3EF;border-radius:6px;padding:12px;text-align:center">' +
        '<div style="font-size:22px;font-weight:bold;color:' + CONFIG.BRAND_COLOR + '">' + esc_(x[1]) + '</div>' +
        '<div style="font-size:12px;color:#777">' + esc_(x[0]) + '</div></td>'
    ).join('') + '</tr></table>';
}

function button_(text, url) {
  return '<p style="margin:20px 0 4px"><a href="' + esc_(url) + '" style="background:' + CONFIG.BRAND_COLOR +
    ';color:#FFFFFF;text-decoration:none;padding:10px 18px;border-radius:5px;display:inline-block">' + esc_(text) + '</a></p>';
}
