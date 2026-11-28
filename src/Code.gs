/**
 * Weekly Sales & Profit Report - Google Sheets + Apps Script
 * Menu: Weekly Report -> Refresh report / Email report (PDF) / weekly schedule.
 * The cleaning and calculation rules are in Logic.gs.
 */

var NAVY = '#1b2a4a', ORANGE = '#e86a26', LIGHT = '#eef1f7', GREEN = '#2e7d4f', RED = '#c62828';

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Weekly Report')
    .addItem('Refresh report', 'refreshReport')
    .addItem('Email report (PDF)', 'emailReport')
    .addSeparator()
    .addItem('Turn on weekly email (Mondays 8:00)', 'turnOnWeekly')
    .addItem('Turn off weekly email', 'turnOffWeekly')
    .addToUi();
}

/** Reads the Settings tab into an object. */
function getSettings_() {
  var sh = SpreadsheetApp.getActive().getSheetByName('Settings');
  if (!sh) throw new Error('The "Settings" tab is missing.');
  var v = sh.getRange('A2:B12').getValues(), s = {};
  v.forEach(function (r) { if (r[0]) s[String(r[0]).trim()] = r[1]; });
  var pct = Number(s['Payment fee %']);
  return {
    folderId: String(s['Raw files folder ID'] || '').trim(),
    feePercent: pct > 1 ? pct / 100 : pct,
    feeFixed: Number(s['Fixed fee per order ($)']) || 0,
    testEmail: String(s['Test order email'] || '').trim(),
    sendTo: String(s['Send report to'] || '').trim(),
    company: String(s['Company name'] || 'Weekly Report').trim()
  };
}

/** Newest file in the folder whose name starts with the prefix. */
function latestFile_(folder, prefix) {
  var it = folder.getFiles(), best = null;
  while (it.hasNext()) {
    var f = it.next();
    if (f.getName().toLowerCase().indexOf(prefix) === 0 && f.getName().toLowerCase().slice(-4) === '.csv') {
      if (!best || f.getLastUpdated() > best.getLastUpdated()) best = f;
    }
  }
  if (!best) throw new Error('No file starting with "' + prefix + '" found in the raw files folder.');
  return best;
}

/** Menu: import the newest exports and rebuild the report. */
function refreshReport() {
  var ss = SpreadsheetApp.getActive();
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) throw new Error('The report is already being refreshed. Try again in a minute.');
  try {
    var cfg = getSettings_();
    if (!cfg.folderId) throw new Error('Add the Drive folder ID on the Settings tab first.');
    var folder = DriveApp.getFolderById(cfg.folderId);
    var fo = latestFile_(folder, 'shopify_orders_export');
    var fa = latestFile_(folder, 'meta_ads_spend');
    var costSh = ss.getSheetByName('Product costs');
    var costRows = costSh.getLastRow() > 1 ? costSh.getRange(2, 1, costSh.getLastRow() - 1, 3).getValues() : [];

    var r = buildReport_(fo.getBlob().getDataAsString('UTF-8'), fa.getBlob().getDataAsString('UTF-8'), costRows, cfg);

    writeCleanOrders_(ss, r);
    writeAds_(ss, r);
    writeReport_(ss, r, cfg);
    logRun_(ss, r, fo.getName(), fa.getName());
    ss.setActiveSheet(ss.getSheetByName('Report'));
    try {
      ss.toast('Week ' + r.kpis.weekStart + ' to ' + r.kpis.weekEnd + ': net profit $' + r.kpis.profit.toFixed(2),
               'Report updated', 6);
    } catch (e) {}
    return r;
  } finally {
    lock.releaseLock();
  }
}

function sheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function header_(range) {
  range.setBackground(NAVY).setFontColor('white').setFontWeight('bold');
}

function writeCleanOrders_(ss, r) {
  var sh = sheet_(ss, 'Clean orders');
  sh.clear();
  var rows = [['Order', 'Date', 'Status', 'Subtotal', 'Discount', 'Shipping', 'Refunded', 'Total', 'Net revenue', 'Payment fee']];
  r.orders.forEach(function (o) {
    rows.push([o.order, o.date, o.status, o.subtotal, o.discount, o.shipping, o.refunded, o.total, o.net, o.fee]);
  });
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  header_(sh.getRange(1, 1, 1, rows[0].length));
  if (rows.length > 1) {
    sh.getRange(2, 2, rows.length - 1, 1).setNumberFormat('yyyy-mm-dd');
    sh.getRange(2, 4, rows.length - 1, 7).setNumberFormat('$#,##0.00');
  }
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, rows[0].length);
}

function writeAds_(ss, r) {
  var sh = sheet_(ss, 'Clean ads');
  sh.clear();
  var rows = [['Date', 'Campaign', 'Spend']];
  r.ads.forEach(function (a) { rows.push([a.date, a.campaign, a.spend]); });
  sh.getRange(1, 1, rows.length, 3).setValues(rows);
  header_(sh.getRange(1, 1, 1, 3));
  if (rows.length > 1) {
    sh.getRange(2, 1, rows.length - 1, 1).setNumberFormat('yyyy-mm-dd');
    sh.getRange(2, 3, rows.length - 1, 1).setNumberFormat('$#,##0.00');
  }
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, 3);
}

function writeReport_(ss, r, cfg) {
  var sh = sheet_(ss, 'Report');
  sh.getCharts().forEach(function (c) { sh.removeChart(c); });
  sh.clear();
  sh.setHiddenGridlines(true);
  var widths = [100, 230, 90, 110, 110, 110, 90];
  widths.forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  var k = r.kpis;

  // Title
  sh.getRange('A1:G1').merge().setValue(cfg.company + ' - Weekly Sales & Profit Report')
    .setBackground(NAVY).setFontColor('white').setFontSize(15).setFontWeight('bold');
  sh.setRowHeight(1, 38);
  var tz = ss.getSpreadsheetTimeZone();
  sh.getRange('A2:G2').merge().setValue('Week ' + k.weekStart + ' to ' + k.weekEnd +
    '   |   Updated ' + Utilities.formatDate(new Date(), tz, 'EEE d MMM yyyy, HH:mm'))
    .setFontColor('#666666').setFontStyle('italic');

  // KPI cards: 2 rows of 6
  var cards = [
    ['Orders', k.orders, '0'], ['Gross sales', k.gross, '$#,##0'], ['Net revenue', k.net, '$#,##0'],
    ['Ad spend', k.ads, '$#,##0'], ['Net profit', k.profit, '$#,##0'], ['ROAS', k.roas, '0.00"x"'],
    ['Discounts', k.discounts, '$#,##0'], ['Shipping', k.shipping, '$#,##0'], ['Refunds', k.refunds, '$#,##0'],
    ['COGS', k.cogs, '$#,##0'], ['Payment fees', k.fees, '$#,##0'], ['Avg order value', k.aov, '$#,##0.00']
  ];
  cards.forEach(function (c, i) {
    var row = i < 6 ? 4 : 7, col = (i % 6) + 1;
    sh.getRange(row, col).setValue(c[0]).setFontSize(9).setFontColor('#4a5a7a').setBackground(LIGHT);
    var cell = sh.getRange(row + 1, col).setValue(c[1]).setNumberFormat(c[2])
      .setFontSize(16).setFontWeight('bold').setBackground(LIGHT).setHorizontalAlignment('left');
    if (c[0] === 'Net profit') cell.setFontColor(c[1] >= 0 ? GREEN : RED);
    else cell.setFontColor(NAVY);
  });
  sh.setRowHeight(5, 34); sh.setRowHeight(8, 34);

  // By product
  var row = 10;
  sh.getRange(row, 1).setValue('By product').setFontWeight('bold').setFontSize(12).setFontColor(NAVY);
  var skuRows = [['SKU', 'Product', 'Units', 'Revenue', 'COGS', 'Gross profit', 'Margin %']];
  r.bySku.forEach(function (s) {
    skuRows.push([s.sku, s.product + (s.missing ? '  (no cost)' : ''), s.units, s.revenue, s.cogs, s.profit, s.missing ? '' : s.margin]);
  });
  var skuTop = row + 1;
  sh.getRange(skuTop, 1, skuRows.length, 7).setValues(skuRows);
  header_(sh.getRange(skuTop, 1, 1, 7));
  sh.getRange(skuTop + 1, 4, skuRows.length - 1, 3).setNumberFormat('$#,##0.00');
  sh.getRange(skuTop + 1, 7, skuRows.length - 1, 1).setNumberFormat('0.0%');
  r.bySku.forEach(function (s, i) {
    if (s.missing) sh.getRange(skuTop + 1 + i, 1, 1, 7).setBackground('#fde2e2').setFontColor(RED);
  });
  banding_(sh.getRange(skuTop + 1, 1, skuRows.length - 1, 7), r.bySku);

  // By day
  row = skuTop + skuRows.length + 1;
  sh.getRange(row, 1).setValue('By day').setFontWeight('bold').setFontSize(12).setFontColor(NAVY);
  var dayRows = [['Date', 'Day', 'Orders', 'Net revenue', 'Ad spend', 'ROAS', '']];
  r.byDay.forEach(function (d) {
    dayRows.push([d.date, d.day, d.orders, d.net, d.ads, d.ads ? d.net / d.ads : '', '']);
  });
  var dayTop = row + 1;
  sh.getRange(dayTop, 1, dayRows.length, 7).setValues(dayRows);
  header_(sh.getRange(dayTop, 1, 1, 6));
  sh.getRange(dayTop + 1, 1, dayRows.length - 1, 1).setNumberFormat('mmm d');
  sh.getRange(dayTop + 1, 4, dayRows.length - 1, 2).setNumberFormat('$#,##0.00');
  sh.getRange(dayTop + 1, 6, dayRows.length - 1, 1).setNumberFormat('0.00"x"');
  banding_(sh.getRange(dayTop + 1, 1, dayRows.length - 1, 6));

  // Checks
  row = dayTop + dayRows.length + 1;
  sh.getRange(row, 1).setValue('Data checks').setFontWeight('bold').setFontSize(12).setFontColor(NAVY);
  var chkTop = row + 1;
  sh.getRange(chkTop, 1, 1, 3).setValues([['Type', 'Check', 'Detail']]);
  header_(sh.getRange(chkTop, 1, 1, 7));
  r.checks.forEach(function (c, i) {
    var rr = chkTop + 1 + i;
    sh.getRange(rr, 1, 1, 3).setNumberFormat('@').setHorizontalAlignment('left').setValues([c]);
    sh.getRange(rr, 3, 1, 5).merge().setWrap(true);
    if (c[0] === 'Action needed') sh.getRange(rr, 1, 1, 7).setBackground('#fde2e2').setFontColor(RED).setFontWeight('bold');
  });
  sh.getRange(1, 1, chkTop + r.checks.length, 7).setFontFamily('Arial').setVerticalAlignment('middle');

  // Charts (right side)
  var dayLen = dayRows.length;
  sh.insertChart(sh.newChart().setChartType(Charts.ChartType.COLUMN)
    .addRange(sh.getRange(dayTop, 2, dayLen, 1))
    .addRange(sh.getRange(dayTop, 4, dayLen, 1))
    .addRange(sh.getRange(dayTop, 5, dayLen, 1))
    .setNumHeaders(1)
    .setOption('title', 'Net revenue vs ad spend by day')
    .setOption('colors', [NAVY, ORANGE])
    .setOption('legend', { position: 'bottom' })
    .setOption('width', 520).setOption('height', 300)
    .setPosition(3, 9, 0, 0).build());
  sh.insertChart(sh.newChart().setChartType(Charts.ChartType.BAR)
    .addRange(sh.getRange(skuTop, 2, skuRows.length, 1))
    .addRange(sh.getRange(skuTop, 6, skuRows.length, 1))
    .setNumHeaders(1)
    .setOption('title', 'Gross profit by product')
    .setOption('colors', [GREEN])
    .setOption('legend', { position: 'none' })
    .setOption('width', 520).setOption('height', 300)
    .setPosition(20, 9, 0, 0).build());
}

function banding_(range) {
  var n = range.getNumRows(), w = range.getNumColumns();
  var bg = [];
  for (var i = 0; i < n; i++) {
    var row = [];
    for (var j = 0; j < w; j++) row.push(i % 2 ? '#f6f7fa' : '#ffffff');
    bg.push(row);
  }
  // keep red rows (missing cost) red
  var cur = range.getBackgrounds();
  for (var a = 0; a < n; a++) for (var b = 0; b < w; b++) if (cur[a][b] === '#fde2e2') bg[a][b] = '#fde2e2';
  range.setBackgrounds(bg).setBorder(true, true, true, true, true, true, '#dde1e8', SpreadsheetApp.BorderStyle.SOLID);
}

function logRun_(ss, r, ordersFile, adsFile) {
  var sh = ss.getSheetByName('Run log');
  if (!sh) {
    sh = ss.insertSheet('Run log');
    sh.appendRow(['Run at', 'Week start', 'Week end', 'Orders file', 'Ads file', 'Orders', 'Net revenue', 'Net profit', 'Action items']);
    header_(sh.getRange(1, 1, 1, 9));
    sh.setFrozenRows(1);
  }
  sh.appendRow([new Date(), r.kpis.weekStart, r.kpis.weekEnd, ordersFile, adsFile, r.kpis.orders, r.kpis.net, r.kpis.profit,
    r.checks.filter(function (c) { return c[0] === 'Action needed'; }).length]);
  var last = sh.getLastRow();
  sh.getRange(last, 1).setNumberFormat('yyyy-mm-dd hh:mm');
  sh.getRange(last, 7, 1, 2).setNumberFormat('$#,##0.00');
}

/** Menu: email the Report tab as a PDF to the address on Settings. */
function emailReport() {
  var ss = SpreadsheetApp.getActive(), cfg = getSettings_();
  if (!cfg.sendTo) throw new Error('Add an email address in "Send report to" on the Settings tab.');
  var sh = ss.getSheetByName('Report');
  var url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=pdf&gid=' + sh.getSheetId() +
    '&portrait=false&fitw=true&gridlines=false&printtitle=false&sheetnames=false&pagenum=UNDEFINED&top_margin=0.4&bottom_margin=0.4&left_margin=0.4&right_margin=0.4';
  var pdf = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } })
    .getBlob().setName('Weekly report.pdf');
  var kp = sh.getRange('A2').getValue();
  MailApp.sendEmail({
    to: cfg.sendTo,
    subject: cfg.company + ' - weekly report',
    htmlBody: '<p>Hi,</p><p>The weekly sales & profit report is attached.</p><p style="color:#666">' + kp +
      '</p><p><a href="' + ss.getUrl() + '">Open the report</a></p>',
    attachments: [pdf]
  });
  try { ss.toast('Report sent to ' + cfg.sendTo, 'Email', 5); } catch (e) {}
}

/** Runs every Monday: refresh, then email. */
function weeklyJob() {
  refreshReport();
  emailReport();
}

function turnOnWeekly() {
  turnOffWeekly(true);
  ScriptApp.newTrigger('weeklyJob').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(8).create();
  SpreadsheetApp.getUi().alert('Weekly email is on: every Monday around 8:00 the report is refreshed and emailed.');
}

function turnOffWeekly(silent) {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'weeklyJob') ScriptApp.deleteTrigger(t);
  });
  if (silent !== true) SpreadsheetApp.getUi().alert('Weekly email is off.');
}
