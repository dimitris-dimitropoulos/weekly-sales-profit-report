/**
 * Weekly Sales & Profit Report - cleaning and calculation logic.
 * Pure JavaScript: no Google services are used in this file,
 * so the same rules can be tested outside Google Sheets.
 */

/** Parses CSV text (quoted fields, commas inside quotes, CRLF). */
function parseCsvText_(text) {
  var rows = [], row = [], field = '', q = false;
  text = String(text).replace(/^\uFEFF/, '');
  for (var i = 0; i < text.length; i++) {
    var c = text[i];
    if (q) {
      if (c === '"') {
        if (text[i + 1] === '"') { field += '"'; i++; } else { q = false; }
      } else { field += c; }
    } else if (c === '"') { q = true; }
    else if (c === ',') { row.push(field); field = ''; }
    else if (c === '\n' || c === '\r') {
      if (c === '\r' && text[i + 1] === '\n') i++;
      row.push(field); rows.push(row); row = []; field = '';
    } else { field += c; }
  }
  if (field !== '' || row.length) { row.push(field); rows.push(row); }
  return rows;
}

/** "$1,234.50", " 12 ", "" -> number (blank = 0). */
function money_(v) {
  if (v === null || v === undefined) return 0;
  if (typeof v === 'number') return v;
  var t = String(v).replace(/[$,\s]/g, '');
  if (t === '') return 0;
  var n = Number(t);
  if (isNaN(n)) throw new Error('Not a number: "' + v + '"');
  return n;
}

/** " pp-105 ", "PP104" -> "PP-105", "PP-104". */
function cleanSku_(v) {
  var u = String(v || '').trim().toUpperCase();
  if (u === '') return '';
  if (u.indexOf('PP') === 0 && u.charAt(2) !== '-') u = 'PP-' + u.substring(2);
  return u;
}

/** "2026-11-17 07:06:00 -0600" or "11/17/2026 10:40" -> "2026-11-17". */
function isoDate_(v) {
  var t = String(v || '').trim();
  if (t === '') return '';
  if (t.indexOf('/') > -1) {
    var p = t.split(' ')[0].split('/');
    return p[2] + '-' + ('0' + p[0]).slice(-2) + '-' + ('0' + p[1]).slice(-2);
  }
  return t.substring(0, 10);
}

/** "Nov 17, 2026" -> "2026-11-17". */
function isoFromMonthText_(v) {
  var months = ['jan','feb','mar','apr','may','jun','jul','aug','sep','oct','nov','dec'];
  var p = String(v).replace(',', '').trim().split(/\s+/);
  var m = months.indexOf(p[0].substring(0, 3).toLowerCase()) + 1;
  if (m < 1) throw new Error('Unknown date: "' + v + '"');
  return p[2] + '-' + ('0' + m).slice(-2) + '-' + ('0' + p[1]).slice(-2);
}

function round2_(x) { return Math.round((x + 1e-9) * 100) / 100; }

function dayName_(iso) {
  var p = iso.split('-');
  var d = new Date(Date.UTC(+p[0], +p[1] - 1, +p[2]));
  return ['Sunday','Monday','Tuesday','Wednesday','Thursday','Friday','Saturday'][d.getUTCDay()];
}

/**
 * Builds the whole report.
 * @param {string} ordersCsv  Shopify orders export (text)
 * @param {string} adsCsv     Meta Ads export (text)
 * @param {Array<Array>} costRows  [[SKU, Product, Unit cost], ...] without header
 * @param {Object} cfg  {feePercent, feeFixed, testEmail}
 */
function buildReport_(ordersCsv, adsCsv, costRows, cfg) {
  // ---------- Orders ----------
  var all = parseCsvText_(ordersCsv);
  var head = all[0].map(function (h) { return String(h).trim(); });
  var col = function (name) {
    var i = head.indexOf(name);
    if (i < 0) throw new Error('Column "' + name + '" not found in the Shopify export.');
    return i;
  };
  var C = {
    name: col('Name'), email: col('Email'), status: col('Financial Status'), created: col('Created at'),
    subtotal: col('Subtotal'), shipping: col('Shipping'), total: col('Total'),
    discount: col('Discount Amount'), refunded: col('Refunded Amount'),
    qty: col('Lineitem quantity'), item: col('Lineitem name'), price: col('Lineitem price'), sku: col('Lineitem sku')
  };
  var body = all.slice(1).filter(function (r) {
    return r.some(function (v) { return String(v).trim() !== ''; });
  });
  var rawRows = body.length;
  var seen = {}, distinct = [];
  body.forEach(function (r) {
    var key = r.join('\u0001');
    if (!seen[key]) { seen[key] = true; distinct.push(r); }
  });
  var duplicateRows = rawRows - distinct.length;

  var lines = [], lastStatus = '', lastCreated = '';
  distinct.forEach(function (r) {
    var isOrderRow = String(r[C.status]).trim() !== '';
    if (isOrderRow) { lastStatus = r[C.status]; lastCreated = r[C.created]; }
    var email = String(r[C.email]).trim().toLowerCase();
    var status = String(lastStatus).trim().toLowerCase();
    var excluded = email === cfg.testEmail.toLowerCase() ? 'Test order' : (status === 'voided' ? 'Voided' : '');
    lines.push({
      order: String(r[C.name]).trim(), date: isoDate_(lastCreated), status: status, email: email,
      isOrderRow: isOrderRow, sku: cleanSku_(r[C.sku]), product: String(r[C.item]).trim(),
      qty: money_(r[C.qty]), price: money_(r[C.price]),
      subtotal: isOrderRow ? money_(r[C.subtotal]) : 0, discount: isOrderRow ? money_(r[C.discount]) : 0,
      shipping: isOrderRow ? money_(r[C.shipping]) : 0, refunded: isOrderRow ? money_(r[C.refunded]) : 0,
      total: isOrderRow ? money_(r[C.total]) : 0, excluded: excluded
    });
  });

  var orders = lines.filter(function (l) { return l.isOrderRow && !l.excluded; }).map(function (l) {
    var net = l.subtotal - l.discount + l.shipping - l.refunded;
    return { order: l.order, date: l.date, status: l.status, subtotal: l.subtotal, discount: l.discount,
             shipping: l.shipping, refunded: l.refunded, total: l.total, net: net,
             fee: l.total * cfg.feePercent + cfg.feeFixed };
  });

  // ---------- Ads ----------
  var adsAll = parseCsvText_(adsCsv);
  var ah = adsAll[0].map(function (h) { return String(h).trim(); });
  var aDate = ah.indexOf('Reporting starts'), aCamp = ah.indexOf('Campaign name'), aSpend = ah.indexOf('Amount spent (USD)');
  if (aDate < 0 || aSpend < 0) throw new Error('Meta export: columns "Reporting starts" / "Amount spent (USD)" not found.');
  var ads = adsAll.slice(1).filter(function (r) {
    var t = String(r[aDate] || '').trim().toLowerCase();
    return t !== '' && t !== 'total';
  }).map(function (r) {
    return { date: isoFromMonthText_(r[aDate]), campaign: String(r[aCamp]).trim(), spend: money_(r[aSpend]) };
  });

  // ---------- Costs ----------
  var costs = {};
  costRows.forEach(function (r) {
    var s = cleanSku_(r[0]);
    if (s && String(r[2]).trim() !== '') costs[s] = { product: String(r[1]).trim(), cost: money_(r[2]) };
  });

  // ---------- By SKU (fully refunded orders are not sold) ----------
  var skuMap = {};
  lines.filter(function (l) { return !l.excluded && l.status !== 'refunded' && l.sku; }).forEach(function (l) {
    var s = skuMap[l.sku] || (skuMap[l.sku] = { sku: l.sku, product: '', units: 0, revenue: 0, cogs: 0, missing: false });
    var c = costs[l.sku];
    s.product = s.product || (c ? c.product : l.product);
    s.units += l.qty;
    s.revenue += l.qty * l.price;
    if (c) s.cogs += l.qty * c.cost; else s.missing = true;
  });
  var bySku = Object.keys(skuMap).map(function (k) {
    var s = skuMap[k];
    s.profit = s.revenue - s.cogs;
    s.margin = s.revenue ? s.profit / s.revenue : 0;
    return s;
  }).sort(function (a, b) { return b.revenue - a.revenue; });

  // ---------- By day ----------
  var dates = orders.map(function (o) { return o.date; }).concat(ads.map(function (a) { return a.date; }))
    .filter(String).sort();
  var byDay = [];
  if (dates.length) {
    var p = dates[0].split('-'), end = dates[dates.length - 1];
    var d = new Date(Date.UTC(+p[0], +p[1] - 1, +p[2]));
    for (var guard = 0; guard < 62; guard++) {
      var iso = d.toISOString().substring(0, 10);
      var o = orders.filter(function (x) { return x.date === iso; });
      byDay.push({
        date: iso, day: dayName_(iso), orders: o.length,
        net: o.reduce(function (s, x) { return s + x.net; }, 0),
        ads: ads.filter(function (a) { return a.date === iso; }).reduce(function (s, a) { return s + a.spend; }, 0)
      });
      if (iso === end) break;
      d.setUTCDate(d.getUTCDate() + 1);
    }
  }

  // ---------- KPIs ----------
  var sum = function (arr, f) { return arr.reduce(function (s, x) { return s + x[f]; }, 0); };
  var k = {
    orders: orders.length, gross: sum(orders, 'subtotal'), discounts: sum(orders, 'discount'),
    shipping: sum(orders, 'shipping'), refunds: sum(orders, 'refunded'), cogs: sum(bySku, 'cogs'),
    ads: sum(ads, 'spend'), fees: sum(orders, 'fee')
  };
  k.net = k.gross - k.discounts + k.shipping - k.refunds;
  k.profit = k.net - k.cogs - k.ads - k.fees;
  k.roas = k.ads ? k.net / k.ads : 0;
  k.aov = k.orders ? k.net / k.orders : 0;
  k.weekStart = byDay.length ? byDay[0].date : '';
  k.weekEnd = byDay.length ? byDay[byDay.length - 1].date : '';
  Object.keys(k).forEach(function (n) { if (typeof k[n] === 'number' && n !== 'orders') k[n] = round2_(k[n]); });

  // ---------- Checks ----------
  var fmt = function (x) { return '$' + round2_(x).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ','); };
  var checks = [];
  bySku.filter(function (s) { return s.missing; }).forEach(function (s) {
    checks.push(['Action needed', 'Missing product cost',
      s.sku + ' ' + s.product + ': ' + s.units + ' units, ' + fmt(s.revenue) +
      ' revenue. COGS counted as $0 - add the cost on the "Product costs" tab.']);
  });
  var orderRows = lines.filter(function (l) { return l.isOrderRow; });
  var refunded = orders.filter(function (o) { return o.refunded > 0; });
  var full = refunded.filter(function (o) { return o.status === 'refunded'; }).length;
  checks.push(['Info', 'Rows read', rawRows + ' line items in the Shopify export']);
  checks.push(['Info', 'Duplicate rows removed', String(duplicateRows)]);
  checks.push(['Info', 'Test orders excluded',
    orderRows.filter(function (l) { return l.excluded === 'Test order'; }).length + ' (' + cfg.testEmail + ')']);
  checks.push(['Info', 'Voided orders excluded',
    String(orderRows.filter(function (l) { return l.excluded === 'Voided'; }).length)]);
  checks.push(['Info', 'Refunded orders', refunded.length + ' (' + full + ' full, ' + (refunded.length - full) +
    ' partial), ' + fmt(sum(refunded, 'refunded')) + '. Fully refunded items are not counted as sold.']);

  return { kpis: k, bySku: bySku, byDay: byDay, checks: checks, lines: lines, orders: orders, ads: ads,
           rawRows: rawRows, duplicateRows: duplicateRows };
}

if (typeof module !== 'undefined') module.exports = { buildReport_: buildReport_ };
