/**
 * LEGO Inventory – Google Apps Script (bound to your Google Sheet). 100% free.
 * Fills Name / Year / Pieces / Minifigs / 6-month avg sold price for new rows.
 * Menu: LEGO > Set up (tabs + 1-minute trigger) | Enrich now | Re-price all
 *
 * Script Properties (Project Settings > Script properties):
 *   REBRICKABLE_KEY                      (free: rebrickable.com/api)
 *   BL_CONSUMER_KEY, BL_CONSUMER_SECRET, BL_TOKEN, BL_TOKEN_SECRET   (free: bricklink.com API registration)
 */
var INV = 'Inventory', CFG = 'Config';
var AUTO = ['Added','Set #','Barcode','Name','Year','Pieces','Minifigs','Avg Sold 6mo New','Avg Sold 6mo Used'];
var DEFAULT_FIELDS = [
  ['Qty','number','','1'],
  ['Status','select','New (sealed),Open box,Partial,Parts only,Built','New (sealed)'],
  ['Box included','toggle','','No'],
  ['My value','text','',''],
  ['Location','text','',''],
  ['Notes','text','','']
];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('LEGO')
    .addItem('Set up (tabs + trigger)', 'setup')
    .addItem('Enrich now', 'enrich')
    .addItem('Re-price all', 'repriceAll')
    .addToUi();
}

function setup() {
  var ss = SpreadsheetApp.getActive();
  var cfg = ss.getSheetByName(CFG) || ss.insertSheet(CFG);
  if (cfg.getLastRow() < 1) {
    cfg.getRange(1, 1, 1, 4).setValues([['Field','Type (text|number|select|date)','Options (comma separated)','Default']]).setFontWeight('bold');
    cfg.getRange(2, 1, DEFAULT_FIELDS.length, 4).setValues(DEFAULT_FIELDS);
  }
  var inv = ss.getSheetByName(INV) || ss.insertSheet(INV);
  if (inv.getLastRow() < 1) {
    var heads = AUTO.concat(DEFAULT_FIELDS.map(function (f) { return f[0]; }));
    inv.getRange(1, 1, 1, heads.length).setValues([heads]).setFontWeight('bold');
    inv.setFrozenRows(1);
  }
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'enrich') ScriptApp.deleteTrigger(t); });
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'enrich') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('enrich').timeBased().everyMinutes(1).create();
  ScriptApp.newTrigger('enrich').forSpreadsheet(ss).onChange().create(); // runs right after the app syncs rows
  SpreadsheetApp.getUi().alert('Done. Add your API keys in Project Settings > Script properties, then use the web app.');
}

function enrich() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try { enrichLocked(); } finally { lock.releaseLock(); }
}
function enrichLocked() {
  var sh = SpreadsheetApp.getActive().getSheetByName(INV);
  if (!sh || sh.getLastRow() < 2) return;
  var data = sh.getDataRange().getValues(), h = data[0], c = {};
  h.forEach(function (n, i) { c[n] = i; });
  var started = Date.now(), done = 0;
  for (var r = 1; r < data.length && done < 30 && Date.now() - started < 240000; r++) {
    var row = data[r];
    if (row[c['Name']] !== '' || (!row[c['Set #']] && !row[c['Barcode']])) continue;
    done++;
    var set = String(row[c['Set #']] || '').trim();
    try {
      if (!set) {
        set = setFromBarcode(String(row[c['Barcode']]).trim());
        if (!set) { sh.getRange(r + 1, c['Name'] + 1).setValue('? Barcode not matched – type Set # in column B'); continue; }
      }
      if (!/-\d+$/.test(set)) set += '-1';
      sh.getRange(r + 1, c['Set #'] + 1).setValue(set);
      var info = rebrickable(set);
      if (!info) { sh.getRange(r + 1, c['Name'] + 1).setValue('? Set not found: ' + set); continue; }
      put(sh, r, c, 'Year', info.year); put(sh, r, c, 'Pieces', info.pieces); put(sh, r, c, 'Minifigs', info.minifigs);
      put(sh, r, c, 'Avg Sold 6mo New', blPrice(set, 'N'));
      put(sh, r, c, 'Avg Sold 6mo Used', blPrice(set, 'U'));
      put(sh, r, c, 'Name', info.name);   // Name last = "row finished" marker
    } catch (e) {
      sh.getRange(r + 1, c['Name'] + 1).setValue('? Error: ' + e.message);
    }
  }
}

function repriceAll() {
  var sh = SpreadsheetApp.getActive().getSheetByName(INV), h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var n = sh.getLastRow() - 1; if (n < 1) return;
  ['Avg Sold 6mo New','Avg Sold 6mo Used','Name'].forEach(function (k) { sh.getRange(2, h.indexOf(k) + 1, n, 1).clearContent(); });
}

function put(sh, r, c, name, v) { if (c[name] !== undefined && v !== null && v !== undefined) sh.getRange(r + 1, c[name] + 1).setValue(v); }
function prop(k) { return PropertiesService.getScriptProperties().getProperty(k); }

// ---- Barcode (EAN/UPC) -> set number via UPCitemdb free trial (~100 lookups/day) ----
function setFromBarcode(code) {
  var res = UrlFetchApp.fetch('https://api.upcitemdb.com/prod/trial/lookup?upc=' + encodeURIComponent(code), { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) return '';
  var items = (JSON.parse(res.getContentText()).items || []);
  for (var i = 0; i < items.length; i++) {
    var m = String(items[i].title || '').match(/\b(\d{4,6})\b/g) || [];
    for (var j = 0; j < m.length; j++) { var n = +m[j]; if (!(n >= 1990 && n <= 2035 && m.length > 1)) return m[j]; }
  }
  return '';
}

// ---- Rebrickable (free key) ----
function rebrickable(set) {
  var key = prop('REBRICKABLE_KEY'); if (!key) throw new Error('Missing REBRICKABLE_KEY');
  var H = { headers: { Authorization: 'key ' + key }, muteHttpExceptions: true };
  var r = UrlFetchApp.fetch('https://rebrickable.com/api/v3/lego/sets/' + set + '/', H);
  if (r.getResponseCode() !== 200) return null;
  var s = JSON.parse(r.getContentText()), figs = 0;
  var f = UrlFetchApp.fetch('https://rebrickable.com/api/v3/lego/sets/' + set + '/minifigs/?page_size=1000', H);
  if (f.getResponseCode() === 200) JSON.parse(f.getContentText()).results.forEach(function (m) { figs += m.quantity || 1; });
  return { name: s.name, year: s.year, pieces: s.num_parts, minifigs: figs };
}

// ---- BrickLink price guide (free API): avg of SOLD listings, last 6 months ----
function blPrice(set, cond) {
  if (!prop('BL_CONSUMER_KEY')) return '';
  var base = 'https://api.bricklink.com/api/store/v1/items/SET/' + set + '/price';
  var q = { guide_type: 'sold', new_or_used: cond, currency_code: 'USD' };
  var res = UrlFetchApp.fetch(base + '?' + qs(q), { headers: { Authorization: oauth('GET', base, q) }, muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) return '';
  var d = JSON.parse(res.getContentText()).data;
  return d && +d.total_quantity > 0 ? Math.round(+d.avg_price * 100) / 100 : '';
}
function enc(s) { return encodeURIComponent(s).replace(/[!'()*]/g, function (c) { return '%' + c.charCodeAt(0).toString(16).toUpperCase(); }); }
function qs(o) { return Object.keys(o).map(function (k) { return enc(k) + '=' + enc(o[k]); }).join('&'); }
function oauth(method, url, params) {
  var o = { oauth_consumer_key: prop('BL_CONSUMER_KEY'), oauth_token: prop('BL_TOKEN'), oauth_signature_method: 'HMAC-SHA1',
    oauth_timestamp: String(Math.floor(Date.now() / 1000)), oauth_nonce: Utilities.getUuid().replace(/-/g, ''), oauth_version: '1.0' };
  var all = {}; Object.keys(params).forEach(function (k) { all[k] = params[k]; }); Object.keys(o).forEach(function (k) { all[k] = o[k]; });
  var norm = Object.keys(all).sort().map(function (k) { return enc(k) + '=' + enc(all[k]); }).join('&');
  var base = method + '&' + enc(url) + '&' + enc(norm);
  var key = enc(prop('BL_CONSUMER_SECRET')) + '&' + enc(prop('BL_TOKEN_SECRET'));
  o.oauth_signature = Utilities.base64Encode(Utilities.computeHmacSha1Signature(base, key));
  return 'OAuth ' + Object.keys(o).map(function (k) { return k + '="' + enc(o[k]) + '"'; }).join(', ');
}


// ---- Quick-scan endpoint: scan.html POSTs here. Deploy > New deployment > Web app (Execute as: Me, Access: Anyone).
// Set Script property SCAN_TOKEN to any password; enter the same one in scan.html on first sync.
function doPost(e) {
  var out = function (o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var body = JSON.parse(e.postData.contents);
    var tok = prop('SCAN_TOKEN');
    if (!tok || body.token !== tok) return out({ ok: false, error: 'bad token' });
    var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName('Scans');
    if (!sh) { sh = ss.insertSheet('Scans'); sh.getRange(1, 1, 1, 5).setValues([['ID', 'Scanned', 'Barcode', 'Qty', 'Status']]).setFontWeight('bold'); sh.setFrozenRows(1); }
    var have = {};
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(function (r) { have[r[0]] = 1; });
    var rows = (body.rows || []).filter(function (r) { return !have[r.id]; })
      .map(function (r) { return [r.id, r.time, String(r.barcode), r.qty, r.status]; });
    if (rows.length) {
      var start = sh.getLastRow() + 1;
      sh.getRange(start, 3, rows.length, 1).setNumberFormat('@');
      sh.getRange(start, 1, rows.length, 5).setValues(rows);
    }
    return out({ ok: true, added: rows.length, ids: (body.rows || []).map(function (r) { return r.id; }) });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally { try { lock.releaseLock(); } catch (x) {} }
}
