/************************************************************************
 * Jr.Sr. (Amour Hygiene) — Multi-Marketplace PRICE Tracker
 * ---------------------------------------------------------------------
 * One spreadsheet, alag-alag sheets per marketplace. Har run me price
 * fetch hoti hai (Google servers), aur har sheet me ek nayi DATED price
 * column aage (newest-first) insert hoti hai:
 *     price GHATE = light green, price BADHE = light red (vs pichhla run).
 *
 * MEESHO sheet: PID | SKU Name | Link | <dated prices...>
 *   (price sabhi locations pe same hai, isliye ek hi price.)
 *
 * SETUP: Run trackPrices (auth), phir Run setupSchedule (DAILY auto-run).
 ************************************************************************/

var SPREADSHEET_ID = "1LU3fvdCEI12pCmib4IXHQdj0pvdlyjBTiL1hMoMqRsg";
var MEESHO_SHEET   = "Meesho";

// Amour ke 4 Meesho location accounts (name, public handle, masked feed id)
var STORES = [
  { name: "MP",        handle: "AMOURHYGIENEPRIVATELIMITED", mask: "ud1b"  },
  { name: "Gurgaon",   handle: "AmourGurgaon",               mask: "1zuhp" },
  { name: "Kolkata",   handle: "AmourKolkata",               mask: "1j069" },
  { name: "Bangalore", handle: "AmourBangalore",             mask: "1mwm3" }
];

var FEED_URL = "https://www.meesho.com/api/v1/meri-shop/feed";
var PDP_BASE = "https://www.meesho.com/s/p/"; // + base36(pid)

/* ---- feed fetch (paginated) for one store; retries on non-200 ---- */
function fetchStoreCatalogs_(mask) {
  var cats = [], offset = 0, seen = {};
  for (var guard = 0; guard < 40; guard++) {
    var payload = {
      limit: 20, offset: offset, supplier_id: mask,
      featured_collection_type: null,
      filter: { selected_filter_ids: [], type: "shop", sort_option: null, session_state: null }
    };
    var opts = {
      method: "post", contentType: "application/json",
      payload: JSON.stringify(payload), muteHttpExceptions: true,
      headers: {
        "accept": "application/json",
        "origin": "https://www.meesho.com",
        "referer": "https://www.meesho.com/",
        "user-agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0 Safari/537.36"
      }
    };
    var code = 0, body = "";
    for (var attempt = 0; attempt < 4; attempt++) {
      var res = UrlFetchApp.fetch(FEED_URL, opts);
      code = res.getResponseCode();
      if (code === 200) { body = res.getContentText(); break; }
      Utilities.sleep(1200 * (attempt + 1));
    }
    if (code !== 200) break;
    var page = [];
    try { page = (JSON.parse(body).catalogs) || []; } catch (e) { break; }
    if (!page.length) break;
    for (var i = 0; i < page.length; i++) {
      if (!seen[page[i].id]) { seen[page[i].id] = 1; cats.push(page[i]); }
    }
    offset += 20;
    Utilities.sleep(400);
  }
  return cats;
}

/* ---- MEESHO: fetch all 4 locations, write price-only sheet ---- */
function trackPrices() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var data = {}, order = [], report = [], allOk = true;

  for (var s = 0; s < STORES.length; s++) {
    var st = STORES[s];
    var cats = fetchStoreCatalogs_(st.mask);
    report.push(st.name + "=" + cats.length);
    if (cats.length === 0) allOk = false;
    for (var c = 0; c < cats.length; c++) {
      var cat = cats[c];
      var pids = (cat.product_images || []).map(function (x) { return x.id; })
                   .filter(function (v) { return !!v; });
      if (!pids.length && cat.hero_pid) pids = [cat.hero_pid];
      for (var p = 0; p < pids.length; p++) {
        var pid = pids[p];
        if (!data[pid]) { data[pid] = { name: cat.name || "", price: null }; order.push(pid); }
        var pr = cat.min_product_price;
        if (pr != null && (data[pid].price === null || pr < data[pid].price)) data[pid].price = pr;
      }
    }
  }

  Logger.log("Meesho fetched " + report.join(" | ") + " | uniquePIDs=" + order.length);

  // SAFETY: agar koi store 0 de (block) to sheet ko chhedo mat — purana data safe.
  if (!allOk || order.length === 0) {
    Logger.log("ABORT: incomplete Meesho fetch (rate-limit). Sheet unchanged.");
    return;
  }

  writePriceSheet_(ss, MEESHO_SHEET, data, order, 3, function (d, pid) {
    return [pid, d.name, PDP_BASE + Number(pid).toString(36)]; // PID, SKU Name, Link
  }, ["PID", "SKU Name", "Link"], "Jr Sr All Locations");
}

/* ---- generic price-only sheet writer (reusable for all marketplaces) ----
 * staticCols: number of fixed left columns (keys + link)
 * rowFn(d,key) -> array of staticCols values ; d must have .price for today
 * headers: staticCols header labels ; renameFrom: old sheet name to reuse  */
function writePriceSheet_(ss, sheetName, data, order, staticCols, rowFn, headers, renameFrom) {
  var sh = ss.getSheetByName(sheetName);
  if (!sh && renameFrom) { var old = ss.getSheetByName(renameFrom); if (old) sh = old.setName(sheetName); }
  if (!sh) {
    var shs = ss.getSheets();
    if (shs.length === 1 && shs[0].getLastRow() < 1) sh = shs[0].setName(sheetName);
    else sh = ss.insertSheet(sheetName);
  }

  var needReset = true;
  if (sh.getLastRow() >= 1) {
    var cur = sh.getRange(1, 1, 1, staticCols).getValues()[0];
    needReset = (cur[0] !== headers[0] || cur[staticCols - 1] !== headers[staticCols - 1]);
  }
  if (needReset) {
    sh.clear();
    sh.getRange(1, 1, 1, staticCols).setValues([headers])
      .setFontWeight("bold").setBackground("#263238").setFontColor("#ffffff");
    sh.setFrozenRows(1);
    sh.setFrozenColumns(staticCols);
  }

  // existing key order + fallback static (for keys gone this run)
  var lastRow = sh.getLastRow(), existOrder = [], fb = {};
  if (lastRow >= 2) {
    var block = sh.getRange(2, 1, lastRow - 1, staticCols).getValues();
    for (var i = 0; i < block.length; i++) { existOrder.push(block[i][0]); fb[block[i][0]] = block[i]; }
  }
  var seen = {};
  existOrder.forEach(function (k) { seen[k] = 1; });
  var fullOrder = existOrder.slice();
  order.forEach(function (k) { if (!seen[k]) { fullOrder.push(k); seen[k] = 1; } });

  var rows = [], prices = [];
  for (var r = 0; r < fullOrder.length; r++) {
    var key = fullOrder[r], d = data[key];
    if (d) { rows.push(rowFn(d, key)); prices.push(d.price == null ? "" : d.price); }
    else { rows.push(fb[key].slice(0, staticCols)); prices.push(""); }
  }

  var nR = rows.length;
  if (nR) sh.getRange(2, 1, nR, staticCols).setValues(rows);

  // new dated price column at staticCols+1 (newest-first)
  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "Asia/Kolkata", "dd-MMM");
  sh.insertColumnBefore(staticCols + 1);
  sh.getRange(1, staticCols + 1).setValue(today)
    .setFontWeight("bold").setBackground("#1b5e20").setFontColor("#ffffff");
  if (nR) {
    sh.getRange(2, staticCols + 1, nR, 1).setValues(prices.map(function (p) { return [p]; }));
    if (sh.getLastColumn() >= staticCols + 2) {
      var prev = sh.getRange(2, staticCols + 2, nR, 1).getValues(), bg = [];
      for (var r2 = 0; r2 < nR; r2++) {
        var a = prices[r2], b = prev[r2][0], col = null;
        if (a !== "" && b !== "" && !isNaN(a) && !isNaN(b)) {
          if (a > b) col = "#ffcdd2";       // price UP -> light red
          else if (a < b) col = "#c8e6c9";  // price DOWN -> light green
        }
        bg.push([col]);
      }
      sh.getRange(2, staticCols + 1, nR, 1).setBackgrounds(bg);
    }
  }
  SpreadsheetApp.flush();
}

/* ---- FEASIBILITY TEST: can GAS fetch Flipkart/Amazon prices? ---- */
function testMarketplaces() {
  var UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0 Safari/537.36";
  var urls = [
    ["Flipkart-baby", "https://www.flipkart.com/jr-sr-advanced-leak-protection-pant-diapers-l/p/itm3025ff6dc2cd7?pid=DPRGTHKJHZWY8VQP"],
    ["Amazon-search", "https://www.amazon.in/s?k=jr+sr+diapers"],
    ["Amazon-seller", "https://www.amazon.in/s?me=A1RFVRZQXVODC6"]
  ];
  urls.forEach(function (u) {
    try {
      var res = UrlFetchApp.fetch(u[1], { muteHttpExceptions: true, followRedirects: true,
        headers: { "user-agent": UA, "accept": "text/html", "accept-language": "en-IN,en;q=0.9" } });
      var t = res.getContentText();
      var asins = [];
      var m = t.match(/\/dp\/([A-Z0-9]{10})/g) || [];
      for (var i = 0; i < m.length; i++) { var a = m[i].slice(4); if (asins.indexOf(a) < 0) asins.push(a); }
      Logger.log(u[0] + " -> code=" + res.getResponseCode() + " len=" + t.length + " ASINs=" + asins.length + " " + asins.slice(0, 8).join(","));
    } catch (e) { Logger.log(u[0] + " -> ERROR " + String(e).slice(0, 80)); }
  });
}

/* ---- schedule: DAILY auto-run ---- */
function setupSchedule() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === "trackPrices") ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("trackPrices").timeBased().everyDays(1).atHour(7).create();
}

/* ---- manual run menu ---- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("Jr.Sr. Tracker")
    .addItem("Run now", "trackPrices")
    .addItem("Setup auto-run (daily)", "setupSchedule")
    .addToUi();
}
