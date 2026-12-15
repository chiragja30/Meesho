/************************************************************************
 * Jr.Sr. (Amour Hygiene) — Meesho MULTI-LOCATION Price & Stock Tracker
 * ---------------------------------------------------------------------
 * SAB EK HI SHEET ME ("Jr Sr All Locations") — koi nayi sheet nahi.
 * Har run me chaaron location accounts ka poora catalog feed fetch
 * karta hai (Google servers Meesho tak pahunchte hain), aur:
 *   - Static block (refresh): PID, Name, Category, Variants, Link,
 *     har location ka Price + Stock(✓/OOS), Min ₹, Cheapest At,
 *     Price Across Locations (Same/Varies), MP-OOS-live-elsewhere flag.
 *   - Dated price column (har run ek nayi, newest-first): min live price,
 *     price GHATE = light green, price BADHE = light red (vs pichhla run).
 *
 * SETUP (one-time):
 *   1. Run > trackPrices  -> pehli baar Google authorization (Allow).
 *   2. Run > setupSchedule -> har 3 din auto-run trigger ban jaata hai.
 ************************************************************************/

var SPREADSHEET_ID = "1LU3fvdCEI12pCmib4IXHQdj0pvdlyjBTiL1hMoMqRsg";
var SHEET_NAME     = "Jr Sr All Locations";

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
      Utilities.sleep(1200 * (attempt + 1)); // backoff on block/rate-limit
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

/* ---- main ---- */
function trackPrices() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var data = {};   // pid -> { name, cat, nd, stores:{ STORE:{price,mrp} } }
  var order = [];

  var report = [], allOk = true;
  for (var s = 0; s < STORES.length; s++) {
    var st = STORES[s];
    var cats = fetchStoreCatalogs_(st.mask);
    report.push(st.name + "=" + cats.length);
    if (cats.length === 0) allOk = false;   // store fetch failed / blocked
    for (var c = 0; c < cats.length; c++) {
      var cat = cats[c];
      var pids = (cat.product_images || []).map(function (x) { return x.id; })
                   .filter(function (v) { return !!v; });
      if (!pids.length && cat.hero_pid) pids = [cat.hero_pid];
      for (var p = 0; p < pids.length; p++) {
        var pid = pids[p];
        if (!data[pid]) {
          data[pid] = { name: cat.name || "", cat: cat.sub_sub_category_name || "",
                        nd: cat.num_designs || pids.length, stores: {} };
          order.push(pid);
        }
        data[pid].stores[st.name] = { price: cat.min_product_price, mrp: cat.original_price };
      }
    }
  }

  Logger.log("Fetched " + report.join(" | ") + " | uniquePIDs=" + order.length);

  // SAFETY: if any store returned 0 (rate-limited/blocked) or nothing at all,
  // do NOT touch the sheet — keep last good data instead of wiping it.
  if (!allOk || order.length === 0) {
    Logger.log("ABORT: incomplete fetch (likely Meesho rate-limit). Sheet left unchanged.");
    return;
  }

  writeSheet_(ss, data, order);
}

/* ---- single sheet: static block (refresh) + dated price column (history) ---- */
function writeSheet_(ss, data, order) {
  // PID,Name,Category,Variants,Price,Link + Stk*n + "Live At" + Flag
  var STATIC = 6 + STORES.length + 2;

  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    var shs = ss.getSheets();
    if (shs.length === 1 && shs[0].getLastRow() < 1) sh = shs[0].setName(SHEET_NAME);
    else sh = ss.insertSheet(SHEET_NAME);
  }

  var hdr = ["PID", "SKU Name", "Category", "Variants", "Price ₹", "Link"];
  for (var s = 0; s < STORES.length; s++) hdr.push(STORES[s].name + " Stk");
  hdr.push("Live At", "MP OOS, live elsewhere?");

  // reset sheet if header/layout changed (or first time)
  var needReset = true;
  if (sh.getLastRow() >= 1) {
    var cur = sh.getRange(1, 1, 1, STATIC).getValues()[0];
    needReset = (cur[0] !== "PID" || cur[4] !== "Price ₹" || cur[STATIC - 1] !== "MP OOS, live elsewhere?");
  }
  if (needReset) {
    sh.clear();
    sh.getRange(1, 1, 1, STATIC).setValues([hdr])
      .setFontWeight("bold").setBackground("#263238").setFontColor("#ffffff");
    sh.setFrozenRows(1);
    sh.setFrozenColumns(2);
  }

  // existing rows -> pid order + fallback name/cat/link/price (for delisted pids)
  var lastRow = sh.getLastRow(), existOrder = [], fallback = {};
  if (lastRow >= 2) {
    var block = sh.getRange(2, 1, lastRow - 1, STATIC).getValues();
    for (var i = 0; i < block.length; i++) {
      var pp = block[i][0];
      existOrder.push(pp);
      fallback[pp] = { name: block[i][1], cat: block[i][2], link: block[i][5] };
    }
  }
  var seen = {};
  existOrder.forEach(function (p) { seen[p] = 1; });
  var fullOrder = existOrder.slice();
  order.forEach(function (p) { if (!seen[p]) { fullOrder.push(p); seen[p] = 1; } });

  // build static rows + today's price per row
  var rows = [], mins = [];
  for (var r = 0; r < fullOrder.length; r++) {
    var pid = fullOrder[r], d = data[pid], row, min = null;
    if (d) {
      var max = null, mpLive = false, liveAt = [];
      for (var s2 = 0; s2 < STORES.length; s2++) {
        var e = d.stores[STORES[s2].name];
        if (e && e.price != null) {
          liveAt.push(STORES[s2].name);
          if (STORES[s2].name === "MP") mpLive = true;
          if (min === null || e.price < min) min = e.price;
          if (max === null || e.price > max) max = e.price;
        }
      }
      var priceCell = (min === null) ? "" : (min === max ? min : (min + "–" + max)); // same -> number; rare vary -> range
      row = [pid, d.name, d.cat, d.nd, priceCell, PDP_BASE + Number(pid).toString(36)];
      for (var s2b = 0; s2b < STORES.length; s2b++) {
        row.push(d.stores[STORES[s2b].name] ? "✓" : "OOS");
      }
      row.push(liveAt.join(", "));
      row.push((!mpLive && liveAt.length > 0) ? "YES" : "");
    } else {
      var fb = fallback[pid] || { name: "", cat: "", link: "" };
      row = [pid, fb.name, fb.cat, "", "", fb.link];
      for (var s3 = 0; s3 < STORES.length; s3++) row.push("OOS");
      row.push("", "");
    }
    rows.push(row);
    mins.push(min === null ? "" : min);
  }

  var nR = rows.length;
  if (nR) sh.getRange(2, 1, nR, STATIC).setValues(rows);

  // colour static: stock cells + MP-OOS flag
  if (nR) {
    for (var s4 = 0; s4 < STORES.length; s4++) {
      var stkCol = 6 + s4 + 1;
      var rng = sh.getRange(2, stkCol, nR, 1), v = rng.getValues(), bg = [];
      for (var k = 0; k < v.length; k++) bg.push([v[k][0] === "OOS" ? "#ffebee" : "#e8f5e9"]);
      rng.setBackgrounds(bg);
    }
    var fr = sh.getRange(2, STATIC, nR, 1), fv = fr.getValues(), fb2 = [];
    for (var k2 = 0; k2 < fv.length; k2++) fb2.push([fv[k2][0] === "YES" ? "#fff176" : null]);
    fr.setBackgrounds(fb2);
  }

  // dated price column (newest-first) at STATIC+1 ; green=down, red=up vs previous
  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "Asia/Kolkata", "dd-MMM");
  sh.insertColumnBefore(STATIC + 1);
  sh.getRange(1, STATIC + 1).setValue(today)
    .setFontWeight("bold").setBackground("#1b5e20").setFontColor("#ffffff");
  if (nR) {
    sh.getRange(2, STATIC + 1, nR, 1).setValues(mins.map(function (m) { return [m]; }));
    if (sh.getLastColumn() >= STATIC + 2) {
      var prev = sh.getRange(2, STATIC + 2, nR, 1).getValues(), bg = [];
      for (var r2 = 0; r2 < nR; r2++) {
        var a = mins[r2], b = prev[r2][0], col = null;
        if (a !== "" && b !== "" && !isNaN(a) && !isNaN(b)) {
          if (a > b) col = "#ffcdd2";       // price UP -> light red
          else if (a < b) col = "#c8e6c9";  // price DOWN -> light green
        }
        bg.push([col]);
      }
      sh.getRange(2, STATIC + 1, nR, 1).setBackgrounds(bg);
    }
  }

  SpreadsheetApp.flush();
}

/* ---- FEASIBILITY TEST: can GAS fetch Flipkart/Amazon prices? ---- */
function testMarketplaces() {
  var UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0 Safari/537.36";
  var urls = [
    ["Flipkart-baby", "https://www.flipkart.com/jr-sr-advanced-leak-protection-pant-diapers-l/p/itm3025ff6dc2cd7?pid=DPRGTHKJHZWY8VQP"],
    ["Flipkart-adult", "https://www.flipkart.com/jr-sr-pull-up-pants-wetness-indicator-76-127-cm-30-50-pack-6-adult-diapers-l/p/itmfba608fa0bb73?pid=DPRGTSEUMFY7DMF8"],
    ["Amazon-store", "https://www.amazon.in/stores/page/C57B1433-D575-4913-826A-A6846B8FF7BB"],
    ["Amazon-product", "https://www.amazon.in/dp/B0CJNRTQH3"]
  ];
  urls.forEach(function (u) {
    try {
      var res = UrlFetchApp.fetch(u[1], { muteHttpExceptions: true, followRedirects: true,
        headers: { "user-agent": UA, "accept": "text/html,application/xhtml+xml", "accept-language": "en-IN,en;q=0.9" } });
      var code = res.getResponseCode();
      var t = res.getContentText();
      var hasFsp = /"fsp"\s*:\s*\d+/.test(t);
      var hasPriceWhole = /priceToPay|a-price-whole|"finalPrice"/.test(t);
      var hasRupee = /₹|&#8377;|\\u20b9/.test(t);
      var blocked = /captcha|automated access|To discuss automated|Enter the characters you see|unusual traffic|Robot Check/i.test(t);
      Logger.log(u[0] + " -> code=" + code + " len=" + t.length +
        " fsp=" + hasFsp + " priceTag=" + hasPriceWhole + " rupee=" + hasRupee + " BLOCKED=" + blocked);
    } catch (e) {
      Logger.log(u[0] + " -> ERROR " + String(e).slice(0, 80));
    }
  });
}

/* ---- schedule: har 3 din auto-run ---- */
function setupSchedule() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === "trackPrices") ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("trackPrices").timeBased().everyDays(3).atHour(8).create();
}

/* ---- manual run menu ---- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("Jr.Sr. Tracker")
    .addItem("Run now (all locations)", "trackPrices")
    .addItem("Setup auto-run (every 3 days)", "setupSchedule")
    .addToUi();
}
