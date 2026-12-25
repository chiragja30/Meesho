/************************************************************************
 * Jr.Sr. (Amour Hygiene) — Multi-Marketplace PRICE Tracker
 * ---------------------------------------------------------------------
 * One spreadsheet, alag-alag sheets per marketplace. Har run me price
 * fetch hoti hai (Google servers), aur har sheet me ek nayi DATED price
 * column aage (newest-first) insert hoti hai:
 *     price GHATE = light green, price BADHE = light red (vs pichhla run).
 *
 * MEESHO sheet:   PID | SKU Name | Link | <dated prices...>
 *   (price sabhi locations pe same hai, isliye ek hi price.)
 * FLIPKART sheet: PID | SKU Name | Link | <dated prices...>
 *   (nayi row: Link column me Flipkart product link paste karo; PID/naam
 *    script khud bhar dega. Out of stock = "OOS".)
 * AMAZON sheet:   ASIN | SKU Name | Link | <dated prices...>
 *   (Link column me amazon.in product link ya ASIN paste karo.)
 *
 * Daily: trackPrices (Meesho + Flipkart) 7 AM; trackAmazon 8 AM, 12, 4 PM, 8 PM (sirf khaali rows).
 * Har sheet ka apna guard: fetch khaali aaye to woh sheet untouched.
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
function trackMeesho() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var data = {}, order = [], report = [], allOk = true;

  // Step 1: feed se catalog -> member PIDs + naam (price yahan NAHI, wo catalog-min hoti hai)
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
      }
    }
  }

  Logger.log("Meesho feed " + report.join(" | ") + " | uniquePIDs=" + order.length);
  if (!allOk || order.length === 0) {
    throw new Error("Meesho feed incomplete (block/rate-limit). Sheet unchanged.");
  }

  // Step 2: har LISTING ka apna price + asli product name uske /s/p page se
  var info = fetchMeeshoPrices_(order), got = 0;
  for (var i = 0; i < order.length; i++) {
    var pid = order[i], res = info[pid] || {};
    data[pid].price = (res.price === undefined) ? null : res.price;
    if (res.name) data[pid].name = res.name;          // catalog name ki jagah asli product name
    data[pid].master = deriveMaster_(data[pid].name); // Master SKU: type+size+counts
    if (typeof res.price === "number") got++;
  }
  Logger.log("Meesho per-listing priced OK=" + got + "/" + order.length);

  // SAFETY: bahut saare /s/p fail (block) -> sheet mat chhedo, purana data safe.
  if (got < order.length * 0.5) {
    throw new Error("Meesho /s/p mostly failed (block). Sheet unchanged.");
  }

  writePriceSheet_(ss, MEESHO_SHEET, data, order, 4, function (d, pid) {
    return [pid, d.name, d.master || "", PDP_BASE + Number(pid).toString(36)]; // PID, Product Name, Master SKU, Link
  }, ["PID", "Product Name", "Master SKU", "Link"], "Jr Sr All Locations");
}

/* ---- har member PID ka apna price + product name /s/p page se (fetchAll batches) ---- */
function fetchMeeshoPrices_(pids) {
  var out = {}, CHUNK = 50;
  for (var i = 0; i < pids.length; i += CHUNK) {
    var slice = pids.slice(i, i + CHUNK);
    var reqs = slice.map(function (pid) {
      return { url: PDP_BASE + Number(pid).toString(36), muteHttpExceptions: true,
               headers: { "user-agent": BROWSER_UA } };
    });
    var resps = null;
    try { resps = UrlFetchApp.fetchAll(reqs); } catch (e) { resps = null; }
    for (var j = 0; j < slice.length; j++) {
      var pid = slice[j], price = null, nm = "";
      try {
        if (resps && resps[j] && resps[j].getResponseCode() === 200) {
          var t = resps[j].getContentText();
          var ins = t.match(/"in_stock":(true|false)/);
          var m = t.match(/"min_product_price":(\d+)/);
          if (ins && ins[1] === "false") price = "OOS";
          else if (m) price = Number(m[1]);
          // product name: "name" ya "product_name" field; sabse POORA (longest) jr-product name lo
          // (chhota "name" me size hota hai, poora "product_name" me "Pack of N"/"Counts" bhi)
          var cands = t.match(/"(?:product_name|name)":"((?:[^"\\]|\\.){5,200})"/g) || [];
          for (var q = 0; q < cands.length; q++) {
            var c = cands[q].replace(/^"[a-z_]+":"/, "").replace(/"$/, "")
                      .replace(/\\u0026/g, "&").replace(/\\"/g, '"').replace(/\\\//g, "/").replace(/\s+/g, " ").trim();
            if (!/jr\.?\s*sr/i.test(c) || !/(diaper|pant|wipe)/i.test(c)) continue;
            if (c.length > nm.length) nm = c; // fullest product name
          }
        }
      } catch (e2) {}
      out[pid] = { price: price, name: nm };
    }
    Utilities.sleep(400); // Meesho ko breathing room
  }
  return out;
}

/* ---- product name se Master SKU derive karo: type + size + counts ---- */
function deriveMaster_(name) {
  var n = String(name || "");
  if (!n) return "";
  var low = n.toLowerCase();
  if (/wipe/.test(low)) {
    var nums = (n.match(/\d+/g) || []).map(Number);
    return nums.length ? ("Wipes " + Math.max.apply(null, nums)) : "Wipes";
  }
  var type = /adult/.test(low) ? "Adult Diaper" : "Baby Diaper";
  var size = "";
  if (/xxxl/.test(low)) size = "XXXL";
  else if (/xxl/.test(low)) size = "XXL";
  else if (/extra\s*large/.test(low)) size = "XL";
  else if (/new\s*born/.test(low)) size = "NB";
  else if (/\bmedium\b/.test(low)) size = "M";
  else if (/\blarge\b/.test(low)) size = "L";
  else if (/\bsmall\b/.test(low)) size = "S";
  else { var sm = n.match(/\|\s*(XXXL|XXL|XL|NB|M|L|S)\s*\|/i); if (sm) size = sm[1].toUpperCase(); }
  var cm = n.match(/(\d+)\s*Counts?/i);
  var cnt = cm ? cm[1] : ((n.match(/Pack of\s*(\d+)/i) || [])[1] || ""); // Counts, warna "Pack of N"
  if (size && cnt) return type + " " + size + cnt;
  if (size) return type + " " + size;
  return type;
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

  // dated price column at staticCols+1 (newest-first).
  var tz = Session.getScriptTimeZone() || "Asia/Kolkata";
  var today = Utilities.formatDate(new Date(), tz, "dd-MMM");
  // displayValue date ho ya text, dono me "22-Dec" hi dikhega -> robust compare
  function colHdr_(col) { return String(sh.getRange(1, col).getDisplayValue()).trim(); }
  // leading khaali-header dated columns hatao (purane @-format glitch ki safai)
  while (sh.getLastColumn() >= staticCols + 1 && colHdr_(staticCols + 1) === "") sh.deleteColumn(staticCols + 1);
  // aaj ki duplicate columns ek me collapse karo
  while (sh.getLastColumn() >= staticCols + 2 && colHdr_(staticCols + 1) === today && colHdr_(staticCols + 2) === today) sh.deleteColumn(staticCols + 1);
  // aaj ki column pehle se hai (retry/dusra run)? to usi ko update karo, nayi mat banao
  var haveToday = (sh.getLastColumn() >= staticCols + 1) && (colHdr_(staticCols + 1) === today);
  if (!haveToday) sh.insertColumnBefore(staticCols + 1);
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

/* ---- INSPECT: Amazon product page price + variation ASIN structure ---- */
function testMarketplaces() {
  var UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0 Safari/537.36";
  var res = UrlFetchApp.fetch("https://www.amazon.in/dp/B0CJNRTQH3", { muteHttpExceptions: true,
    headers: { "user-agent": UA, "accept": "text/html", "accept-language": "en-IN,en;q=0.9" } });
  var t = res.getContentText();
  function g(re){var m=t.match(re);return m?(m[1]||m[0]).slice(0,60):null;}
  Logger.log("code=" + res.getResponseCode() + " len=" + t.length);
  Logger.log("title=" + g(/<title>([^<]{5,70})/));
  Logger.log("priceToPay=" + g(/"priceToPay"[\s\S]{0,120}?"value":\s*([\d.]+)/));
  Logger.log("a-price-whole=" + g(/a-price-whole">([\d,]+)/));
  Logger.log("displayPrice=" + g(/"displayPrice":"[^0-9]*([\d,]+)/));
  Logger.log("hasTwister=" + /twister|dimensionValuesDisplayData|asinVariationValues/.test(t));
  var dv = t.match(/"dimensionValuesDisplayData"\s*:\s*\{([\s\S]{0,2000}?)\}/);
  var asins = dv ? (dv[1].match(/"([A-Z0-9]{10})"\s*:/g) || []).map(function(x){return x.replace(/[":\s]/g,"");}) : [];
  Logger.log("variationASINs(" + asins.length + ")=" + asins.slice(0, 12).join(","));
}

/* =====================================================================
 * DAILY ENTRY POINTS (Google ka 6-min limit dekhte hue do triggers):
 *   trackPrices  -> Meesho + Flipkart   (roz ~7 AM)
 *   trackAmazon  -> Amazon (47+ ASINs)  (roz 8/12/16/20 baje, khaali rows)
 * Har sheet alag try/catch me, taaki ek fail ho to baaki chalti rahein.
 * ===================================================================== */
var RETRY_GAP_HOURS = 3;   // fail hone par itne ghante baad retry
var RETRY_MAX       = 4;   // max itni baar (uske baad agle daily run tak wait)

function trackPrices() {
  var ok = true;
  var jobs = [["Meesho", trackMeesho], ["Flipkart", trackFlipkart], ["Plan", updateCompetitorAndPlan]];
  for (var j = 0; j < jobs.length; j++) {
    try { jobs[j][1](); }
    catch (e) { ok = false; Logger.log(jobs[j][0] + " FAILED: " + String(e).slice(0, 200)); }
  }

  var props = PropertiesService.getScriptProperties();
  if (ok) {
    props.deleteProperty("retryCount");
    deleteRetryTriggers_();
    Logger.log("trackPrices: sab OK.");
    return;
  }
  // kuch fail hua (block) -> thodi der baad khud retry
  var n = Number(props.getProperty("retryCount") || 0);
  deleteRetryTriggers_();
  if (n < RETRY_MAX) {
    props.setProperty("retryCount", String(n + 1));
    ScriptApp.newTrigger("retryTrackPrices").timeBased().after(RETRY_GAP_HOURS * 3600 * 1000).create();
    Logger.log("trackPrices: fetch fail -> retry #" + (n + 1) + " ~" + RETRY_GAP_HOURS + "h me.");
  } else {
    props.deleteProperty("retryCount");
    Logger.log("trackPrices: fetch fail -> max retries, agle daily run tak wait.");
  }
}

// retry trigger yahan aata hai: fired trigger hatao, phir dobara chalao
function retryTrackPrices() {
  deleteRetryTriggers_();
  trackPrices();
}

function deleteRetryTriggers_() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === "retryTrackPrices") ScriptApp.deleteTrigger(t);
  });
}

var FLIPKART_SHEET = "Flipkart";
var AMAZON_SHEET   = "Amazon";
var MP_DATA_ROW    = 3;      // row 1 = header, row 2 = "kaise add karein" note
var MP_GAP_MS      = 2500;   // har request ke beech gap (block se bachne ke liye)
var MP_BUDGET_MS   = 5 * 60 * 1000; // 5 min ke baad naye fetch band (6-min limit se pehle likh do)
var BROWSER_UA     = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0 Safari/537.36";

// Pehli baar Flipkart sheet in 24 variants se banegi (15-Dec-2026 list).
var FLIPKART_SEED = [
  ["DPRHM8WQYRPSG6CZ", "Jr.Sr. Baby Pant New Born - 40 pcs", "https://www.flipkart.com/jr-sr-baby-diaper-pants-advanced-leak-protection-soft-comfortable-pant-diapers-new-born/p/itm7713852cc2b63?pid=DPRHM8WQYRPSG6CZ"],
  ["DPRHP2URFPEG4QKD", "Jr.Sr. Baby Pant S - 38 pcs", "https://www.flipkart.com/jr-sr-baby-diaper-pants-advanced-leak-protection-soft-comfortable-pack-1-pant-diapers-s/p/itma51a625dea89a?pid=DPRHP2URFPEG4QKD"],
  ["DPRHFPTHMYFKDUJS", "Jr.Sr. Baby Pant S - 40 pcs", "https://www.flipkart.com/jr-sr-baby-diaper-pants-advanced-leak-protection-soft-comfortable-pack-1-pant-diapers-s/p/itm8dfb68b6f99f6?pid=DPRHFPTHMYFKDUJS"],
  ["DPRGTHKKSFP2J7AR", "Jr.Sr. Baby Pant S - 76 pcs", "https://www.flipkart.com/jr-sr-advanced-leak-protection-pant-diapers-s/p/itma80bb497a46b5?pid=DPRGTHKKSFP2J7AR"],
  ["DPRGTHMXRHGV7NWM", "Jr.Sr. Baby Pant S - 152 pcs", "https://www.flipkart.com/jr-sr-baby-diaper-pants-advanced-leak-protection-soft-comfortable-pant-diapers-s/p/itma87b729584be3?pid=DPRGTHMXRHGV7NWM"],
  ["DPRHFPZJTXHCCRZK", "Jr.Sr. Baby Pant M - 36 pcs", "https://www.flipkart.com/jr-sr-baby-diaper-pants-advanced-leak-protection-soft-comfortable-pack-1-pant-diapers-m/p/itmf751ae4767cd4?pid=DPRHFPZJTXHCCRZK"],
  ["DPRGTHKJRZXYT5QT", "Jr.Sr. Baby Pant M - 70 pcs", "https://www.flipkart.com/jr-sr-advanced-leak-protection-pant-diapers-m/p/itm1c0d9a9279ccc?pid=DPRGTHKJRZXYT5QT"],
  ["DPRGTHKKN23MZQZN", "Jr.Sr. Baby Pant M - 140 pcs", "https://www.flipkart.com/jr-sr-baby-diaper-pants-advanced-leak-protection-soft-comfortable-pant-diapers-m/p/itm7eb694f390ca4?pid=DPRGTHKKN23MZQZN"],
  ["DPRHP2URG6ZBZXNT", "Jr.Sr. Baby Pant L - 28 pcs", "https://www.flipkart.com/jr-sr-baby-diaper-pants-advanced-leak-protection-soft-comfortable-pack-1-pant-diapers-l/p/itmea66acf800090?pid=DPRHP2URG6ZBZXNT"],
  ["DPRHMJSH7UTR3TYE", "Jr.Sr. Baby Pant L - 32 pcs (Super Soft & Breathable)", "https://www.flipkart.com/jr-sr-baby-diaper-pants-super-soft-breathable-comfort-upto-12-hrs-protection-pant-diapers-l/p/itm8f39cf62dbb19?pid=DPRHMJSH7UTR3TYE"],
  ["DPRGTHKJHZWY8VQP", "Jr.Sr. Baby Pant L - 60 pcs", "https://www.flipkart.com/jr-sr-advanced-leak-protection-pant-diapers-l/p/itm3025ff6dc2cd7?pid=DPRGTHKJHZWY8VQP"],
  ["DPRGTHKJFWYUXZY3", "Jr.Sr. Baby Pant L - 120 pcs", "https://www.flipkart.com/jr-sr-baby-diaper-pants-advanced-leak-protection-soft-comfortable-pant-diapers-l/p/itm0629cf2de043d?pid=DPRGTHKJFWYUXZY3"],
  ["DPRHP2URHHBKM9JY", "Jr.Sr. Baby Pant XL - 22 pcs", "https://www.flipkart.com/jr-sr-baby-diaper-pants-advanced-leak-protection-soft-comfortable-pack-1-pant-diapers-xl/p/itme84d26569c1e4?pid=DPRHP2URHHBKM9JY"],
  ["DPRGTHKHGHQDAXZD", "Jr.Sr. Baby Pant XL - 52 pcs", "https://www.flipkart.com/jr-sr-advanced-leak-protection-pant-diapers-xl/p/itm8f0957aee9a1d?pid=DPRGTHKHGHQDAXZD"],
  ["DPRGTHKJZGNMZEH2", "Jr.Sr. Baby Pant XL - 104 pcs", "https://www.flipkart.com/jr-sr-baby-diaper-pants-advanced-leak-protection-soft-comfortable-pack-2-pant-diapers-xl/p/itm41e15174b12cd?pid=DPRGTHKJZGNMZEH2"],
  ["DPRHP2UR6BBENZFU", "Jr.Sr. Baby Pant XXL - 17 pcs", "https://www.flipkart.com/jr-sr-baby-diaper-pants-advanced-leak-protection-soft-comfortable-pack-1-pant-diapers-xxl/p/itm9caffa5ca2b12?pid=DPRHP2UR6BBENZFU"],
  ["DPRGYRYHCW7D8PJ4", "Jr.Sr. Baby Pant XXL - 42 pcs", "https://www.flipkart.com/jr-sr-advanced-leak-protection-pant-diapers-xxl/p/itm017e75900897c?pid=DPRGYRYHCW7D8PJ4"],
  ["DPRGYRYHH2CKH7GP", "Jr.Sr. Baby Pant XXL - 84 pcs", "https://www.flipkart.com/jr-sr-baby-diaper-pants-advanced-leak-protection-soft-comfortable-pant-diapers-xxl/p/itm145e5550fb969?pid=DPRGYRYHH2CKH7GP"],
  ["DPRGTSEFFHWJ4KNZ", "Jr.Sr. Adult Pant M - 10 pcs", "https://www.flipkart.com/jr-sr-pull-up-pants-wetness-indicator-61-102-cm-24-40-pack-1-adult-diapers-m/p/itm3b0e71b0fea74?pid=DPRGTSEFFHWJ4KNZ"],
  ["DPRGTSFA3ZSTPGFH", "Jr.Sr. Adult Pant M - 20 pcs", "https://www.flipkart.com/jr-sr-pull-up-pants-wetness-indicator-61-102-cm-24-40-pack-2-adult-diapers-m/p/itmbbcbe4289970d?pid=DPRGTSFA3ZSTPGFH"],
  ["DPRGTSEB55ZKMA68", "Jr.Sr. Adult Pant L - 20 pcs", "https://www.flipkart.com/jr-sr-pull-up-pants-wetness-indicator-76-127-cm-30-50-pack-2-adult-diapers-l/p/itm507266a9def27?pid=DPRGTSEB55ZKMA68"],
  ["DPRGTSEUMFY7DMF8", "Jr.Sr. Adult Pant L - 60 pcs", "https://www.flipkart.com/jr-sr-pull-up-pants-wetness-indicator-76-127-cm-30-50-pack-6-adult-diapers-l/p/itmfba608fa0bb73?pid=DPRGTSEUMFY7DMF8"],
  ["DPRGTSDWTYBGXNAT", "Jr.Sr. Adult Pant XL - 10 pcs", "https://www.flipkart.com/jr-sr-pull-up-pants-wetness-indicator-86-150-cm-34-59-pack-1-adult-diapers-xl/p/itm044de4b6c351d?pid=DPRGTSDWTYBGXNAT"],
  ["DPRGTSE7QWV8ZYFR", "Jr.Sr. Adult Pant XL - 20 pcs", "https://www.flipkart.com/jr-sr-pull-up-pants-wetness-indicator-86-150-cm-34-59-pack-2-adult-diapers-xl/p/itm1f53eb0bc426a?pid=DPRGTSE7QWV8ZYFR"]
];

// Pehli baar Amazon sheet in 47 ASINs se banegi (Chirag ki list, 15-Dec-2026).
var AMAZON_SEED_ASINS = [
  "B0GM15C8ZJ",
  "B0GM114RXG",
  "B0D4YVWFN1",
  "B0G5P8QRD5",
  "B0CJNRTQH3",
  "B0GLZTZMVM",
  "B0GM1BKTZ7",
  "B0CX5KDR9B",
  "B0D4YT3BN8",
  "B0G5PLNYR5",
  "B0CJNSKB3G",
  "B0GM15HBN7",
  "B0CJVDBNRH",
  "B0CX5LDTT6",
  "B0D4YVR9GF",
  "B0G5P4Y4CC",
  "B0CJNRPD6B",
  "B0F4RB76HP",
  "B0GM11561M",
  "B0CJVD5DMB",
  "B0CX5JZ8KD",
  "B0D4R7494Q",
  "B0G5PTKWQS",
  "B0CJNPSBDM",
  "B0D5446LLB",
  "B0CX8MX5VQ",
  "B0CVN91TR9",
  "B0CVN8L11L",
  "B0FR958R6K",
  "B0FR94BRZV",
  "B0FR8VR62J",
  "B0FR92WMG2",
  "B0FR94NSC1",
  "B0CKBRPPMP",
  "B0CKBR3CHQ",
  "B0H1H8KWPP",
  "B0H1H9L8M4",
  "B0H1HCRZHF",
  "B0H1H61D34",
  "B0F54312G2",
  "B0F544LZJK",
  "B0F541WJGT",
  "B0F5453NCW",
  "B0F543QMCF",
  "B0F547L1GK",
  "B0F544TRW7",
  "B0F543649T"
];

/* ---------------- shared helpers (Flipkart + Amazon) ---------------- */

function fetchHtml_(url, opts) {
  opts = opts || {};
  var tries = opts.tries || 3;
  for (var a = 0; a < tries; a++) {
    try {
      var res = UrlFetchApp.fetch(url, {
        muteHttpExceptions: true, followRedirects: true,
        headers: { "user-agent": BROWSER_UA, "accept": "text/html,application/xhtml+xml",
                   "accept-language": "en-IN,en;q=0.9" }
      });
      var code = res.getResponseCode(), t = res.getContentText();
      if (code === 200 && t.length > 3000) return { code: code, html: t };
      Logger.log("  fetch " + code + " len=" + t.length + " try " + (a + 1));
    } catch (e) { Logger.log("  fetch error try " + (a + 1) + ": " + String(e).slice(0, 80)); }
    Utilities.sleep(4000 * (a + 1));
  }
  return null;
}

function decodeHtml_(s) {
  return String(s || "").replace(/&amp;/g, "&").replace(/&quot;/g, '"').replace(/&#39;|&#x27;/g, "'")
    .replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&nbsp;/g, " ").replace(/\s+/g, " ").trim();
}

function toNum_(s) {
  var n = Number(String(s).replace(/[,\s₹]/g, ""));
  return isNaN(n) || n <= 0 ? null : n;
}

// all JSON-LD blocks of a page, flattened (arrays + @graph)
function jsonLd_(html) {
  var out = [], re = /<script[^>]*application\/ld\+json[^>]*>([\s\S]*?)<\/script>/gi, m;
  while ((m = re.exec(html)) !== null) {
    try {
      var j = JSON.parse(m[1]);
      var stack = [j];
      while (stack.length) {
        var x = stack.pop();
        if (Array.isArray(x)) { x.forEach(function (y) { stack.push(y); }); continue; }
        if (x && typeof x === "object") { out.push(x); if (x["@graph"]) stack.push(x["@graph"]); }
      }
    } catch (e) {}
  }
  return out;
}

/* Sheet banao / kholo: header + note row. Existing sheet ko haath nahi lagata. */
function ensureMarketSheet_(ss, name, headers, note, seed) {
  var sh = ss.getSheetByName(name);
  if (sh) return sh;
  sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, 3).setValues([headers])
    .setFontWeight("bold").setBackground("#263238").setFontColor("#ffffff");
  sh.getRange(2, 1, 1, 3).merge().setValue(note)
    .setFontStyle("italic").setFontColor("#455a64").setBackground("#fff8e1").setWrap(true);
  sh.setFrozenRows(2);
  sh.setFrozenColumns(3);
  sh.setColumnWidth(1, 150); sh.setColumnWidth(2, 320); sh.setColumnWidth(3, 260);
  if (seed && seed.length) sh.getRange(MP_DATA_ROW, 1, seed.length, 3).setValues(seed);
  SpreadsheetApp.flush();
  return sh;
}

/* Rows padho (row 3 se), har row ke liye fetchFn chalao, phir dated column likho.
 * fetchFn(row) -> {key, name, link, price}  ; price = number | "OOS" | null(fail)
 * Guard: ek bhi row ka result na aaye (sab fail) to sheet untouched. */
function runMarketSheet_(sh, label, fetchFn, opts) {
  opts = opts || {};
  var last = sh.getLastRow();
  if (last < MP_DATA_ROW) { Logger.log(label + ": koi row nahi, skip."); return; }
  var n = last - MP_DATA_ROW + 1;
  var vals = sh.getRange(MP_DATA_ROW, 1, n, 3).getValues();
  var results = [], ok = 0, tried = 0, oos = 0, t0 = Date.now(), outOfTime = false;
  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "Asia/Kolkata", "dd-MMM");
  var head = sh.getLastColumn() >= 4 ? String(sh.getRange(1, 4).getDisplayValue()) : "";
  // fillGaps: aaj ka column pehle se hai to sirf khaali rows fetch karo, bhare hue rehne do
  var existing = (opts.fillGaps && head === today) ? sh.getRange(MP_DATA_ROW, 4, n, 1).getValues() : null;
  var startFails = 0;

  for (var i = 0; i < n; i++) {
    var row = { key: String(vals[i][0] || "").trim(), name: String(vals[i][1] || "").trim(),
                link: String(vals[i][2] || "").trim() };
    if (!row.key && !row.link) { results.push(null); continue; }   // khaali row: skip
    if (existing && existing[i][0] !== "" && existing[i][0] !== null) {  // aaj pehle hi mil gaya
      results.push({ key: row.key, name: row.name, link: row.link, price: existing[i][0], keep: true });
      continue;
    }
    if (opts.stopAfterFails && ok === 0 && startFails >= opts.stopAfterFails) {  // shuru me hi block: aage try mat karo
      results.push({ key: row.key, name: row.name, link: row.link, price: null });
      continue;
    }
    if (Date.now() - t0 > MP_BUDGET_MS) {           // time khatam: baaki rows blank, data safe
      if (!outOfTime) Logger.log(label + ": time budget khatam, baaki rows skip.");
      outOfTime = true;
      results.push({ key: row.key, name: row.name, link: row.link, price: null });
      continue;
    }
    if (tried > 0) Utilities.sleep(MP_GAP_MS);
    tried++;
    var r = null;
    try { r = fetchFn(row); } catch (e) { Logger.log("  row " + (MP_DATA_ROW + i) + " error " + String(e).slice(0, 80)); }
    if (r && r.price != null) { ok++; if (r.price === "OOS") oos++; } else startFails++;
    results.push(r || { key: row.key, name: row.name, link: row.link, price: null });
    Logger.log("  " + label + " r" + (MP_DATA_ROW + i) + " " + (r ? r.key : row.key) + " -> " + (r ? r.price : "FAIL"));
  }

  Logger.log(label + " fetched: rows=" + tried + " ok=" + ok + " oos=" + oos + " failed=" + (tried - ok));
  if (tried === 0) return;
  if (startFails >= (opts.stopAfterFails || 1e9) && ok === 0) Logger.log(label + ": shuru ke " + startFails + " fail, baaki is run me skip.");
  if (ok === 0) { Logger.log("ABORT: " + label + " fetch khaali (block?). Sheet unchanged."); return; }

  // static columns: PID/ASIN, naam, clean link bharo (sirf jahan mila)
  var stat = vals.map(function (v, i) {
    var r = results[i];
    if (!r) return v;
    return [r.key || v[0], v[1] || r.name || "", r.link || v[2]];
  });
  sh.getRange(MP_DATA_ROW, 1, n, 3).setValues(stat);

  // dated price column at D (newest first). Same din dobara chale to D overwrite.
  if (head !== today) sh.insertColumnBefore(4);
  sh.getRange(1, 4).setNumberFormat("@").setValue(today)
    .setFontWeight("bold").setBackground("#1b5e20").setFontColor("#ffffff");
  sh.getRange(2, 4).setValue("").setBackground(null);

  var prices = results.map(function (r) { return [r && r.price != null ? r.price : ""]; });
  sh.getRange(MP_DATA_ROW, 4, n, 1).setValues(prices).setFontWeight("normal").setFontColor(null);

  var prev = sh.getLastColumn() >= 5 ? sh.getRange(MP_DATA_ROW, 5, n, 1).getValues() : null;
  var bg = [], fc = [];
  for (var k = 0; k < n; k++) {
    var a = prices[k][0], b = prev ? prev[k][0] : "", col = null;
    if (typeof a === "number" && typeof b === "number") {
      if (a > b) col = "#ffcdd2";        // price UP   -> light red
      else if (a < b) col = "#c8e6c9";   // price DOWN -> light green
    }
    bg.push([col]);
    fc.push([a === "OOS" ? "#b71c1c" : null]);
  }
  sh.getRange(MP_DATA_ROW, 4, n, 1).setBackgrounds(bg).setFontColors(fc);
  SpreadsheetApp.flush();
}

/* ============================ FLIPKART ============================ */

function trackFlipkart() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sh = ensureMarketSheet_(ss, FLIPKART_SHEET, ["PID", "SKU Name", "Link"],
    "Naya product add karna ho: neeche khaali row me sirf Link column (C) me Flipkart product link paste karo. PID aur naam script khud bhar dega. OOS = out of stock.",
    FLIPKART_SEED);
  runMarketSheet_(sh, "Flipkart", fetchFlipkartRow_);
}

function fkPid_(link) {
  var m = String(link).match(/[?&]pid=([A-Z0-9]{10,20})/i);
  return m ? m[1].toUpperCase() : "";
}

function fkCleanLink_(link, pid) {
  var m = String(link).match(/^(https?:\/\/(?:www\.|dl\.)?flipkart\.com\/[^?#]+)/i);
  if (m && pid) return m[1].replace("//dl.", "//www.") + "?pid=" + pid;
  if (pid) return "https://www.flipkart.com/product/p/itm?pid=" + pid;
  return link;
}

function fetchFlipkartRow_(row) {
  var pid = fkPid_(row.link) || row.key.toUpperCase();
  if (!pid) return null;
  var link = fkCleanLink_(row.link, pid);
  var got = fetchHtml_(link);
  if (!got) return { key: pid, name: row.name, link: link, price: null };
  var p = parseFlipkart_(got.html, pid);
  return { key: pid, name: p.name, link: link, price: p.oos ? "OOS" : p.price };
}

function parseFlipkart_(html, pid) {
  var out = { price: null, oos: false, name: "", via: "" };
  // 1) JSON-LD Product (sirf main product ka hota hai)
  var ld = jsonLd_(html);
  for (var i = 0; i < ld.length; i++) {
    var t = ld[i]["@type"];
    if (t === "Product" || (Array.isArray(t) && t.indexOf("Product") >= 0)) {
      out.name = out.name || decodeHtml_(ld[i].name);
      var of = ld[i].offers; if (Array.isArray(of)) of = of[0];
      if (of) {
        var pr = toNum_(of.price || of.lowPrice);
        if (pr && out.price == null) { out.price = pr; out.via = "ld"; }
        if (/OutOfStock|SoldOut|Discontinued/i.test(String(of.availability || ""))) out.oos = true;
      }
    }
  }
  // 2) page state JSON (finalPrice / fsp) — fallback
  if (out.price == null) {
    var m = html.match(/"finalPrice"\s*:\s*\{[^{}]*?"value"\s*:\s*(\d+(?:\.\d+)?)/) ||
            html.match(/"fsp"\s*:\s*(\d+(?:\.\d+)?)/);
    if (m) { out.price = toNum_(m[1]); out.via = "state"; }
  }
  // 3) stock text (main product block)
  if (!out.oos && /(Currently Unavailable|Sold Out|This item is currently out of stock)/i.test(html)) out.oos = true;
  if (!out.name) {
    var tm = html.match(/<h1[^>]*>([\s\S]*?)<\/h1>/i) || html.match(/<title>([\s\S]*?)<\/title>/i);
    if (tm) out.name = decodeHtml_(tm[1].replace(/<[^>]+>/g, "")).replace(/\s*(Price in India|- Buy|\| Flipkart)[\s\S]*$/i, "");
  }
  return out;
}

/* ============================= AMAZON ============================= */

function trackAmazon() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sh = ensureMarketSheet_(ss, AMAZON_SHEET, ["ASIN", "SKU Name", "Link"],
    "Kaise add karein: neeche khaali row me ASIN (column A) ya amazon.in product link (column C) paste karo, ek row me ek product. Link, naam aur price script khud bharega. Khaali rows skip hoti hain. OOS = out of stock.",
    AMAZON_SEED_ASINS.map(function (a) { return [a, "", "https://www.amazon.in/dp/" + a]; }));
  runMarketSheet_(sh, "Amazon", fetchAmazonRow_, { fillGaps: true, stopAfterFails: 3 });
}

function amzAsin_(s) {
  s = String(s || "").trim();
  if (/^[A-Z0-9]{10}$/i.test(s)) return s.toUpperCase();
  var m = s.match(/\/(?:dp|gp\/product|gp\/aw\/d|product|d)\/([A-Z0-9]{10})(?:[/?#]|$)/i) ||
          s.match(/[?&]asin=([A-Z0-9]{10})/i);
  return m ? m[1].toUpperCase() : "";
}

// amzn.in / amzn.to short link -> asli link (redirect header se)
function amzResolveShort_(link) {
  if (!/^https?:\/\/(amzn\.(in|to|eu)|a\.co)\//i.test(link)) return link;
  for (var hop = 0; hop < 4; hop++) {
    try {
      var res = UrlFetchApp.fetch(link, { followRedirects: false, muteHttpExceptions: true,
        headers: { "user-agent": BROWSER_UA } });
      var loc = res.getHeaders()["Location"] || res.getHeaders()["location"];
      if (!loc) return link;
      link = loc;
      if (amzAsin_(link)) return link;
    } catch (e) { return link; }
  }
  return link;
}

function fetchAmazonRow_(row) {
  var src = row.link || row.key;
  var asin = amzAsin_(src) || amzAsin_(amzResolveShort_(src)) || amzAsin_(row.key);
  if (!asin) { Logger.log("  Amazon: ASIN nahi mila -> " + String(src).slice(0, 60)); return null; }
  var link = "https://www.amazon.in/dp/" + asin;
  var got = fetchHtml_(link);
  if (!got) return { key: asin, name: row.name, link: link, price: null };
  var p = parseAmazon_(got.html);
  if (p.captcha) { Logger.log("  Amazon captcha page for " + asin); return { key: asin, name: row.name, link: link, price: null }; }
  return { key: asin, name: p.name, link: link, price: p.oos ? "OOS" : p.price };
}

function parseAmazon_(html) {
  var out = { price: null, oos: false, name: "", captcha: false };
  // asli captcha page chhota hota hai (~5-10 KB); product page MBs ka
  if (html.length < 60000 && /validateCaptcha|Type the characters you see|api-services-support@amazon/i.test(html)) { out.captcha = true; return out; }
  var t = html.match(/id="productTitle"[^>]*>([\s\S]*?)<\/span>/i);
  if (t) out.name = decodeHtml_(t[1]);
  // main buy-box price: corePrice block ke andar pehla a-price-whole
  var anchors = ["corePriceDisplay_desktop_feature_div", "corePrice_feature_div", "corePrice_desktop", "apex_desktop"];
  for (var i = 0; i < anchors.length && out.price == null; i++) {
    var at = html.indexOf('id="' + anchors[i] + '"');
    if (at < 0) continue;
    var seg = html.substr(at, 15000);
    var m = seg.match(/class="a-price-whole">([\d,]+)/) || seg.match(/class="a-offscreen">\s*₹\s*([\d,]+(?:\.\d+)?)/);
    if (m) out.price = toNum_(m[1]);
  }
  if (out.price == null) {
    var m2 = html.match(/"priceAmount"\s*:\s*(\d+(?:\.\d+)?)/);
    if (m2) out.price = toNum_(m2[1]);
  }
  var av = html.indexOf('id="availability"');
  var avSeg = av >= 0 ? html.substr(av, 1500) : "";
  if (/Currently unavailable|out of stock/i.test(avSeg) || html.indexOf('id="outOfStock"') >= 0) out.oos = true;
  return out;
}

/* ---- PARSE TEST (sheet ko nahi chhedta): pehle 3 Amazon ASINs ---- */
function testAmazonParse() {
  AMAZON_SEED_ASINS.slice(0, 3).forEach(function (a, k) {
    if (k) Utilities.sleep(MP_GAP_MS);
    var url = "https://www.amazon.in/dp/" + a;
    var res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true,
      headers: { "user-agent": BROWSER_UA, "accept": "text/html,application/xhtml+xml", "accept-language": "en-IN,en;q=0.9" } });
    var t = res.getContentText(), p = parseAmazon_(t);
    var title = ((t.match(/<title>([\s\S]*?)<\/title>/i) || [])[1] || "").slice(0, 60);
    Logger.log(a + " code=" + res.getResponseCode() + " len=" + t.length + " captcha=" + p.captcha + " price=" + p.price +
      " oos=" + p.oos + " core=" + (t.indexOf("corePriceDisplay_desktop_feature_div") >= 0) +
      " whole=" + ((t.match(/class="a-price-whole">([\d,]+)/) || [])[1]) + " | title=" + title + " | name=" + p.name.slice(0, 50));
  });
}

/* ---- PARSE TEST (sheet ko nahi chhedta): pehle kuch Flipkart rows ---- */
function testFlipkartParse() {
  var picks = [0, 3, 9, 18];
  picks.forEach(function (ix, k) {
    if (k) Utilities.sleep(MP_GAP_MS);
    var s = FLIPKART_SEED[ix];
    var got = fetchHtml_(s[2], { tries: 2 });
    if (!got) { Logger.log(s[0] + " FETCH FAIL"); return; }
    var p = parseFlipkart_(got.html, s[0]);
    var fin = (got.html.match(/"finalPrice"\s*:\s*\{[^{}]*?"value"\s*:\s*(\d+)/) || [])[1];
    var fsp = (got.html.match(/"fsp"\s*:\s*(\d+)/) || [])[1];
    Logger.log(s[0] + " len=" + got.html.length + " price=" + p.price + " via=" + p.via + " oos=" + p.oos +
      " | ldCount=" + jsonLd_(got.html).length + " finalPrice1=" + fin + " fsp1=" + fsp + " | name=" + p.name.slice(0, 70));
  });
}

/* ---- schedule: DAILY auto-run ---- */
function setupSchedule() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    var h = t.getHandlerFunction();
    if (h === "trackPrices" || h === "trackAmazon") ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("trackPrices").timeBased().everyDays(1).atHour(7).create(); // Meesho + Flipkart
  [8, 12, 16, 20].forEach(function (h) {   // Amazon: din me 4 baar, har baar sirf khaali rows
    ScriptApp.newTrigger("trackAmazon").timeBased().everyDays(1).atHour(h).create();
  });
}

/* ---- manual run menu ---- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("Jr.Sr. Tracker")
    .addItem("Run now (Meesho + Flipkart)", "trackPrices")
    .addItem("Run Meesho only", "trackMeesho")
    .addItem("Run Flipkart only", "trackFlipkart")
    .addItem("Run Amazon only", "trackAmazon")
    .addItem("Setup auto-run (daily)", "setupSchedule")
    .addToUi();
}

/* ===== COMPETITOR TRACKING + PRICING PLAN ===== */
var COMPETITORS = [
  {t:'A',sz:'L',pcs:10,br:'Caresouth',slug:'90mkum'},
  {t:'A',sz:'L',pcs:20,br:'Not Out',slug:'68m92k'},
  {t:'A',sz:'L',pcs:60,br:'Lyfcare',slug:'1x3f9u'},
  {t:'A',sz:'M',pcs:10,br:'Kindfit',slug:'51y034'},
  {t:'A',sz:'M',pcs:20,br:'Evelance',slug:'8y2yiu'},
  {t:'A',sz:'M',pcs:30,br:'Kindfit',slug:'79cf9i'},
  {t:'A',sz:'M',pcs:60,br:'Lyfcare',slug:'6qho18'},
  {t:'A',sz:'XL',pcs:10,br:'Pomee Buzz',slug:'6lzc8y'},
  {t:'A',sz:'XL',pcs:20,br:'Not Out',slug:'68m9cs'},
  {t:'B',sz:'L',pcs:24,br:'Little Angel',slug:'12ml8i'},
  {t:'B',sz:'L',pcs:28,br:'Teddyy',slug:'9scj5j'},
  {t:'B',sz:'L',pcs:30,br:'Duggu',slug:'69zuvu'},
  {t:'B',sz:'L',pcs:48,br:'Honey Bunny',slug:'3ev326'},
  {t:'B',sz:'L',pcs:50,br:'Kiddysoft',slug:'ahxkgu'},
  {t:'B',sz:'L',pcs:60,br:'Little Smile',slug:'7luso8'},
  {t:'B',sz:'L',pcs:62,br:'Honey Bunny',slug:'6nmel7'},
  {t:'B',sz:'M',pcs:32,br:'Duggu',slug:'69zval'},
  {t:'B',sz:'M',pcs:34,br:'Honey Bunny',slug:'3k1z2k'},
  {t:'B',sz:'M',pcs:40,br:'Little Angel',slug:'13lqzt'},
  {t:'B',sz:'M',pcs:54,br:'Honey Bunny',slug:'3ev0y7'},
  {t:'B',sz:'M',pcs:68,br:'Honey Bunny',slug:'3exzx4'},
  {t:'B',sz:'M',pcs:70,br:'Little Smile',slug:'7wj552'},
  {t:'B',sz:'M',pcs:72,br:'Honey Bunny',slug:'6ndo2e'},
  {t:'B',sz:'NB',pcs:36,br:'Bumtum',slug:'dib6ij'},
  {t:'B',sz:'NB',pcs:40,br:'Bumtum',slug:'6etyk1'},
  {t:'B',sz:'NB',pcs:44,br:'Little Smile',slug:'78v4sk'},
  {t:'B',sz:'NB',pcs:56,br:'Honey Bunny',slug:'7s6hjm'},
  {t:'B',sz:'NB',pcs:60,br:'Bumtum',slug:'4gnzxo'},
  {t:'B',sz:'NB',pcs:84,br:'Honey Bunny',slug:'3f2hz7'},
  {t:'B',sz:'S',pcs:38,br:'Duggu',slug:'7zuk85'},
  {t:'B',sz:'S',pcs:40,br:'Kiddle Care',slug:'77k7l1'},
  {t:'B',sz:'S',pcs:42,br:'Kiddysoft',slug:'403ks9'},
  {t:'B',sz:'S',pcs:68,br:'Honey Bunny',slug:'3eumc5'},
  {t:'B',sz:'S',pcs:76,br:'Little Smile',slug:'6t4bio'},
  {t:'B',sz:'S',pcs:78,br:'Honey Bunny',slug:'78b8pv'},
  {t:'B',sz:'S',pcs:80,br:'Honey Bunny',slug:'3ew92z'},
  {t:'B',sz:'XL',pcs:24,br:'Bumtum',slug:'13cz5w'},
  {t:'B',sz:'XL',pcs:26,br:'Honey Bunny',slug:'71j9v5'},
  {t:'B',sz:'XL',pcs:50,br:'Little Smile',slug:'6t5b1k'},
  {t:'B',sz:'XL',pcs:52,br:'Bumtum',slug:'fqtdd7'},
  {t:'B',sz:'XL',pcs:54,br:'Honey Bunny',slug:'81r5a3'},
  {t:'B',sz:'XXL',pcs:22,br:'Honey Bunny',slug:'70tu00'},
  {t:'B',sz:'XXL',pcs:40,br:'Bumtum',slug:'93bxx5'},
  {t:'B',sz:'XXL',pcs:44,br:'Honey Bunny',slug:'3eymwq'},
  {t:'B',sz:'XXL',pcs:48,br:'Honey Bunny',slug:'81rrqj'},
  {t:'B',sz:'XXXL',pcs:24,br:'Bumtum',slug:'4hff2d'},
];

// Fetch competitor live prices. Chunked (CH per burst) with sleeps so Meesho
// doesn't rate-limit the batch; one retry pass for the ones that came back empty.
function fetchCompSlugs_(idxs) {
  var got = {}, CH = 10;
  for (var s = 0; s < idxs.length; s += CH) {
    var slice = idxs.slice(s, s + CH);
    var reqs = slice.map(function (i) {
      return { url: PDP_BASE + COMPETITORS[i].slug, muteHttpExceptions: true, headers: { "user-agent": BROWSER_UA } };
    });
    var resps = null; try { resps = UrlFetchApp.fetchAll(reqs); } catch (e) { resps = null; }
    for (var k = 0; k < slice.length; k++) {
      var price = null;
      try {
        if (resps && resps[k] && resps[k].getResponseCode() === 200) {
          var t = resps[k].getContentText();
          var ins = t.match(/"in_stock":(true|false)/), m = t.match(/"min_product_price":(\d+)/);
          if (ins && ins[1] === "false") price = "OOS"; else if (m) price = Number(m[1]);
        }
      } catch (e2) {}
      if (price !== null) got[slice[k]] = price;
    }
    Utilities.sleep(1500);
  }
  return got;
}

function getCompetitorData_() {
  var all = COMPETITORS.map(function (_, i) { return i; });
  var got = fetchCompSlugs_(all);
  // retry the ones that returned nothing
  var missed = all.filter(function (i) { return !(i in got); });
  if (missed.length) { Utilities.sleep(5000); var got2 = fetchCompSlugs_(missed); for (var key in got2) got[key] = got2[key]; }
  return COMPETITORS.map(function (c, i) {
    var price = (i in got) ? got[i] : null;
    var type = c.t === "A" ? "Adult" : "Baby";
    var rpc = (typeof price === "number" && c.pcs) ? price / c.pcs : null;
    return { type: type, size: c.sz, pcs: c.pcs, brand: c.br, slug: c.slug, price: price, rpc: rpc };
  });
}

function writeCompetitorSheet_(ss, comp) {
  var sh = ss.getSheetByName("Competitor") || ss.insertSheet("Competitor");
  sh.clear();
  var hdr = ["Brand", "Type", "Size", "Pcs", "Price \u20b9", "\u20b9/pc", "Rating", "Link", "Updated"];
  sh.getRange(1, 1, 1, hdr.length).setValues([hdr]).setFontWeight("bold").setBackground("#263238").setFontColor("#ffffff");
  sh.setFrozenRows(1);
  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "Asia/Kolkata", "dd-MMM HH:mm");
  var rows = comp.map(function (c) {
    return [c.brand, c.type, c.size, c.pcs, (c.price == null ? "" : c.price),
            (c.rpc == null ? "" : Math.round(c.rpc * 100) / 100), "", PDP_BASE + c.slug, today];
  });
  if (rows.length) sh.getRange(2, 1, rows.length, hdr.length).setValues(rows);
}

function parseMaster_(m) {
  var s = String(m), low = s.toLowerCase();
  var type = /adult/.test(low) ? "Adult" : (/wipe/.test(low) ? "Wipes" : "Baby");
  var size = "", cnt = null;
  var sc = s.match(/(XXXL|XXL|XL|NB|S|M|L)\s*(\d+)\s*$/i);
  if (sc) { size = sc[1].toUpperCase(); cnt = Number(sc[2]); }
  if (type === "Wipes") { var w = s.match(/(\d+)/); cnt = w ? Number(w[1]) : null; size = ""; }
  return { type: type, size: size, count: cnt, prices: [] };
}

function buildPlan_(ss, comp) {
  var compBy = {};
  comp.forEach(function (c) { if (c.rpc == null) return; var k = c.type + "|" + c.size; (compBy[k] = compBy[k] || []).push(c); });
  var sh = ss.getSheetByName(MEESHO_SHEET); var last = sh.getLastRow(); if (last < 2) return;
  var vals = sh.getRange(2, 1, last - 1, 5).getValues(); // PID,Name,Master,Link,latestPrice
  var grp = {};
  for (var i = 0; i < vals.length; i++) {
    var master = String(vals[i][2] || ""), price = vals[i][4];
    if (!master || typeof price !== "number") continue;
    if (!grp[master]) grp[master] = parseMaster_(master);
    grp[master].prices.push(price);
  }
  var rows = [], outMap = {};
  Object.keys(grp).forEach(function (m) {
    var g = grp[m]; if (!g.prices.length || !g.count) return;
    g.prices.sort(function (a, b) { return a - b; });
    var med = g.prices[Math.floor(g.prices.length / 2)], mn = g.prices[0], mx = g.prices[g.prices.length - 1];
    var ourRpc = med / g.count;
    var list = compBy[g.type + "|" + g.size] || [], cc = null;
    list.forEach(function (c) { if (!cc || Math.abs(c.pcs - g.count) < Math.abs(cc.pcs - g.count)) cc = c; });
    var updated = "", raise = "", raisePct = "", note = "";
    if (cc && cc.rpc) {
      var target = Math.round(cc.rpc * 0.97 * g.count);   // 3% below competitor
      var capped = Math.round(med * 1.08);                // 8% raise cap
      if (target > med) { updated = Math.min(target, capped); raise = updated - med; note = (updated < target ? "capped @8%" : "~3% below comp"); }
      else { updated = med; raise = 0; note = "already competitive (hold)"; }
      raisePct = med ? (Math.round(raise / med * 1000) / 10 + "%") : "";
    } else { note = (g.type === "Wipes" ? "wipes (no comp)" : "no comp match"); }
    rows.push([m, g.type, g.size, g.count, g.prices.length, med, mn + "\u2013" + mx, Math.round(ourRpc * 100) / 100,
               cc ? cc.brand : "", cc ? cc.pcs : "", (cc && cc.rpc) ? Math.round(cc.rpc * 100) / 100 : "",
               updated, raise, raisePct, note]);
    outMap[m] = { updated: (typeof updated === "number" ? updated : med), med: med };
  });
  rows.sort(function (a, b) { return (a[1] + a[2] + ("0000" + (a[3] || 0)).slice(-4)).localeCompare(b[1] + b[2] + ("0000" + (b[3] || 0)).slice(-4)); });
  var sh2 = ss.getSheetByName("Price vs Competitor") || ss.insertSheet("Price vs Competitor");
  sh2.clear();
  var hdr = ["Master SKU", "Type", "Size", "Count", "#List", "Existing WDRP", "Min\u2013Max", "Our \u20b9/pc", "Competitor", "Comp Pcs", "Comp \u20b9/pc", "Updated WDRP", "Raise \u20b9", "Raise %", "Note"];
  sh2.getRange(1, 1, 1, hdr.length).setValues([hdr]).setFontWeight("bold").setBackground("#263238").setFontColor("#ffffff");
  sh2.setFrozenRows(1); sh2.setFrozenColumns(1);
  if (rows.length) sh2.getRange(2, 1, rows.length, hdr.length).setValues(rows);
  if (rows.length) {
    var rr = sh2.getRange(2, 13, rows.length, 1), rv = rr.getValues(), bg = [];
    for (var k = 0; k < rv.length; k++) bg.push([(typeof rv[k][0] === "number" && rv[k][0] > 0) ? "#c8e6c9" : null]);
    rr.setBackgrounds(bg);
  }
  return outMap;
}

// Per-listing WDRP equalisation + low-shipping pause list.
// For each master SKU, target = Updated WDRP (single price for all its listings).
// Listing >= target -> Keep; within 8% below -> Raise to WDRP; >8% below -> Pause (low-ship drag).
function writeListingActions_(ss, map) {
  var sh = ss.getSheetByName(MEESHO_SHEET); var last = sh.getLastRow(); if (last < 2) return;
  var vals = sh.getRange(2, 1, last - 1, 5).getValues(); // PID,Name,Master,Link,price
  var rows = [];
  for (var i = 0; i < vals.length; i++) {
    var pid = vals[i][0], name = vals[i][1], master = String(vals[i][2] || ""), link = vals[i][3], price = vals[i][4];
    if (!master || typeof price !== "number") continue;
    var tgt = map[master] ? map[master].updated : "";
    var gap = (typeof tgt === "number") ? tgt - price : "";
    var action = "", pause = "";
    if (typeof tgt === "number") {
      var belowPct = Math.round((1 - price / tgt) * 100);
      if (price >= tgt) action = "Keep @WDRP";
      else if (price >= tgt * 0.92) action = "Raise to " + tgt;              // within 1 step
      else if (price >= tgt * 0.60) { action = "PAUSE (low-ship)"; pause = belowPct + "% below"; } // real cheap dragger
      else { action = "CHECK (SKU mismatch?)"; pause = belowPct + "% below"; } // >40% off = likely wrong master grouping
    } else action = "no target";
    rows.push([master, name, price, tgt, gap, action, pause, link]);
  }
  rows.sort(function (a, b) { return String(a[0]).localeCompare(String(b[0])) || (b[3] - b[2]) - (a[3] - a[2]); });
  var sh3 = ss.getSheetByName("WDRP Actions") || ss.insertSheet("WDRP Actions");
  sh3.clear();
  var hdr = ["Master SKU", "Product (listing)", "Existing WDRP", "Updated WDRP", "Gap \u20b9", "Action", "Pause note", "Link"];
  sh3.getRange(1, 1, 1, hdr.length).setValues([hdr]).setFontWeight("bold").setBackground("#263238").setFontColor("#ffffff");
  sh3.setFrozenRows(1);
  if (rows.length) {
    sh3.getRange(2, 1, rows.length, hdr.length).setValues(rows);
    var ac = sh3.getRange(2, 6, rows.length, 1).getValues(), bg = [];
    for (var k = 0; k < ac.length; k++) {
      var a = String(ac[k][0]);
      bg.push([/PAUSE/.test(a) ? "#ffcdd2" : (/CHECK/.test(a) ? "#ffe0b2" : (/Raise/.test(a) ? "#fff9c4" : (/Keep/.test(a) ? "#c8e6c9" : null)))]);
    }
    sh3.getRange(2, 6, rows.length, 1).setBackgrounds(bg);
  }
}

function updateCompetitorAndPlan() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var comp = getCompetitorData_();
  var live = comp.filter(function (c) { return typeof c.price === "number"; }).length;
  // Guard: a throttled run (few live prices) must not wipe a good plan. Need >=40% live.
  if (live < Math.ceil(comp.length * 0.4)) {
    Logger.log("Competitor fetch throttled (live=" + live + "/" + comp.length + ") - keeping previous plan, sheets untouched.");
    return;
  }
  writeCompetitorSheet_(ss, comp);
  var pm = buildPlan_(ss, comp);
  writeListingActions_(ss, pm || {});
  Logger.log("Competitor+Plan updated. live comp=" + live + "/" + comp.length);
}
