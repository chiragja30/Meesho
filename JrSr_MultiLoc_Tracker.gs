/************************************************************************
 * Jr.Sr. (Amour Hygiene) — Meesho MULTI-LOCATION Price & Stock Tracker
 * ---------------------------------------------------------------------
 * Har run me chaaron location seller accounts ka poora catalog feed
 * fetch karta hai (Google servers Meesho tak pahunchte hain), aur:
 *   Sheet 1 "Live - All Locations"  -> har PID ki ek row, har location
 *       ka price + stock (✓/OOS), min price, cheapest location, aur
 *       flag: MP me OOS par kisi aur location pe live?  (refresh each run)
 *   Sheet 2 "Price History"         -> har run ek dated column (min live
 *       price across locations), up=red / down=green highlight.
 *
 * SETUP (one-time):
 *   1. Is sheet me Extensions > Apps Script -> ye code paste -> Save.
 *   2. Run > trackPrices -> pehli baar Google authorization (Allow).
 *   3. Triggers (clock icon) > Add Trigger: function=trackPrices,
 *      event=Time-driven, Week timer, Monday  (ek trigger)
 *      + ek aur trigger Thursday ke liye. (week me 2 baar)
 ************************************************************************/

var SPREADSHEET_ID = "1LU3fvdCEI12pCmib4IXHQdj0pvdlyjBTiL1hMoMqRsg";

// Amour ke 4 Meesho location accounts (name, public handle, masked feed id)
var STORES = [
  { name: "MP",        handle: "AMOURHYGIENEPRIVATELIMITED", mask: "ud1b"  },
  { name: "Gurgaon",   handle: "AmourGurgaon",               mask: "1zuhp" },
  { name: "Kolkata",   handle: "AmourKolkata",               mask: "1j069" },
  { name: "Bangalore", handle: "AmourBangalore",             mask: "1mwm3" }
];

var FEED_URL = "https://www.meesho.com/api/v1/meri-shop/feed";
var PDP_BASE = "https://www.meesho.com/s/p/"; // + base36(pid)

/* ---- feed fetch (paginated) for one store ---- */
function fetchStoreCatalogs_(mask) {
  var cats = [], offset = 0, seen = {};
  for (var guard = 0; guard < 40; guard++) {
    var payload = {
      limit: 20, offset: offset, supplier_id: mask,
      featured_collection_type: null,
      filter: { selected_filter_ids: [], type: "shop", sort_option: null, session_state: null }
    };
    var res = UrlFetchApp.fetch(FEED_URL, {
      method: "post", contentType: "application/json",
      payload: JSON.stringify(payload), muteHttpExceptions: true,
      headers: {
        "accept": "application/json",
        "origin": "https://www.meesho.com",
        "referer": "https://www.meesho.com/",
        "user-agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0 Safari/537.36"
      }
    });
    if (res.getResponseCode() !== 200) break;
    var page = [];
    try { page = (JSON.parse(res.getContentText()).catalogs) || []; } catch (e) { break; }
    if (!page.length) break;
    for (var i = 0; i < page.length; i++) {
      if (!seen[page[i].id]) { seen[page[i].id] = 1; cats.push(page[i]); }
    }
    offset += 20;
    Utilities.sleep(150);
  }
  return cats;
}

/* ---- main ---- */
function trackPrices() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var data = {};   // pid -> { name, cat, nd, stores:{ STORE:{price,mrp,slug} } }
  var order = [];

  for (var s = 0; s < STORES.length; s++) {
    var st = STORES[s];
    var cats = fetchStoreCatalogs_(st.mask);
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
        data[pid].stores[st.name] = {
          price: cat.min_product_price, mrp: cat.original_price,
          slug: Number(pid).toString(36)
        };
      }
    }
  }

  writeLive_(ss, data, order);
  writeHistory_(ss, data, order);
}

/* ---- Sheet 1: Live - All Locations (overwrite each run) ---- */
function writeLive_(ss, data, order) {
  var name = "Live - All Locations";
  var sh = ss.getSheetByName(name) || ss.insertSheet(name, 0);
  sh.clear();

  var hdr = ["PID", "SKU Name", "Category", "Variants"];
  for (var s = 0; s < STORES.length; s++) hdr.push(STORES[s].name + " ₹", STORES[s].name + " Stock");
  hdr.push("Min ₹", "Cheapest At", "Price Across Locations", "MP OOS, live elsewhere?", "Link");

  var rows = [hdr];
  for (var i = 0; i < order.length; i++) {
    var pid = order[i], d = data[pid];
    var row = [pid, d.name, d.cat, d.nd];
    var min = null, max = null, minAt = "", anySlug = "", mpSlug = "";
    var liveStores = 0, mpLive = false, livePrices = [];
    for (var s = 0; s < STORES.length; s++) {
      var stn = STORES[s].name, e = d.stores[stn];
      if (e) {
        row.push(e.price, "✓");
        liveStores++;
        if (stn === "MP") mpLive = true;
        if (e.price != null) {
          livePrices.push(e.price);
          if (min === null || e.price < min) { min = e.price; minAt = stn; }
          if (max === null || e.price > max) { max = e.price; }
        }
        if (!anySlug) anySlug = e.slug;
        if (stn === "MP") mpSlug = e.slug;
      } else {
        row.push("", "OOS");
      }
    }
    row.push(min === null ? "" : min, minAt);
    // Price Across Locations: Same vs Varies
    var spread = "";
    if (livePrices.length > 0) spread = (min === max) ? ("Same ₹" + min) : ("Varies ₹" + min + "–₹" + max);
    row.push(spread);
    row.push((!mpLive && liveStores > 0) ? "YES" : "");
    var slug = mpSlug || anySlug;
    row.push(slug ? (PDP_BASE + slug) : "");
    rows.push(row);
  }

  sh.getRange(1, 1, rows.length, hdr.length).setValues(rows);

  // formatting
  sh.getRange(1, 1, 1, hdr.length).setFontWeight("bold").setBackground("#263238").setFontColor("#ffffff");
  sh.setFrozenRows(1);
  sh.setFrozenColumns(2);
  var nR = rows.length - 1;
  if (nR > 0) {
    // stock cells color + MP-OOS flag highlight
    var flagCol = hdr.indexOf("MP OOS, live elsewhere?") + 1;
    for (var s = 0; s < STORES.length; s++) {
      var stockCol = 4 + (s * 2) + 2; // Variants=4; each store price,stock
      var rng = sh.getRange(2, stockCol, nR, 1);
      var vals = rng.getValues(), bg = [];
      for (var r = 0; r < vals.length; r++) bg.push([vals[r][0] === "OOS" ? "#ffebee" : "#e8f5e9"]);
      rng.setBackgrounds(bg);
    }
    var fRng = sh.getRange(2, flagCol, nR, 1), fv = fRng.getValues(), fb = [];
    for (var r = 0; r < fv.length; r++) fb.push([fv[r][0] === "YES" ? "#fff176" : null]);
    fRng.setBackgrounds(fb);
    var spreadCol = hdr.indexOf("Price Across Locations") + 1;
    var spRng = sh.getRange(2, spreadCol, nR, 1), sv = spRng.getValues(), sb = [];
    for (var r = 0; r < sv.length; r++) sb.push([String(sv[r][0]).indexOf("Varies") === 0 ? "#ffe0b2" : null]);
    spRng.setBackgrounds(sb);
  }
  for (var col = 1; col <= hdr.length; col++) sh.autoResizeColumn(col);

  // summary note
  var liveTotal = {};
  STORES.forEach(function (x) { liveTotal[x.name] = 0; });
  var mpOosElse = 0;
  for (var i = 0; i < order.length; i++) {
    var d = data[order[i]], mpLive = !!d.stores["MP"], anyLive = false;
    STORES.forEach(function (x) { if (d.stores[x.name]) { liveTotal[x.name]++; if (x.name !== "MP") anyLive = true; } });
    if (!mpLive && anyLive) mpOosElse++;
  }
  Logger.log("Updated " + new Date() + " | unique PIDs: " + order.length +
             " | live per store: " + JSON.stringify(liveTotal) +
             " | MP-OOS-but-live-elsewhere: " + mpOosElse);
}

/* ---- Sheet 2: Price History (min live price across locations) ---- */
function writeHistory_(ss, data, order) {
  var name = "Price History";
  var sh = ss.getSheetByName(name);
  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "Asia/Kolkata", "dd-MMM");

  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, 2).setValues([["PID", "SKU Name"]]).setFontWeight("bold");
    sh.setFrozenRows(1); sh.setFrozenColumns(2);
  }

  // map existing pid -> row
  var last = sh.getLastRow();
  var rowOf = {};
  if (last >= 2) {
    var pidCol = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < pidCol.length; i++) rowOf[pidCol[i][0]] = i + 2;
  }

  // insert new dated column at C (newest first)
  sh.insertColumnBefore(3);
  sh.getRange(1, 3).setValue(today).setFontWeight("bold").setBackground("#263238").setFontColor("#ffffff");

  // append any new pids at bottom
  for (var i = 0; i < order.length; i++) {
    var pid = order[i];
    if (!rowOf[pid]) {
      last = Math.max(last, 1) + 1;
      sh.getRange(last, 1, 1, 2).setValues([[pid, data[pid].name]]);
      rowOf[pid] = last;
    }
  }

  // write today's min live price per pid
  var writes = [];
  for (var i = 0; i < order.length; i++) {
    var pid = order[i], d = data[pid], min = null;
    STORES.forEach(function (x) { var e = d.stores[x.name]; if (e && e.price != null && (min === null || e.price < min)) min = e.price; });
    writes.push({ row: rowOf[pid], val: (min === null ? "" : min) });
  }
  writes.forEach(function (w) { sh.getRange(w.row, 3).setValue(w.val); });

  // highlight vs previous column (D)
  var lastRow = sh.getLastRow();
  if (lastRow >= 2 && sh.getLastColumn() >= 4) {
    var cur = sh.getRange(2, 3, lastRow - 1, 1).getValues();
    var prev = sh.getRange(2, 4, lastRow - 1, 1).getValues();
    var bg = [];
    for (var r = 0; r < cur.length; r++) {
      var a = cur[r][0], b = prev[r][0], color = null;
      if (a !== "" && b !== "" && !isNaN(a) && !isNaN(b)) {
        if (a > b) color = "#ffcdd2";      // price up -> red
        else if (a < b) color = "#c8e6c9"; // price down -> green
      }
      bg.push([color]);
    }
    sh.getRange(2, 3, cur.length, 1).setBackgrounds(bg);
  }
}

/* ---- manual run menu ---- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("Jr.Sr. Tracker")
    .addItem("Run now (all locations)", "trackPrices").addToUi();
}
