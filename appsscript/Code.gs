/**
 * Meesho Price Tracker — Google Apps Script (CLOUD, laptop band ho tab bhi chalta hai)
 * -----------------------------------------------------------------------------------
 * Google ke servers se chalti hai (Meesho inhe block nahi karta), free, aur daily
 * time-trigger se apne-aap. Har run par ek NAYA dated price column (col D) insert hota
 * hai -> newest price hamesha saamne, aur price badhne pe laal / ghatne pe hara highlight.
 *
 * SETUP (ek baar):
 *  1. apni Google Sheet kholo -> Extensions -> Apps Script -> ye poora code paste karo.
 *  2. SPREADSHEET_ID aur SHEET_NAME neeche set karo.
 *  3. Triggers (ghadi icon) -> Add Trigger -> function: fetchMeeshoPrices,
 *     event: Time-driven -> Day timer -> 11am-12pm. Save. Bas.
 *  4. Pehli baar manually "Run" -> permissions allow.
 *
 * PRODUCTS list niche hai — isi me apne saare SKU/variant URLs rakho. Nayi listing aaye
 * ya koi OOS ho jaye to is list ko update karna hota hai. Poori current list (saare
 * catalogs + variants) auto-banane ke liye local Playwright script use karo (alag file).
 */

var SPREADSHEET_ID = "1tH_f2zo9XE_79PMIbUla0xCotaoBI7BEyEg8uNKTZW0";
var SHEET_NAME     = "Meesho price tracker";

// -------- apne saare product URLs yahan (sku optional; PID auto URL se nikal jayega) --------
var PRODUCTS = [
  { sku: "Jr.Sr. Adult diaper | Medium | 10 Counts | Pack of 1", url: "https://www.meesho.com/x/p/5sc5j6" },
  { sku: "Jr.Sr. Adult diaper | Medium | 10 Counts | Pack of 1 (listing 2)", url: "https://www.meesho.com/x/p/5nuy56" },
  { sku: "Jr.Sr. Adult diaper | Large | 10 Counts | Pack of 1", url: "https://www.meesho.com/x/p/5st6na" },
  { sku: "Jr.Sr. Baby Pants S | 4-8 Kg | Pack-152 (listing 1)", url: "https://www.meesho.com/x/p/fm224k" },
  { sku: "Jr.Sr. Baby Pants S | 4-8 Kg | Pack-152 (listing 2)", url: "https://www.meesho.com/x/p/fm224l" }
  // ... baaki saare SKU/variant URLs yahan add karo (local script poori list bana ke de dega)
];

function fetchMeeshoPrices() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);

  var opts = {
    muteHttpExceptions: true,
    followRedirects: true,
    headers: { "User-Agent":
      "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36" }
  };

  // ---- static columns ek baar: A=Product Name, B=PID, C=Product Link ----
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1,1,1,3).setValues([["Product Name","PID","Product Link"]]);
    var staticRows = PRODUCTS.map(function(p){
      return [ p.sku || "", slugToPid_(p.url), canonical_(p.url) ];
    });
    if (staticRows.length) sheet.getRange(2,1,staticRows.length,3).setValues(staticRows);
  }

  // ---- naya dated price column col D par insert (newest hamesha saamne) ----
  var COL = 4;
  sheet.insertColumns(COL);
  var tz = ss.getSpreadsheetTimeZone();
  sheet.getRange(1,COL).setValue(Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm"));

  // kal ka price (ab col E) — comparison ke liye
  var prev = [];
  if (sheet.getLastColumn() >= 5) prev = sheet.getRange(2,5,PRODUCTS.length,1).getValues();

  var out = [], bg = [];
  for (var i=0; i<PRODUCTS.length; i++) {
    var p = PRODUCTS[i], price = "NOT FOUND", color = "white";
    try {
      var resp = UrlFetchApp.fetch(p.url, opts);
      var code = resp.getResponseCode();
      if (code === 404 || code === 410) {
        price = "OOS/REMOVED";             // listing hata di gayi
      } else {
        price = extractPrice_(resp.getContentText());
      }
    } catch (e) { price = "ERROR"; }

    // change highlight (laal=badhi, hara=ghati)
    if (prev.length > i) {
      var o = parseInt(prev[i][0],10), n = parseInt(price,10);
      if (!isNaN(o) && !isNaN(n)) {
        if (n > o) color = "#FFCCCC";
        else if (n < o) color = "#D9EAD3";
      }
    }
    out.push([price]); bg.push([color]);
    Utilities.sleep(800);                  // Meesho ko gentle rate
  }

  if (out.length) {
    var r = sheet.getRange(2, COL, out.length, 1);
    r.setValues(out); r.setBackgrounds(bg); r.setFontColor("#000000");
  }
  formatTable_(sheet);
}

// price nikaalne ke 3 tareeke (jo pehle mile wahi)
function extractPrice_(html) {
  var m = html.match(/"min_product_price"\s*:\s*(\d+)/)
       || html.match(/"price"\s*:\s*(\d+)/)
       || html.match(/<span[^>]*itemprop="price"[^>]*>([\d,]+)<\/span>/)
       || html.match(/₹\s*([\d,]+)/);
  if (m && m[1]) return String(m[1]).replace(/,/g,"");
  return "NOT FOUND";
}

// Meesho slug (base36) -> numeric PID,  e.g. 5sc5j6 -> 349927170
function slugToPid_(url) {
  var m = String(url).match(/\/p\/([0-9a-z]+)/i);
  if (!m) return "";
  var v = parseInt(m[1].toLowerCase(), 36);
  return isNaN(v) ? "" : v;
}
function canonical_(url){ var m=String(url).match(/\/p\/([0-9a-z]+)/i); return m ? "https://www.meesho.com/x/p/"+m[1] : url; }

function formatTable_(sheet){
  var lr = sheet.getLastRow(), lc = sheet.getLastColumn();
  if (lr<1 || lc<1) return;
  var full = sheet.getRange(1,1,lr,lc);
  full.setBorder(true,true,true,true,true,true,"#444444",SpreadsheetApp.BorderStyle.SOLID);
  var h = sheet.getRange(1,1,1,lc);
  h.setFontWeight("bold").setBackground("#CFE2F3").setHorizontalAlignment("center");
  full.setVerticalAlignment("middle");
  sheet.setFrozenRows(1); sheet.setFrozenColumns(3);
}
