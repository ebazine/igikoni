/**
 * Igikoni – Google Sheet sync
 * Author: Elies Bazine
 *
 * SETUP (once, on a computer)
 * 1. Make a new Google Sheet, for example "Igikoni".
 * 2. In the Sheet: Extensions > Apps Script. Delete the code you see and paste ALL of this file.
 * 3. Change SECRET below to your own secret word (letters and numbers, at least 8).
 * 4. Click Deploy > New deployment > type: Web app.
 *      Execute as: Me
 *      Who has access: Anyone
 *    Click Deploy, allow access, and copy the "Web app" link (it ends with /exec).
 * 5. In Igikoni on each phone: Settings > Google Sheet. Paste the link and the secret word.
 *
 * The app makes three tabs: Recipes, Shopping list and Purchases.
 * Edit recipes in the app, not in the Sheet. The Sheet is for reading, and for your own sums.
 *
 * After you change this code: Deploy > Manage deployments > Edit (pencil) > Version: New version > Deploy.
 * The link stays the same. Google may ask you to allow access again (the script now also opens recipe links).
 */

const SECRET = "change-this-secret";

const TABS = {
  recipes: "Recipes",
  shop: "Shopping list",
  purchases: "Purchases",
  sync: "Sync (do not edit)"
};
const RECIPE_HEAD = ["Title (English)", "Title (Kinyarwanda)", "Original title", "People", "Favourite",
  "Notes", "Ingredients", "Made", "Web page", "id", "updated", "synced", "deleted", "data 1", "data 2", "data 3"];
const R = {id: 9, updated: 10, synced: 11, deleted: 12, data: 13};   // 0-based column positions
const CHUNK = 45000;                                                    // a cell holds 50 000 characters
/* Saved text starts with "~" so the Sheet never turns it into a number, date or formula. */
const pack = s => s ? "~" + s : "";
const unpack = v => { v = v == null ? "" : String(v); return v.charAt(0) === "~" ? v.slice(1) : v; };
const joinChunks = (a, b, c) => unpack(a) + unpack(b) + unpack(c);
const SHOP_HEAD = ["Section", "Item", "Item (Kinyarwanda)", "Amount", "Bought", "Price (RWF)", "For"];
const BUY_HEAD = ["Date", "Item", "Item (Kinyarwanda)", "Amount", "Price (RWF)", "For", "key"];
const SYNC_HEAD = ["name", "updated", "synced", "data 1", "data 2", "data 3"];

function doGet() {
  return out({ok: true, app: "igikoni", message: "The Igikoni script is running."});
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e && e.postData ? e.postData.contents : "{}"); }
  catch (err) { return out({ok: false, error: "bad_request"}); }
  if (!req || req.token !== SECRET || SECRET === "change-this-secret") {
    return out({ok: false, error: "secret"});
  }
  if (req.action === "fetch") return out(fetchPage(req.url));   // a recipe link: get the web page for the app

  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const now = Date.now();
    const since = Number(req.since) || 0;
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    const recipes = syncRecipes(ss, Array.isArray(req.recipes) ? req.recipes : [], since, now);
    const shop = syncShop(ss, req.shop, since, now);
    savePurchases(ss, Array.isArray(req.purchases) ? req.purchases : []);

    return out({ok: true, now: now, recipes: recipes.changed, total: recipes.total, shop: shop});
  } catch (err) {
    return out({ok: false, error: String(err && err.message || err)});
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Recipes ---------- */
function syncRecipes(ss, incoming, since, now) {
  const sh = tab(ss, TABS.recipes, RECIPE_HEAD);
  const values = sh.getDataRange().getValues();
  const rowOf = {};
  for (let i = 1; i < values.length; i++) if (values[i][R.id]) rowOf[String(values[i][R.id])] = i;

  for (const rec of incoming) {
    if (!rec || typeof rec.id !== "string" || !/^[A-Za-z0-9_-]{2,60}$/.test(rec.id)) continue;
    const updated = Number(rec.updated) || 0;
    const i = rowOf[rec.id];
    if (i != null && Number(values[i][R.updated]) >= updated) continue;   // the Sheet has a newer or the same version
    const row = recipeRow(rec, updated, now, i != null ? values[i] : null);
    if (i != null) values[i] = row;
    else { rowOf[rec.id] = values.length; values.push(row); }
  }
  if (values.length > 1) sh.getRange(1, 1, values.length, RECIPE_HEAD.length).setValues(values);

  const changed = [];
  let total = 0;
  for (let i = 1; i < values.length; i++) {
    const v = values[i];
    if (!v[R.id]) continue;
    if (!v[R.deleted]) total++;
    if (Number(v[R.synced]) <= since) continue;
    if (v[R.deleted]) { changed.push({id: String(v[R.id]), updated: Number(v[R.updated]), deleted: true}); continue; }
    try {
      const rec = JSON.parse(joinChunks(v[R.data], v[R.data + 1], v[R.data + 2]));
      rec.updated = Number(v[R.updated]);
      changed.push(rec);
    } catch (err) { /* a broken row is skipped */ }
  }
  return {changed: changed, total: total};
}

function recipeRow(rec, updated, now, oldRow) {
  if (rec.deleted) {   // keep the old title so you can see what was deleted
    const keep = oldRow ? oldRow.slice(0, 9) : ["", "", "", "", "", "", "", "", ""];
    keep[0] = String(keep[0]).indexOf("(deleted)") === 0 ? keep[0] : "(deleted) " + keep[0];
    return keep.concat([rec.id, updated, now, true, "", "", ""]);
  }
  const view = Array.isArray(rec.view) ? rec.view.slice(0, 9) : [];
  while (view.length < 9) view.push("");
  const row = view.map(x => clean(x));
  const copy = {};
  for (const k in rec) if (k !== "view") copy[k] = rec[k];
  const json = JSON.stringify(copy);
  if (json.length > CHUNK * 3) throw new Error("Recipe " + rec.id + " is too long for the Sheet.");
  return row.concat([rec.id, updated, now, false, pack(json.slice(0, CHUNK)), pack(json.slice(CHUNK, CHUNK * 2)), pack(json.slice(CHUNK * 2))]);
}

/* ---------- Shopping list (one shared list) ---------- */
function syncShop(ss, incoming, since, now) {
  const sh = tab(ss, TABS.sync, SYNC_HEAD);
  const values = sh.getDataRange().getValues();
  let i = -1;
  for (let r = 1; r < values.length; r++) if (values[r][0] === "shop") i = r;
  let current = i > 0 ? {updated: Number(values[i][1]), synced: Number(values[i][2]), json: joinChunks(values[i][3], values[i][4], values[i][5])} : null;

  const stamp = incoming && typeof incoming === "object" ? Number(incoming.updated) || 0 : 0;
  if (stamp > 0 && (!current || stamp > current.updated)) {
    const json = JSON.stringify(incoming.data == null ? null : incoming.data);
    if (json.length <= CHUNK * 3) {
      const row = ["shop", stamp, now, pack(json.slice(0, CHUNK)), pack(json.slice(CHUNK, CHUNK * 2)), pack(json.slice(CHUNK * 2))];
      if (i > 0) sh.getRange(i + 1, 1, 1, SYNC_HEAD.length).setValues([row]);
      else sh.appendRow(row);
      current = {updated: row[1], synced: now, json: json};
      writeShopView(ss, Array.isArray(incoming.view) ? incoming.view : []);
    }
  }
  if (!current || current.synced <= since) return null;
  let data = null;
  try { data = JSON.parse(current.json); } catch (err) { return null; }
  return {updated: current.updated, data: data};
}

function writeShopView(ss, rows) {
  const sh = tab(ss, TABS.shop, SHOP_HEAD);
  const last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, SHOP_HEAD.length).clearContent();
  const clean7 = rows.filter(r => Array.isArray(r)).slice(0, 500).map(r => {
    const row = r.slice(0, SHOP_HEAD.length).map(x => clean(x));
    while (row.length < SHOP_HEAD.length) row.push("");
    return row;
  });
  if (clean7.length) sh.getRange(2, 1, clean7.length, SHOP_HEAD.length).setValues(clean7);
}

/* ---------- Purchases (what was bought, with prices) ---------- */
function savePurchases(ss, items) {
  if (!items.length) return;
  const sh = tab(ss, TABS.purchases, BUY_HEAD);
  const values = sh.getDataRange().getValues();
  const rowOf = {};
  for (let r = 1; r < values.length; r++) if (values[r][6]) rowOf[String(values[r][6])] = r + 1;   // sheet row number
  const toDelete = [];
  for (const p of items.slice(0, 1000)) {
    if (!p || typeof p.key !== "string" || !p.key) continue;
    const price = Number(p.price);
    const existing = rowOf[p.key];
    if (!(price > 0)) { if (existing) toDelete.push(existing); continue; }
    const date = p.date ? new Date(p.date) : new Date();
    const row = [isNaN(date) ? new Date() : date, clean(p.en), clean(p.rw), clean(p.amount), price, clean(p.for), p.key];
    if (existing) sh.getRange(existing, 1, 1, BUY_HEAD.length).setValues([row]);
    else { sh.appendRow(row); rowOf[p.key] = sh.getLastRow(); }
  }
  toDelete.sort((a, b) => b - a).forEach(r => sh.deleteRow(r));
}

/* ---------- Recipe links ----------
   Phones cannot read most web pages directly, so the app asks this script to get the page.
   Only the page text and its recipe data are sent back (scripts, styles and pictures are removed). */
function fetchPage(url) {
  if (typeof url !== "string" || url.length > 2000 || !/^https?:\/\/[^\s]+$/i.test(url)) return {ok: false, error: "bad_url"};
  try {
    const r = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true, followRedirects: true,
      headers: {"User-Agent": "Mozilla/5.0 (Linux; Android 14) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0 Mobile Safari/537.36",
                "Accept-Language": "sv,en;q=0.8"}
    });
    const code = r.getResponseCode();
    if (code >= 400) return {ok: false, error: "http_" + code};
    let html = r.getContentText();
    html = html.replace(/<!--[\s\S]*?-->/g, "")
      .replace(/<style[\s\S]*?<\/style>/gi, "")
      .replace(/<svg[\s\S]*?<\/svg>/gi, "")
      .replace(/<script(?![^>]*ld\+json)[\s\S]*?<\/script>/gi, "");
    return {ok: true, html: html.slice(0, 1500000)};
  } catch (err) {
    return {ok: false, error: String(err && err.message || err).slice(0, 200)};
  }
}

/* ---------- helpers ---------- */
function tab(ss, name, head) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight("bold");
    sh.setFrozenRows(1);
  }
  return sh;
}
/* Text from phones is stored as plain text, never as a formula. */
function clean(x) {
  if (x == null) return "";
  if (typeof x === "number" || typeof x === "boolean") return x;
  let s = String(x).slice(0, 5000);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}
function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
