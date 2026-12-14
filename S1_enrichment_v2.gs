/**
 * CitiSen - administrative enrichment routine, REVISED version (v2).
 * Proposed in response to referee comments 4 and 5. NOT yet deployed:
 * the authors must test it on a copy of the production sheet before use.
 *
 * Changes with respect to the deployed version (Listing A1 in the manuscript):
 *  1. Explicit processing status per row (columns L-O; columns I-K hold the
 *     AppSheet fields Photograph, Description and System message and are
 *     never written), so that a successful
 *     geocoder response with an unavailable level is final (no perpetual retry).
 *  2. Bounded retries with exponential back-off for failed requests.
 *  3. Strict coordinate parsing (no trailing text, no exponents) and a coarse
 *     Greece bounding-box check, followed by a country check on the response.
 *  4. Components are read from ONE geocoder result; locality is used for the
 *     municipality only if administrative_area_level_4 is absent, and the
 *     fallback is logged.
 *  5. Region names are normalised to the 13 official Kallikratis regions.
 *  6. Exceptions (incl. quota exhaustion) are caught; row identity is
 *     re-checked before writing to guard against concurrent edits/deletions.
 */

const SHEET_NAME = "Φύλλο1";
const HEADER_ROW = 1;

const COL_ID = 1;          // A  record ID (UNIQUEID())
const COL_LOCATION = 4;    // D  LatLong (never modified)
const COL_REGION = 5;      // E
const COL_REGUNIT = 6;     // F
const COL_MUNICIPAL = 7;   // G
const COL_COMMUNITY = 8;   // H
// Columns I-K (Photograph, Description, System message) belong to AppSheet and are never written.
const COL_STATUS = 12;     // L  "", DONE, RETRY, FAILED, INVALID_COORD, OUTSIDE_GR, REVIEW
const COL_ATTEMPTS = 13;   // M  number of geocoder calls made for the row
const COL_LASTTRY = 14;    // N  ISO timestamp of last attempt
const COL_NOTE = 15;       // O  machine-readable note (missing levels, fallback, error)
const N_COLS = COL_NOTE;   // read A..O in one call

const MAX_GEOCODES_PER_RUN = 20;
const MAX_ATTEMPTS = 5;
const BACKOFF_BASE_MIN = 15;          // 15, 30, 60, 120 min between attempts
const TIME_BUDGET_MS = 25000;
const GR_BBOX = { latMin: 34.5, latMax: 42.0, lngMin: 19.0, lngMax: 30.0 }; // coarse, with buffer

const TERMINAL = new Set(["DONE", "FAILED", "INVALID_COORD", "OUTSIDE_GR", "REVIEW"]);

function enrichPendingRows() {
  const t0 = Date.now();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    if (!sheet) throw new Error("Sheet not found: " + SHEET_NAME);
    const lastRow = sheet.getLastRow();
    if (lastRow <= HEADER_ROW) return;
    const startRow = HEADER_ROW + 1;
    const rows = sheet.getRange(startRow, 1, lastRow - HEADER_ROW, N_COLS).getValues();
    const now = new Date();
    let geocodes = 0;

    for (let i = 0; i < rows.length; i++) {
      if (geocodes >= MAX_GEOCODES_PER_RUN || Date.now() - t0 > TIME_BUDGET_MS) break;
      const r = rows[i];
      const status = String(r[COL_STATUS - 1] || "");
      if (TERMINAL.has(status)) continue;                      // never reselect finished rows
      const attempts = Number(r[COL_ATTEMPTS - 1]) || 0;
      if (status === "RETRY" && !backoffElapsed_(r[COL_LASTTRY - 1], attempts, now)) continue;

      const rowNum = startRow + i;
      const id = r[COL_ID - 1];
      const loc = r[COL_LOCATION - 1];
      const p = parseLatLngStrict_(loc);
      if (!p.ok) { writeRow_(sheet, rowNum, id, loc, null, "INVALID_COORD", attempts, now, p.reason); continue; }
      if (!inBBox_(p.lat, p.lng)) { writeRow_(sheet, rowNum, id, loc, null, "OUTSIDE_GR", attempts, now, "bbox"); continue; }

      let res;
      try {
        geocodes++;
        res = reverseGeocodeAdminV2_(p.lat, p.lng);
      } catch (e) {
        const msg = String(e && e.message || e);
        if (/too many times|quota|rate/i.test(msg)) break;     // quota: stop run, do not count attempt
        res = { ok: false, reason: "EXCEPTION: " + msg.slice(0, 80) };
      }

      const att = attempts + 1;
      if (res.ok) {
        const status2 = res.country !== "GR" ? "OUTSIDE_GR" : (res.region ? "DONE" : "REVIEW");
        writeRow_(sheet, rowNum, id, loc, status2 === "OUTSIDE_GR" ? null : res, status2, att, now, res.note);
      } else if (res.reason === "ZERO_RESULTS") {
        writeRow_(sheet, rowNum, id, loc, null, "REVIEW", att, now, "ZERO_RESULTS (offshore?)");
      } else {
        writeRow_(sheet, rowNum, id, loc, null, att >= MAX_ATTEMPTS ? "FAILED" : "RETRY", att, now, res.reason);
      }
    }
  } finally {
    lock.releaseLock();
  }
}

/** Writes E..H and L..O (never I..K) only after re-checking that row still holds the same record. */
function writeRow_(sheet, rowNum, id, loc, res, status, attempts, now, note) {
  const check = sheet.getRange(rowNum, 1, 1, COL_LOCATION).getValues()[0];
  if (check[COL_ID - 1] !== id || String(check[COL_LOCATION - 1]) !== String(loc)) return false;
  const admin = res ? [res.region, res.regUnit, res.municipality, res.community] : ["", "", "", ""];
  sheet.getRange(rowNum, COL_REGION, 1, COL_COMMUNITY - COL_REGION + 1).setValues([admin]);
  sheet.getRange(rowNum, COL_STATUS, 1, COL_NOTE - COL_STATUS + 1)
       .setValues([[status, attempts, now.toISOString(), note || ""]]);
  return true;
}

function backoffElapsed_(lastTry, attempts, now) {
  const t = lastTry ? new Date(lastTry) : null;
  if (!t || isNaN(t.getTime())) return true;
  const waitMin = BACKOFF_BASE_MIN * Math.pow(2, Math.max(0, attempts - 1));
  return (now.getTime() - t.getTime()) >= waitMin * 60000;
}

/** Accepts "lat, lng" or "lat; lng" with dot decimals only. */
function parseLatLngStrict_(input) {
  const s = String(input == null ? "" : input).trim();
  if (!s) return { ok: false, reason: "empty" };
  const m = s.match(/^(-?\d{1,2}(?:\.\d+)?)\s*[,;]\s*(-?\d{1,3}(?:\.\d+)?)$/);
  if (!m) return { ok: false, reason: "format" };
  const lat = Number(m[1]), lng = Number(m[2]);
  if (lat < -90 || lat > 90 || lng < -180 || lng > 180) return { ok: false, reason: "range" };
  return { ok: true, lat, lng };
}

function inBBox_(lat, lng) {
  return lat >= GR_BBOX.latMin && lat <= GR_BBOX.latMax && lng >= GR_BBOX.lngMin && lng <= GR_BBOX.lngMax;
}

/** Reads all levels from a single geocoder result to avoid mixing components across results. */
function reverseGeocodeAdminV2_(lat, lng) {
  const geo = Maps.newGeocoder().setLanguage("el").reverseGeocode(lat, lng);
  if (!geo || geo.status !== "OK" || !geo.results || !geo.results.length) {
    return { ok: false, reason: geo ? geo.status : "NO_RESPONSE" };
  }
  const has = (res, t) => (res.address_components || []).some(c => (c.types || []).includes(t));
  const best = geo.results.find(r => has(r, "administrative_area_level_4"))
            || geo.results.find(r => has(r, "administrative_area_level_3"))
            || geo.results[0];
  const get = (t, key) => {
    const c = (best.address_components || []).find(c => (c.types || []).includes(t));
    return c ? (c[key || "long_name"] || "") : "";
  };
  let municipality = get("administrative_area_level_4");
  const notes = [];
  if (!municipality && get("locality")) { municipality = get("locality"); notes.push("MUN_FROM_LOCALITY"); }
  const regionRaw = get("administrative_area_level_2");
  const region = normaliseRegion_(regionRaw);
  if (regionRaw && !region) notes.push("REGION_UNMAPPED:" + regionRaw);
  const out = {
    ok: true,
    country: get("country", "short_name"),
    region: region || "",
    regUnit: get("administrative_area_level_3"),
    municipality: municipality,
    community: get("administrative_area_level_5")
  };
  ["regUnit", "municipality", "community"].forEach(k => { if (!out[k]) notes.push("MISSING_" + k.toUpperCase()); });
  if (!out.region) notes.push("MISSING_REGION");
  out.note = notes.join(";");
  return out;
}

/** Maps geocoder region strings (with/without "Περιφέρεια", nominative/genitive) to the 13 official regions. */
const REGIONS_ = {
  "Ανατολική Μακεδονία και Θράκη": ["ανατολικης μακεδονιας και θρακης"],
  "Κεντρική Μακεδονία": ["κεντρικης μακεδονιας"],
  "Δυτική Μακεδονία": ["δυτικης μακεδονιας"],
  "Ήπειρος": ["ηπειρου"],
  "Θεσσαλία": ["θεσσαλιας"],
  "Ιόνια Νησιά": ["ιονιων νησων", "ιονιων νησιων"],
  "Δυτική Ελλάδα": ["δυτικης ελλαδας", "δυτικης ελλαδος"],
  "Στερεά Ελλάδα": ["στερεας ελλαδας", "στερεας ελλαδος"],
  "Αττική": ["αττικης"],
  "Πελοπόννησος": ["πελοποννησου"],
  "Βόρειο Αιγαίο": ["βορειου αιγαιου"],
  "Νότιο Αιγαίο": ["νοτιου αιγαιου"],
  "Κρήτη": ["κρητης"]
};
function fold_(s) {
  return String(s || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "")
    .toLowerCase().replace(/ς/g, "σ").replace(/\s+/g, " ").trim();
}
function normaliseRegion_(raw) {
  const f = fold_(raw).replace(/^περιφερεια\s+/, "");
  if (!f) return "";
  for (const canon in REGIONS_) {
    const forms = [fold_(canon)].concat(REGIONS_[canon].map(fold_));
    if (forms.includes(f)) return canon;
  }
  return "";
}

/** Run once to install a 5-minute trigger (the dashboard cache refreshes every 15 min anyway). */
function installTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === "enrichPendingRows") ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("enrichPendingRows").timeBased().everyMinutes(5).create();
}
