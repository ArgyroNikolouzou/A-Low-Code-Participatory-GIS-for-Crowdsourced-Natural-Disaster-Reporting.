/**
 * FINAL (Solution B): Time-driven trigger every 1 minute
 * Fills columns E–H for new or incomplete records.
 * Never modifies column D (Location).
 */

const SHEET_NAME = "Sheet1";
const HEADER_ROW = 1;

const COL_LOCATION = 4;       // D
const COL_REGION = 5;         // E
const COL_REGIONAL_UNIT = 6;  // F
const COL_MUNICIPALITY = 7;   // G
const COL_COMMUNITY = 8;      // H

const MAX_ROWS_PER_RUN = 20; // Prevents excessive quota usage

function fillAdministrativeLevelsEveryMinute() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return;

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) throw new Error("Sheet not found: " + SHEET_NAME);

    const lastRow = sheet.getLastRow();
    if (lastRow <= HEADER_ROW) return;

    const startRow = HEADER_ROW + 1;
    const numRows = lastRow - HEADER_ROW;

    // Read only columns D–H
    const range = sheet.getRange(
      startRow,
      COL_LOCATION,
      numRows,
      COL_COMMUNITY - COL_LOCATION + 1
    );

    const rows = range.getValues(); // [[D, E, F, G, H], ...]

    const updates = [];

    for (let i = 0; i < rows.length; i++) {
      const [location, region, regionalUnit, municipality, community] = rows[i];

      if (!isValidLatLong_(location)) continue;

      const needsFill = (
        !region ||
        !regionalUnit ||
        !municipality ||
        community === null ||
        community === ""
      );

      if (!needsFill) continue;

      updates.push({ row: startRow + i, location });

      if (updates.length >= MAX_ROWS_PER_RUN) break;
    }

    // Reverse geocode and write only to columns E–H
    for (const update of updates) {
      const result = reverseGeocodeAdministrativeLevels_(update.location);

      if (result.ok) {
        sheet.getRange(update.row, COL_REGION, 1, 4).setValues([[
          result.region,
          result.regionalUnit,
          result.municipality,
          result.community // Only administrative_area_level_5 or ""
        ]]);
      }
    }

  } finally {
    lock.releaseLock();
  }
}

function reverseGeocodeAdministrativeLevels_(latLng) {
  const parsed = parseLatLng_(latLng);

  if (!parsed.ok) {
    return { ok: false, reason: parsed.reason };
  }

  const geo = Maps.newGeocoder()
    .setLanguage("en")
    .reverseGeocode(parsed.lat, parsed.lng);

  if (!geo || geo.status !== "OK" || !geo.results?.length) {
    return {
      ok: false,
      reason: "Geocoder status: " + (geo ? geo.status : "NO_RESPONSE")
    };
  }

  let region = "";
  let regionalUnit = "";
  let municipality = "";
  let community = "";

  for (const result of geo.results) {
    for (const component of (result.address_components || [])) {
      const types = component.types || [];
      const name = component.long_name || "";

      // Region = administrative_area_level_2
      if (types.includes("administrative_area_level_2") && !region) {
        region = name;
      }

      // Regional Unit = administrative_area_level_3
      if (types.includes("administrative_area_level_3") && !regionalUnit) {
        regionalUnit = name;
      }

      // Municipality = administrative_area_level_4 (fallback: locality)
      if (types.includes("administrative_area_level_4") && !municipality) {
        municipality = name;
      }

      if (types.includes("locality") && !municipality) {
        municipality = name;
      }

      // Community = administrative_area_level_5 only
      if (types.includes("administrative_area_level_5") && !community) {
        community = name;
      }
    }
  }

  return {
    ok: true,
    region,
    regionalUnit,
    municipality,
    community: community || ""
  };
}

function isValidLatLong_(location) {
  return parseLatLng_(location).ok;
}

function parseLatLng_(input) {
  let value = String(input).trim().replace(";", ",");

  if (!value) {
    return { ok: false, reason: "Empty location" };
  }

  const parts = value.split(",");

  if (parts.length !== 2) {
    return { ok: false, reason: "Expected format: 'lat, lng'" };
  }

  const lat = parseFloat(parts[0].trim());
  const lng = parseFloat(parts[1].trim());

  if (!isFinite(lat) || !isFinite(lng)) {
    return { ok: false, reason: "Invalid numeric coordinates" };
  }

  if (lat < -90 || lat > 90 || lng < -180 || lng > 180) {
    return { ok: false, reason: "Coordinates out of range" };
  }

  if (Math.abs(lat) < 1e-9 && Math.abs(lng) < 1e-9) {
    return { ok: false, reason: "Invalid coordinates (0,0)" };
  }

  return { ok: true, lat, lng };
}