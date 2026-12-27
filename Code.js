// ============================================================
// MELEE EVENTS → GOOGLE CALENDAR SYNC
// ============================================================
// HOW TO USE:
//   1. Open script.google.com → New Project → paste this file, then create a
//      Google Calendar and set CALENDAR_ID and SPREADSHEET_ID below
//   2. Run syncMeleeEvents() once manually to authorize & test
//   3. Set a daily trigger: Triggers → Add Trigger →
//      syncMeleeEvents → Time-driven → Day timer
//
// NEW SEASON CHECKLIST:
//   Update SPREADSHEET_ID and SEASON_START, then add the old spreadsheet to the
//   "Previous calendars" list in README.md
//
// IDEMPOTENCY STRATEGY:
//   Since we have read-only access to the spreadsheet, we cannot
//   store a CalendarEventID back to the sheet. Instead, "Tournament Name"
//   is used as the primary key. On each run the script:
//     1. Loads all existing events from the calendar into a name→event map
//     2. For each sheet row: updates the matching event, or creates a new one
//     3. Deletes any calendar events whose name is no longer in the sheet
//        (handles tournaments that were removed or renamed). Events that start
//        before SEASON_START are never loaded, updated or deleted.
//
//   IMPORTANT: Tournament names must be unique in the sheet. If two rows
//   share the same tournament name, only the last one is synced.
//
// FAILURES:
//   Anything that needs attention throws, so Apps Script emails the trigger owner.
//
// EXPECTED COLUMNS (found by name, order doesn't matter):
//   Tournament Name | Start Date | End Date | Week | Region |
//   Subregion | City | Organizer | start.gg
// ============================================================

// --- CONFIGURATION -----------------------------------------------------------

const REPO_LINK      = "https://github.com/nvelaborja/ssbm-public-calendar";
const SPREADSHEET_ID = "1DHQm5vcQ_U3bKB_NnXhnX-q2Nxn4TztbTxXCB_d2Wjk";
const SHEET_NAME     = "View only Melee events";
// Looked up by ID because another calendar could share the name.
// Find yours under Calendar settings → Integrate calendar.
const CALENDAR_ID    = "5fd0068893ffb45d19e8b6dbedb7572b66ea57a6aecbb8ed824a08904f720d2c@group.calendar.google.com";
const CONTACT_EMAIL  = "n.velaborja@gmail.com";

// The exact header text the script looks for (case-insensitive).
// If the sheet renames a column, update the value here.
const EXPECTED_HEADERS = {
  TOURNAMENT: "tournament name",
  DATE_START: "start date",
  DATE_END:   "end date",
  REGION:     "region",
  SUBREGION:  "subregion",
  CITY:       "city",
  ORGANIZER:  "organizer",
  STARTGG:    "start.gg",
};

// How far down to search for the header row before giving up
const MAX_HEADER_SCAN_ROWS = 20;

// Each spreadsheet only lists one season, so anything starting before it must be
// left alone or the sync would delete the history of previous seasons.
// Update this together with SPREADSHEET_ID every year.
const SEASON_START = new Date(2027, 0, 1);

const CALENDAR_SCAN_YEARS_FORWARD = 3;

// A broken or half-loaded sheet looks like a mass cancellation, so one run refuses to delete
// more than the larger of these two. Raise them temporarily if a large removal is intended.
const MAX_DELETIONS          = 5;
const MAX_DELETION_FRACTION  = 0.25;

// -----------------------------------------------------------------------------

/**
 * Main entry point. Safe to run repeatedly — creates, updates, or deletes
 * calendar events to stay in sync with the sheet.
 */
function syncMeleeEvents() {
  const runStart = new Date();
  log_("INFO", `===== Sync started at ${runStart.toISOString()} =====`);

  // --- Open spreadsheet ---
  let spreadsheet;
  try {
    spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
  } catch (e) {
    fail_(`Could not open spreadsheet ID "${SPREADSHEET_ID}". ` +
          `Verify the ID is correct and this script has been granted access. ` +
          `Error: ${e.message}`);
  }

  // --- Find sheet ---
  const sheet = spreadsheet.getSheetByName(SHEET_NAME);
  if (!sheet) {
    fail_(`Sheet "${SHEET_NAME}" not found. ` +
          `Available sheets: [${spreadsheet.getSheets().map(s => '"' + s.getName() + '"').join(", ")}]. ` +
          `Update SHEET_NAME in the config if the tab was renamed.`);
  }

  // --- Locate header row dynamically ---
  const headerInfo = findHeaderRow_(sheet);
  if (!headerInfo) {
    fail_(`Could not find a header row containing "${EXPECTED_HEADERS.TOURNAMENT}" ` +
          `in the first ${MAX_HEADER_SCAN_ROWS} rows of sheet "${SHEET_NAME}". ` +
          `Make sure a cell contains exactly "${EXPECTED_HEADERS.TOURNAMENT}" (case-insensitive). ` +
          `If the column was renamed, update EXPECTED_HEADERS.TOURNAMENT in the config.`);
  }

  const { headerRowIndex, colMap } = headerInfo;
  log_("INFO", `Header row found at sheet row ${headerRowIndex + 1}.`);
  log_("INFO", `Column mapping (0-based indices): ${JSON.stringify(colMap)}`);

  // --- Validate all required columns exist ---
  const missingCols = Object.entries(EXPECTED_HEADERS)
    .filter(([key]) => colMap[key] === undefined)
    .map(([, label]) => `"${label}"`);

  if (missingCols.length > 0) {
    fail_(`The following expected column headers were NOT found in the header row: ` +
          `[${missingCols.join(", ")}]. ` +
          `Check that each header exists in the sheet exactly as shown (case-insensitive). ` +
          `If a column was renamed, update EXPECTED_HEADERS in the config to match.`);
  }

  // --- Open calendar ---
  const calendar = getCalendar_();

  // --- Load all existing calendar events into a name→event map ---
  // This is the core of the idempotency strategy: we match by title.
  const { eventsByName, duplicates } = loadCalendarEvents_(calendar);
  log_("INFO", `Loaded ${Object.keys(eventsByName).length} existing event(s) from calendar.`);

  // --- Read all data rows from the sheet ---
  const lastRow      = sheet.getLastRow();
  const firstDataRow = headerRowIndex + 2; // 1-indexed

  // An empty tab still goes through the deletion guard below, which reports it
  const numDataRows = Math.max(0, lastRow - firstDataRow + 1);
  const numCols     = sheet.getLastColumn();
  const allData     = numDataRows ? sheet.getRange(firstDataRow, 1, numDataRows, numCols).getValues() : [];

  log_("INFO", `Processing ${numDataRows} data row(s) from sheet row ${firstDataRow}.`);

  // Track which tournament names we've seen in the sheet this run,
  // so we can delete calendar events that are no longer present.
  const seenInSheet = new Set();

  // Creating an event per duplicate row would leave extras behind, so only the last row counts
  const lastRowByName = new Map(allData.map((row, i) => [cellStr_(row, colMap.TOURNAMENT), i]));
  const timeZone = spreadsheet.getSpreadsheetTimeZone();

  let created = 0, updated = 0, skipped = 0, errors = 0;

  allData.forEach((row, i) => {
    const sheetRow = firstDataRow + i;

    try {
      const tournament = cellStr_(row, colMap.TOURNAMENT);
      const startRaw   = row[colMap.DATE_START];
      const endRaw     = row[colMap.DATE_END];
      const region     = cellStr_(row, colMap.REGION);
      const subregion  = cellStr_(row, colMap.SUBREGION);
      const city       = cellStr_(row, colMap.CITY);
      const organizer  = cellStr_(row, colMap.ORGANIZER);
      const startGG    = cellStr_(row, colMap.STARTGG);

      // Silently skip fully empty rows
      if (!tournament && !startRaw) { skipped++; return; }

      // Warn and skip rows missing the tournament name (our primary key)
      if (!tournament) {
        log_("WARN", `Row ${sheetRow}: Skipping — "Tournament Name" is empty. ` +
                     `Start Date: "${startRaw}", City: "${city}". ` +
                     `Add a tournament name to include this event in the calendar.`);
        skipped++; return;
      }

      // Recorded before any validation so a half-edited row never deletes its event
      seenInSheet.add(tournament);

      if (lastRowByName.get(tournament) !== i) {
        log_("WARN", `Row ${sheetRow}: Duplicate tournament name "${tournament}" — ` +
                     `only row ${firstDataRow + lastRowByName.get(tournament)} is synced. ` +
                     `Tournament names must be unique for the sync to work correctly.`);
        skipped++; return;
      }

      // Warn and skip rows missing a start date
      if (!startRaw) {
        log_("WARN", `Row ${sheetRow}: Skipping "${tournament}" — "Start Date" is empty. ` +
                     `Any existing event is left unchanged until a start date is provided.`);
        skipped++; return;
      }

      // Parse start date
      let startDate = parseDate_(startRaw, timeZone);
      if (!startDate) {
        log_("ERROR", `Row ${sheetRow}: Cannot sync "${tournament}" — ` +
                      `failed to parse Start Date: "${startRaw}" (type: ${typeof startRaw}). ` +
                      `Expected a date-formatted cell, "YYYY-MM-DD", or "Month D, YYYY". ` +
                      `Fix the cell in the sheet to resolve this.`);
        errors++; return;
      }

      // Parse end date (optional, falls back to same day as start)
      let endDate = endRaw ? parseDate_(endRaw, timeZone) : null;
      if (endRaw && !endDate) {
        log_("WARN", `Row ${sheetRow}: Could not parse End Date "${endRaw}" for "${tournament}". ` +
                     `Treating as a single-day event.`);
      }
      if (!endDate) endDate = new Date(startDate);

      if (endDate < startDate) {
        log_("WARN", `Row ${sheetRow}: End Date (${fmtDate_(endDate)}) is before Start Date ` +
                     `(${fmtDate_(startDate)}) for "${tournament}" — looks like a data entry error. ` +
                     `Swapping them to correct the event dates.`);
        [startDate, endDate] = [endDate, startDate];
      }

      // Events this old are never loaded back, so creating one would add a new copy on every run
      if (startDate < SEASON_START) {
        log_("WARN", `Row ${sheetRow}: Skipping "${tournament}" — starts before the season ` +
                     `(${fmtDate_(startDate)}).`);
        skipped++; return;
      }

      // Google Calendar all-day events: end date must be the day AFTER the last day
      const calEndDate = new Date(endDate);
      calEndDate.setDate(calEndDate.getDate() + 1);

      const locationStr = city; // Calendar location field: city only
      const description = buildDescription_(startDate, endDate, region, subregion, city, organizer, startGG);

      // --- Match against existing calendar event by tournament name ---
      const existing = eventsByName[tournament];

      if (existing) {
        // Compare existing values — only write fields that have actually changed
        const existingStart = existing.getAllDayStartDate();
        const existingEnd   = existing.getAllDayEndDate(); // exclusive end per Calendar API
        const existingLoc   = existing.getLocation();
        const existingDesc  = existing.getDescription();

        const startChanged = !existingStart || existingStart.toDateString() !== startDate.toDateString();
        const endChanged   = !existingEnd   || existingEnd.toDateString()   !== calEndDate.toDateString();
        const locChanged   = existingLoc  !== locationStr;
        const descChanged  = existingDesc !== description;

        if (startChanged || endChanged || locChanged || descChanged) {
          if (startChanged || endChanged) existing.setAllDayDates(startDate, calEndDate);
          if (locChanged)                 existing.setLocation(locationStr);
          if (descChanged)                existing.setDescription(description);

          const changes = [
            startChanged || endChanged ? "dates" : null,
            locChanged                 ? "location" : null,
            descChanged                ? "description" : null,
          ].filter(Boolean).join(", ");

          updated++;
          log_("INFO", `Row ${sheetRow}: Updated "${tournament}" — changed: ${changes}`);
        } else {
          skipped++;
          log_("INFO", `Row ${sheetRow}: No changes for "${tournament}" — skipping`);
        }
      } else {
        // Create a new event
        calendar.createAllDayEvent(tournament, startDate, calEndDate, {
          description: description,
          location:    locationStr,
        });
        created++;
        log_("INFO", `Row ${sheetRow}: Created "${tournament}" (${fmtDate_(startDate)}–${fmtDate_(endDate)})`);
      }

    } catch (e) {
      log_("ERROR", `Row ${sheetRow}: Unexpected error — ${e.message} | Stack: ${e.stack}`);
      errors++;
    }
  });

  // --- Delete calendar events that are no longer in the sheet ---
  const stale = Object.entries(eventsByName)
    .filter(([name]) => !seenInSheet.has(name))
    .map(([, event]) => event)
    .concat(duplicates);

  const eventCount     = Object.keys(eventsByName).length + duplicates.length;
  const deletionLimit  = Math.max(MAX_DELETIONS, Math.floor(eventCount * MAX_DELETION_FRACTION));
  const sheetLooksEmpty = seenInSheet.size === 0 && stale.length > 0;
  const refuseDeletion  = sheetLooksEmpty || stale.length > deletionLimit;

  let deleted = 0;
  if (!refuseDeletion) {
    for (const event of stale) {
      const name = event.getTitle();
      try {
        event.deleteEvent();
        deleted++;
        log_("INFO", `Deleted stale calendar event: "${name}"`);
      } catch (e) {
        log_("ERROR", `Failed to delete stale event "${name}": ${e.message}`);
        errors++;
      }
    }
  }

  const elapsed = ((new Date() - runStart) / 1000).toFixed(1);
  log_("INFO", `===== Sync finished in ${elapsed}s | ` +
               `Created: ${created} | Updated: ${updated} | ` +
               `Deleted: ${deleted} | Skipped: ${skipped} | Errors: ${errors} =====`);

  if (refuseDeletion) {
    fail_(`Refused to delete ${stale.length} of ${eventCount} event(s): ` +
          `${stale.map(e => `"${e.getTitle()}"`).join(", ")}. ` +
          `Check the sheet. If the removal is intended, delete them by hand or raise MAX_DELETIONS.`);
  }

  if (errors > 0) {
    fail_(`${errors} row(s) or event(s) had errors. Review the [ERROR] log entries above. ` +
          `Common causes: unparseable dates, or column headers that no longer ` +
          `match EXPECTED_HEADERS in the script config.`);
  }
}


// ---- HELPERS ----------------------------------------------------------------

/**
 * Loads this season's events, keyed by title. Any extra event sharing a title
 * is returned separately so it can be cleaned up.
 *
 * Errors are not caught: an empty result would recreate every event.
 */
function loadCalendarEvents_(calendar) {
  const now    = new Date();
  const future = new Date(now.getFullYear() + CALENDAR_SCAN_YEARS_FORWARD, now.getMonth(), now.getDate());

  const eventsByName = {};
  const duplicates   = [];
  for (const event of getSeasonEvents_(calendar, future)) {
    const title = event.getTitle();
    if (eventsByName[title]) {
      log_("WARN", `Duplicate calendar event found with title "${title}".`);
      duplicates.push(event);
    } else {
      eventsByName[title] = event;
    }
  }

  return { eventsByName, duplicates };
}

/**
 * getEvents() also returns events that merely overlap the range, so filter on
 * the start date to keep late-December events from the previous season.
 */
function getSeasonEvents_(calendar, until) {
  return calendar.getEvents(SEASON_START, until)
    .filter(e => e.isAllDayEvent() && e.getAllDayStartDate() >= SEASON_START);
}

/**
 * Scans the sheet to find the header row, identified by the presence of
 * EXPECTED_HEADERS.TOURNAMENT (case-insensitive).
 * Returns { headerRowIndex (0-based), colMap } or null if not found.
 * colMap keys match EXPECTED_HEADERS keys; values are 0-based column indices.
 */
function findHeaderRow_(sheet) {
  const numCols  = sheet.getLastColumn();
  const scanRows = Math.min(MAX_HEADER_SCAN_ROWS, sheet.getLastRow());
  if (scanRows === 0 || numCols === 0) return null;

  const scanData = sheet.getRange(1, 1, scanRows, numCols).getValues();

  for (let r = 0; r < scanData.length; r++) {
    const normalizedRow = scanData[r].map(cell => String(cell).trim().toLowerCase());

    if (normalizedRow.indexOf(EXPECTED_HEADERS.TOURNAMENT) === -1) continue;

    // Found the header row — map all expected column headers
    const colMap = {};
    for (const [key, label] of Object.entries(EXPECTED_HEADERS)) {
      const idx = normalizedRow.indexOf(label);
      if (idx !== -1) colMap[key] = idx;
    }
    return { headerRowIndex: r, colMap };
  }

  return null;
}

/**
 * Builds the calendar event description.
 */
function buildDescription_(startDate, endDate, region, subregion, city, organizer, startGG) {
  const lines = [];

  const startStr = fmtDate_(startDate);
  const endStr   = fmtDate_(endDate);
  lines.push(startStr === endStr ? `Date: ${startStr}` : `Dates: ${startStr} – ${endStr}`);

  if (city)      lines.push(`Location: ${city}`);

  const regionStr = [subregion, region].filter(Boolean).join(", ");
  if (regionStr) lines.push(`Region: ${regionStr}`);

  if (organizer) lines.push(`Organizer: ${organizer}`);
  if (startGG)   lines.push(`Bracket: ${startGG}`);

  lines.push("");
  lines.push(`This calendar is synced from the public smash calendar. Source: ${REPO_LINK}`);
  lines.push("");
  lines.push(`Notice something wrong with this calendar? Open an issue at ${REPO_LINK}/issues/new or reach out to ${CONTACT_EMAIL} and I'll get it fixed. Eventually.`);
  lines.push("");
  lines.push(`<3 Wasp`);

  return lines.join("\n");
}

/**
 * Returns a trimmed string from row at 0-based colIdx. Returns "" if absent.
 */
function cellStr_(row, colIdx) {
  if (colIdx === undefined || colIdx === null) return "";
  return String(row[colIdx] || "").trim();
}

/**
 * Formats a Date as "MMM dd, yyyy" using the script's timezone.
 */
function fmtDate_(d) {
  if (!d || !(d instanceof Date) || isNaN(d.getTime())) return String(d);
  return Utilities.formatDate(d, Session.getScriptTimeZone(), "MMM dd, yyyy");
}

/**
 * Parses a date value into a plain Date at midnight LOCAL time.
 * Handles: Date objects (from Sheets), serial numbers, and date strings.
 * Returns null if the value cannot be parsed.
 *
 * TIMEZONE NOTE: a date cell is midnight in the spreadsheet's timezone, which
 * can differ from the script's, so the calendar day is read in the former.
 */
function parseDate_(raw, timeZone) {
  if (!raw) return null;

  if (raw instanceof Date) {
    if (isNaN(raw.getTime())) return null;
    return dateFromIso_(Utilities.formatDate(raw, timeZone, "yyyy-MM-dd"));
  }

  if (typeof raw === "number") {
    if (raw <= 0) return null;
    // Sheets serial: days since Dec 30 1899, always treat as UTC day boundary
    const d = new Date(Date.UTC(1899, 11, 30) + raw * 86400000);
    return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate());
  }

  const s = String(raw).trim();
  if (!s) return null;
  // new Date() would read a bare ISO date as UTC midnight, which is the previous day in the Americas
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return dateFromIso_(s);

  const attempt = new Date(s);
  if (isNaN(attempt.getTime())) return null;
  return new Date(attempt.getFullYear(), attempt.getMonth(), attempt.getDate());
}

function dateFromIso_(isoDate) {
  const [year, month, day] = isoDate.split("-").map(Number);
  return new Date(year, month - 1, day);
}

function getCalendar_() {
  const calendar = CalendarApp.getCalendarById(CALENDAR_ID);
  if (!calendar) {
    fail_(`Calendar "${CALENDAR_ID}" not found. Verify CALENDAR_ID and that this account can edit it.`);
  }
  return calendar;
}

/**
 * Structured logger. Prefixes each line with [LEVEL].
 */
function log_(level, message) {
  Logger.log(`[${level}] ${message}`);
}

function fail_(message) {
  log_("FATAL", message);
  throw new Error(message);
}


// ---- OPTIONAL: MANUAL RESET -------------------------------------------------

/**
 * Deletes this season's events from the Melee calendar.
 * Use this for a clean slate if something goes badly wrong.
 * After running this, syncMeleeEvents() will recreate everything from scratch.
 *
 * !! Run MANUALLY only. Never put this on a trigger. !!
 */
function resetCalendar() {
  log_("INFO", "Starting full calendar reset...");

  const cal    = getCalendar_();
  const future = new Date(new Date().getFullYear() + 5, 0, 1);
  const events = getSeasonEvents_(cal, future);

  events.forEach(e => e.deleteEvent());
  log_("INFO", `Deleted ${events.length} event(s) from "${cal.getName()}".`);
  log_("INFO", `Reset complete. Run syncMeleeEvents() to repopulate from the sheet.`);
}