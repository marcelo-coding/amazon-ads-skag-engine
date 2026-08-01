// ====================================================
// SKAG No-Spend Optimization Engine (MULTI-ACCOUNT, HORIZONTAL)
//
// Accounts tab = horizontal dashboard, one row per account.
//   Row 1 = title bar
//   Row 2 = section header bands (ACCOUNT SETTINGS | NO-SPEND
//           PASS SETTINGS | STATUS) — colored bands spanning
//           groups of columns, matching the Config tab look.
//   Row 3 = column headers
//   Rows 4..200 = one account per row
//
//   Per-account overrides for Lookback, Bid Offset, CPC Cap,
//   Include/Exclude Filter — so one account can run at $0.05
//   while another runs at $0.10.
//   Killswitch: column F — "PAUSED" skips the account entirely, any other
//   value (including empty or ENABLED) runs it. Applies to ALL optimization
//   types, not just No-Spend.
//   Per-account Run Now: click checkbox in column G of that row.
//
// Logs tab = one row per pipeline run (date | name | link).
// ====================================================

// Credentials live in Script Properties (File > Project properties > Script properties),
// never in source, so the sheet can be shared without exposing the LWA app.
const _PROPS = PropertiesService.getScriptProperties();
const CLIENT_ID = _PROPS.getProperty("ADS_CLIENT_ID");
const CLIENT_SECRET = _PROPS.getProperty("ADS_CLIENT_SECRET");
const REFRESH_TOKEN = _PROPS.getProperty("ADS_REFRESH_TOKEN");
const API_BASE = "https://advertising-api.amazon.com";

// Amazon SP campaign name hard limit. PUT /sp/campaigns rejects anything
// longer than this. _rebuildCampaignName progressively shortens names that
// would exceed it.
const CAMPAIGN_NAME_LIMIT = 128;

// ---- Accounts tab layout (column indices, 1-based) ----
// ACCOUNT SETTINGS (1..7) | SKAG OPTIMIZATION (8) | PASS SETTINGS (9..13) | STATUS (14..23)
const ACCT_COL = {
  NAME: 1,            // A
  PROFILE_ID: 2,      // B
  ASIN: 3,            // C
  ASIN_EXCLUDE: 4,    // D
  REGION: 5,          // E
  KILLSWITCH: 6,      // F — PAUSED = skip, anything else = run (applies to all 3 passes)
  RUN_NOW: 7,         // G
  OPT_TYPE: 8,        // H — which pass runs: No Spend / Spend TOS / Spend ROS and PDP
  LOOKBACK: 9,        // I
  BID_OFFSET: 10,     // J
  CPC_CAP: 11,        // K
  INCLUDE_FILTER: 12, // L
  EXCLUDE_FILTER: 13, // M
  STEP1: 14,          // N
  STEP2: 15,          // O
  STEP3: 16,          // P
  STEP4: 17,          // Q
  STEP5: 18,          // R
  STEP6: 19,          // S
  STEP7: 20,          // T
  LAST_RUN: 21,       // U
  LAST_RESULT: 22,    // V
  DETAILS: 23,        // W
};
const ACCT_LAST_COL = 23;

const ACCT_TITLE_ROW = 1;
const ACCT_SECTION_ROW = 2;
const ACCT_HEADER_ROW = 3;
const ACCT_FIRST_DATA_ROW = 4;
const ACCT_LAST_DATA_ROW = 200;

// Section bands. OPT_TYPE is its own single-cell section between Run Now and
// PASS SETTINGS (the per-account tuning knobs that apply to whichever pass is
// selected — CPC Cap / Include / Exclude / Lookback / Offset are all shared).
const ACCT_SECTIONS = [
  { name: "ACCOUNT SETTINGS",  firstCol: 1,  lastCol: 7,  color: "#FCE4D6" }, // peach
  { name: "SKAG OPTIMIZATION", firstCol: 8,  lastCol: 8,  color: "#FFF2CC" }, // light yellow
  { name: "PASS SETTINGS",     firstCol: 9,  lastCol: 13, color: "#DEEBF7" }, // light blue
  { name: "STATUS",            firstCol: 14, lastCol: 23, color: "#E2EFDA" }, // light green
];

// Allowed values for the Optimization Type column. Three non-overlapping passes
// that partition SKAG campaigns by data source so the same campaign is never
// optimized twice in one day:
//   No Spend SKAG       — $0 spend campaigns in the lookback window
//   Spend SKAG TOS      — has TOS clicks → new bid = TOS CPC
//   Spend SKAG ROS and PDP — TOS clicks == 0 but PDP/ROS clicks > 0
//                            → new bid = (PDP + ROS combined CPC) - $0.05
const OPT_TYPE_NO_SPEND     = "No Spend SKAG";
const OPT_TYPE_SPEND_TOS    = "Spend SKAG TOS";
const OPT_TYPE_SPEND_ROSPDP = "Spend SKAG ROS and PDP";
const OPT_TYPES = [OPT_TYPE_NO_SPEND, OPT_TYPE_SPEND_TOS, OPT_TYPE_SPEND_ROSPDP];

const STEP_LABELS = {
  1: "Authenticate",
  2: "List Campaigns",
  3: "Download Report",
  4: "Filter Campaigns",
  5: "Get Bid Recs",
  6: "Apply Bids",
  7: "Apply Campaigns",
};

const STEP_STATUS_COLORS = {
  "Pending": "#F2F2F2",
  "Running": "#BDD7EE",
  "Operational": "#C6EFCE",
  "Failed": "#FFC7CE",
  "Skipped": "#FFFFCC",
};

// ====================================================
// HELPERS
// ====================================================
function getSheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return sh;
}

// Run Log schema (per-account standalone sheet). Both passes write to the same
// per-account sheet; the Pass column says which one wrote each row. Cols 13-16
// added 2026-04-14 to capture the CPC source so you can tell from the log alone
// whether a spend-pass bid came from TOS CPC or PDP/ROS-0.05, without having to
// cross-reference the ephemeral Spend Bid Recs tab. Col 17 "Camp State" added
// same day to flag rows whose campaign was PAUSED at run time (day-parting
// tool manages state; we optimize paused campaigns so bids are fresh when
// they come back on, but never touch the state). Legacy sheets are migrated
// in place by _ensureRunLogHeader — historical rows stay blank in new cols.
const RUN_LOG_HEADER = [
  "Date", "Time", "Account", "Pass", "Keyword",
  "Old Bid", "New Bid", "TOS %", "High Bid", "Status",
  "Before Name", "After Name",
  "Mode", "Source", "TOS CPC", "PDP/ROS CPC",
  "Camp State",
];
const RUN_LOG_WIDTHS = [100, 80, 160, 110, 220, 80, 80, 70, 80, 90, 360, 360, 80, 120, 80, 100, 90];

// Ensures the given Run Log sheet has the current 12-col header. Migrates
// legacy 9-col sheets in place (overwriting row 1 only — historical data rows
// are left untouched, they just have empty Pass / Before Name / After Name).
function _ensureRunLogHeader(sh) {
  const lastCol = sh.getLastColumn();
  let needsRewrite = lastCol < RUN_LOG_HEADER.length;
  if (!needsRewrite) {
    const cur = sh.getRange(1, 1, 1, RUN_LOG_HEADER.length).getValues()[0];
    for (let i = 0; i < RUN_LOG_HEADER.length; i++) {
      if (String(cur[i] || "").trim() !== RUN_LOG_HEADER[i]) { needsRewrite = true; break; }
    }
  }
  if (!needsRewrite) return;
  sh.getRange(1, 1, 1, RUN_LOG_HEADER.length).setValues([RUN_LOG_HEADER])
    .setFontWeight("bold").setBackground("#2F5496").setFontColor("white");
  sh.setFrozenRows(1);
  for (let i = 0; i < RUN_LOG_WIDTHS.length; i++) sh.setColumnWidth(i + 1, RUN_LOG_WIDTHS[i]);
}

// Returns the Run Log sheet for a given account — a STANDALONE external Google
// Sheet, ONE persistent file per account. First call ever for an account creates
// a new spreadsheet named "Run Log {accountName}", seeds its header, and adds a
// row to the Logs index (in the main spreadsheet) linking to it. Subsequent
// calls reopen the same sheet via the Sheet ID stored in Logs col C, so each
// account always has exactly one Run Log file that grows over time.
function getAccountRunLogSheet(account) {
  const accountName = account.name;
  const sheetName = "Run Log " + accountName;
  const mainSs = SpreadsheetApp.getActiveSpreadsheet();

  // Ensure the Logs index tab exists with the right header.
  // Schema: Account | Run Log | Sheet ID | Last Updated
  const logsSh = mainSs.getSheetByName("Logs") || mainSs.insertSheet("Logs");
  let needsHeader = logsSh.getLastRow() === 0;
  if (!needsHeader) {
    const firstHeader = String(logsSh.getRange(1, 1).getValue() || "").trim();
    if (firstHeader !== "Account") needsHeader = true; // legacy date-based schema
  }
  if (needsHeader) {
    if (logsSh.getLastRow() > 0) logsSh.clear();
    logsSh.getRange(1, 1, 1, 4).setValues([["Account", "Run Log", "Sheet ID", "Last Updated"]])
      .setFontWeight("bold").setBackground("#2F5496").setFontColor("white");
    logsSh.setFrozenRows(1);
    logsSh.setColumnWidth(1, 200);
    logsSh.setColumnWidth(2, 280);
    logsSh.setColumnWidth(3, 320);
    logsSh.setColumnWidth(4, 160);
  }

  // Look for an existing entry for this account in Logs
  const lastRow = logsSh.getLastRow();
  if (lastRow >= 2) {
    const rows = logsSh.getRange(2, 1, lastRow - 1, 3).getValues();
    for (let i = 0; i < rows.length; i++) {
      const rowAccount = String(rows[i][0] || "").trim();
      const existingId = rows[i][2] ? String(rows[i][2]).trim() : "";
      if (rowAccount === accountName && existingId) {
        // Touch Last Updated and return the existing sheet (header migrated if needed)
        logsSh.getRange(i + 2, 4).setValue(now());
        const sh = SpreadsheetApp.openById(existingId).getSheets()[0];
        _ensureRunLogHeader(sh);
        return sh;
      }
    }
  }

  // Create a brand-new standalone spreadsheet for this account
  const newSs = SpreadsheetApp.create(sheetName);
  const newSh = newSs.getSheets()[0];
  newSh.setName("Run Log");
  _ensureRunLogHeader(newSh);

  // Append the account's row to the Logs index
  const newRow = logsSh.getLastRow() + 1;
  logsSh.getRange(newRow, 1).setValue(accountName);
  logsSh.getRange(newRow, 2).setFormula(
    '=HYPERLINK("' + newSs.getUrl() + '","' + sheetName + '")'
  );
  logsSh.getRange(newRow, 3).setValue(newSs.getId());
  logsSh.getRange(newRow, 4).setValue(now());

  return newSh;
}

// Append one row to an account's Run Log. Caller passes the pass label
// ("No-Spend" / "Spend") and a record with keyword, oldBid, newBid, tos, high,
// status, beforeName, afterName, plus (for spend rows) mode, source, tosCpc,
// pdpRosCpc so the log captures which CPC drove the new bid without having to
// cross-reference the ephemeral Spend Bid Recs tab.
function writeRunLogRow(logSheet, account, passLabel, rec) {
  const dateStr = Utilities.formatDate(new Date(), "America/New_York", "yyyy-MM-dd");
  const timeStr = Utilities.formatDate(new Date(), "America/New_York", "HH:mm:ss");
  logSheet.appendRow([
    dateStr, timeStr, account.name, passLabel, rec.keyword || "",
    rec.oldBid != null ? rec.oldBid : "",
    rec.newBid != null ? rec.newBid : "",
    rec.tos != null ? rec.tos : "",
    rec.high != null ? rec.high : "",
    rec.status || "Applied",
    rec.beforeName || "",
    rec.afterName || "",
    rec.mode || "",
    rec.source || "",
    rec.tosCpc != null ? rec.tosCpc : "",
    rec.pdpRosCpc != null ? rec.pdpRosCpc : "",
    rec.campState || "",
  ]);
}

function now() {
  return Utilities.formatDate(new Date(), "America/New_York", "yyyy-MM-dd HH:mm:ss");
}

// Derive the TOS placement multiplier from a base bid + Amazon's highest
// suggested bid, enforcing the +900% API ceiling. Amazon caps placement bid
// adjustments at +900% (10×), so if raw mult would exceed that we clamp to 900
// AND bump the base bid up to high/10 so the effective TOS bid still lands on
// the ceiling instead of undershooting (Option B). Side effect: PDP/ROS bids,
// which use the base directly, also rise on the affected campaign. Marc's
// rule: Spend pass only — the No-Spend bell curve shouldn't ever produce
// >900% but we call this defensively there too.
// Returns { newBid, tosMult, bumped }. bumped=true means newBid was raised.
function _deriveTosMultiplier(newBid, high) {
  if (newBid <= 0 || high <= 0) return { newBid: newBid, tosMult: 0, bumped: false };
  const rawMult = ((high / newBid) - 1) * 100;
  if (rawMult > 900) {
    return { newBid: Math.round((high / 10) * 100) / 100, tosMult: 900, bumped: true };
  }
  return { newBid: newBid, tosMult: Math.max(0, Math.round(rawMult)), bumped: false };
}

function apiHeaders(token, profileId, contentType) {
  return {
    "Authorization": "Bearer " + token,
    "Amazon-Advertising-API-ClientId": CLIENT_ID,
    "Amazon-Advertising-API-Scope": profileId,
    "Content-Type": contentType,
    "Accept": contentType,
  };
}

function lookupProfileIdByName(accountName) {
  const sh = getSheet("Profiles");
  if (sh.getLastRow() < 2) return "";
  const data = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
  for (const row of data) {
    if (row[0] && row[0].toString().trim() === accountName.trim()) {
      return String(row[1]);
    }
  }
  return "";
}

function parseAccountRow(rowData, rowNum) {
  // rowData is a 1D array of one row's cells (length ACCT_LAST_COL)
  const name = String(rowData[ACCT_COL.NAME - 1] || "").trim();
  if (!name) return null;

  const state = String(rowData[ACCT_COL.KILLSWITCH - 1] || "").trim().toUpperCase();

  let profileId = String(rowData[ACCT_COL.PROFILE_ID - 1] || "").trim();
  if (!/^\d+$/.test(profileId)) {
    const resolved = lookupProfileIdByName(name);
    if (resolved) profileId = resolved;
  }

  const cpcCapRaw = String(rowData[ACCT_COL.CPC_CAP - 1] || "NONE").toUpperCase();
  const cpcCap = cpcCapRaw === "NONE" || cpcCapRaw === "" ? null : parseFloat(cpcCapRaw);

  // Optimization Type — defaults to No Spend SKAG if blank/unknown
  let optType = String(rowData[ACCT_COL.OPT_TYPE - 1] || "").trim();
  if (OPT_TYPES.indexOf(optType) === -1) optType = OPT_TYPE_NO_SPEND;

  return {
    rowNum: rowNum,
    name: name,
    profileId: profileId,
    region: String(rowData[ACCT_COL.REGION - 1] || "US").trim().toUpperCase(),
    asin: String(rowData[ACCT_COL.ASIN - 1] || "").trim(),
    asinExclude: String(rowData[ACCT_COL.ASIN_EXCLUDE - 1] || "").trim(),
    lookbackDays: parseInt(rowData[ACCT_COL.LOOKBACK - 1]) || 14,
    bidOffset: parseFloat(rowData[ACCT_COL.BID_OFFSET - 1]) || 0.05,
    cpcCap: cpcCap,
    includeFilter: String(rowData[ACCT_COL.INCLUDE_FILTER - 1] || "SKAG").trim(),
    excludeFilter: String(rowData[ACCT_COL.EXCLUDE_FILTER - 1] || "").trim(),
    paused: state === "PAUSED",
    optType: optType,
  };
}

// ====================================================
// ACCOUNTS READER (row-based)
// ====================================================
function getEnabledAccounts() {
  const sh = getSheet("Accounts");
  const lastRow = Math.max(sh.getLastRow(), ACCT_FIRST_DATA_ROW);
  const numRows = lastRow - ACCT_FIRST_DATA_ROW + 1;
  if (numRows < 1) return [];

  const data = sh.getRange(ACCT_FIRST_DATA_ROW, 1, numRows, ACCT_LAST_COL).getValues();
  const accounts = [];
  for (let i = 0; i < data.length; i++) {
    const acct = parseAccountRow(data[i], ACCT_FIRST_DATA_ROW + i);
    if (!acct) continue;
    if (acct.paused) continue;
    accounts.push(acct);
  }
  return accounts;
}

function getAccountAtRow(rowNum) {
  if (rowNum < ACCT_FIRST_DATA_ROW) return null;
  const sh = getSheet("Accounts");
  const data = sh.getRange(rowNum, 1, 1, ACCT_LAST_COL).getValues()[0];
  return parseAccountRow(data, rowNum);
}

// ====================================================
// STATUS WRITERS
// ====================================================
function setAccountStepStatus(rowNum, stepNum, status, details) {
  const sh = getSheet("Accounts");
  const col = ACCT_COL["STEP" + stepNum];
  const cell = sh.getRange(rowNum, col);
  cell.setValue(status);
  cell.setBackground(STEP_STATUS_COLORS[status] || "#F2F2F2");
  cell.setHorizontalAlignment("center");
  if (details) cell.setNote(String(details).substring(0, 500));
  sh.getRange(rowNum, ACCT_COL.LAST_RUN).setValue(now());
  if (details) sh.getRange(rowNum, ACCT_COL.DETAILS).setValue(details);
  SpreadsheetApp.flush();
}

function resetAccountPipelineRow(rowNum) {
  const sh = getSheet("Accounts");
  for (let s = 1; s <= 7; s++) {
    const col = ACCT_COL["STEP" + s];
    sh.getRange(rowNum, col).setValue("Pending")
      .setBackground(STEP_STATUS_COLORS["Pending"])
      .setHorizontalAlignment("center").clearNote();
  }
  sh.getRange(rowNum, ACCT_COL.LAST_RESULT).clearContent();
  sh.getRange(rowNum, ACCT_COL.DETAILS).clearContent();
}

// ====================================================
// STEP 1: AUTHENTICATE (global, runs once per pipeline)
// ====================================================
function step1_authenticate() {
  console.log("🔑 Step 1: Authenticate");
  const resp = UrlFetchApp.fetch("https://api.amazon.com/auth/o2/token", {
    method: "post",
    contentType: "application/x-www-form-urlencoded",
    payload: {
      grant_type: "refresh_token",
      refresh_token: REFRESH_TOKEN,
      client_id: CLIENT_ID,
      client_secret: CLIENT_SECRET,
    },
    muteHttpExceptions: true,
  });
  const data = JSON.parse(resp.getContentText());
  if (!data.access_token) {
    throw new Error("Token refresh failed: " + resp.getContentText().substring(0, 100));
  }
  PropertiesService.getScriptProperties().setProperty("ACCESS_TOKEN", data.access_token);
  console.log("   Token OK");
  return data.access_token;
}

function getToken() {
  return PropertiesService.getScriptProperties().getProperty("ACCESS_TOKEN");
}

// ====================================================
// STEP 2: LIST SKAG CAMPAIGNS -> "Campaigns" tab (APPEND)
// ====================================================
function step2_listCampaigns(token, account) {
  // Comma-separated filters — ANY token match wins (both include and exclude).
  const includeList = (account.includeFilter || "SKAG")
    .split(",").map(s => s.trim().toUpperCase()).filter(s => s);
  const excludeList = account.excludeFilter
    ? account.excludeFilter.split(",").map(s => s.trim().toUpperCase()).filter(s => s)
    : [];
  const asinIncludeList = account.asin
    ? account.asin.split(",").map(s => s.trim().toUpperCase()).filter(s => s)
    : [];
  const asinExcludeList = account.asinExclude
    ? account.asinExclude.split(",").map(s => s.trim().toUpperCase()).filter(s => s)
    : [];
  // Overlap guard: any campaign already tagged with today's MM-dd has already
  // been optimized today by ANY pass and must be skipped. Applies to all 3 passes.
  const todayTag = Utilities.formatDate(new Date(), "America/New_York", "MM-dd");

  console.log("📦 [" + account.name + "] Step 2: List Campaigns matching [" + includeList.join(", ") + "]"
    + (excludeList.length ? " excluding [" + excludeList.join(", ") + "]" : ""));
  setAccountStepStatus(account.rowNum, 2, "Running", "Fetching...");

  const ct = "application/vnd.spCampaign.v3+json";
  const camps = [];
  let nextToken = null;

  do {
    // Include PAUSED: day-parting tools pause campaigns intraday and re-enable
    // them later. We want fresh bids ready for when they come back on, so we
    // optimize paused campaigns too. The PUT payload in step 7 / 7s only sends
    // name + dynamicBidding — no state field — so paused stays paused.
    const body = { stateFilter: { include: ["ENABLED", "PAUSED"] }, maxResults: 100 };
    if (nextToken) body.nextToken = nextToken;
    const resp = UrlFetchApp.fetch(API_BASE + "/sp/campaigns/list", {
      method: "post", headers: apiHeaders(token, account.profileId, ct),
      payload: JSON.stringify(body), muteHttpExceptions: true,
    });
    if (resp.getResponseCode() !== 200) {
      setAccountStepStatus(account.rowNum, 2, "Failed", "HTTP " + resp.getResponseCode());
      throw new Error("Campaign list failed: " + resp.getResponseCode());
    }
    const data = JSON.parse(resp.getContentText());
    for (const c of (data.campaigns || [])) {
      if (!c.name) continue;
      const upper = c.name.toUpperCase();
      if (includeList.length && !includeList.some(f => upper.includes(f))) continue;
      if (excludeList.length && excludeList.some(f => upper.includes(f))) continue;
      if (asinIncludeList.length && !asinIncludeList.some(a => upper.includes(a))) continue;
      if (asinExcludeList.some(a => upper.includes(a))) continue;
      // Skip campaigns already optimized today (MM-dd name tag)
      if (c.name.indexOf("| " + todayTag) >= 0 || c.name.indexOf("|" + todayTag) >= 0) continue;
      camps.push(c);
    }
    nextToken = data.nextToken || null;
    Utilities.sleep(300);
  } while (nextToken);

  // Append to Campaigns tab with Account column
  const sh = getSheet("Campaigns");
  if (sh.getLastRow() === 0) {
    sh.getRange("A1:E1").setValues([["Account", "Campaign ID", "Name", "State", "TOS %"]]);
    sh.getRange("A1:E1").setFontWeight("bold").setBackground("#2F5496").setFontColor("white");
    sh.setFrozenRows(1);
  }
  if (camps.length > 0) {
    const rows = camps.map(c => {
      const tos = (c.dynamicBidding?.placementBidding || []).find(p => p.placement === "PLACEMENT_TOP");
      return [account.name, c.campaignId, c.name, c.state, tos ? tos.percentage : 0];
    });
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, 5).setValues(rows);
  }

  setAccountStepStatus(account.rowNum, 2, "Operational", camps.length + " campaigns");
  console.log("   Found " + camps.length);
  return camps;
}

// ====================================================
// STEP 3: DOWNLOAD SPEND REPORT -> "Spend Data" tab (APPEND)
// ====================================================
function step3_downloadReport(token, account, skagCampIds) {
  console.log("📊 [" + account.name + "] Step 3: Download Report");
  setAccountStepStatus(account.rowNum, 3, "Running", "Requesting...");

  const ct = "application/vnd.createasyncreportrequest.v3+json";
  const today = new Date();
  const start = new Date(today);
  start.setDate(start.getDate() - account.lookbackDays);
  const fmt = (d) => Utilities.formatDate(d, "America/New_York", "yyyy-MM-dd");

  const body = {
    name: "SKAG spend " + account.name,
    startDate: fmt(start),
    endDate: fmt(today),
    configuration: {
      adProduct: "SPONSORED_PRODUCTS",
      groupBy: ["campaign"],
      columns: ["campaignId", "campaignName", "cost", "impressions", "clicks"],
      reportTypeId: "spCampaigns",
      timeUnit: "SUMMARY",
      format: "GZIP_JSON",
    },
  };

  let reportId = null;
  let lastError = "";
  for (let attempt = 0; attempt < 5; attempt++) {
    setAccountStepStatus(account.rowNum, 3, "Running", "Requesting attempt " + (attempt + 1));
    const resp = UrlFetchApp.fetch(API_BASE + "/reporting/reports", {
      method: "post", headers: apiHeaders(token, account.profileId, ct),
      payload: JSON.stringify(body), muteHttpExceptions: true,
    });
    const code = resp.getResponseCode();
    const respText = resp.getContentText();
    console.log("   Report request: HTTP " + code);

    if (code === 425 || code === 429) {
      const waitSec = 60 * (attempt + 1);
      setAccountStepStatus(account.rowNum, 3, "Running", "Throttled (" + code + "), waiting " + waitSec + "s");
      Utilities.sleep(waitSec * 1000);
      continue;
    }
    if (code === 200 || code === 202) {
      try {
        reportId = JSON.parse(respText).reportId;
        console.log("   Report ID: " + reportId);
        break;
      } catch (e) { lastError = "Parse error: " + respText.substring(0, 200); break; }
    }
    if (code === 401) {
      console.log("   Token expired, refreshing...");
      token = step1_authenticate();
      continue;
    }
    lastError = "HTTP " + code + ": " + respText.substring(0, 200);
    setAccountStepStatus(account.rowNum, 3, "Failed", lastError.substring(0, 120));
    break;
  }
  if (!reportId) {
    setAccountStepStatus(account.rowNum, 3, "Failed", lastError || "Could not request report");
    throw new Error("Report request failed: " + lastError);
  }

  // Poll
  setAccountStepStatus(account.rowNum, 3, "Running", "Polling " + reportId);
  const maxWait = 1200000;
  const startTime = Date.now();
  let wait = 30000;
  let pollCount = 0;

  while (Date.now() - startTime < maxWait) {
    Utilities.sleep(wait);
    pollCount++;
    const resp = UrlFetchApp.fetch(API_BASE + "/reporting/reports/" + reportId, {
      method: "get", headers: apiHeaders(token, account.profileId, ct), muteHttpExceptions: true,
    });
    if (resp.getResponseCode() === 429) { Utilities.sleep(60000); continue; }
    const data = JSON.parse(resp.getContentText());
    const elapsed = Math.round((Date.now() - startTime) / 1000);
    setAccountStepStatus(account.rowNum, 3, "Running", "Poll #" + pollCount + ": " + data.status + " (" + elapsed + "s)");
    console.log("   Poll #" + pollCount + ": " + data.status);

    if (data.status === "COMPLETED") {
      setAccountStepStatus(account.rowNum, 3, "Running", "Downloading...");
      const dlResp = UrlFetchApp.fetch(data.url, { muteHttpExceptions: true });
      const blob = dlResp.getBlob().setContentType("application/x-gzip");
      const rows = JSON.parse(Utilities.ungzip(blob).getDataAsString());

      // Append to Spend Data tab with Account column
      const sh = getSheet("Spend Data");
      if (sh.getLastRow() === 0) {
        sh.getRange("A1:G1").setValues([["Account", "Campaign ID", "Campaign Name", "Cost", "Impressions", "Clicks", "Is Zero Spend"]]);
        sh.getRange("A1:G1").setFontWeight("bold").setBackground("#2F5496").setFontColor("white");
        sh.setFrozenRows(1);
      }

      const skagRows = rows.filter(r => skagCampIds.has(String(r.campaignId)));
      if (skagRows.length > 0) {
        const sheetData = skagRows.map(r => [
          account.name, String(r.campaignId), r.campaignName || "",
          parseFloat(r.cost || 0), parseInt(r.impressions || 0), parseInt(r.clicks || 0),
          parseFloat(r.cost || 0) === 0 ? "YES" : "NO",
        ]);
        const startRow = sh.getLastRow() + 1;
        sh.getRange(startRow, 1, sheetData.length, 7).setValues(sheetData);
        sh.getRange(startRow, 4, sheetData.length, 1).setNumberFormat("$#,##0.00");
      }

      setAccountStepStatus(account.rowNum, 3, "Operational", skagRows.length + " rows");
      console.log("   Downloaded " + skagRows.length + " rows");
      return rows;
    }
    if (data.status === "FAILED") {
      setAccountStepStatus(account.rowNum, 3, "Failed", "Report failed");
      throw new Error("Report failed");
    }
    wait = Math.min(wait + 15000, 60000);
  }
  setAccountStepStatus(account.rowNum, 3, "Failed", "Timed out");
  throw new Error("Report timed out");
}

// ====================================================
// STEP 4: IDENTIFY ZERO-SPEND
// ====================================================
function step4_identifyZeroSpend(reportRows, campMap, account) {
  console.log("🎯 [" + account.name + "] Step 4: Zero-Spend");
  setAccountStepStatus(account.rowNum, 4, "Running", "Filtering...");
  const spendMap = {};
  for (const row of reportRows) spendMap[String(row.campaignId)] = parseFloat(row.cost || 0);
  const zeroSpendIds = Object.keys(campMap).filter(cid => (spendMap[cid] || 0) === 0);
  setAccountStepStatus(account.rowNum, 4, "Operational", zeroSpendIds.length + " / " + Object.keys(campMap).length);
  console.log("   " + zeroSpendIds.length + " zero-spend");
  return zeroSpendIds;
}

// ====================================================
// STEP 5: BID RECOMMENDATIONS -> "Bid Recs" tab (APPEND)
// ====================================================
function step5_getBidRecs(token, account, zeroSpendIds, campMap) {
  console.log("💡 [" + account.name + "] Step 5: Bid Recs");
  setAccountStepStatus(account.rowNum, 5, "Running", "Fetching keywords...");

  const ct = "application/vnd.spKeyword.v3+json";
  const allKws = [];
  for (let i = 0; i < zeroSpendIds.length; i += 50) {
    const chunk = zeroSpendIds.slice(i, i + 50);
    const resp = UrlFetchApp.fetch(API_BASE + "/sp/keywords/list", {
      method: "post", headers: apiHeaders(token, account.profileId, ct),
      payload: JSON.stringify({ campaignIdFilter: { include: chunk }, stateFilter: { include: ["ENABLED"] }, maxResults: 1000 }),
      muteHttpExceptions: true,
    });
    allKws.push(...(JSON.parse(resp.getContentText()).keywords || []));
    Utilities.sleep(300);
  }

  const kwByCamp = {};
  for (const kw of allKws) {
    if (!kwByCamp[kw.campaignId]) kwByCamp[kw.campaignId] = [];
    kwByCamp[kw.campaignId].push(kw);
  }

  const sh = getSheet("Bid Recs");
  if (sh.getLastRow() === 0) {
    sh.getRange("A1:K1").setValues([["Account", "Campaign ID", "Ad Group ID", "Keyword ID", "Keyword", "Current Bid", "Low", "Suggested", "High", "New Bid", "TOS %"]]);
    sh.getRange("A1:K1").setFontWeight("bold").setBackground("#2F5496").setFontColor("white");
    sh.setFrozenRows(1);
  }

  const bidRecCt = "application/vnd.spThemeBasedBidRecommendation.v3+json";
  let processed = 0;
  let skipped = 0;
  const total = zeroSpendIds.length;

  for (const cid of zeroSpendIds) {
    const kws = kwByCamp[cid] || [];
    if (!kws.length) continue;
    const kw = kws[0];
    processed++;
    setAccountStepStatus(account.rowNum, 5, "Running", processed + "/" + total + ": " + kw.keywordText);

    const resp = UrlFetchApp.fetch(API_BASE + "/sp/targets/bid/recommendations", {
      method: "post", headers: apiHeaders(token, account.profileId, bidRecCt),
      payload: JSON.stringify({
        recommendationType: "BIDS_FOR_EXISTING_AD_GROUP",
        adGroupId: kw.adGroupId, campaignId: cid,
        targetingExpressions: [{ type: "KEYWORD_EXACT_MATCH", value: kw.keywordText }],
      }),
      muteHttpExceptions: true,
    });
    Utilities.sleep(500);

    if (resp.getResponseCode() !== 200) {
      skipped++;
      sh.appendRow([account.name, cid, kw.adGroupId, kw.keywordId, kw.keywordText, kw.bid || 0, "", "", "", "SKIPPED", ""]);
      continue;
    }
    const data = JSON.parse(resp.getContentText());
    const recs = data.bidRecommendations || [];
    const targets = recs.length ? (recs[0].bidRecommendationsForTargetingExpressions || []) : [];
    if (!targets.length || !targets[0].bidValues || targets[0].bidValues.length < 3) {
      skipped++;
      sh.appendRow([account.name, cid, kw.adGroupId, kw.keywordId, kw.keywordText, kw.bid || 0, "", "", "", "SKIPPED", ""]);
      continue;
    }
    const bids = targets[0].bidValues;
    const low = bids[0].suggestedBid;
    const suggested = bids[1].suggestedBid;
    const high = bids[2].suggestedBid;
    let newBid = Math.round((low + account.bidOffset) * 100) / 100;
    if (account.cpcCap && newBid > account.cpcCap) newBid = account.cpcCap;
    // Defensive 900% cap enforcement. The No-Spend formula (low + offset)
    // shouldn't ever produce a mult > 900% because it's anchored to low, but
    // we call the helper anyway so the math goes through one place.
    const derived = _deriveTosMultiplier(newBid, high);
    if (derived.bumped) newBid = derived.newBid;
    const tosMult = derived.tosMult;

    sh.appendRow([account.name, cid, kw.adGroupId, kw.keywordId, kw.keywordText, kw.bid || 0, low, suggested, high, newBid, tosMult]);
  }

  setAccountStepStatus(account.rowNum, 5, "Operational", (processed - skipped) + " recs, " + skipped + " skipped");
  console.log("   Done: " + (processed - skipped) + " recs");
}

// ====================================================
// STEP 6: APPLY KEYWORD BIDS (for one account)
// ====================================================
// tabName is "Bid Recs" for the no-spend pass and "Spend Bid Recs" for the
// spend pass. Both tabs share the same first 11 columns: Account | Campaign ID
// | Ad Group ID | Keyword ID | Keyword | Current Bid | Low | Suggested | High
// | New Bid | TOS %.
function step6_applyBids(token, account, tabName) {
  if (!tabName) tabName = "Bid Recs";
  console.log("💰 [" + account.name + "] Step 6: Apply Bids (" + tabName + ")");
  setAccountStepStatus(account.rowNum, 6, "Running", "Reading recs...");

  const sh = getSheet(tabName);
  if (sh.getLastRow() <= 1) {
    setAccountStepStatus(account.rowNum, 6, "Skipped", "No recs");
    return;
  }
  const data = sh.getRange(2, 1, sh.getLastRow() - 1, 11).getValues();
  const seenKw = new Set();
  const payloads = [];
  for (const row of data) {
    if (row[0] !== account.name) continue;
    if (row[9] === "SKIPPED" || !row[9]) continue;
    const kwId = String(row[3]);
    if (seenKw.has(kwId)) continue;
    seenKw.add(kwId);
    payloads.push({ keywordId: kwId, bid: parseFloat(row[9]) });
  }
  if (payloads.length === 0) {
    setAccountStepStatus(account.rowNum, 6, "Skipped", "Nothing to apply");
    return;
  }

  setAccountStepStatus(account.rowNum, 6, "Running", "Applying " + payloads.length + "...");
  const ct = "application/vnd.spKeyword.v3+json";
  const resp = UrlFetchApp.fetch(API_BASE + "/sp/keywords", {
    method: "put", headers: apiHeaders(token, account.profileId, ct),
    payload: JSON.stringify({ keywords: payloads }), muteHttpExceptions: true,
  });
  const result = JSON.parse(resp.getContentText());
  const success = (result.keywords?.success || []).length;
  const errList = result.keywords?.error || [];
  const errors = errList.length;
  if (errors) {
    const sample = errList.slice(0, 3).map(e =>
      (e.errors?.[0]?.errorType || e.code || "?") + ": " + (e.errors?.[0]?.errorValue?.message || e.message || JSON.stringify(e).substring(0, 100))
    ).join(" | ");
    console.log("   Sample errors: " + sample);
  }
  setAccountStepStatus(account.rowNum, 6, errors === 0 ? "Operational" : "Failed", success + " OK, " + errors + " err");
  console.log("   " + success + " updated, " + errors + " errors");
}

// ====================================================
// STEP 7: APPLY CAMPAIGN UPDATES (names + TOS)
// ====================================================
//
// Name-preserving rename strategy:
// - Take the existing campaign name from campMap (fetched in step 2)
// - Strip any recognizable trailing metadata (everything from the first pipe
//   segment that looks like a date "MM-DD" or "yyyyMMdd", a match type "E",
//   or a "$bid - X% - $high" tuple)
// - Ensure the remaining prefix contains the campaign's actual ASIN (looked
//   up via /sp/productAds/list) — injected right before "SKAG" if possible
// - Ensure the remaining prefix contains the keyword (add it if missing)
// - Append fresh metadata: " | MM-DD | E | $bid - X% - $high"
// This preserves human-entered prefixes like "ACCT - SKAG - blue widget
// - Exact" while still driving the trailing metadata deterministically.

// Batch-fetch the promoted ASIN for each campaign id via /sp/productAds/list.
// Returns { campaignId: asin }. First enabled/paused ad per campaign wins.
function fetchCampaignAsins(token, account, campaignIds) {
  const result = {};
  if (!campaignIds || !campaignIds.length) return result;
  const ct = "application/vnd.spProductAd.v3+json";
  for (let i = 0; i < campaignIds.length; i += 100) {
    const batch = campaignIds.slice(i, i + 100);
    const resp = UrlFetchApp.fetch(API_BASE + "/sp/productAds/list", {
      method: "post",
      headers: apiHeaders(token, account.profileId, ct),
      payload: JSON.stringify({
        campaignIdFilter: { include: batch },
        stateFilter: { include: ["ENABLED", "PAUSED"] },
        maxResults: 500,
      }),
      muteHttpExceptions: true,
    });
    if (resp.getResponseCode() !== 200) {
      console.log("   ⚠️ productAds/list " + resp.getResponseCode() + ": " + resp.getContentText().substring(0, 200));
      continue;
    }
    const data = JSON.parse(resp.getContentText());
    for (const ad of (data.productAds || [])) {
      const cid = String(ad.campaignId);
      if (!result[cid] && ad.asin) result[cid] = ad.asin;
    }
    Utilities.sleep(300);
  }
  return result;
}

function _stripTrailingMetadata(name) {
  const parts = name.split("|").map(s => s.trim());
  // A pipe segment is metadata if it STARTS with one of our tag shapes. Using
  // "starts with" instead of "equals" is important — legacy names sometimes
  // look like "| 04-07 - IT_PRDCTS" where the MM-DD tag has garbage appended
  // after a dash. Anchoring with startsWith lets those segments (and
  // everything after) get stripped cleanly.
  const isMeta = (s) =>
    /^\d{1,2}-\d{1,2}(\b|$|\s)/.test(s) ||                   // MM-DD (with or without trailing cruft)
    /^\d{8}(\b|$)/.test(s) ||                                // yyyyMMdd (legacy)
    /^E(\b|$)/i.test(s) ||                                   // match type
    /^\$[\d.]+\s*-\s*-?\d+%\s*-\s*\$[\d.]+$/.test(s);        // $bid - X% - $high
  let cut = parts.length;
  for (let i = 0; i < parts.length; i++) {
    if (isMeta(parts[i])) { cut = i; break; }
  }
  return parts.slice(0, cut).join(" | ").trim();
}

// Build the dynamicBidding payload with all three placements explicitly set.
// TOP gets the calculated multiplier; REST_OF_SEARCH and PRODUCT_PAGE default
// to 0 unless the caller passes overrides.
function _buildDynamicBidding(tosMult, restMult, pdpMult) {
  return {
    placementBidding: [
      { placement: "PLACEMENT_TOP",            percentage: tosMult || 0 },
      { placement: "PLACEMENT_REST_OF_SEARCH", percentage: restMult || 0 },
      { placement: "PLACEMENT_PRODUCT_PAGE",   percentage: pdpMult || 0 },
    ],
    strategy: "LEGACY_FOR_SALES",
  };
}

// Shared name-rebuild helper: given the existing campaign name, the ASIN, the
// keyword, and a fresh metadata tail, produce the new name preserving any
// human-entered prefix and ensuring the ASIN/keyword are present.
//
// If the final name would exceed CAMPAIGN_NAME_LIMIT (Amazon's 128-char cap),
// progressively shorten in this order — applied ONLY when needed, not to
// names that already fit:
//   Pass 1: strip standalone match-type tokens (" - Broad", " - Exact",
//           " - Phrase") from the prefix. Keyword text is preserved even if
//           it happens to contain those words as substrings.
//   Pass 2: strip the short account prefix (and its trailing separator)
//           from the front.
//   Pass 3: shrink the metadata suffix itself — drop the match-type marker,
//           TOS multiplier, and highest suggested bid. Keeps only the date
//           and the new set bid (" | 04-14 | $3.26").
// Names that fit under the limit on the first try are untouched.
function _rebuildCampaignName(existing, asin, keyword, todayTag, newBid, tosMult, high) {
  let prefix = _stripTrailingMetadata(existing || "");
  if (!prefix) {
    const asinPart = asin ? (asin + " - ") : "";
    prefix = asinPart + "SKAG - " + keyword + " - Exact";
  }
  if (asin && !prefix.toUpperCase().includes(asin.toUpperCase())) {
    const upperPrefix = prefix.toUpperCase();
    const skagIdx = upperPrefix.indexOf("SKAG");
    if (skagIdx > 0) {
      prefix = prefix.slice(0, skagIdx) + asin + " - " + prefix.slice(skagIdx);
    } else {
      prefix = prefix + " - " + asin;
    }
  }
  if (keyword && !prefix.toUpperCase().includes(keyword.toUpperCase())) {
    prefix = prefix + " - " + keyword;
  }

  let suffix = " | " + todayTag +
    " | E | $" + newBid.toFixed(2) + " - " + tosMult + "% - $" + high.toFixed(2);
  let full = prefix + suffix;

  // Pass 1 — strip match-type tokens if over the limit. Only matches when the
  // token sits between " - " separators, before a " | " segment break, or at
  // end of prefix — so a keyword like "broad appeal handrail" won't get
  // mangled.
  if (full.length > CAMPAIGN_NAME_LIMIT) {
    prefix = prefix
      .replace(/\s*-\s*(Broad|Exact|Phrase)(?=\s*-\s|\s*\||\s*$)/gi, "")
      .replace(/\s{2,}/g, " ")
      .trim();
    full = prefix + suffix;
  }

  // Pass 2 drops the short account prefix if we are still over the limit.
  if (full.length > CAMPAIGN_NAME_LIMIT) {
    prefix = prefix.replace(/^[A-Z0-9]{2,6}\s*-\s*/i, "").trim();
    full = prefix + suffix;
  }

  // Pass 3 — shrink the metadata suffix itself. Drops the match-type "E",
  // TOS multiplier, and highest suggested bid. Keeps only the date and the
  // new set bid so the name can fit under the limit.
  if (full.length > CAMPAIGN_NAME_LIMIT) {
    suffix = " | " + todayTag + " | $" + newBid.toFixed(2);
    full = prefix + suffix;
  }

  return full;
}

function step7_applyCampaigns(token, account, campMap) {
  console.log("📝 [" + account.name + "] Step 7: Apply Campaigns");
  setAccountStepStatus(account.rowNum, 7, "Running", "Reading recs...");

  const sh = getSheet("Bid Recs");
  if (sh.getLastRow() <= 1) {
    setAccountStepStatus(account.rowNum, 7, "Skipped", "No recs");
    return;
  }
  const data = sh.getRange(2, 1, sh.getLastRow() - 1, 11).getValues();
  const todayTag = Utilities.formatDate(new Date(), "America/New_York", "MM-dd");

  // First pass: collect unique campaign IDs we're about to rename
  const toRename = [];
  const seenFirst = new Set();
  for (const row of data) {
    if (row[0] !== account.name) continue;
    if (row[9] === "SKIPPED" || !row[9]) continue;
    const cid = String(row[1]);
    if (seenFirst.has(cid)) continue;
    seenFirst.add(cid);
    toRename.push(cid);
  }

  // Fetch each campaign's real ASIN from the product ads so we can ensure
  // it ends up in the name (human-entered names are inconsistent).
  setAccountStepStatus(account.rowNum, 7, "Running", "Fetching ASINs for " + toRename.length + " camps...");
  const asinByCamp = fetchCampaignAsins(token, account, toRename);

  const seenCamp = new Set();
  const payloads = [];
  const applied = [];

  for (const row of data) {
    if (row[0] !== account.name) continue;
    if (row[9] === "SKIPPED" || !row[9]) continue;
    const cid = String(row[1]);
    if (seenCamp.has(cid)) continue;
    seenCamp.add(cid);
    const keyword = String(row[4] || "");
    const newBid = parseFloat(row[9]);
    const tosMult = parseInt(row[10]);
    const high = parseFloat(row[8]);
    const asin = asinByCamp[cid] || "";

    const existing = (campMap && campMap[cid]) ? String(campMap[cid].name || "") : "";
    const campState = (campMap && campMap[cid]) ? String(campMap[cid].state || "") : "";
    const newName = _rebuildCampaignName(existing, asin, keyword, todayTag, newBid, tosMult, high);

    payloads.push({
      campaignId: cid, name: newName,
      dynamicBidding: _buildDynamicBidding(tosMult, 0, 0),
    });
    applied.push({
      keyword: keyword, oldBid: row[5], newBid: newBid, tos: tosMult, high: high,
      beforeName: existing, afterName: newName,
      mode: "No-Spend", source: "Lowest suggested + offset",
      campState: campState,
    });
  }
  if (payloads.length === 0) {
    setAccountStepStatus(account.rowNum, 7, "Skipped", "Nothing to apply");
    return;
  }

  setAccountStepStatus(account.rowNum, 7, "Running", "Applying " + payloads.length + "...");
  const ct = "application/vnd.spCampaign.v3+json";
  const resp = UrlFetchApp.fetch(API_BASE + "/sp/campaigns", {
    method: "put", headers: apiHeaders(token, account.profileId, ct),
    payload: JSON.stringify({ campaigns: payloads }), muteHttpExceptions: true,
  });
  const result = JSON.parse(resp.getContentText());
  const success = (result.campaigns?.success || []).length;
  const errList = result.campaigns?.error || [];
  const errors = errList.length;
  if (errors) {
    const sample = errList.slice(0, 3).map(e =>
      (e.errors?.[0]?.errorType || e.code || "?") + ": " + (e.errors?.[0]?.errorValue?.message || e.message || JSON.stringify(e).substring(0, 120))
    ).join(" | ");
    console.log("   Sample errors: " + sample);
  }

  // Per-keyword Run Log — writes to this account's persistent Run Log sheet
  const logSheet = getAccountRunLogSheet(account);
  for (const a of applied) {
    writeRunLogRow(logSheet, account, "No-Spend", { ...a, status: "Applied" });
  }

  // Last Result summary on Accounts tab
  const resultMsg = "[No-Spend] " + success + " applied, " + errors + " errors";
  getSheet("Accounts").getRange(account.rowNum, ACCT_COL.LAST_RESULT).setValue(resultMsg);

  setAccountStepStatus(account.rowNum, 7, errors === 0 ? "Operational" : "Failed", resultMsg);
  console.log("   " + success + " updated, " + errors + " errors");
}

// ====================================================
// SPEND PASS PIPELINE (TOS and ROS/PDP modes)
// ----------------------------------------------------
// Parallel pipeline for SKAGs that DO have spend in the lookback window.
// Two non-overlapping modes share the same plumbing:
//   "TOS"    → new bid = TOS CPC (last 14d), only campaigns where TOS clicks > 0
//   "ROSPDP" → new bid = (PDP + ROS combined CPC) - $0.05,
//              only campaigns where TOS clicks == 0 but PDP+ROS clicks > 0
// Both modes:
//   - cap at account.cpcCap (recompute multiplier from cap if hit)
//   - TOS multiplier = ((highest suggested bid / new bid) - 1) * 100
//   - skip campaigns whose name already contains today's MM-dd metadata tag
//     (i.e. already optimized today by another pass — overlap prevention)
// Tabs (parallel to the no-spend ones):
//   Placement Spend — step 3 output (placement-segmented spend report)
//   Spend Bid Recs  — step 5 output (per-campaign bid recommendations)
// Re-uses the no-spend step 6 with a tabName argument.
// ====================================================

// Bucket Amazon's placementClassification values into TOS / PDP / ROS.
// Amazon's SP campaign report with campaignPlacement groupBy returns TOP /
// PRODUCT_PAGE / OTHER (no explicit REST_OF_SEARCH bucket — it's lumped into
// "OTHER"). In practice, the non-TOS non-PDP bucket IS Rest of Search, so we
// label it ROS directly.
function _placementBucket(label) {
  const s = String(label || "").toUpperCase();
  if (s.indexOf("TOP") >= 0) return "TOS";
  if (s.indexOf("DETAIL") >= 0 || s.indexOf("PRODUCT_PAGE") >= 0) return "PDP";
  return "ROS";
}

// Step 3 (Spend pass): download placement-segmented spend report.
// Returns an array of { campaignId, bucket, cost, clicks, impressions }.
function step3s_downloadPlacementReport(token, account, skagCampIds) {
  console.log("📊 [" + account.name + "] Spend Step 3: Placement Spend Report");
  setAccountStepStatus(account.rowNum, 3, "Running", "Requesting placement report...");

  const ct = "application/vnd.createasyncreportrequest.v3+json";
  const today = new Date();
  const start = new Date(today);
  start.setDate(start.getDate() - account.lookbackDays);
  const fmt = (d) => Utilities.formatDate(d, "America/New_York", "yyyy-MM-dd");

  const body = {
    name: "SKAG placement spend " + account.name,
    startDate: fmt(start),
    endDate: fmt(today),
    configuration: {
      adProduct: "SPONSORED_PRODUCTS",
      groupBy: ["campaign", "campaignPlacement"],
      columns: ["campaignId", "campaignName", "placementClassification", "cost", "impressions", "clicks"],
      reportTypeId: "spCampaigns",
      timeUnit: "SUMMARY",
      format: "GZIP_JSON",
    },
  };

  let reportId = null;
  let lastError = "";
  for (let attempt = 0; attempt < 5; attempt++) {
    setAccountStepStatus(account.rowNum, 3, "Running", "Requesting attempt " + (attempt + 1));
    const resp = UrlFetchApp.fetch(API_BASE + "/reporting/reports", {
      method: "post", headers: apiHeaders(token, account.profileId, ct),
      payload: JSON.stringify(body), muteHttpExceptions: true,
    });
    const code = resp.getResponseCode();
    const respText = resp.getContentText();
    console.log("   Report request: HTTP " + code);

    if (code === 425 || code === 429) {
      const waitSec = 60 * (attempt + 1);
      setAccountStepStatus(account.rowNum, 3, "Running", "Throttled (" + code + "), waiting " + waitSec + "s");
      Utilities.sleep(waitSec * 1000);
      continue;
    }
    if (code === 200 || code === 202) {
      try {
        reportId = JSON.parse(respText).reportId;
        console.log("   Report ID: " + reportId);
        break;
      } catch (e) { lastError = "Parse error: " + respText.substring(0, 200); break; }
    }
    if (code === 401) {
      console.log("   Token expired, refreshing...");
      token = step1_authenticate();
      continue;
    }
    lastError = "HTTP " + code + ": " + respText.substring(0, 200);
    setAccountStepStatus(account.rowNum, 3, "Failed", lastError.substring(0, 120));
    break;
  }
  if (!reportId) {
    setAccountStepStatus(account.rowNum, 3, "Failed", lastError || "Could not request report");
    throw new Error("Placement report request failed: " + lastError);
  }

  setAccountStepStatus(account.rowNum, 3, "Running", "Polling " + reportId);
  const maxWait = 1200000;
  const startTime = Date.now();
  let wait = 30000;
  let pollCount = 0;
  let rows = null;

  while (Date.now() - startTime < maxWait) {
    Utilities.sleep(wait);
    pollCount++;
    const resp = UrlFetchApp.fetch(API_BASE + "/reporting/reports/" + reportId, {
      method: "get", headers: apiHeaders(token, account.profileId, ct), muteHttpExceptions: true,
    });
    if (resp.getResponseCode() === 429) { Utilities.sleep(60000); continue; }
    const data = JSON.parse(resp.getContentText());
    const elapsed = Math.round((Date.now() - startTime) / 1000);
    setAccountStepStatus(account.rowNum, 3, "Running", "Poll #" + pollCount + ": " + data.status + " (" + elapsed + "s)");
    console.log("   Poll #" + pollCount + ": " + data.status);

    if (data.status === "COMPLETED") {
      setAccountStepStatus(account.rowNum, 3, "Running", "Downloading...");
      const dlResp = UrlFetchApp.fetch(data.url, { muteHttpExceptions: true });
      const blob = dlResp.getBlob().setContentType("application/x-gzip");
      rows = JSON.parse(Utilities.ungzip(blob).getDataAsString());
      break;
    }
    if (data.status === "FAILED") {
      setAccountStepStatus(account.rowNum, 3, "Failed", "Report failed");
      throw new Error("Report failed");
    }
    wait = Math.min(wait + 15000, 60000);
  }
  if (!rows) {
    setAccountStepStatus(account.rowNum, 3, "Failed", "Timed out");
    throw new Error("Placement report timed out");
  }

  // Filter to SKAG campaigns and bucket the placement
  const filtered = rows
    .filter(r => skagCampIds.has(String(r.campaignId)))
    .map(r => ({
      campaignId: String(r.campaignId),
      bucket: _placementBucket(r.placementClassification),
      cost: parseFloat(r.cost || 0),
      impressions: parseInt(r.impressions || 0),
      clicks: parseInt(r.clicks || 0),
    }));

  // Append to Placement Spend tab
  const sh = getSheet("Placement Spend");
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, 6).setValues([["Account", "Campaign ID", "Placement", "Cost", "Impressions", "Clicks"]])
      .setFontWeight("bold").setBackground("#2F5496").setFontColor("white");
    sh.setFrozenRows(1);
  }
  if (filtered.length > 0) {
    const sheetData = filtered.map(r => [account.name, r.campaignId, r.bucket, r.cost, r.impressions, r.clicks]);
    const startRow = sh.getLastRow() + 1;
    sh.getRange(startRow, 1, sheetData.length, 6).setValues(sheetData);
    sh.getRange(startRow, 4, sheetData.length, 1).setNumberFormat("$#,##0.00");
  }

  setAccountStepStatus(account.rowNum, 3, "Operational", filtered.length + " placement rows");
  console.log("   Downloaded " + filtered.length + " placement-segmented rows");
  return filtered;
}

// Helper: aggregate placement rows into per-campaign TOS / PDP / ROS buckets.
function _aggPlacementByCampaign(placementRows) {
  const agg = {};
  for (const r of placementRows) {
    if (!agg[r.campaignId]) agg[r.campaignId] = { TOS: { cost: 0, clicks: 0 }, PDP: { cost: 0, clicks: 0 }, ROS: { cost: 0, clicks: 0 } };
    agg[r.campaignId][r.bucket].cost += r.cost || 0;
    agg[r.campaignId][r.bucket].clicks += r.clicks || 0;
  }
  return agg;
}

// Step 4 (Spend pass): identify SKAG campaigns matching the given mode.
// MM-dd overlap prevention is handled upstream in step2 (campaigns already
// tagged today are dropped before they reach this step).
//   mode "TOS"    → TOS clicks > 0
//   mode "ROSPDP" → TOS clicks == 0 AND (PDP clicks + ROS clicks) > 0
function step4s_identifySpendCampaigns(placementRows, campMap, account, mode) {
  console.log("🎯 [" + account.name + "] Spend Step 4: Identify (" + mode + ")");
  setAccountStepStatus(account.rowNum, 4, "Running", "Filtering (" + mode + ")...");

  const aggByCamp = _aggPlacementByCampaign(placementRows);
  let wrongMode = 0;
  let noData = 0;
  const out = [];

  for (const cid of Object.keys(campMap)) {
    const agg = aggByCamp[cid];
    if (!agg) { noData++; continue; }
    const tosClicks = agg.TOS.clicks;
    const otherClicks = agg.PDP.clicks + agg.ROS.clicks;

    let matches = false;
    if (mode === "TOS") {
      matches = tosClicks > 0;
    } else if (mode === "ROSPDP") {
      matches = tosClicks === 0 && otherClicks > 0;
    }
    if (!matches) { wrongMode++; continue; }
    out.push(cid);
  }

  setAccountStepStatus(account.rowNum, 4, "Operational",
    out.length + " match, " + wrongMode + " wrong mode, " + noData + " no data");
  console.log("   " + out.length + " " + mode + " campaigns (" + wrongMode + " wrong mode, " + noData + " no data)");
  return out;
}

// Step 5 (Spend pass): compute new bids from per-placement CPC + the highest
// suggested bid (for the multiplier). Writes to "Spend Bid Recs" with the same
// first-11-column shape as Bid Recs so step 6 can apply them.
//   mode "TOS"    → new bid = TOS CPC
//   mode "ROSPDP" → new bid = (PDP + ROS combined CPC) - $0.05
function step5s_getSpendBidRecs(token, account, spendCampIds, campMap, placementRows, mode) {
  console.log("💡 [" + account.name + "] Spend Step 5: Spend Bid Recs (" + mode + ")");
  setAccountStepStatus(account.rowNum, 5, "Running", "Fetching keywords (" + mode + ")...");

  const aggByCamp = _aggPlacementByCampaign(placementRows);

  // Pull keywords for each campaign in chunks of 50
  const ct = "application/vnd.spKeyword.v3+json";
  const allKws = [];
  for (let i = 0; i < spendCampIds.length; i += 50) {
    const chunk = spendCampIds.slice(i, i + 50);
    const resp = UrlFetchApp.fetch(API_BASE + "/sp/keywords/list", {
      method: "post", headers: apiHeaders(token, account.profileId, ct),
      payload: JSON.stringify({ campaignIdFilter: { include: chunk }, stateFilter: { include: ["ENABLED"] }, maxResults: 1000 }),
      muteHttpExceptions: true,
    });
    allKws.push(...(JSON.parse(resp.getContentText()).keywords || []));
    Utilities.sleep(300);
  }
  const kwByCamp = {};
  for (const kw of allKws) {
    if (!kwByCamp[kw.campaignId]) kwByCamp[kw.campaignId] = [];
    kwByCamp[kw.campaignId].push(kw);
  }

  const sh = getSheet("Spend Bid Recs");
  if (sh.getLastRow() === 0) {
    // First 11 cols match Bid Recs so step 6 can read it. Extra cols 12-16
    // hold per-placement CPC data + mode + cap flag for debugging/trace.
    sh.getRange(1, 1, 1, 16).setValues([[
      "Account", "Campaign ID", "Ad Group ID", "Keyword ID", "Keyword",
      "Current Bid", "Low", "Suggested", "High", "New Bid", "TOS %",
      "TOS CPC", "PDP/ROS CPC", "Mode", "Source", "Capped",
    ]]);
    sh.getRange(1, 1, 1, 16).setFontWeight("bold").setBackground("#2F5496").setFontColor("white");
    sh.setFrozenRows(1);
  }

  const bidRecCt = "application/vnd.spThemeBasedBidRecommendation.v3+json";
  let processed = 0;
  let skipped = 0;
  const total = spendCampIds.length;

  for (const cid of spendCampIds) {
    const kws = kwByCamp[cid] || [];
    if (!kws.length) { skipped++; continue; }
    const kw = kws[0];
    processed++;
    setAccountStepStatus(account.rowNum, 5, "Running", processed + "/" + total + ": " + kw.keywordText);

    // Compute placement CPCs
    const agg = aggByCamp[cid] || { TOS: { cost: 0, clicks: 0 }, PDP: { cost: 0, clicks: 0 }, ROS: { cost: 0, clicks: 0 } };
    const tosCpc = agg.TOS.clicks > 0 ? agg.TOS.cost / agg.TOS.clicks : 0;
    const pdpRosClicks = agg.PDP.clicks + agg.ROS.clicks;
    const pdpRosCost   = agg.PDP.cost   + agg.ROS.cost;
    const pdpRosCpc = pdpRosClicks > 0 ? pdpRosCost / pdpRosClicks : 0;

    // Fetch Amazon's bid recs FIRST — we need low/high to apply the "CPC > high
    // → fall back to low" rule and the 900% multiplier cap before committing
    // to a base bid.
    const recResp = UrlFetchApp.fetch(API_BASE + "/sp/targets/bid/recommendations", {
      method: "post", headers: apiHeaders(token, account.profileId, bidRecCt),
      payload: JSON.stringify({
        recommendationType: "BIDS_FOR_EXISTING_AD_GROUP",
        adGroupId: kw.adGroupId, campaignId: cid,
        targetingExpressions: [{ type: "KEYWORD_EXACT_MATCH", value: kw.keywordText }],
      }),
      muteHttpExceptions: true,
    });
    Utilities.sleep(500);

    let high = 0;
    let suggested = 0;
    let low = 0;
    if (recResp.getResponseCode() === 200) {
      const data = JSON.parse(recResp.getContentText());
      const recs = data.bidRecommendations || [];
      const targets = recs.length ? (recs[0].bidRecommendationsForTargetingExpressions || []) : [];
      if (targets.length && targets[0].bidValues && targets[0].bidValues.length >= 3) {
        const bids = targets[0].bidValues;
        low = bids[0].suggestedBid;
        suggested = bids[1].suggestedBid;
        high = bids[2].suggestedBid;
      }
    }

    // Mode-specific bid choice (no fallback across modes — that's the point of
    // having two passes that don't overlap)
    let rawBid = 0;
    let source = "";
    if (mode === "TOS" && tosCpc > 0) {
      rawBid = tosCpc;
      source = "TOS CPC";
    } else if (mode === "ROSPDP" && pdpRosCpc > 0) {
      rawBid = pdpRosCpc - 0.05;
      source = "PDP/ROS - 0.05";
    }
    if (rawBid <= 0) {
      skipped++;
      sh.appendRow([account.name, cid, kw.adGroupId, kw.keywordId, kw.keywordText, kw.bid || 0, low, suggested, high, "SKIPPED", "", tosCpc, pdpRosCpc, mode, source || "none", ""]);
      continue;
    }

    // Fallback: if the CPC we picked exceeds Amazon's highest suggested bid,
    // fall back to the lowest suggested bid. Marc's rule: CPC>high means our
    // historical performance data is out of range of what Amazon thinks the
    // keyword is worth, so anchor to low instead of trusting the stale CPC.
    if (high > 0 && rawBid > high) {
      rawBid = low;
      source = source + " → LOW (CPC>high)";
    }

    let newBid = Math.round(rawBid * 100) / 100;
    let capped = "";
    if (account.cpcCap && newBid > account.cpcCap) {
      newBid = account.cpcCap;
      capped = "YES";
    }

    // Derive TOS multiplier with 900% cap enforcement (Option B — bumps base
    // up to high/10 if raw mult would exceed 900%).
    const derived = _deriveTosMultiplier(newBid, high);
    if (derived.bumped) {
      newBid = derived.newBid;
      source = source + " [bumped for 900% cap]";
    }
    const tosMult = derived.tosMult;

    sh.appendRow([
      account.name, cid, kw.adGroupId, kw.keywordId, kw.keywordText, kw.bid || 0,
      low, suggested, high, newBid, tosMult,
      Math.round(tosCpc * 100) / 100, Math.round(pdpRosCpc * 100) / 100, mode, source, capped,
    ]);
  }

  setAccountStepStatus(account.rowNum, 5, "Operational", (processed - skipped) + " recs, " + skipped + " skipped");
  console.log("   Done: " + (processed - skipped) + " spend recs");
}

// Step 7 (Spend pass): apply campaign updates with full placement payload and
// log Before/After names with the "Spend" pass label.
function step7s_applySpendCampaigns(token, account, campMap) {
  console.log("📝 [" + account.name + "] Spend Step 7: Apply Campaigns");
  setAccountStepStatus(account.rowNum, 7, "Running", "Reading recs...");

  const sh = getSheet("Spend Bid Recs");
  if (sh.getLastRow() <= 1) {
    setAccountStepStatus(account.rowNum, 7, "Skipped", "No recs");
    return;
  }
  // Read all 16 cols now so we can thread mode/source/CPC debug fields into
  // the Run Log (cols 12-16 are TOS CPC, PDP/ROS CPC, Mode, Source, Capped).
  const data = sh.getRange(2, 1, sh.getLastRow() - 1, 16).getValues();
  const todayTag = Utilities.formatDate(new Date(), "America/New_York", "MM-dd");

  // First pass: collect unique campaign IDs
  const toRename = [];
  const seenFirst = new Set();
  for (const row of data) {
    if (row[0] !== account.name) continue;
    if (row[9] === "SKIPPED" || !row[9]) continue;
    const cid = String(row[1]);
    if (seenFirst.has(cid)) continue;
    seenFirst.add(cid);
    toRename.push(cid);
  }

  setAccountStepStatus(account.rowNum, 7, "Running", "Fetching ASINs for " + toRename.length + " camps...");
  const asinByCamp = fetchCampaignAsins(token, account, toRename);

  const seenCamp = new Set();
  const payloads = [];
  const applied = [];

  for (const row of data) {
    if (row[0] !== account.name) continue;
    if (row[9] === "SKIPPED" || !row[9]) continue;
    const cid = String(row[1]);
    if (seenCamp.has(cid)) continue;
    seenCamp.add(cid);
    const keyword = String(row[4] || "");
    const newBid = parseFloat(row[9]);
    const tosMult = parseInt(row[10]);
    const high = parseFloat(row[8]);
    const tosCpc = row[11] !== "" ? parseFloat(row[11]) : "";
    const pdpRosCpc = row[12] !== "" ? parseFloat(row[12]) : "";
    const mode = String(row[13] || "");
    const sourceRaw = String(row[14] || "");
    const capped = String(row[15] || "");
    const source = capped === "YES" ? sourceRaw + " (capped)" : sourceRaw;
    const asin = asinByCamp[cid] || "";

    const existing = (campMap && campMap[cid]) ? String(campMap[cid].name || "") : "";
    const campState = (campMap && campMap[cid]) ? String(campMap[cid].state || "") : "";
    const newName = _rebuildCampaignName(existing, asin, keyword, todayTag, newBid, tosMult, high);

    payloads.push({
      campaignId: cid, name: newName,
      dynamicBidding: _buildDynamicBidding(tosMult, 0, 0),
    });
    applied.push({
      keyword: keyword, oldBid: row[5], newBid: newBid, tos: tosMult, high: high,
      beforeName: existing, afterName: newName,
      mode: mode, source: source, tosCpc: tosCpc, pdpRosCpc: pdpRosCpc,
      campState: campState,
    });
  }
  if (payloads.length === 0) {
    setAccountStepStatus(account.rowNum, 7, "Skipped", "Nothing to apply");
    return;
  }

  setAccountStepStatus(account.rowNum, 7, "Running", "Applying " + payloads.length + "...");
  const ct = "application/vnd.spCampaign.v3+json";
  const resp = UrlFetchApp.fetch(API_BASE + "/sp/campaigns", {
    method: "put", headers: apiHeaders(token, account.profileId, ct),
    payload: JSON.stringify({ campaigns: payloads }), muteHttpExceptions: true,
  });
  const result = JSON.parse(resp.getContentText());
  const success = (result.campaigns?.success || []).length;
  const errList = result.campaigns?.error || [];
  const errors = errList.length;
  if (errors) {
    const sample = errList.slice(0, 3).map(e =>
      (e.errors?.[0]?.errorType || e.code || "?") + ": " + (e.errors?.[0]?.errorValue?.message || e.message || JSON.stringify(e).substring(0, 120))
    ).join(" | ");
    console.log("   Sample errors: " + sample);
  }

  const logSheet = getAccountRunLogSheet(account);
  for (const a of applied) {
    writeRunLogRow(logSheet, account, "Spend", { ...a, status: "Applied" });
  }

  const resultMsg = "[Spend] " + success + " applied, " + errors + " errors";
  getSheet("Accounts").getRange(account.rowNum, ACCT_COL.LAST_RESULT).setValue(resultMsg);

  setAccountStepStatus(account.rowNum, 7, errors === 0 ? "Operational" : "Failed", resultMsg);
  console.log("   " + success + " updated, " + errors + " errors");
}

// ====================================================
// PIPELINE RUNNERS
// ====================================================
// Dispatcher: routes a single account to the right pipeline based on its
// Optimization Type dropdown (col W). Picked up by both the bulk runner
// (runPipeline) and the per-row runner (runPipelineForRow).
function runPipelineForAccount(account, token) {
  try {
    if (account.optType === OPT_TYPE_SPEND_TOS) {
      runSpendPipelineForAccount(account, token, "TOS");
    } else if (account.optType === OPT_TYPE_SPEND_ROSPDP) {
      runSpendPipelineForAccount(account, token, "ROSPDP");
    } else {
      runNoSpendPipelineForAccount(account, token);
    }
  } catch (e) {
    console.log("❌ [" + account.name + "] Pipeline error: " + e.message);
  }
}

// No-Spend pass: campaigns with zero spend in last N days → bump to lowest
// suggested bid + offset, multiplier from highest suggested.
function runNoSpendPipelineForAccount(account, token) {
  const camps = step2_listCampaigns(token, account);
  const campMap = {};
  const skagCampIds = new Set();
  for (const c of camps) { campMap[c.campaignId] = c; skagCampIds.add(String(c.campaignId)); }

  if (camps.length === 0) {
    for (let s = 3; s <= 7; s++) setAccountStepStatus(account.rowNum, s, "Skipped", "No matching campaigns");
    return;
  }

  // No-spend pass: run the LIGHT campaign-only spend report (no placement
  // groupBy — much faster than the spend-pass placement report) to identify
  // which SKAG campaigns have zero spend. Only those get suggested-bid bumps.
  // Campaigns with any spend are left alone — they belong to a spend pass.
  const reportRows = step3_downloadReport(token, account, skagCampIds);
  const zeroSpendIds = step4_identifyZeroSpend(reportRows, campMap, account);

  if (zeroSpendIds.length === 0) {
    for (let s = 5; s <= 7; s++) setAccountStepStatus(account.rowNum, s, "Skipped", "No zero-spend");
    return;
  }

  step5_getBidRecs(token, account, zeroSpendIds, campMap);

  const freshToken = step1_authenticate();
  step6_applyBids(freshToken, account, "Bid Recs");
  step7_applyCampaigns(freshToken, account, campMap);
}

// Spend pass (TOS or ROSPDP mode): campaigns with spend in the matching
// placement bucket → rebid off per-placement CPC, multiplier from highest
// suggested. Mode partitioning ensures no campaign is double-optimized.
function runSpendPipelineForAccount(account, token, mode) {
  const camps = step2_listCampaigns(token, account);
  const campMap = {};
  const skagCampIds = new Set();
  for (const c of camps) { campMap[c.campaignId] = c; skagCampIds.add(String(c.campaignId)); }

  if (camps.length === 0) {
    for (let s = 3; s <= 7; s++) setAccountStepStatus(account.rowNum, s, "Skipped", "No matching campaigns");
    return;
  }

  const placementRows = step3s_downloadPlacementReport(token, account, skagCampIds);
  const spendCampIds = step4s_identifySpendCampaigns(placementRows, campMap, account, mode);

  if (spendCampIds.length === 0) {
    for (let s = 5; s <= 7; s++) setAccountStepStatus(account.rowNum, s, "Skipped", "No " + mode + " spend");
    return;
  }

  step5s_getSpendBidRecs(token, account, spendCampIds, campMap, placementRows, mode);

  const freshToken = step1_authenticate();
  step6_applyBids(freshToken, account, "Spend Bid Recs");
  step7s_applySpendCampaigns(freshToken, account, campMap);
}

function clearDataTabs() {
  for (const name of ["Campaigns", "Spend Data", "Bid Recs", "Placement Spend", "Spend Bid Recs"]) {
    const sh = getSheet(name);
    sh.clear();
  }
}

// Removes rows where col A === accountName from a single data tab, leaving
// other accounts' rows (and the header row) intact. Used by single-row runs so
// repeated "▶ Run Now" clicks on the same account don't accumulate duplicate
// payloads in Bid Recs (which would make step 6/7 submit duplicate ids and
// have Amazon reject all but the first occurrence).
function clearAccountRowsFromTab(tabName, accountName) {
  const sh = getSheet(tabName);
  const last = sh.getLastRow();
  if (last < 2) return;
  const colA = sh.getRange(2, 1, last - 1, 1).getValues();
  const toDelete = [];
  for (let i = 0; i < colA.length; i++) {
    if (colA[i][0] === accountName) toDelete.push(i + 2);
  }
  for (let i = toDelete.length - 1; i >= 0; i--) {
    sh.deleteRow(toDelete[i]);
  }
}

function clearAccountRowsFromDataTabs(accountName) {
  for (const name of ["Campaigns", "Spend Data", "Bid Recs", "Placement Spend", "Spend Bid Recs"]) {
    clearAccountRowsFromTab(name, accountName);
  }
}

function runPipeline() {
  console.log("=".repeat(60));
  console.log("🚀 SKAG PIPELINE - MULTI-ACCOUNT");
  console.log("=".repeat(60));

  const accounts = getEnabledAccounts();
  if (accounts.length === 0) {
    console.log("⛔ No enabled accounts in Accounts tab.");
    try {
      SpreadsheetApp.getUi().alert("No enabled accounts.\n\nGo to the Accounts tab, pick an account in column A of any row, and make sure the Killswitch (column F) is not set to PAUSED.");
    } catch (e) {}
    return;
  }
  console.log("   Running " + accounts.length + " accounts");

  clearDataTabs();
  for (const acct of accounts) resetAccountPipelineRow(acct.rowNum);

  let token;
  try {
    token = step1_authenticate();
  } catch (e) {
    console.log("❌ Auth failed: " + e.message);
    for (const acct of accounts) setAccountStepStatus(acct.rowNum, 1, "Failed", e.message);
    return;
  }
  for (const acct of accounts) setAccountStepStatus(acct.rowNum, 1, "Operational", "Token OK");

  for (const acct of accounts) {
    console.log("-".repeat(60));
    console.log("▶ " + acct.name + " [" + acct.optType + "] (profile " + acct.profileId + ")");
    if (!acct.profileId) {
      setAccountStepStatus(acct.rowNum, 2, "Failed", "No Profile ID for '" + acct.name + "'");
      continue;
    }
    runPipelineForAccount(acct, token);
  }

  console.log("=".repeat(60));
  console.log("🏁 PIPELINE COMPLETE");
  console.log("=".repeat(60));
}

function runPipelineForRow(rowNum) {
  const account = getAccountAtRow(rowNum);
  if (!account) {
    try { SpreadsheetApp.getUi().alert("Row " + rowNum + " has no Account Name in column A. Pick one first."); } catch (e) {}
    return;
  }
  if (account.paused) {
    try { SpreadsheetApp.getUi().alert(account.name + " is PAUSED. Clear or set col F to ENABLED to run it."); } catch (e) {}
    return;
  }
  if (!account.profileId) {
    try { SpreadsheetApp.getUi().alert(account.name + " has no Profile ID."); } catch (e) {}
    return;
  }

  console.log("=".repeat(60));
  console.log("🚀 SKAG SINGLE ACCOUNT: " + account.name);
  console.log("=".repeat(60));

  resetAccountPipelineRow(rowNum);
  clearAccountRowsFromDataTabs(account.name);

  let token;
  try {
    token = step1_authenticate();
  } catch (e) {
    setAccountStepStatus(rowNum, 1, "Failed", e.message);
    return;
  }
  setAccountStepStatus(rowNum, 1, "Operational", "Token OK");

  runPipelineForAccount(account, token);

  console.log("🏁 DONE: " + account.name);
}

function runCurrentRow() {
  const cell = SpreadsheetApp.getActiveSheet().getActiveCell();
  if (cell.getSheet().getName() !== "Accounts") {
    try { SpreadsheetApp.getUi().alert("Switch to the Accounts tab first, then click a cell inside the account row you want to run."); } catch (e) {}
    return;
  }
  const row = cell.getRow();
  if (row < ACCT_FIRST_DATA_ROW) {
    try { SpreadsheetApp.getUi().alert("Click a cell inside an account row (row 4 or later) first."); } catch (e) {}
    return;
  }
  runPipelineForRow(row);
}

// ====================================================
// INSTALLABLE onEdit — "▶ Run Now" checkbox handler (col G)
// ====================================================
function onEditHandler(e) {
  if (!e || !e.range) return;
  try {
    const sh = e.range.getSheet();
    if (sh.getName() !== "Accounts") return;
    const row = e.range.getRow();
    const col = e.range.getColumn();
    if (row < ACCT_FIRST_DATA_ROW) return;

    if (col === ACCT_COL.RUN_NOW) {
      if (e.value === "TRUE" || e.value === true) {
        e.range.setValue(false);
        runPipelineForRow(row);
      }
    }
  } catch (err) {
    console.log("onEditHandler error: " + err.message);
  }
}

// ====================================================
// CHECK CONNECTIONS
// ====================================================
function checkConnections() {
  console.log("🔍 Connection check");
  let authOk = false;
  try {
    const resp = UrlFetchApp.fetch("https://api.amazon.com/auth/o2/token", {
      method: "post", contentType: "application/x-www-form-urlencoded",
      payload: { grant_type: "refresh_token", refresh_token: REFRESH_TOKEN, client_id: CLIENT_ID, client_secret: CLIENT_SECRET },
      muteHttpExceptions: true,
    });
    authOk = !!JSON.parse(resp.getContentText()).access_token;
  } catch (e) {}

  const accounts = getEnabledAccounts();
  const msg =
    (authOk ? "✅ Auth OK" : "❌ Auth FAILED") + "\n" +
    accounts.length + " enabled accounts\n" +
    "Checked: " + now();
  console.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}

// ====================================================
// TRIGGERS SETUP
// ====================================================
function setupTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  for (const t of triggers) ScriptApp.deleteTrigger(t);

  ScriptApp.newTrigger("runPipeline")
    .timeBased().atHour(6).everyDays(1).inTimezone("America/New_York").create();

  ScriptApp.newTrigger("onEditHandler")
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onEdit().create();

  try {
    SpreadsheetApp.getUi().alert(
      "Triggers set.\n\n" +
      "• Pipeline: Daily 6 AM EST\n" +
      "• Run Now checkbox onEdit handler (per-account instant run)"
    );
  } catch (e) {}
}

// ====================================================
// SETUP: ACCOUNTS TAB (horizontal, Config-style sections)
// ====================================================
function setupAccountsTab() {
  const sh = getSheet("Accounts");
  // Unfreeze BEFORE clearing/merging — sh.clear() does not reset freezes,
  // and you can't merge across a frozen/non-frozen boundary.
  sh.setFrozenRows(0);
  sh.setFrozenColumns(0);
  try { sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart(); } catch (e) {}
  sh.clear();
  sh.clearNotes();
  // sh.clear() does not remove data validations.
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).clearDataValidations();

  // Make sure the sheet has enough columns/rows
  const currentMaxCol = sh.getMaxColumns();
  if (currentMaxCol < ACCT_LAST_COL) {
    sh.insertColumnsAfter(currentMaxCol, ACCT_LAST_COL - currentMaxCol);
  }
  const currentMaxRow = sh.getMaxRows();
  if (currentMaxRow < ACCT_LAST_DATA_ROW) {
    sh.insertRowsAfter(currentMaxRow, ACCT_LAST_DATA_ROW - currentMaxRow);
  }

  // ---- Column widths ----
  const widths = {
    1: 220, // Account Name
    2: 140, // Profile ID
    3: 100, // ASIN
    4: 120, // ASIN Exclude
    5: 70,  // Region
    6: 110, // Killswitch (ENABLED/PAUSED/empty)
    7: 90,  // Run Now
    8: 200, // Optimization Type
    9: 90,  // Lookback
    10: 100, // Bid Offset
    11: 90, // CPC Cap
    12: 120, // Include Filter
    13: 120, // Exclude Filter
    14: 95, 15: 95, 16: 95, 17: 95, 18: 95, 19: 95, 20: 95, // Steps 1-7
    21: 150, // Last Run
    22: 200, // Last Result
    23: 220, // Details
  };
  for (const c in widths) sh.setColumnWidth(parseInt(c), widths[c]);

  // ---- Row 1: Title bar ----
  // Col A standalone (frozen col), cols B..end merged — merges can't cross freeze boundary
  sh.getRange(ACCT_TITLE_ROW, 1)
    .setValue("SKAG")
    .setFontSize(14).setFontWeight("bold").setFontColor("white")
    .setBackground("#2F5496").setHorizontalAlignment("center");
  sh.getRange(ACCT_TITLE_ROW, 2, 1, ACCT_LAST_COL - 1).merge()
    .setValue("SKAG OPTIMIZATION ENGINE")
    .setFontSize(14).setFontWeight("bold").setFontColor("white")
    .setBackground("#2F5496").setHorizontalAlignment("center");
  sh.setRowHeight(ACCT_TITLE_ROW, 32);

  // ---- Row 2: Section header bands (merged across column groups) ----
  // Section that starts at col 1 is split: A2 standalone + B2..lastCol2 merged
  for (const s of ACCT_SECTIONS) {
    if (s.firstCol === 1) {
      // Col A standalone (same color, no label)
      sh.getRange(ACCT_SECTION_ROW, 1)
        .setBackground(s.color)
        .setFontWeight("bold").setFontColor("#1F3864");
      // Cols 2..lastCol merged with section label
      const numColsRight = s.lastCol - 1;
      if (numColsRight >= 1) {
        sh.getRange(ACCT_SECTION_ROW, 2, 1, numColsRight).merge()
          .setValue(s.name)
          .setBackground(s.color)
          .setFontWeight("bold").setFontColor("#1F3864")
          .setHorizontalAlignment("center");
      }
    } else {
      const numCols = s.lastCol - s.firstCol + 1;
      sh.getRange(ACCT_SECTION_ROW, s.firstCol, 1, numCols).merge()
        .setValue(s.name)
        .setBackground(s.color)
        .setFontWeight("bold").setFontColor("#1F3864")
        .setHorizontalAlignment("center");
    }
  }
  sh.setRowHeight(ACCT_SECTION_ROW, 24);

  // ---- Row 3: Column headers ----
  const headers = [
    "Account Name", "Profile ID", "ASIN", "ASIN Exclude", "Region",
    "Killswitch", "▶ Run Now",
    "Optimization Type",
    "Lookback Days", "Bid Offset", "CPC Cap", "Include Filter", "Exclude Filter",
    "1. Auth", "2. Campaigns", "3. Report", "4. Filter",
    "5. Bid Recs", "6. Apply Bids", "7. Apply Camps",
    "Last Run", "Last Result", "Details",
  ];
  sh.getRange(ACCT_HEADER_ROW, 1, 1, ACCT_LAST_COL).setValues([headers])
    .setFontWeight("bold").setBackground("#1F3864").setFontColor("white")
    .setHorizontalAlignment("center");
  sh.setRowHeight(ACCT_HEADER_ROW, 24);

  // ---- Data validations on rows 4..200 ----
  const profilesSh = getSheet("Profiles");
  const lastProfileRow = profilesSh.getLastRow();
  if (lastProfileRow > 1) {
    sh.getRange(ACCT_FIRST_DATA_ROW, ACCT_COL.NAME, ACCT_LAST_DATA_ROW - ACCT_FIRST_DATA_ROW + 1, 1)
      .setDataValidation(
        SpreadsheetApp.newDataValidation()
          .requireValueInRange(profilesSh.getRange(2, 1, lastProfileRow - 1, 1), true)
          .setAllowInvalid(false).build()
      );
  }
  sh.getRange(ACCT_FIRST_DATA_ROW, ACCT_COL.REGION, ACCT_LAST_DATA_ROW - ACCT_FIRST_DATA_ROW + 1, 1)
    .setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(["US", "CA", "MX", "BR"], true).setAllowInvalid(true).build()
    );
  sh.getRange(ACCT_FIRST_DATA_ROW, ACCT_COL.KILLSWITCH, ACCT_LAST_DATA_ROW - ACCT_FIRST_DATA_ROW + 1, 1)
    .setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(["ENABLED", "PAUSED"], true).setAllowInvalid(true).build()
    );
  sh.getRange(ACCT_FIRST_DATA_ROW, ACCT_COL.LOOKBACK, ACCT_LAST_DATA_ROW - ACCT_FIRST_DATA_ROW + 1, 1)
    .setDataValidation(
      SpreadsheetApp.newDataValidation().requireNumberBetween(1, 60).setAllowInvalid(true).setHelpText("1-60 days").build()
    );
  sh.getRange(ACCT_FIRST_DATA_ROW, ACCT_COL.BID_OFFSET, ACCT_LAST_DATA_ROW - ACCT_FIRST_DATA_ROW + 1, 1)
    .setDataValidation(
      SpreadsheetApp.newDataValidation().requireNumberBetween(0.01, 1.00).setAllowInvalid(true).setHelpText("$0.01-$1.00").build()
    );
  sh.getRange(ACCT_FIRST_DATA_ROW, ACCT_COL.CPC_CAP, ACCT_LAST_DATA_ROW - ACCT_FIRST_DATA_ROW + 1, 1)
    .setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(
        ["NONE", "2.00", "2.50", "3.00", "3.50", "4.00", "5.00", "6.00", "8.00", "10.00", "15.00", "20.00"], true
      ).setAllowInvalid(true).build()
    );
  sh.getRange(ACCT_FIRST_DATA_ROW, ACCT_COL.OPT_TYPE, ACCT_LAST_DATA_ROW - ACCT_FIRST_DATA_ROW + 1, 1)
    .setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(OPT_TYPES, true)
        .setAllowInvalid(true)
        .build()
    );

  // ---- Run Now: checkboxes on col G, rows 4..200 ----
  sh.getRange(ACCT_FIRST_DATA_ROW, ACCT_COL.RUN_NOW, ACCT_LAST_DATA_ROW - ACCT_FIRST_DATA_ROW + 1, 1)
    .insertCheckboxes();

  // ---- Per-row default formulas ----
  // All gated on A<row> being non-blank, so empty rows stay empty.
  const numDataRows = ACCT_LAST_DATA_ROW - ACCT_FIRST_DATA_ROW + 1;
  const profileFx = [];
  const regionFx = [];
  const nspFx = [];
  const lookbackFx = [];
  const offsetFx = [];
  const cpcFx = [];
  const incFx = [];
  const excFx = [];
  const optFx = [];
  const stepFx = [];
  for (let r = ACCT_FIRST_DATA_ROW; r <= ACCT_LAST_DATA_ROW; r++) {
    profileFx.push(['=IF(A' + r + '="","",IFERROR(VLOOKUP(A' + r + ',Profiles!A:B,2,FALSE),""))']);
    regionFx.push(['=IF(A' + r + '="","",IFERROR(REGEXEXTRACT(A' + r + ',"\\[(\\w+)\\]"),"US"))']);
    nspFx.push(['=IF(A' + r + '="","","ENABLED")']);
    lookbackFx.push(['=IF(A' + r + '="","",14)']);
    offsetFx.push(['=IF(A' + r + '="","",0.05)']);
    cpcFx.push(['=IF(A' + r + '="","","NONE")']);
    incFx.push(['=IF(A' + r + '="","","SKAG")']);
    excFx.push(['=IF(A' + r + '="","","")']);
    optFx.push(['=IF(A' + r + '="","","' + OPT_TYPE_NO_SPEND + '")']);
    stepFx.push([
      '=IF($A' + r + '="","","Pending")', '=IF($A' + r + '="","","Pending")',
      '=IF($A' + r + '="","","Pending")', '=IF($A' + r + '="","","Pending")',
      '=IF($A' + r + '="","","Pending")', '=IF($A' + r + '="","","Pending")',
      '=IF($A' + r + '="","","Pending")',
    ]);
  }
  sh.getRange(ACCT_FIRST_DATA_ROW, ACCT_COL.PROFILE_ID,     numDataRows, 1).setFormulas(profileFx);
  sh.getRange(ACCT_FIRST_DATA_ROW, ACCT_COL.REGION,         numDataRows, 1).setFormulas(regionFx);
  sh.getRange(ACCT_FIRST_DATA_ROW, ACCT_COL.KILLSWITCH,  numDataRows, 1).setFormulas(nspFx);
  sh.getRange(ACCT_FIRST_DATA_ROW, ACCT_COL.LOOKBACK,       numDataRows, 1).setFormulas(lookbackFx);
  sh.getRange(ACCT_FIRST_DATA_ROW, ACCT_COL.BID_OFFSET,     numDataRows, 1).setFormulas(offsetFx);
  sh.getRange(ACCT_FIRST_DATA_ROW, ACCT_COL.CPC_CAP,        numDataRows, 1).setFormulas(cpcFx);
  sh.getRange(ACCT_FIRST_DATA_ROW, ACCT_COL.INCLUDE_FILTER, numDataRows, 1).setFormulas(incFx);
  sh.getRange(ACCT_FIRST_DATA_ROW, ACCT_COL.EXCLUDE_FILTER, numDataRows, 1).setFormulas(excFx);
  sh.getRange(ACCT_FIRST_DATA_ROW, ACCT_COL.OPT_TYPE,       numDataRows, 1).setFormulas(optFx);
  sh.getRange(ACCT_FIRST_DATA_ROW, ACCT_COL.STEP1,          numDataRows, 7).setFormulas(stepFx);

  // ---- Formatting ----
  sh.getRange(ACCT_FIRST_DATA_ROW, ACCT_COL.BID_OFFSET, numDataRows, 1).setNumberFormat("$0.00");
  // Profile ID styled as computed/gray
  sh.getRange(ACCT_FIRST_DATA_ROW, ACCT_COL.PROFILE_ID, numDataRows, 1)
    .setBackground("#F2F2F2").setFontColor("#808080").setFontStyle("italic");
  // Step cells centered with pending gray
  sh.getRange(ACCT_FIRST_DATA_ROW, ACCT_COL.STEP1, numDataRows, 7)
    .setBackground(STEP_STATUS_COLORS["Pending"]).setHorizontalAlignment("center");

  // ---- Column header notes ----
  sh.getRange(ACCT_HEADER_ROW, ACCT_COL.NAME).setNote("Pick an account from the Profiles tab list.");
  sh.getRange(ACCT_HEADER_ROW, ACCT_COL.PROFILE_ID).setNote("Auto-computed via VLOOKUP against Profiles tab.");
  sh.getRange(ACCT_HEADER_ROW, ACCT_COL.ASIN).setNote("Optional. Comma-separated list of ASINs to INCLUDE.");
  sh.getRange(ACCT_HEADER_ROW, ACCT_COL.ASIN_EXCLUDE).setNote("Optional. Comma-separated list of ASINs to EXCLUDE.");
  sh.getRange(ACCT_HEADER_ROW, ACCT_COL.REGION).setNote("Auto-extracted from [US] / [CA] / [MX] / [BR] suffix in Account Name.");
  sh.getRange(ACCT_HEADER_ROW, ACCT_COL.KILLSWITCH).setNote(
    "KILLSWITCH — applies to all 3 optimization passes.\n\n" +
    "• PAUSED → account is skipped entirely\n" +
    "• ENABLED → account runs\n" +
    "• empty → account runs (treated as enabled)"
  );
  sh.getRange(ACCT_HEADER_ROW, ACCT_COL.RUN_NOW).setNote("Click the checkbox to run the pipeline for this row immediately. Auto-unchecks after firing.");
  sh.getRange(ACCT_HEADER_ROW, ACCT_COL.LOOKBACK).setNote("Per-account override: days of spend data to check. Default 14.");
  sh.getRange(ACCT_HEADER_ROW, ACCT_COL.BID_OFFSET).setNote("Per-account override: New Bid = Lowest Suggested + Bid Offset. Default $0.05.");
  sh.getRange(ACCT_HEADER_ROW, ACCT_COL.CPC_CAP).setNote("Per-account override: hard ceiling on any new bid. NONE = unlimited.");
  sh.getRange(ACCT_HEADER_ROW, ACCT_COL.INCLUDE_FILTER).setNote("Per-account override: campaign name must contain this substring. Default SKAG.");
  sh.getRange(ACCT_HEADER_ROW, ACCT_COL.EXCLUDE_FILTER).setNote("Per-account override: campaign name must NOT contain this substring.");
  for (let s = 1; s <= 7; s++) {
    sh.getRange(ACCT_HEADER_ROW, ACCT_COL["STEP" + s]).setNote("Step " + s + ": " + STEP_LABELS[s] +
      "\n\nColors:\n- Pending (gray)\n- Running (blue)\n- Operational (green)\n- Failed (red)\n- Skipped (yellow)");
  }
  sh.getRange(ACCT_HEADER_ROW, ACCT_COL.LAST_RUN).setNote("Timestamp of the last status write.");
  sh.getRange(ACCT_HEADER_ROW, ACCT_COL.LAST_RESULT).setNote("One-line summary of the last run.");
  sh.getRange(ACCT_HEADER_ROW, ACCT_COL.DETAILS).setNote("Latest step detail message.");
  sh.getRange(ACCT_HEADER_ROW, ACCT_COL.OPT_TYPE).setNote(
    "Which SKAG pass runs for this account:\n\n" +
    "• No Spend SKAG — campaigns with $0 spend in last N days → bump to lowest suggested + offset\n" +
    "• Spend SKAG TOS — campaigns with TOS clicks → new bid = TOS CPC\n" +
    "• Spend SKAG ROS and PDP — campaigns with TOS=0 but PDP+ROS clicks > 0 → new bid = (PDP+ROS CPC) − $0.05\n\n" +
    "The 3 passes partition campaigns by data source so none are double-optimized. Today's MM-dd tag in the campaign name also blocks re-optimization."
  );

  // ---- Freeze AFTER all merges (can't merge across freeze boundary) ----
  sh.setFrozenRows(3);
  sh.setFrozenColumns(1);

  const msg =
    "✅ Accounts tab ready.\n\n" +
    "Each row is one account:\n" +
    "1. Pick an Account Name (column A) from the dropdown\n" +
    "2. Defaults auto-fill: Profile ID, Region, ENABLED, settings, Pending\n" +
    "3. Tweak per-account Lookback / Bid Offset / CPC Cap / Filters as needed\n" +
    "4. Fill ASIN / ASIN Exclude (optional)\n" +
    "5. Either:\n" +
    "     • click the ▶ Run Now checkbox (col G) in that row, or\n" +
    "     • use the SKAG menu → Run Pipeline (all enabled accounts)\n\n" +
    "Killswitch: flip Killswitch (col F) to PAUSED to skip an account without deleting it. Empty or ENABLED both run. Applies to all 3 optimization passes.";
  console.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}

// ====================================================
// SETUP: DATA TABS
// ====================================================
// Shared helper: build a header-only tab with blue header row, frozen, auto-sized
function _setupDataTab(tabName, headers, colWidths) {
  const sh = getSheet(tabName);
  sh.clear();
  sh.getRange(1, 1, 1, headers.length).setValues([headers])
    .setFontWeight("bold").setBackground("#2F5496").setFontColor("white");
  sh.setFrozenRows(1);
  if (colWidths) {
    for (let i = 0; i < colWidths.length; i++) {
      if (colWidths[i]) sh.setColumnWidth(i + 1, colWidths[i]);
    }
  }
  console.log("✅ " + tabName + " tab ready");
}


function setupCampaignsTab() {
  _setupDataTab("Campaigns",
    ["Account", "Campaign ID", "Name", "State", "TOS %"],
    [180, 140, 320, 100, 90]);
}

function setupSpendDataTab() {
  _setupDataTab("Spend Data",
    ["Account", "Campaign ID", "Campaign Name", "Cost", "Impressions", "Clicks", "Is Zero Spend"],
    [180, 140, 320, 100, 110, 90, 120]);
}

function setupBidRecsTab() {
  _setupDataTab("Bid Recs",
    ["Account", "Campaign ID", "Ad Group ID", "Keyword ID", "Keyword", "Current Bid", "Low", "Suggested", "High", "New Bid", "TOS %"],
    [180, 140, 140, 140, 240, 100, 80, 100, 80, 100, 80]);
}

function setupPlacementSpendTab() {
  _setupDataTab("Placement Spend",
    ["Account", "Campaign ID", "Placement", "Cost", "Impressions", "Clicks"],
    [180, 140, 110, 100, 110, 90]);
}

function setupSpendBidRecsTab() {
  _setupDataTab("Spend Bid Recs",
    ["Account", "Campaign ID", "Ad Group ID", "Keyword ID", "Keyword",
     "Current Bid", "Low", "Suggested", "High", "New Bid", "TOS %",
     "TOS CPC", "PDP/ROS CPC", "Mode", "Source", "Capped"],
    [180, 140, 140, 140, 240, 100, 80, 100, 80, 100, 80, 90, 100, 110, 130, 80]);
}

// Initializes the Logs index tab (Date | Run Log link | Sheet ID) — init-only,
// never clears. The Logs tab accumulates history and must not be wiped by
// setupAllTabs.
function setupLogsTab() {
  const sh = getSheet("Logs");
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, 3).setValues([["Date", "Run Log", "Sheet ID"]])
      .setFontWeight("bold").setBackground("#2F5496").setFontColor("white");
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 140);
    sh.setColumnWidth(2, 260);
    sh.setColumnWidth(3, 320);
  }
}

// ====================================================
// SYNC PROFILES — pulls all accessible profiles from Amazon Ads API
// and appends any not yet in the Profiles tab.
// ====================================================
function syncProfilesTab() {
  console.log("🔄 Syncing Profiles tab from Amazon Ads API...");
  const token = step1_authenticate();
  const resp = UrlFetchApp.fetch(API_BASE + "/v2/profiles", {
    method: "get",
    headers: {
      "Authorization": "Bearer " + token,
      "Amazon-Advertising-API-ClientId": CLIENT_ID,
      "Content-Type": "application/json",
    },
    muteHttpExceptions: true,
  });
  if (resp.getResponseCode() !== 200) {
    const err = "Profiles fetch failed: " + resp.getResponseCode() + " " + resp.getContentText().substring(0, 200);
    console.log("❌ " + err);
    try { SpreadsheetApp.getUi().alert(err); } catch (e) {}
    return;
  }
  const profiles = JSON.parse(resp.getContentText());
  console.log("   Fetched " + profiles.length + " profiles from Amazon");

  const sh = getSheet("Profiles");

  // Ensure header row
  if (sh.getLastRow() === 0) {
    sh.getRange("A1:D1").setValues([["Name", "Profile ID", "Country", "Type"]])
      .setFontWeight("bold").setBackground("#2F5496").setFontColor("white");
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 280);
    sh.setColumnWidth(2, 180);
    sh.setColumnWidth(3, 80);
    sh.setColumnWidth(4, 100);
  }

  // Load existing profile IDs (col B) into a Set
  const existingIds = new Set();
  if (sh.getLastRow() >= 2) {
    const existing = sh.getRange(2, 2, sh.getLastRow() - 1, 1).getValues();
    for (const row of existing) {
      if (row[0]) existingIds.add(String(row[0]).trim());
    }
  }

  // Build new rows for profiles whose ID is not yet present
  const newRows = [];
  for (const p of profiles) {
    const pid = String(p.profileId);
    if (existingIds.has(pid)) continue;
    const cc = (p.countryCode || "").toUpperCase();
    const accountName = (p.accountInfo && p.accountInfo.name) ? p.accountInfo.name : ("Profile " + pid);
    const type = (p.accountInfo && p.accountInfo.type) ? p.accountInfo.type : "";
    const displayName = cc ? accountName + " [" + cc + "]" : accountName;
    newRows.push([displayName, pid, cc, type]);
  }

  if (newRows.length === 0) {
    const msg = "✅ Profiles tab already up to date.\n\nAmazon returned " + profiles.length +
      " profiles, all already present in the sheet.";
    console.log(msg);
    try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
    return;
  }

  // Sort new rows alphabetically by display name before appending
  newRows.sort((a, b) => a[0].localeCompare(b[0]));

  const firstNewRow = sh.getLastRow() + 1;
  sh.getRange(firstNewRow, 1, newRows.length, 4).setValues(newRows);

  const msg = "✅ Profiles synced.\n\n" +
    "• " + profiles.length + " profiles returned from Amazon\n" +
    "• " + newRows.length + " new profile(s) added to the Profiles tab\n" +
    "• " + existingIds.size + " already existed\n\n" +
    "New profiles are now selectable in the Accounts tab dropdown.";
  console.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}

function setupAllTabs() {
  setupAccountsTab();
  setupCampaignsTab();
  setupSpendDataTab();
  setupBidRecsTab();
  setupPlacementSpendTab();
  setupSpendBidRecsTab();
  setupLogsTab();
  const msg = "✅ All tabs ready:\n\n" +
    "• Accounts — pick accounts, configure per-row settings\n" +
    "• Campaigns — Step 2 output (matched campaigns)\n" +
    "• Spend Data — No-Spend Step 3 output (campaign spend report)\n" +
    "• Bid Recs — No-Spend Step 5 output (bid recommendations)\n" +
    "• Placement Spend — Spend Step 3 output (placement-segmented spend)\n" +
    "• Spend Bid Recs — Spend Step 5 output (TOS / ROSPDP bids)\n" +
    "• Logs — per-account Run Log index (one row per account)";
  console.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}

// ====================================================
// MENU
// ====================================================
function onOpen() {
  SpreadsheetApp.getActiveSpreadsheet().addMenu("SKAG", [
    { name: "▶ Run Pipeline (all enabled accounts)", functionName: "runPipeline" },
    { name: "▶ Run Current Account Row", functionName: "runCurrentRow" },
    { name: "🔍 Check Connections", functionName: "checkConnections" },
    { name: "⚙ Setup Auto Triggers", functionName: "setupTriggers" },
    { name: "🔄 Sync Profiles from Amazon", functionName: "syncProfilesTab" },
    null,
    { name: "📑 Setup All Tabs", functionName: "setupAllTabs" },
    null,
    { name: "📋 Setup Accounts Tab", functionName: "setupAccountsTab" },
    { name: "📦 Setup Campaigns Tab", functionName: "setupCampaignsTab" },
    { name: "💰 Setup Spend Data Tab", functionName: "setupSpendDataTab" },
    { name: "🎯 Setup Bid Recs Tab", functionName: "setupBidRecsTab" },
    { name: "🧭 Setup Placement Spend Tab", functionName: "setupPlacementSpendTab" },
    { name: "💵 Setup Spend Bid Recs Tab", functionName: "setupSpendBidRecsTab" },
    { name: "📜 Setup Logs Index Tab", functionName: "setupLogsTab" },
  ]);
}
