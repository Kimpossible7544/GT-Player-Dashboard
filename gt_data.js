// gt_data.js — fetches and parses the GT Excel file from Dropbox
// Serves gt_standings.html, gt_dashboard.html, and gt_projections.html
// Depends on SheetJS (xlsx.full.min.js) already loaded on the page.

// ---------------------------------------------------------
// WEEK LABEL DATES
// 2026 sheets:      "Month D - Month D"        (no year -> 2026)
// 2027 and later:   "Month D - Month D YYYY"   (year = the END date's year)
//   e.g. "December 28 - January 2 2027" -> Dec 28, 2026 to Jan 2, 2027
// The old code guessed the year from today's date, which misdated
// spring 2026 weeks as 2027 once the new year started.
// ---------------------------------------------------------
const LEGACY_WEEK_YEAR = 2026;
const WEEK_LABEL_RE = /^\s*([A-Za-z]+\.? \d{1,2})\s*-\s*([A-Za-z]+\.? \d{1,2})(?:,?\s+(\d{4}))?\s*$/;

// Returns { start, end } Dates for a week label, or null if it can't be read.
function parseWeekRange(weekLabel) {
  const m = WEEK_LABEL_RE.exec(String(weekLabel || ""));
  if (!m) return null;
  let start, end;
  if (m[3]) {
    const endYear = Number(m[3]);
    end   = new Date(`${m[2]}, ${endYear}`);
    start = new Date(`${m[1]}, ${endYear}`);
    if (start > end) start = new Date(`${m[1]}, ${endYear - 1}`);   // Dec -> Jan week
  } else {
    start = new Date(`${m[1]}, ${LEGACY_WEEK_YEAR}`);
    end   = new Date(`${m[2]}, ${LEGACY_WEEK_YEAR}`);
    if (end < start) end = new Date(`${m[2]}, ${LEGACY_WEEK_YEAR + 1}`);
  }
  if (isNaN(start.getTime()) || isNaN(end.getTime())) return null;
  return { start, end };
}

function shouldCountWeekForJoinDate(week, joinDate) {
  const range = parseWeekRange(week.label);
  if (!range) return false;
  if (range.start >= joinDate) return true;

  // Keep the entire partial join week when the player has any weekly score.
  return range.start <= joinDate && range.end >= joinDate && (week.score || 0) > 0;
}

// Returns true if the week has started (start date has arrived).
function hasWeekStarted(weekLabel) {
  const r = parseWeekRange(weekLabel);
  if (!r) return true;
  return new Date() >= r.start;
}

// Returns true if the week's end date has fully passed.
function isWeekComplete(weekLabel) {
  const r = parseWeekRange(weekLabel);
  if (!r) return true;
  const completionDate = new Date(r.end);
  completionDate.setDate(completionDate.getDate() + 1);
  return new Date() >= completionDate;
}

// Season start date — all charts and data begin here.
const SEASON_START = new Date("July 13, 2026");

// Returns true if the week begins on or after the season start date.
function isOnOrAfterSeasonStart(weekLabel) {
  const r = parseWeekRange(weekLabel);
  if (!r) return true;
  return r.start >= SEASON_START;
}

// Parses a week label into the start-of-week date (or null).
function parseWeekStartDate(weekLabel) {
  const r = parseWeekRange(weekLabel);
  return r ? r.start : null;
}

function parseScoreCell(value) {
  if (typeof value === "number") return Number.isFinite(value) ? value : 0;
  if (typeof value !== "string") return 0;
  const normalized = value.trim().replace(/,/g, "");
  if (!/^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(normalized)) return 0;
  return Number(normalized);
}

// ---------------------------------------------------------
// ROLLING CHART WINDOW
// Charts show the last N weeks; totals, ranks and missed goals
// are always computed from every week. Choice is remembered per browser.
// ---------------------------------------------------------
const CHART_RANGE_OPTIONS = [6, 12, 0];   // 0 = all weeks
const CHART_RANGE_DEFAULT = 6;
function getChartRange() {
  try {
    const raw = localStorage.getItem("gtChartRange");
    if (raw !== null && raw !== "") {
      const v = Number(raw);
      if (CHART_RANGE_OPTIONS.includes(v)) return v;
    }
  } catch (e) {}
  return CHART_RANGE_DEFAULT;
}
function setChartRange(n) {
  try { localStorage.setItem("gtChartRange", String(n)); } catch (e) {}
}
// Index to start slicing an array of `length` weeks from.
function chartRangeStart(length) {
  const n = getChartRange();
  return n > 0 ? Math.max(0, length - n) : 0;
}

// Parses an MM/DD/YYYY string into a Date (or null).
function parseDateMMDDYYYY(dateStr) {
  if (!dateStr) return null;
  const [m, d, y] = String(dateStr).split('/').map(Number);
  if (!m || !d || !y) return null;
  return new Date(y, m - 1, d);
}

// Daily goals. Thursday is raised from 6M to 8M from the current week forward.
// Saturday (Enemy Buster) goal is display-only: it colors met/missed but is never
// counted in missed daily goals or days-hit, which only loop Mon–Fri.
const DAILY_GOALS_NEW = { Monday: 6000000, Tuesday: 3000000, Wednesday: 4000000, Thursday: 8000000, Friday: 3000000, Saturday: 10000000 };
const DAILY_GOALS_OLD = { Monday: 6000000, Tuesday: 3000000, Wednesday: 4000000, Thursday: 6000000, Friday: 3000000, Saturday: 10000000 };

// Goals from the week of Aug 31, 2026 on (fixed date, not "current week"):
// Mon-Fri 6M, Saturday (Enemy Buster) 10M, weekly 30M. Saturday counts toward
// missed daily goals only when a score exists - a blank day is never a miss.
// Weeks before Aug 31 keep the old rules above (Mon 6M, Tue 3M, Wed 4M, Thu 6M, Fri 3M, 20M weekly).
const GOALS_V2_START = new Date("August 31, 2026");
const DAILY_GOALS_V2 = { Monday: 6000000, Tuesday: 6000000, Wednesday: 6000000, Thursday: 6000000, Friday: 6000000, Saturday: 10000000 };
const WEEKLY_GOAL_V2 = 30000000;

// True for weeks starting on/after Aug 31, 2026 (or when no week is given).
function usesGoalsV2(weekLabel) {
  if (!weekLabel) return true;
  const start = parseWeekStartDate(weekLabel);
  return !start || start >= GOALS_V2_START;
}

function getDailyGoal(day, weekLabel, cutoffLabel) {
  if (usesGoalsV2(weekLabel)) return DAILY_GOALS_V2[day] || 0;
  const cutoff = cutoffLabel ? parseWeekStartDate(cutoffLabel) : null;
  const weekStart = weekLabel ? parseWeekStartDate(weekLabel) : null;
  const goals = (cutoff && weekStart && weekStart < cutoff) ? DAILY_GOALS_OLD : DAILY_GOALS_NEW;
  return goals[day] || 0;
}

// Weekly goal for a week. legacyGoal = what that page used before Aug 31.
function getWeeklyGoal(weekLabel, legacyGoal) {
  return usesGoalsV2(weekLabel) ? WEEKLY_GOAL_V2 : (legacyGoal || 20000000);
}

// Score used for the weekly goal check. Weekly totals (week.score) are Mon-Fri
// only; from Aug 31 on, the weekly goal counts as met if Mon-Sat reaches it, so
// goalScore = Mon-Fri total + Saturday (Enemy Buster). Set in fetchGTData.
function weeklyGoalScore(w) {
  return (w && w.goalScore != null) ? w.goalScore : ((w && w.score) || 0);
}

// Days that count toward missed daily goals: Mon-Fri, plus Saturday from Aug 31 on.
function goalDays(weekLabel) {
  const d = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday"];
  return usesGoalsV2(weekLabel) ? d.concat("Saturday") : d;
}

// Parses a power value into a float expressed in MILLIONS.
// Values are normally entered in millions ("182.6 M", "182.6", 157.7), but a
// few cells hold the full raw count (e.g. 161660000). Anything >= 100000 is
// treated as a raw count and divided by 1,000,000 so every value is in millions.
function parsePower(val) {
  if (!val && val !== 0) return null;
  const isG = /\d\s*G\s*$/i.test(String(val));   // e.g. "1.0G" = billions
  const str = String(val).replace(/Mil/gi, "").replace(/[MG]/gi, "").replace(/\s/g, "").trim();
  let num = parseFloat(str);
  if (isNaN(num)) return null;
  if (isG) return num * 1000;
  if (Math.abs(num) >= 100000) num = num / 1000000;
  return num;
}

// Formats a date-or-string cell into an MM/DD/YYYY string.
function fmtCellDate(v) {
  if (v instanceof Date) {
    return String(v.getMonth() + 1).padStart(2, "0") + "/" +
           String(v.getDate()).padStart(2, "0") + "/" + v.getFullYear();
  }
  return String(v);
}

// Parses one Arena Power sheet row into a growth object.
// Column layout (0-indexed):
//   0=Name, 1=Date, 2=Level, 3=Arena Power, 4=HQ Power,
//   5=Δ Arena session, 6=Δ HQ session, 7=Δ Arena overall, 8=Δ HQ overall,
//   9=Level note
//   History groups of 4 starting at col 10 (date,level,arena,HQ), oldest furthest right.
function parseArenaRow(row) {
  // History stops at the first cell that holds a NAME (text with letters
  // that isn't a power like "96.00 M"). That's where a parked block starts,
  // e.g. the one-time WPX snapshot ImportKimWPXArena parked on
  // Kimpossible7544's row - it is not part of this row's history.
  for (let c = 10; c < row.length; c++) {
    const v = row[c];
    if (typeof v === "string" && /[a-z]/i.test(v) && parsePower(v) === null) {
      row = row.slice(0, c);
      break;
    }
  }

  const currentArena = parsePower(row[3]);
  const currentHQ    = parsePower(row[4]);
  const currentLevel = row[2] || null;

  let firstArena = null;
  let firstHQ    = null;
  let firstLevel = null;
  let baselineDate = null;

  for (let c = 12; c < row.length; c += 4) {
    const v = parsePower(row[c]);
    if (v !== null) firstArena = v;
  }
  for (let c = 13; c < row.length; c += 4) {
    const v = parsePower(row[c]);
    if (v !== null) firstHQ = v;
  }
  for (let c = 11; c < row.length; c += 4) {
    const v = row[c];
    if (v !== null && v !== "") firstLevel = v;
  }
  for (let c = 10; c < row.length; c += 4) {
    const v = row[c];
    if (v !== null && v !== "" && String(v).trim() !== "-") baselineDate = fmtCellDate(v);
  }

  // If no history yet, first = current
  if (firstArena === null) firstArena = currentArena;
  if (firstHQ    === null) firstHQ    = currentHQ;
  if (firstLevel === null) firstLevel = currentLevel;
  if (baselineDate === null && row[1]) baselineDate = fmtCellDate(row[1]);

  // Full snapshot series, oldest first, with the current snapshot appended last.
  const arenaSeries = [];
  for (let c = 10; c < row.length; c += 4) {
    const rawDate = row[c];
    const rawLevel = row[c + 1];
    const arena = parsePower(row[c + 2]);
    const hq    = parsePower(row[c + 3]);
    const hasDate = rawDate !== null && rawDate !== undefined && rawDate !== "" && String(rawDate).trim() !== "-";
    if (!hasDate && arena === null && hq === null) continue;
    arenaSeries.push({
      date:  hasDate ? fmtCellDate(rawDate) : null,
      level: (rawLevel === null || rawLevel === undefined || rawLevel === "") ? null : rawLevel,
      arena,
      hq
    });
  }
  arenaSeries.reverse();
  if (currentArena !== null || currentHQ !== null) {
    arenaSeries.push({
      date:  row[1] ? fmtCellDate(row[1]) : null,
      level: currentLevel,
      arena: currentArena,
      hq:    currentHQ
    });
  }

  return {
    currentLevel,
    currentArena,
    currentHQ,
    currentDate:        fmtCellDate(row[1]),
    firstLevel,
    firstArena,
    firstHQ,
    baselineDate,
    deltaArenaSession:  parsePower(row[5]),
    deltaHQSession:     parsePower(row[6]),
    deltaArenaOverall:  parsePower(row[7]),
    deltaHQOverall:     parsePower(row[8]),
    levelNote:          row[9] || null,
    arenaSeries
  };
}

async function fetchWithRetry(url, options = {}, retries = 3, baseDelay = 800) {
  let lastErr;
  let delay = baseDelay;

  for (let i = 0; i < retries; i++) {
    const cacheBuster = (url.includes("?") ? "&" : "?") + "cb=" + Date.now();
    const fullUrl = url + cacheBuster;
    const controller = new AbortController();
    const timeoutId = setTimeout(() => controller.abort(), 60000);

    try {
      const resp = await fetch(fullUrl, { ...options, cache: "no-store", signal: controller.signal });
      clearTimeout(timeoutId);

      if (resp.ok) return resp;

      if (resp.status >= 400 && resp.status < 500 && resp.status !== 429) {
        throw new Error(`Dropbox returned ${resp.status} ${resp.statusText}. Make sure the file is shared as 'Anyone with the link'.`);
      }
      throw new Error(`Dropbox returned ${resp.status} ${resp.statusText}.`);
    } catch (err) {
      clearTimeout(timeoutId);
      if (err.name === "AbortError") {
        lastErr = new Error("Dropbox took longer than 60 seconds to respond.");
      } else {
        lastErr = err;
      }
      if (i < retries - 1) {
        console.warn(`[GT] Fetch attempt ${i + 1}/${retries} failed: ${lastErr.message}; retrying in ${delay}ms`);
        await new Promise(resolve => setTimeout(resolve, delay));
        delay *= 2;
      }
    }
  }

  throw lastErr;
}

const GT_DROPBOX_URL =
  "https://dl.dropboxusercontent.com/scl/fi/plipw5fh84qfrx0xd926i/GTStatsFINAL.xlsm" +
  "?rlkey=6tcdmtjhd3zqiodkmjhgon4mb&raw=1";

// Roster IDs are compared as digit strings ("01,030" -> "1030").
function gtNormalizeId(value) {
  if (value === null || value === undefined || value === "") return "";
  let text = String(value).trim().replace(/[\s,]/g, "");
  if (!text || !/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(text)) return "";
  if (/e/i.test(text)) text = Number(text).toFixed(0);
  const digits = text.replace(/\D/g, "").replace(/^0+(?=\d)/, "");
  return digits === "0" ? "" : digits;
}

// Column C of the "Master IDs" sheet: checkbox TRUE, or Yes / Y / X / 1.
function gtIsMasterMark(value) {
  if (value === true || value === 1) return true;
  return ["true", "yes", "y", "x", "1", "\u2713", "\u2714"].includes(String(value ?? "").trim().toLowerCase());
}

// "Master IDs" sheet: A = roster ID, B = name, C = Master mark.
function gtParseMasterIds(workbook) {
  const masterIds = [];
  if (!workbook.SheetNames.includes("Master IDs")) return masterIds;
  const rows = XLSX.utils.sheet_to_json(workbook.Sheets["Master IDs"], { header: 1, defval: null });
  rows.forEach((row) => {
    const id = gtNormalizeId(row[0]);
    if (id && gtIsMasterMark(row[2]) && !masterIds.includes(id)) masterIds.push(id);
  });
  return masterIds;
}

// Lightweight loader for the landing-page login: reads only the Roster and
// Master IDs sheets. Returns { idToPlayer, masterIds }.
async function loadGTLoginIds() {
  const response = await fetchWithRetry(GT_DROPBOX_URL);
  const buffer = await response.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: "array", sheets: ["Roster", "Master IDs"] });
  const idToPlayer = {};
  if (workbook.SheetNames.includes("Roster")) {
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets["Roster"], { header: 1, defval: null });
    [[0, 1], [4, 5], [8, 9], [12, 13]].forEach(([idCol, nameCol]) => {
      for (let r = 1; r < rows.length; r++) {
        const id = gtNormalizeId(rows[r][idCol]);
        const name = rows[r][nameCol];
        if (id && name) idToPlayer[id] = String(name).trim();
      }
    });
  }
  return { idToPlayer, masterIds: gtParseMasterIds(workbook) };
}

async function loadGTData() {

  // =========================================================
  // DROPBOX FILE LOCATION
  // =========================================================
  const DROPBOX_URL = GT_DROPBOX_URL;

  // Previous team's workbook — used only to pull Arena/HQ power history for
  // players who were on BOTH teams so their growth spans both.
  const WPX_DROPBOX_URL =
    "https://dl.dropboxusercontent.com/scl/fi/dx7xgqmjshf8hciso3uya/WPXStatsFinal.xlsm" +
    "?rlkey=oyw14lm3fod48uxygykdnixar&raw=1";

  // Roster IDs whose WPX Arena/HQ power history should be merged into their GT
  // growth card and shown as a legacy WPX History card. Leave empty to resolve
  // all GT roster IDs through the WPX ID Map, roster ID, or AKA name.
  const CROSS_TEAM_PLAYER_IDS = [];

  const PLAYER_TRACKING_SHEET = "Player Tracking";
  const WEEK_SETTINGS_SHEET   = "Week Settings";
  const ARENA_POWER_SHEET     = "Arena Power";

  const DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday"];

  // Saturday (Enemy Buster) lives in column Q of the weekly sheets and is only
  // filled when the duel needs it. It is tracked alongside DAYS but kept out of
  // the Mon–Fri averages. Before Aug 31 it never counted toward goals; from Aug 31
  // on it has a 10M goal (see goalDays) - a blank Saturday is never a miss.
  const SAT = "Saturday";
  const SAT_COL = 16; // column Q

  const WEEKLY_GOAL = 20000000;

  // =========================================================
  // VERIFY SHEETJS EXISTS
  // =========================================================
  if (typeof XLSX === "undefined") {
    throw new Error(
      "SheetJS (XLSX) is not loaded. " +
      "Make sure xlsx.full.min.js loads BEFORE gt_data.js"
    );
  }

  // =========================================================
  // FETCH EXCEL FILE
  // =========================================================
  let response;
  try {
    response = await fetchWithRetry(DROPBOX_URL);
  } catch (err) {
    console.error("[GT] Fetch failed after retries:", err);
    throw new Error("Could not reach Dropbox after multiple attempts. Details: " + err.message);
  }

  if (!response.ok) {
    throw new Error(
      `Dropbox returned ${response.status} ${response.statusText}. ` +
      "Make sure the file is shared as 'Anyone with the link'."
    );
  }

  const buffer = await response.arrayBuffer();

  if (!buffer || buffer.byteLength < 1000) {
    throw new Error("Downloaded file is invalid or too small.");
  }

  // =========================================================
  // PARSE EXCEL FILE
  // =========================================================
  let workbook;
  try {
    workbook = XLSX.read(buffer, { type: "array", cellDates: true });
  } catch (err) {
    console.error("[GT] XLSX parse failed:", err);
    throw new Error("SheetJS could not parse the Excel file: " + err.message);
  }

  // =========================================================
  // VERIFY PLAYER TRACKING SHEET EXISTS
  // =========================================================
  if (!workbook.SheetNames.includes(PLAYER_TRACKING_SHEET)) {
    throw new Error(
      `Sheet "${PLAYER_TRACKING_SHEET}" not found.\n` +
      `Available sheets: ${workbook.SheetNames.join(", ")}`
    );
  }

  // =========================================================
  // READ PLAYER TRACKING SHEET
  // =========================================================
  const ptRows = XLSX.utils.sheet_to_json(
    workbook.Sheets[PLAYER_TRACKING_SHEET],
    { header: 1, defval: null }
  );

  if (ptRows.length < 2) {
    throw new Error("Player Tracking sheet is empty.");
  }

  const headers = ptRows[0];

  // =========================================================
  // PARSE WEEK COLUMNS
  // =========================================================
  const weekColumnsByLabel = new Map();

  let weekStartCol = -1;
  for (let c = 0; c < headers.length; c++) {
    const h = headers[c];
    if (h && typeof h === "string" && h.match(/Weekly Total \(.+\)/)) {
      weekStartCol = c;
      break;
    }
  }

  if (weekStartCol < 0) throw new Error("No 'Weekly Total' columns found.");

  for (let c = weekStartCol; c < headers.length; c += 2) {
    const h = headers[c];
    if (!h || typeof h !== "string") break;
    const match = h.match(/Weekly Total \((.+)\)/);
    if (!match) break;
    const label = match[1].trim();
    if (!hasWeekStarted(label)) {
      console.log(`[GT] Skipping future week: ${label}`);
      continue;
    }
    if (!isOnOrAfterSeasonStart(label)) {
      console.log(`[GT] Skipping pre-season week: ${label}`);
      continue;
    }
    weekColumnsByLabel.set(label, { total: c, rank: c + 1 });
  }

  // Include a started weekly sheet even before Player Tracking has its
  // aggregate columns for that week.
  for (const rawLabel of workbook.SheetNames) {
    const label = rawLabel.trim();
    if (!WEEK_LABEL_RE.test(label) || !hasWeekStarted(label) || !isOnOrAfterSeasonStart(label)) continue;
    if (!weekColumnsByLabel.has(label)) weekColumnsByLabel.set(label, { total: -1, rank: -1 });
  }

  const orderedWeekColumns = Array.from(weekColumnsByLabel.entries())
    .map(([label, columns]) => ({ label, ...columns }))
    .sort((a, b) => parseWeekStartDate(a.label) - parseWeekStartDate(b.label));
  const weekLabels = orderedWeekColumns.map(week => week.label);
  const weekTotalCols = orderedWeekColumns.map(week => week.total);
  const weekRankCols = orderedWeekColumns.map(week => week.rank);

  if (weekLabels.length === 0) throw new Error("No valid weeks found.");

  const currentWeekLabel = weekLabels.find(label => !isWeekComplete(label)) || null;

  // =========================================================
  // BUILD PLAYER OBJECTS
  // =========================================================
  const colOf = (label) => headers.indexOf(label);
  const COL_JOIN_DATE   = 1; // Column B — player join date
  const COL_TOTAL       = colOf("Overall Total");
  const COL_PUSH_TOTAL  = colOf("Pushing Total");
  const COL_RANK        = colOf("Overall Rank");
  const COL_PUSH_RANK   = colOf("Pushing Rank");
  const COL_AVG         = colOf("Overall Weekly Average");
  const COL_MISS_DAILY  = colOf("Overall Missed Daily Goals");
  const COL_MISS_WEEKLY = colOf("Overall Missed Weekly Goals");

  // Legacy WPX career figures, written by the WPXTrackingMerge macro. Kept apart
  // from the GT columns above so every ranking on this site stays GT-only.
  const COL_WPX_TOTAL = colOf("WPX Overall Total");
  const COL_WPX_WEEKS = colOf("WPX Weeks Played");
  const COL_WPX_AVG   = colOf("WPX Weekly Average");
  const COL_WPX_RANK  = colOf("WPX Overall Rank");

  const numOrNull = (v) => (typeof v === "number" && isFinite(v) ? v : null);

  const players = {};

  for (let r = 1; r < ptRows.length; r++) {
    const row  = ptRows[r];
    const name = row[0];
    if (!name) continue;

    // Parse join date from column B
    let joinDate = null;
    const rawDate = row[COL_JOIN_DATE];
    if (rawDate instanceof Date) {
      joinDate = String(rawDate.getMonth()+1).padStart(2,"0") + "/" +
                 String(rawDate.getDate()).padStart(2,"0") + "/" + rawDate.getFullYear();
    } else if (rawDate) {
      joinDate = String(rawDate);
    }

    players[name] = {
      name,
      joinDate,
      totalScore:   (COL_TOTAL      >= 0 ? row[COL_TOTAL]       : row[1]) || 0,
      pushingTotal: (COL_PUSH_TOTAL  >= 0 ? row[COL_PUSH_TOTAL]  : 0)     || 0,
      overallRank:  (COL_RANK        >= 0 ? row[COL_RANK]        : null)   ||
                    (COL_PUSH_RANK   >= 0 ? row[COL_PUSH_RANK]   : null),
      pushingRank:  (COL_PUSH_RANK   >= 0 ? row[COL_PUSH_RANK]   : null),
      weeklyAvg:    (COL_AVG         >= 0 ? row[COL_AVG]         : row[3]) || 0,
      missedDaily:  (COL_MISS_DAILY  >= 0 ? row[COL_MISS_DAILY]  : row[4]) || 0,
      missedWeekly: (COL_MISS_WEEKLY >= 0 ? row[COL_MISS_WEEKLY] : row[5]) || 0,
      weeks: weekTotalCols.map((col, i) => ({
        label:      weekLabels[i],
        score:      row[col]            || 0,
        rank:       row[weekRankCols[i]] || null,
        inProgress: weekLabels[i] === currentWeekLabel
      })),
      // WPX career, or null for players who were never in WPX
      wpxStats: (() => {
        const total = COL_WPX_TOTAL >= 0 ? numOrNull(row[COL_WPX_TOTAL]) : null;
        if (!total) return null;
        return {
          totalScore: total,
          weeksPlayed: COL_WPX_WEEKS >= 0 ? numOrNull(row[COL_WPX_WEEKS]) : null,
          weeklyAvg:   COL_WPX_AVG   >= 0 ? numOrNull(row[COL_WPX_AVG])   : null,
          overallRank: COL_WPX_RANK  >= 0 ? numOrNull(row[COL_WPX_RANK])  : null
        };
      })(),
      // growth populated below from Arena Power sheet
      growth: null
    };
  }

  if (Object.keys(players).length === 0) throw new Error("No player data found.");

  // =========================================================
  // READ WEEK SETTINGS SHEET
  // =========================================================
  const notPushingWeeks = new Set();
  const serverHelpers   = new Map();

  if (workbook.SheetNames.includes(WEEK_SETTINGS_SHEET)) {
    const wsRows = XLSX.utils.sheet_to_json(
      workbook.Sheets[WEEK_SETTINGS_SHEET],
      { header: 1, defval: null }
    );

    for (let r = 1; r < wsRows.length; r++) {
      const weekLabel = wsRows[r][0];
      const pushing   = String(wsRows[r][1] || "").trim().toUpperCase();

      if (weekLabel && pushing === "N") {
        notPushingWeeks.add(String(weekLabel).trim());
      }

      const helpPlayers = String(wsRows[r][2] || "").trim();
      if (weekLabel && helpPlayers) {
        helpPlayers.split(",").forEach(name => {
          const trimmed = name.trim();
          if (trimmed) serverHelpers.set(trimmed + "|||" + String(weekLabel).trim(), true);
        });
      }
    }
  }

  Object.values(players).forEach(player => {
    player.weeks.forEach(week => {
      week.pushing    = !notPushingWeeks.has(week.label);
      const key       = player.name + "|||" + week.label;
      week.serverHelp = serverHelpers.has(key);
    });
  });

  // =========================================================
  // NAME ALIAS MAP (from Roster AKA columns)
  // =========================================================
  // A player who renames mid-week can end up with two rows in that week's
  // sheet — one under the old name (days entered before the rename), one
  // under the new (days entered after) — since each day is filled into
  // whatever name is in column A at entry time. Resolving both back to the
  // current Player Tracking name via the Roster's AKA column keeps that
  // week's daily hit/miss data whole instead of splitting or dropping it.
  // =========================================================
  const nameAliasMap = {};
  const rosterIdToName = {};   // Player ID -> current roster name (survives renames)
  if (workbook.SheetNames.includes("Roster")) {
    const aliasRows = XLSX.utils.sheet_to_json(workbook.Sheets["Roster"], { header: 1, defval: null });
    const aliasNameCols = [1, 5, 9, 13];
    const aliasAkaCols  = [3, 7, 11, 15];
    const normalizeName = (s) => String(s || "").trim().toLowerCase().replace(/\s+/g, " ");
    for (let s = 0; s < aliasNameCols.length; s++) {
      for (let r = 1; r < aliasRows.length; r++) {
        const name = aliasRows[r][aliasNameCols[s]];
        const aka  = aliasRows[r][aliasAkaCols[s]];
        // AKA can list several old names: "Edward, BabyStacy"
        if (name && aka) String(aka).split(/[,;\/]/).forEach(a => {
          const k = normalizeName(a);
          if (k) nameAliasMap[k] = String(name).trim();
        });
        const rid = aliasRows[r][aliasNameCols[s] - 1];
        if (name && rid !== null && rid !== "" && !isNaN(Number(rid))) rosterIdToName[String(Number(rid))] = String(name).trim();
      }
    }
  }
  // Loose key: case-insensitive with all whitespace removed ("Ronburg" == "Ron Burg").
  const looseKey = (s) => String(s || "").toLowerCase().replace(/\s+/g, "");
  const playersByLooseKey = {};
  Object.keys(players).forEach(name => {
    const k = looseKey(name);
    if (!playersByLooseKey[k]) playersByLooseKey[k] = name;
  });
  function resolvePlayerName(rawName, rawId) {
    // Player ID (weekly sheet column V) wins - it doesn't change on renames
    if (rawId !== null && rawId !== undefined && rawId !== "" && !isNaN(Number(rawId))) {
      const byId = rosterIdToName[String(Number(rawId))];
      if (byId && players[byId]) return byId;
    }
    if (players[rawName]) return rawName;
    const trimmed = String(rawName || "").trim();
    if (players[trimmed]) return trimmed;
    const alias = nameAliasMap[trimmed.toLowerCase().replace(/\s+/g, " ")];
    if (alias && players[alias]) return alias;
    const loose = playersByLooseKey[looseKey(trimmed)];
    return loose || rawName;
  }

  // =========================================================
  // BUILD DAILY DATA
  // =========================================================
  const dailyData = { weekOrder: weekLabels, players: {} };

  // An "x" typed into a day cell marks that day as excused: the player was not
  // expected to score, so the day is neither a hit nor a missed goal anywhere.
  const isExcusedCell = (v) => typeof v === "string" && v.trim().toLowerCase() === "x";

  Object.keys(players).forEach(name => {
    dailyData.players[name] = {
      Monday: [], Tuesday: [], Wednesday: [], Thursday: [], Friday: [], Saturday: [], rank: [],
      excused: { Monday: [], Tuesday: [], Wednesday: [], Thursday: [], Friday: [], Saturday: [] }
    };
  });

  for (const weekLabel of weekLabels) {
    const weekSheetName = workbook.SheetNames.find(name => name.trim() === weekLabel);
    if (!weekSheetName) {
      Object.keys(players).forEach(name => {
        DAYS.concat(SAT).forEach(day => {
          dailyData.players[name][day].push(0);
          dailyData.players[name].excused[day].push(false);
        });
        dailyData.players[name].rank.push(null);
      });
      continue;
    }

    const weekRows = XLSX.utils.sheet_to_json(
      workbook.Sheets[weekSheetName],
      { header: 1, defval: null }
    );

    const rankCol = weekRows[0] ? weekRows[0].findIndex(h => String(h || "").trim().toLowerCase() === "rank") : -1;

    const byPlayer = {};
    for (let r = 1; r < weekRows.length; r++) {
      const row  = weekRows[r];
      const rawName = row[0];
      if (!rawName) continue;
      const name = resolvePlayerName(rawName, row[21]);   // col V = Player ID
      const dayCols = { Monday: 2, Tuesday: 3, Wednesday: 4, Thursday: 5, Friday: 6 };
      const dayValues = {
        rank: (rankCol >= 0 ? String(row[rankCol] || "").trim() || null : null),
        excused: {}
      };
      DAYS.forEach(day => {
        const raw = row[dayCols[day]];
        dayValues[day] = parseScoreCell(raw);
        dayValues.excused[day] = isExcusedCell(raw);
      });
      const rawSat = row[SAT_COL];
      dayValues[SAT] = Math.max(0, parseScoreCell(rawSat));
      dayValues.excused[SAT] = isExcusedCell(rawSat);
      const existing = byPlayer[name];
      if (existing) {
        // Merge rather than overwrite: a real day's score lands on only one
        // of the two fragment rows, so keep whichever side has it.
        DAYS.concat(SAT).forEach(day => {
          existing[day] = dayValues[day] || existing[day];
          existing.excused[day] = existing.excused[day] || dayValues.excused[day];
        });
        existing.rank = dayValues.rank || existing.rank;
      } else {
        byPlayer[name] = dayValues;
      }
    }

    const weekIndex = weekLabels.indexOf(weekLabel);
    const hasAggregateColumns = weekTotalCols[weekIndex] >= 0;
    Object.keys(players).forEach(name => {
      const pd = byPlayer[name];
      DAYS.concat(SAT).forEach(day => {
        dailyData.players[name][day].push(pd ? (pd[day] || 0) : 0);
        dailyData.players[name].excused[day].push(pd ? !!pd.excused[day] : false);
      });
      dailyData.players[name].rank.push(pd ? (pd.rank || null) : null);

      const week = players[name].weeks[weekIndex];
      const hasSheetScores = pd && DAYS.some(day => pd[day] > 0);
      if (!hasAggregateColumns || week.inProgress || hasSheetScores) {
        week.score = pd ? DAYS.reduce((total, day) => total + (pd[day] || 0), 0) : 0;
        week.rank = pd ? pd.rank : null;
      }
    });
  }

  // =========================================================
  // FILTER WEEKS BY JOIN DATE AND RECOMPUTE SCORES/RANKS
  // =========================================================
  // Cross-team (WPX) players and any late arrivals should only have weeks
  // on or after their GT join date counted. Recompute totals, averages,
  // missed goals, and ranks from the filtered weeks.
  // =========================================================
  Object.values(players).forEach(player => {
    if (player.joinDate) {
      const joinDate = parseDateMMDDYYYY(player.joinDate);
      if (joinDate) {
        player.weeks = player.weeks.filter(week => shouldCountWeekForJoinDate(week, joinDate));
      }
    }

    // Attach Mon-Sat goal score (Saturday only counts from Aug 31 on).
    const gpd = dailyData.players[player.name];
    player.weeks.forEach(week => {
      const wi  = dailyData.weekOrder.indexOf(week.label);
      const sat = (usesGoalsV2(week.label) && gpd && wi >= 0) ? (gpd[SAT][wi] || 0) : 0;
      week.goalScore = (week.score || 0) + sat;
    });

    let totalScore = 0;
    let pushingTotal = 0;
    let weeksWithScore = 0;

    player.weeks.forEach(week => {
      const score = week.score || 0;
      totalScore += score;
      if (week.pushing) pushingTotal += score;
      if (score > 0) weeksWithScore++;
    });

    player.totalScore = totalScore;
    player.pushingTotal = pushingTotal;
    player.weeklyAvg = weeksWithScore ? totalScore / weeksWithScore : 0;

    let missedDaily = 0, missedWeekly = 0;
    const missedDailyDates = [], missedWeeklyDates = [];
    const DAY_OFFSET = { Monday: 0, Tuesday: 1, Wednesday: 2, Thursday: 3, Friday: 4, Saturday: 5 };

    player.weeks.forEach(week => {
      if (!week.pushing || week.inProgress) return;
      if (!week.score || week.score <= 0) return;

      const wkStart = parseWeekStartDate(week.label);
      if (weeklyGoalScore(week) < getWeeklyGoal(week.label, WEEKLY_GOAL)) {
        missedWeekly++;
        if (wkStart) missedWeeklyDates.push(new Date(wkStart));
      }

      const pd      = dailyData.players[player.name];
      const weekIdx = dailyData.weekOrder.indexOf(week.label);
      if (pd && weekIdx >= 0) {
        goalDays(week.label).forEach(day => {
          if (pd.excused && pd.excused[day] && pd.excused[day][weekIdx]) return;
          const dayScore = (pd[day] || [])[weekIdx];
          if (dayScore > 0 && dayScore < getDailyGoal(day, week.label, currentWeekLabel)) {
            missedDaily++;
            if (wkStart) {
              const dt = new Date(wkStart);
              dt.setDate(dt.getDate() + DAY_OFFSET[day]);
              missedDailyDates.push(dt);
            }
          }
        });
      }
    });

    player.missedDaily  = missedDaily;
    player.missedWeekly = missedWeekly;
    // Dates behind the counts, oldest first (Date objects; weekly = the week's Monday)
    player.missedDailyDates  = missedDailyDates.sort((a, b) => a - b);
    player.missedWeeklyDates = missedWeeklyDates.sort((a, b) => a - b);
  });

  // Recompute overall and pushing ranks from the filtered totals.
  const playersByTotal = Object.values(players).sort((a, b) => b.totalScore - a.totalScore);
  playersByTotal.forEach((player, i) => { player.overallRank = i + 1; });

  const playersByPush = Object.values(players).sort((a, b) => b.pushingTotal - a.pushingTotal);
  playersByPush.forEach((player, i) => { player.pushingRank = i + 1; });

  // =========================================================
  // READ ARENA POWER SHEET
  // =========================================================
  // Column layout (0-indexed):
  //   0=Name, 1=Date, 2=Level, 3=Arena Power, 4=HQ Power,
  //   5=Δ Arena session, 6=Δ HQ session,
  //   7=Δ Arena overall, 8=Δ HQ overall,
  //   9=Level note
  //   History groups of 4 starting at col 10:
  //     10=date, 11=level, 12=arena, 13=HQ, 14=date, 15=level, 16=arena, 17=HQ ...
  // =========================================================

  if (workbook.SheetNames.includes(ARENA_POWER_SHEET)) {
    const apRows = XLSX.utils.sheet_to_json(
      workbook.Sheets[ARENA_POWER_SHEET],
      { header: 1, defval: null }
    );

    for (let r = 1; r < apRows.length; r++) {
      const row  = apRows[r];
      const name = row[0];
      if (!name) continue;

      const growth = parseArenaRow(row);

      // Exact name, roster AKA alias, then case/space-insensitive match
      const target = resolvePlayerName(name);
      if (players[target]) players[target].growth = growth;
    }

    console.log("[GT] Arena Power sheet parsed.");
  } else {
    console.warn("[GT] Arena Power sheet not found — growth data unavailable.");
  }

  // =========================================================
  // BUILD ID -> PLAYER NAME LOOKUP FROM ROSTER SHEET
  // =========================================================
  // Roster layout: ID in cols A(0),E(4),I(8),M(12) — Player Name in B(1),F(5),J(9),N(13)
  // Rank group headers are in the first row above each name column (R4/R5, R3, R2, R1).
  // =========================================================
  const idToPlayer = {};
  const rosterRanks = {};
  const ROSTER_SHEET = "Roster";
  const normalizeId = gtNormalizeId;
  const gtIdToPlayer = {};
  const gtIdToAka = {};

  if (workbook.SheetNames.includes(ROSTER_SHEET)) {
    const rosterRows = XLSX.utils.sheet_to_json(
      workbook.Sheets[ROSTER_SHEET],
      { header: 1, defval: null }
    );

    const idCols   = [0, 4, 8, 12];
    const nameCols = [1, 5, 9, 13];
    const akaCols  = [3, 7, 11, 15];
    const rankHeaders = rosterRows[0] ? [
      rosterRows[0][1],
      rosterRows[0][5],
      rosterRows[0][9],
      rosterRows[0][13]
    ] : [];

    for (let s = 0; s < idCols.length; s++) {
      const header = String(rankHeaders[s] || "");
      const rank = header.split(" - ")[0].trim() || null;
      for (let r = 1; r < rosterRows.length; r++) {
        const row = rosterRows[r];
        const id   = row[idCols[s]];
        const name = row[nameCols[s]];
        const aka  = row[akaCols[s]];
        // Skip header row and non-numeric IDs
        const normalizedId = normalizeId(id);
        if (normalizedId && name) {
          const playerName = String(name).trim();
          idToPlayer[normalizedId] = playerName;
          gtIdToPlayer[normalizedId] = playerName;
          if (aka) gtIdToAka[normalizedId] = String(aka).trim();
          if (rank) {
            rosterRanks[playerName] = rank;
            if (aka) rosterRanks[String(aka).trim()] = rank;
          }
        }
      }
    }
    console.log("[GT] Roster IDs loaded:", Object.keys(idToPlayer).length);
  } else {
    console.warn("[GT] Roster sheet not found — ID login unavailable.");
  }

  // =========================================================
  // RADAR (LastZ Radar API data, imported by the Radar VBA module)
  // Optional: every part is skipped quietly when its sheet is missing, so
  // the rest of the site never depends on it. Rows are matched to players
  // by Player ID (Roster), never by game name.
  //   Radar:         A=Player ID, B=Roster Name, C=Game Name, D=UID, E=Matched By,
  //                  F=Renamed, G=Previous Names, H=Rank, I=HQ Level, J=Power,
  //                  K=Buildings, L=Science, M=Army, N=Heroes, O=Vehicle,
  //                  P=Kills, Q=Joined (most recent), R=Pulled
  //   Radar History: A=Date, B=Player ID, C=UID, D=Game Name, E=Power,
  //                  F=Rank, G=HQ Level, H=Army Power
  //   Radar Squads:  A=Date, B=Player ID, C=UID, D=Game Name, E=Squad #,
  //                  F=Power, G=Troop Types, H=Heroes, I=Seen At
  // =========================================================
  const radarAll = [];
  try {
    const num = (v) => (typeof v === "number" && isFinite(v) ? v : null);
    const dateOf = (v) => (v instanceof Date && !isNaN(v.getTime()) ? v : null);
    const radarPlayer = (rawId, rosterName) => {
      const id = normalizeId(rawId);
      if (!id) return null;
      const name = gtIdToPlayer[id] || rosterName;
      if (name && players[name]) return players[name];
      const resolved = name ? resolvePlayerName(name, id) : null;
      return resolved && players[resolved] ? players[resolved] : null;
    };
    const sheetRows = (sheetName) => workbook.SheetNames.includes(sheetName)
      ? XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { header: 1, defval: null })
      : null;

    const rRows = sheetRows("Radar");
    if (rRows) {
      for (let r = 1; r < rRows.length; r++) {
        const row = rRows[r];
        if (!row || (!row[0] && !row[2])) continue;
        const rec = {
          id:        normalizeId(row[0]) || null,
          rosterName: row[1] ? String(row[1]).trim() : null,
          gameName:  row[2] ? String(row[2]).trim() : null,
          uid:       row[3] ? String(row[3]).replace(/[="\s]/g, "") : null,
          rank:      row[7] ? String(row[7]).trim() : null,
          hqLevel:   num(row[8]),
          power:     num(row[9]),
          buildings: num(row[10]),
          science:   num(row[11]),
          army:      num(row[12]),
          heroes:    num(row[13]),
          vehicle:   num(row[14]),
          kills:     num(row[15]),
          pulled:    dateOf(row[17]),
          squads:    []
        };
        const p = radarPlayer(row[0], rec.rosterName);
        if (p) {
          p.radar = rec;
          rec.playerName = p.name;
        }
        radarAll.push(rec);
      }
    }

    const hRows = sheetRows("Radar History");
    if (hRows) {
      for (let r = 1; r < hRows.length; r++) {
        const row = hRows[r];
        const d = row && dateOf(row[0]);
        if (!d) continue;
        const p = radarPlayer(row[1], null);
        if (!p) continue;
        (p.radarHistory = p.radarHistory || []).push({
          date: d, power: num(row[4]), rank: row[5] ? String(row[5]) : null,
          hqLevel: num(row[6]), army: num(row[7])
        });
      }
      Object.values(players).forEach(p => {
        if (p.radarHistory) p.radarHistory.sort((a, b) => a.date - b.date);
      });
    }

    const sRows = sheetRows("Radar Squads");
    if (sRows) {
      // Squads follow the UID, so players with no Player ID yet still get them in the alliance table
      const radarByUid = {};
      radarAll.forEach(rec => { if (rec.uid) radarByUid[rec.uid] = rec; });
      for (let r = 1; r < sRows.length; r++) {
        const row = sRows[r];
        if (!row || num(row[5]) === null) continue;
        const squad = {
          n: num(row[4]), power: num(row[5]),
          troops: row[6] ? String(row[6]) : "",
          heroes: row[7] ? String(row[7]) : ""
        };
        const uid = row[2] ? String(row[2]).replace(/[="\s]/g, "") : "";
        const p = radarPlayer(row[1], null);
        if (p) {
          p.radarSquads = p.radarSquads || { date: dateOf(row[0]), squads: [] };
          p.radarSquads.squads.push(squad);
        }
        if (uid && radarByUid[uid]) radarByUid[uid].squads.push(squad);
      }
      const byN = (a, b) => (a.n || 0) - (b.n || 0);
      Object.values(players).forEach(p => { if (p.radarSquads) p.radarSquads.squads.sort(byN); });
      radarAll.forEach(rec => rec.squads.sort(byN));
    }

    if (rRows || hRows || sRows) console.log(`[GT] Radar parsed: ${radarAll.length} players.`);
  } catch (err) {
    console.warn("[GT] Radar data skipped:", err.message);
  }

  // =========================================================
  // MASTER IDS — rows ticked in column C of the "Master IDs" sheet.
  // =========================================================
  const masterIds = gtParseMasterIds(workbook);
  console.log("[GT] Master IDs loaded:", masterIds.length);

  // =========================================================
  // CROSS-TEAM ARENA/HQ POWER MERGE (WPX -> GT)
  // Resolve each GT roster ID by WPX ID Map, roster ID, then AKA name; pull
  // the WPX Arena/HQ history so the growth card spans both teams. GT's own
  // Arena Power data stays "current" and the WPX baseline becomes "starting";
  // deltas are recomputed across the full span.
  // =========================================================
  if (WPX_DROPBOX_URL) {
    try {
      const wpxResp = await fetchWithRetry(WPX_DROPBOX_URL);
      if (!wpxResp.ok) throw new Error(`WPX Dropbox returned ${wpxResp.status}`);
      const wpxWorkbook = XLSX.read(await wpxResp.arrayBuffer(), { type: "array", cellDates: true });

      // GT WPX ID Map: GT ID -> WPX ID or player name
      const gtWpxIdMap = {};
      const WPX_ID_MAP_SHEET = "WPX ID Map";
      if (workbook.SheetNames.includes(WPX_ID_MAP_SHEET)) {
        const mapRows = XLSX.utils.sheet_to_json(
          workbook.Sheets[WPX_ID_MAP_SHEET],
          { header: 1, defval: null }
        );
        for (let r = 1; r < mapRows.length; r++) {
          const row = mapRows[r];
          const gtId = normalizeId(row[0]);
          const wpxKey = row[1];
          if (gtId && wpxKey !== null && wpxKey !== undefined && String(wpxKey).trim()) {
            gtWpxIdMap[gtId] = wpxKey;
          }
        }
      }

      // WPX roster and archived players: ID -> player name
      const wpxIdToPlayer = {};
      const wpxRosterSheets = [ROSTER_SHEET, "Archived Players"];
      const idCols = [0, 4, 8, 12];
      const nameCols = [1, 5, 9, 13];
      for (const sheetName of wpxRosterSheets) {
        if (wpxWorkbook.SheetNames.includes(sheetName)) {
          const wr = XLSX.utils.sheet_to_json(wpxWorkbook.Sheets[sheetName], { header: 1, defval: null });
          for (let r = 1; r < wr.length; r++) {
            const row = wr[r];
            for (let s = 0; s < idCols.length; s++) {
              const id = normalizeId(row[idCols[s]]);
              const nm = row[nameCols[s]];
              if (id && nm && !wpxIdToPlayer[id]) wpxIdToPlayer[id] = String(nm).trim();
            }
          }
        }
      }

      // WPX Arena Power: lowercased name -> row
      const wpxArenaByName = {};
      if (wpxWorkbook.SheetNames.includes(ARENA_POWER_SHEET)) {
        const ar = XLSX.utils.sheet_to_json(wpxWorkbook.Sheets[ARENA_POWER_SHEET], { header: 1, defval: null });
        for (let r = 1; r < ar.length; r++) {
          const row = ar[r];
          if (row[0]) wpxArenaByName[String(row[0]).trim().toLowerCase()] = row;
        }
      }

      const diff = (a, b) => (a !== null && b !== null) ? Math.round((a - b) * 10) / 10 : null;

      const crossTeamIds = CROSS_TEAM_PLAYER_IDS.length
        ? CROSS_TEAM_PLAYER_IDS.map(normalizeId).filter(Boolean)
        : Object.keys(gtIdToPlayer);

      crossTeamIds.forEach(rawId => {
        const id = normalizeId(rawId);
        if (!id) return;
        const gtName = gtIdToPlayer[id];
        let wpxName = null;
        let matchType = null;
        const mappedKey = gtWpxIdMap[id];
        if (mappedKey !== undefined) {
          const mappedId = normalizeId(mappedKey);
          if (mappedId && wpxIdToPlayer[mappedId]) {
            wpxName = wpxIdToPlayer[mappedId];
            matchType = "WPX ID Map";
          } else if (!mappedId) {
            wpxName = String(mappedKey).trim();
            matchType = "WPX ID Map";
          }
        }
        if (!wpxName && wpxIdToPlayer[id]) {
          wpxName = wpxIdToPlayer[id];
          matchType = "roster ID";
        }
        if (!wpxName && gtIdToAka[id]) {
          wpxName = gtIdToAka[id];
          matchType = "AKA name";
        }
        if (!gtName || !wpxName || !players[gtName]) return;
        const wpxRow = wpxArenaByName[String(wpxName).trim().toLowerCase()];
        if (!wpxRow) return;

        const wpxG = parseArenaRow(wpxRow);
        const gtG = players[gtName].growth || null;
        const hasGtCurrent = !!(gtG && (gtG.currentArena !== null || gtG.currentHQ !== null));

        const currentArena = hasGtCurrent ? gtG.currentArena : wpxG.currentArena;
        const currentHQ    = hasGtCurrent ? gtG.currentHQ    : wpxG.currentHQ;
        const currentLevel = hasGtCurrent ? gtG.currentLevel : wpxG.currentLevel;

        players[gtName].growth = {
          currentLevel,
          currentArena,
          currentHQ,
          currentDate:  hasGtCurrent ? gtG.currentDate : wpxG.currentDate,
          firstLevel:   wpxG.firstLevel,
          firstArena:   wpxG.firstArena,
          firstHQ:      wpxG.firstHQ,
          baselineDate: wpxG.baselineDate,
          deltaArenaSession: hasGtCurrent ? gtG.deltaArenaSession : wpxG.deltaArenaSession,
          deltaHQSession:    hasGtCurrent ? gtG.deltaHQSession    : wpxG.deltaHQSession,
          deltaArenaOverall: diff(currentArena, wpxG.firstArena),
          deltaHQOverall:    diff(currentHQ, wpxG.firstHQ),
          levelNote:         hasGtCurrent ? gtG.levelNote : wpxG.levelNote,
          // GT rows can carry copies of WPX-era snapshots; keep the WPX one, drop the GT duplicate
          arenaSeries: (function () {
            const wpxS = (wpxG.arenaSeries || []).map(s => ({ ...s, team: "WPX" }));
            const wpxDates = new Set(wpxS.map(s => s.date).filter(Boolean));
            const gtS = hasGtCurrent ? (gtG.arenaSeries || []).filter(s => !s.date || !wpxDates.has(s.date)).map(s => ({ ...s, team: "GT" })) : [];
            return wpxS.concat(gtS);
          })(),
          crossTeam:         true
        };
        players[gtName].wpxHistory = wpxG;
        console.log(`[GT] Merged WPX Arena/HQ power for cross-team player ${gtName} (ID ${id}; matched by ${matchType}).`);
      });
    } catch (err) {
      console.warn("[GT] WPX cross-team power merge skipped:", err.message);
    }
  }

  // =========================================================
  // FINAL LOGGING
  // =========================================================
  console.log(
    `[GT] Loaded ${Object.keys(players).length} players ` +
    `across ${weekLabels.length} weeks`,
    weekLabels
  );

  // =========================================================
  // RETURN FINAL DATA
  // =========================================================
  return {
    weekLabels,
    playerList: Object.keys(players),
    players,
    dailyData,
    currentWeekLabel,
    notPushingWeeks,
    serverHelpers,
    idToPlayer,
    masterIds,
    rosterRanks,
    radarAll,
    DAILY_GOALS: DAILY_GOALS_V2,
    WEEKLY_GOAL: WEEKLY_GOAL_V2
  };
}
