/**
 * MOY Student Growth Dashboard — Read-Only Live Sheet Reader + Growth-to-Target Engine (Code.gs)
 * Embeds official DIBELS 8th Edition Benchmark Goals (K-8) and IXL Grade-Level Targets.
 * Strictly read-only: no action-plan or group-move writes to the spreadsheet.
 */

// 1. PASTE YOUR LIVE SPREADSHEET ID HERE (leave blank '' if script is bound inside the Sheet):
const SPREADSHEET_ID = 'PASTE_YOUR_SPREADSHEET_ID_HERE';

// Legacy tabs ignored when scanning for student data tabs
const IGNORED_TABS = ['_actions', '_groupmoves', 'staff', 'config', 'cutoffs'];

// Default thresholds (automatically overridden if you add an optional 'Config' tab with name | value columns)
const DEFAULT_SETTINGS = {
  CHRONIC_ABSENCE_MAX_ATTN_PCT: 90.0, // <= 90.0% YTD attendance (10%+ days missed) = Chronic Absence
  DIBELS_NEAR_BENCHMARK_PTS: 10,      // 1 to 10 points below MOY Core cutoff = Near Benchmark
  IXL_NEAR_BENCHMARK_PTS: null,       // Set a number (e.g. 20) in Config or here only if school enables IXL near-benchmark
  PASS_PUSH_MAX_GROWTH_PCT: 150,      // Test Outlook 'Needs a push': needs up to 150% of typical MOY->EOY growth to reach the EOY goal
  MIN_DEMOGRAPHIC_GROUP_SIZE: 10      // Hide demographic groups < 10 (+ complementary group)
};

/**
 * Official University of Oregon DIBELS 8th Edition Composite Benchmark Goals (July 2020)
 * Core = Green minimum ("At Benchmark"), Blue = Negligible risk ("Above Benchmark"), Strategic = Yellow minimum ("Below Benchmark")
 */
const DIBELS_8TH_GOALS = {
  'K': { BOY: { strategic: 280, core: 306, blue: 332 }, MOY: { strategic: 356, core: 371, blue: 393 }, EOY: { strategic: 406, core: 420, blue: 450 } },
  '1': { BOY: { strategic: 321, core: 330, blue: 354 }, MOY: { strategic: 377, core: 389, blue: 424 }, EOY: { strategic: 427, core: 441, blue: 480 } },
  '2': { BOY: { strategic: 316, core: 329, blue: 361 }, MOY: { strategic: 373, core: 389, blue: 423 }, EOY: { strategic: 421, core: 439, blue: 474 } },
  '3': { BOY: { strategic: 314, core: 332, blue: 365 }, MOY: { strategic: 377, core: 393, blue: 427 }, EOY: { strategic: 424, core: 442, blue: 467 } },
  '4': { BOY: { strategic: 310, core: 331, blue: 368 }, MOY: { strategic: 380, core: 399, blue: 431 }, EOY: { strategic: 421, core: 442, blue: 461 } },
  '5': { BOY: { strategic: 313, core: 335, blue: 370 }, MOY: { strategic: 380, core: 394, blue: 421 }, EOY: { strategic: 436, core: 449, blue: 469 } },
  '6': { BOY: { strategic: 313, core: 336, blue: 364 }, MOY: { strategic: 370, core: 386, blue: 411 }, EOY: { strategic: 419, core: 435, blue: 454 } },
  '7': { BOY: { strategic: 315, core: 336, blue: 358 }, MOY: { strategic: 374, core: 385, blue: 407 }, EOY: { strategic: 417, core: 430, blue: 450 } },
  '8': { BOY: { strategic: 345, core: 361, blue: 378 }, MOY: { strategic: 391, core: 404, blue: 434 }, EOY: { strategic: 437, core: 452, blue: 478 } }
};

/**
 * IXL Diagnostic Criterion Grade-Level Targets ("On grade" entry thresholds aligned to export scale:
 * 100*G + 10 at MOY, 100*G - 40 at BOY, 100*G + 80 at EOY; Kindergarten 0-100 scale: 20 BOY, 40 MOY, 80 EOY).
 */
const IXL_GOALS = {
  'K': { BOY: { core: 20, blue: 60 },  MOY: { core: 40, blue: 80 },  EOY: { core: 80, blue: 100 } },
  '1': { BOY: { core: 60, blue: 150 }, MOY: { core: 110, blue: 180 }, EOY: { core: 180, blue: 220 } },
  '2': { BOY: { core: 160, blue: 250 }, MOY: { core: 210, blue: 280 }, EOY: { core: 280, blue: 320 } },
  '3': { BOY: { core: 260, blue: 350 }, MOY: { core: 310, blue: 380 }, EOY: { core: 380, blue: 420 } },
  '4': { BOY: { core: 360, blue: 450 }, MOY: { core: 410, blue: 480 }, EOY: { core: 480, blue: 520 } },
  '5': { BOY: { core: 460, blue: 550 }, MOY: { core: 510, blue: 580 }, EOY: { core: 580, blue: 620 } },
  '6': { BOY: { core: 560, blue: 650 }, MOY: { core: 610, blue: 680 }, EOY: { core: 680, blue: 720 } },
  '7': { BOY: { core: 660, blue: 750 }, MOY: { core: 710, blue: 780 }, EOY: { core: 780, blue: 820 } },
  '8': { BOY: { core: 760, blue: 850 }, MOY: { core: 810, blue: 880 }, EOY: { core: 880, blue: 920 } }
};

/**
 * Resolves the target Google Spreadsheet either from SPREADSHEET_ID or the active bound sheet.
 */
function getTargetSpreadsheet_() {
  const cleanId = String(SPREADSHEET_ID || '').trim();
  if (cleanId && cleanId !== 'PASTE_YOUR_SPREADSHEET_ID_HERE') {
    return SpreadsheetApp.openById(cleanId);
  }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active) {
    throw new Error('Please paste your Google Sheet ID into SPREADSHEET_ID on line 8 of Code.gs.');
  }
  return active;
}

/**
 * Adds a custom menu inside Google Sheets when bound to a spreadsheet.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('MOY Dashboard')
    .addItem('Open MOY Growth Dashboard', 'openDashboardModal')
    .addToUi();
}

/**
 * Opens the dashboard inside a large Google Sheets modal dialog.
 */
function openDashboardModal() {
  const html = HtmlService.createHtmlOutputFromFile('Index')
    .setWidth(1360)
    .setHeight(870)
    .setTitle('MOY Student Growth Dashboard');
  SpreadsheetApp.getUi().showModalDialog(html, 'MOY Student Growth Dashboard');
}

/**
 * Web App entry point when deployed as a Google Apps Script Web App.
 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('MOY Student Growth Dashboard')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Loads optional configuration overrides from a 'Config' tab if present.
 */
function loadSettings_(ss) {
  const cfg = Object.assign({}, DEFAULT_SETTINGS);
  const sh = ss.getSheetByName('Config');
  if (!sh || sh.getLastRow() < 2) return cfg;
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues();
  rows.forEach(function(r) {
    const k = String(r[0] || '').trim().toLowerCase();
    const v = String(r[1] || '').trim();
    if (!k || v === '') return;
    const num = Number(v);
    if (k === 'chronic_absence_pct' && Number.isFinite(num)) cfg.CHRONIC_ABSENCE_MAX_ATTN_PCT = 100 - num;
    if (k === 'dibels_near_benchmark_pts' && Number.isFinite(num)) cfg.DIBELS_NEAR_BENCHMARK_PTS = num;
    if (k === 'ixl_near_benchmark_pts' && Number.isFinite(num)) cfg.IXL_NEAR_BENCHMARK_PTS = num;
    if (k === 'pass_push_max_growth_pct' && Number.isFinite(num) && num > 100) cfg.PASS_PUSH_MAX_GROWTH_PCT = num;
    if (k === 'min_demographic_group_size' && Number.isFinite(num)) cfg.MIN_DEMOGRAPHIC_GROUP_SIZE = num;
  });
  return cfg;
}

/**
 * Main read-only data loader invoked by Index.html via google.script.run.
 */
function getLiveDashboardData(requestedTabName) {
  const ss = getTargetSpreadsheet_();
  const settings = loadSettings_(ss);
  const userInfo = resolveUserRole_(ss);
  if (!userInfo.authorized) {
    return { authorized: false, reason: userInfo.reason };
  }

  const allSheets = ss.getSheets();
  const dataTabs = [];
  allSheets.forEach(function(sh) {
    const name = sh.getName();
    if (IGNORED_TABS.indexOf(name.toLowerCase()) !== -1) {
      return;
    }
    if (sh.getLastRow() < 2 || sh.getLastColumn() < 8) return;
    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0]
      .map(function(h) { return String(h || '').trim().toLowerCase(); });
    if (headers.indexOf('moy dibels level') !== -1 || headers.indexOf('moy ixl level') !== -1 ||
        headers.indexOf('moy dibels score') !== -1 || headers.indexOf('moy ixl score') !== -1) {
      dataTabs.push(name);
    }
  });

  let sheet = null;
  if (requestedTabName && ss.getSheetByName(requestedTabName)) {
    sheet = ss.getSheetByName(requestedTabName);
  } else if (dataTabs.length > 0) {
    sheet = ss.getSheetByName(dataTabs[0]);
  } else {
    sheet = allSheets[0];
  }

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  const todayIso = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd');

  if (lastRow < 2) {
    return {
      authorized: true,
      user: userInfo,
      settings: settings,
      benchmarkGoals: { DIBELS: DIBELS_8TH_GOALS, IXL: IXL_GOALS },
      sheetName: sheet.getName(),
      availableTabs: dataTabs.length ? dataTabs : [sheet.getName()],
      asOfDate: todayIso,
      hasGradesPopulated: false,
      students: [],
      demographics: null
    };
  }

  const range = sheet.getRange(1, 1, lastRow, lastCol);
  const rawVals = range.getValues();
  const dispVals = range.getDisplayValues();

  const colMap = {};
  dispVals[0].forEach(function(h, i) {
    const clean = String(h || '').trim().replace(/\s+/g, ' ').toLowerCase();
    if (clean && colMap[clean] === undefined) colMap[clean] = i;
  });

  function getStr(r, colName) {
    const idx = colMap[colName];
    return idx === undefined ? '' : String(dispVals[r][idx] || '').trim();
  }

  /**
   * Strictly parses finite numeric cell values while rejecting dates, formula errors,
   * placeholders ('--', 'Incomplete', 'N/A'), and non-numeric strings.
   */
  function getNum(r, colName) {
    const idx = colMap[colName];
    if (idx === undefined) return null;
    const raw = rawVals[r][idx];
    const disp = String(dispVals[r][idx] || '').trim();
    if (!disp) return null;
    const low = disp.toLowerCase();
    if (low === '--' || low === '-' || low === 'incomplete' || low === 'n/a' || low === 'na' || low === 'missing' || low.charAt(0) === '#') {
      return null;
    }
    if (raw instanceof Date || typeof raw === 'boolean') return null;
    if (typeof raw === 'number' && Number.isFinite(raw)) return raw;
    const cleaned = disp.replace(/,/g, '');
    if (!/^[+-]?\d+(\.\d+)?$/.test(cleaned)) return null;
    const n = Number(cleaned);
    return Number.isFinite(n) ? n : null;
  }

  function getAttnPct(r, colName) {
    const idx = colMap[colName];
    if (idx === undefined) return null;
    const disp = String(dispVals[r][idx] || '').trim();
    const raw = rawVals[r][idx];
    if (!disp && (raw === '' || raw === null)) return null;
    if (disp.charAt(0) === '#') return null;
    if (disp.indexOf('%') !== -1) {
      const p = parseFloat(disp.replace('%', '').replace(/,/g, '').trim());
      return Number.isFinite(p) ? Math.round(p * 100) / 100 : null;
    }
    if (typeof raw === 'number' && Number.isFinite(raw)) {
      const val = raw <= 1.05 ? raw * 100 : raw;
      return Math.round(val * 100) / 100;
    }
    const f = parseFloat(disp);
    return Number.isFinite(f) ? Math.round(f * 100) / 100 : null;
  }

  const historyCols = findHistoryColumns_(Object.keys(colMap));

  const students = [];
  const comparison = { DIBELS: { school: null, grades: {} }, IXL: { school: null, grades: {} } };
  let gradedStudentCount = 0;

  for (let r = 1; r < lastRow; r++) {
    const hasData = dispVals[r].some(function(c) { return String(c || '').trim() !== ''; });
    if (!hasData) continue;

    const sheetRow = r + 1;
    const rawId = getStr(r, 'student id');
    const rawName = getStr(r, 'name');
    const grade = normalizeGrade_(getStr(r, 'grade'));
    const homeroom = getStr(r, 'homeroom') || 'Unassigned';
    const tutoringRaw = getStr(r, 'tutoring');
    const tutoring = tutoringRaw.toLowerCase() === 'yes';

    const attnPct = getAttnPct(r, 'attn % ytd');
    const unexcused = getNum(r, 'unexcused absences');
    const totalAbs = getNum(r, 'total absences');
    const tardies = getNum(r, 'tardies');
    const chronicAbsent = (attnPct !== null) && (attnPct <= settings.CHRONIC_ABSENCE_MAX_ATTN_PCT);

    // Parse DIBELS (uses official DIBELS 8th Ed grade cutoffs when Grade is present; falls back to export level label)
    const boyDibels = parseDibels_(getStr(r, 'boy dibels level'), getNum(r, 'boy dibels score'), grade, 'BOY');
    const moyDibels = parseDibels_(getStr(r, 'moy dibels level'), getNum(r, 'moy dibels score'), grade, 'MOY');
    const dibelsEval = evaluateGrowthToTarget_(
      boyDibels, moyDibels, 'DIBELS', grade, DIBELS_8TH_GOALS[grade] || null, settings.DIBELS_NEAR_BENCHMARK_PTS
    );

    // Parse IXL (uses export level label, plus IXL grade-level targets when Grade is present)
    const boyIxl = parseIxl_(getStr(r, 'boy ixl level'), getNum(r, 'boy ixl score'), grade, 'BOY');
    const moyIxl = parseIxl_(getStr(r, 'moy ixl level'), getNum(r, 'moy ixl score'), grade, 'MOY');
    const ixlEval = evaluateGrowthToTarget_(
      boyIxl, moyIxl, 'IXL', grade, IXL_GOALS[grade] || null, settings.IXL_NEAR_BENCHMARK_PTS
    );

    // Anonymous school/grade counts cover every student, so they are tallied before the access check
    const visible = canAccessStudent_(userInfo, grade, homeroom);
    tallyComparison_(comparison, grade, { DIBELS: dibelsEval, IXL: ixlEval }, visible);

    if (!visible) continue;
    if (grade !== 'Unassigned') gradedStudentCount++;

    const studentKey = rawId || ('ROW-' + sheetRow);
    const displayName = rawName || ('Student #' + (students.length + 1) + ' (Row ' + sheetRow + ')');

    // Optional dedicated Math columns (falls back to IXL Diagnostic if no separate Math column exists)
    const boyMathScore = getNum(r, 'boy math score');
    const moyMathScore = getNum(r, 'moy math score');
    const boyMathLevel = getStr(r, 'boy math level');
    const moyMathLevel = getStr(r, 'moy math level');
    const hasDedicatedMath = (boyMathScore !== null || moyMathScore !== null || boyMathLevel || moyMathLevel);
    const mathEval = hasDedicatedMath
      ? evaluateGrowthToTarget_(
          parseIxl_(boyMathLevel, boyMathScore, grade, 'BOY'),
          parseIxl_(moyMathLevel, moyMathScore, grade, 'MOY'),
          'IXL',
          grade,
          IXL_GOALS[grade] || null,
          settings.IXL_NEAR_BENCHMARK_PTS
        )
      : ixlEval;

    students.push({
      sheetRow: sheetRow,
      student_key: studentKey,
      name: displayName,
      grade: grade,
      cohort: getStr(r, 'graduation cohort') || 'Unassigned',
      homeroom: homeroom,
      tutoring: tutoring,
      tutoringRaw: tutoringRaw || '#N/A',
      // CORE Phonics Survey as typed: section letter (or PASS) and score. Interpreted by parsePhonics() in Index.html
      phonics: { section: getStr(r, 'cp moy s'), score: getStr(r, 'cp moy #') },
      history: readHistory_(historyCols, r, getStr, getNum, getAttnPct),
      mathScore: moyMathScore !== null ? moyMathScore : moyIxl.score,
      mathLevel: moyMathLevel || moyIxl.rawLevel,
      demographics: userInfo.canSeeDemographics ? {
        race: getStr(r, 'race/ethnicity') || 'Unspecified',
        gender: getStr(r, 'gender') || 'Unspecified',
        sped: getStr(r, 'sped') || 'No',
        disadvantaged: getStr(r, 'disadvantaged') || 'No',
        el: getStr(r, 'el') || 'No',
        kaiapuni: getStr(r, 'kaiapuni') || 'No',
        plan504: getStr(r, '504') || 'No'
      } : null,
      attendance: {
        attnPct: attnPct,
        absencePct: attnPct !== null ? Math.round((100 - attnPct) * 100) / 100 : null,
        unexcused: unexcused !== null ? unexcused : 0,
        totalAbs: totalAbs !== null ? totalAbs : 0,
        tardies: tardies !== null ? tardies : 0,
        chronicAbsent: chronicAbsent
      },
      assessments: {
        DIBELS: dibelsEval,
        IXL: ixlEval,
        MATH: mathEval
      }
    });
  }

  const demographics = userInfo.canSeeDemographics
    ? buildSuppressedDemographics_(students, settings.MIN_DEMOGRAPHIC_GROUP_SIZE)
    : null;

  return {
    authorized: true,
    user: userInfo,
    settings: settings,
    benchmarkGoals: { DIBELS: DIBELS_8TH_GOALS, IXL: IXL_GOALS },
    sheetName: sheet.getName(),
    availableTabs: dataTabs.length ? dataTabs : [sheet.getName()],
    asOfDate: todayIso,
    hasGradesPopulated: gradedStudentCount > 0,
    historyColumns: historyCols,
    students: students,
    comparison: finalizeComparison_(comparison, userInfo, settings.MIN_DEMOGRAPHIC_GROUP_SIZE),
    demographics: demographics
  };
}

/* ==========================================================================
   PRIOR-YEAR HISTORY
   ========================================================================== */

/**
 * Finds prior-year columns: any header starting with a school year, such as "25-26 ELA MOY" or
 * "24-25 Attn % YTD". Columns without a year are always this year's data. Expects lowercase headers.
 * Returns { years: ['24-25', '25-26'], cols: { '25-26': { elaMoy: header, ... } }, ignored: [header] }.
 */
function findHistoryColumns_(headers) {
  const out = { years: [], cols: {}, ignored: [] };
  headers.forEach(function(header) {
    const m = header.match(/^(?:sy\s*)?(?:20)?(\d{2})\s*[-\u2013\/]\s*(?:20)?(\d{2})\s+(.+)$/);
    if (!m || (Number(m[1]) + 1) % 100 !== Number(m[2])) return;
    const year = m[1] + '-' + m[2], rest = m[3];
    const subj = /\b(?:ela|dibels|reading)\b/.test(rest) ? 'ela' : (/\b(?:math|ixl)\b/.test(rest) ? 'math' : '');
    const term = (rest.match(/\b(boy|moy|eoy)\b/) || [])[1];
    let key = null;
    if (subj && /\bgrow/.test(rest)) key = subj + 'Growth';
    else if (subj && term && !/\bscore\b/.test(rest)) key = subj + term.charAt(0).toUpperCase() + term.slice(1);
    else if (!subj && /\b(?:attn|attendance)\b/.test(rest)) key = 'attn';
    else if (!subj && /\babsen/.test(rest) && !/unexcused/.test(rest)) key = 'absences';

    if (!key || (out.cols[year] && out.cols[year][key])) { out.ignored.push(header); return; }
    if (!out.cols[year]) { out.cols[year] = {}; out.years.push(year); }
    out.cols[year][key] = header;
  });
  out.years.sort();
  return out;
}

/** One entry per prior year that has any data for this student. "null", "#N/A" and blanks count as no data. */
function readHistory_(historyCols, r, getStr, getNum, getAttnPct) {
  const out = [];
  historyCols.years.forEach(function(year) {
    const cols = historyCols.cols[year], e = { year: year };
    Object.keys(cols).forEach(function(key) {
      let v = null;
      if (key === 'attn') v = getAttnPct(r, cols[key]);
      else if (key === 'absences') v = getNum(r, cols[key]);
      else if (key === 'elaGrowth' || key === 'mathGrowth') {
        // ELA growth is a rating such as "2. Above Average"; math growth is points
        v = getNum(r, cols[key]);
        const text = getStr(r, cols[key]).replace(/^\d+\s*[.):-]\s*/, '');
        if (v === null && /average|typical|expected/i.test(text)) v = text;
      } else v = historyLevel_(getStr(r, cols[key]), key.indexOf('ela') === 0);
      if (v !== null) e[key] = v;
    });
    // The export shows 0 growth for some students who were never tested
    ['ela', 'math'].forEach(function(s) {
      if (e[s + 'Growth'] === 0 && !e[s + 'Boy'] && !e[s + 'Moy'] && !e[s + 'Eoy']) delete e[s + 'Growth'];
    });
    if (Object.keys(e).length > 1) out.push(e);
  });
  return out;
}

/** Returns the same level names used for this year's data, or null when the cell isn't a level. */
function historyLevel_(raw, isEla) {
  const s = raw.toLowerCase().replace(/^\d+\s*[.):-]\s*/, '').replace(/\s+/g, ' ');
  const names = isEla
    ? { 'well below benchmark': 'Well Below Benchmark', 'below benchmark': 'Below Benchmark', 'at benchmark': 'At Benchmark', 'above benchmark': 'Above Benchmark' }
    : { 'far below grade': 'Far below grade', 'below grade': 'Below grade', 'on grade': 'On grade', 'above grade': 'Above grade' };
  return names[s] || null;
}

/* ==========================================================================
   BENCHMARK STATUS & GROWTH-TO-TARGET ENGINE
   ========================================================================== */

/**
 * Normalizes common grade spellings ("Grade K", "Kindergarten", "01", "1st", "First Grade") to
 * the keys used by the goal tables: PK, K, 1-12. Unrecognized text is returned as typed.
 */
function normalizeGrade_(g) {
  const s = String(g || '').trim().toUpperCase()
    .replace(/^(?:GRADE|GR\.?|G(?=\d))\s*/, '')
    .replace(/\s*GRADE$/, '')
    .trim();
  if (!s) return 'Unassigned';
  if (/^(?:PK|PRE-?\s?K(?:INDERGARTEN)?)$/.test(s)) return 'PK';
  if (/^(?:K|KG|KDG|KINDER|KINDERGARTEN)$/.test(s)) return 'K';
  const num = s.match(/^(\d{1,2})(?:\.0+)?(?:ST|ND|RD|TH)?$/);
  if (num) return Number(num[1]) === 0 ? 'K' : String(Number(num[1]));
  const word = ['FIRST', 'SECOND', 'THIRD', 'FOURTH', 'FIFTH', 'SIXTH', 'SEVENTH', 'EIGHTH'].indexOf(s);
  return word !== -1 ? String(word + 1) : s;
}

function parseDibels_(rawLevel, score, grade, win) {
  let clean = String(rawLevel || '').trim();
  const low = clean.toLowerCase();
  const validScore = (score !== null && Number.isFinite(score)) ? score : null;

  if ((!clean || low === '--') && validScore !== null && DIBELS_8TH_GOALS[grade] && DIBELS_8TH_GOALS[grade][win]) {
    const cut = DIBELS_8TH_GOALS[grade][win];
    if (validScore >= cut.blue) clean = 'Above Benchmark';
    else if (validScore >= cut.core) clean = 'At Benchmark';
    else if (validScore >= cut.strategic) clean = 'Below Benchmark';
    else clean = 'Well Below Benchmark';
  }

  const normLow = clean.toLowerCase();
  if ((!clean || normLow === '--') && validScore !== null) {
    // Score present but no level label or grade goals to rate it against: keep the score, leave the level unrated
    return { rawLevel: 'Missing', specTier: 'Missing', exactRank: null, specRank: null, atBenchmark: null, score: validScore, hasScore: false, hasNumericScore: true };
  }
  if (!clean || normLow === '--' || normLow === 'incomplete' || normLow === 'missing') {
    return { rawLevel: 'Missing', specTier: 'Missing', exactRank: null, specRank: null, atBenchmark: null, score: null, hasScore: false, hasNumericScore: false };
  }
  if (normLow === 'above benchmark') {
    return { rawLevel: 'Above Benchmark', specTier: 'Core', exactRank: 4, specRank: 3, atBenchmark: true, score: validScore, hasScore: true, hasNumericScore: validScore !== null };
  }
  if (normLow === 'at benchmark') {
    return { rawLevel: 'At Benchmark', specTier: 'Core', exactRank: 3, specRank: 3, atBenchmark: true, score: validScore, hasScore: true, hasNumericScore: validScore !== null };
  }
  if (normLow === 'below benchmark') {
    return { rawLevel: 'Below Benchmark', specTier: 'Strategic', exactRank: 2, specRank: 2, atBenchmark: false, score: validScore, hasScore: true, hasNumericScore: validScore !== null };
  }
  if (normLow === 'well below benchmark') {
    return { rawLevel: 'Well Below Benchmark', specTier: 'Intensive', exactRank: 1, specRank: 1, atBenchmark: false, score: validScore, hasScore: true, hasNumericScore: validScore !== null };
  }
  return { rawLevel: clean, specTier: clean, exactRank: null, specRank: null, atBenchmark: null, score: validScore, hasScore: validScore !== null, hasNumericScore: validScore !== null };
}

function parseIxl_(rawLevel, score, grade, win) {
  let clean = String(rawLevel || '').trim();
  const low = clean.toLowerCase();
  const validScore = (score !== null && Number.isFinite(score)) ? score : null;

  if ((!clean || low === '--') && validScore !== null && IXL_GOALS[grade] && IXL_GOALS[grade][win]) {
    const cut = IXL_GOALS[grade][win];
    if (validScore >= cut.blue) clean = 'Above grade';
    else if (validScore >= cut.core) clean = 'On grade';
    else if (validScore >= Math.max(10, cut.core - 100)) clean = 'Below grade';
    else clean = 'Far below grade';
  }

  const normLow = clean.toLowerCase();
  if ((!clean || normLow === '--') && validScore !== null) {
    // Score present but no level label or grade goals to rate it against: keep the score, leave the level unrated
    return { rawLevel: 'Missing', specTier: 'Missing', exactRank: null, specRank: null, atBenchmark: null, score: validScore, hasScore: false, hasNumericScore: true };
  }
  if (!clean || normLow === '--' || normLow === 'incomplete' || normLow === 'missing') {
    return { rawLevel: 'Missing', specTier: 'Missing', exactRank: null, specRank: null, atBenchmark: null, score: null, hasScore: false, hasNumericScore: false };
  }
  if (normLow === 'above grade') {
    return { rawLevel: 'Above grade', specTier: 'Above Grade', exactRank: 4, specRank: 3, atBenchmark: true, score: validScore, hasScore: true, hasNumericScore: validScore !== null };
  }
  if (normLow === 'on grade') {
    return { rawLevel: 'On grade', specTier: 'On Grade', exactRank: 3, specRank: 3, atBenchmark: true, score: validScore, hasScore: true, hasNumericScore: validScore !== null };
  }
  if (normLow === 'below grade') {
    return { rawLevel: 'Below grade', specTier: 'Below Grade', exactRank: 2, specRank: 2, atBenchmark: false, score: validScore, hasScore: true, hasNumericScore: validScore !== null };
  }
  if (normLow === 'far below grade') {
    return { rawLevel: 'Far below grade', specTier: 'Far Below Grade', exactRank: 1, specRank: 1, atBenchmark: false, score: validScore, hasScore: true, hasNumericScore: validScore !== null };
  }
  return { rawLevel: clean, specTier: clean, exactRank: null, specRank: null, atBenchmark: null, score: validScore, hasScore: validScore !== null, hasNumericScore: validScore !== null };
}

/** Points of leeway around the expected rise that still count as growing on pace. */
function paceTolerance_(expectedMoyRise) {
  return Math.max(4, Math.round(expectedMoyRise * 0.15));
}

function classifyGrowthPace_(scoreDelta, expectedMoyRise, exactShift, type) {
  if (scoreDelta === null || !Number.isFinite(scoreDelta)) {
    return { id: 'INCOMPLETE', label: 'Incomplete BOY/MOY Score' };
  }
  if (scoreDelta <= 0) {
    return { id: 'NONE_BACKWARD', label: 'Not growing or going backwards' };
  }
  if (expectedMoyRise !== null && expectedMoyRise > 0) {
    const tol = paceTolerance_(expectedMoyRise);
    if (scoreDelta >= expectedMoyRise + tol) return { id: 'FASTER', label: 'Growing faster than expected' };
    if (scoreDelta >= expectedMoyRise - tol) return { id: 'ADEQUATE', label: 'Growing adequately' };
    return { id: 'LAGGING', label: 'Growing but not fast enough' };
  }
  if (exactShift !== null) {
    if (exactShift > 0) return { id: 'FASTER', label: 'Growing faster than expected' };
    if (exactShift === 0) return { id: 'ADEQUATE', label: 'Growing adequately' };
    return { id: 'LAGGING', label: 'Growing but not fast enough' };
  }
  const fallbackExpected = type === 'DIBELS' ? 58 : 50;
  const fallbackTol = Math.round(fallbackExpected * 0.15);
  if (scoreDelta >= fallbackExpected + fallbackTol) return { id: 'FASTER', label: 'Growing faster than expected' };
  if (scoreDelta >= fallbackExpected - fallbackTol) return { id: 'ADEQUATE', label: 'Growing adequately' };
  return { id: 'LAGGING', label: 'Growing but not fast enough' };
}

function evaluateGrowthToTarget_(boy, moy, type, grade, gradeGoals, nearPtsThreshold) {
  const hasBothScores = boy.hasNumericScore && moy.hasNumericScore;
  const scoreDelta = hasBothScores ? Math.round((moy.score - boy.score) * 10) / 10 : null;
  const exactShift = (boy.exactRank !== null && moy.exactRank !== null) ? (moy.exactRank - boy.exactRank) : null;
  const specShift = (boy.specRank !== null && moy.specRank !== null) ? (moy.specRank - boy.specRank) : null;
  const slipped = type === 'DIBELS' ? (specShift !== null && specShift < 0) : (exactShift !== null && exactShift < 0);

  const boyTarget = (gradeGoals && gradeGoals.BOY) ? gradeGoals.BOY.core : null;
  const moyTarget = (gradeGoals && gradeGoals.MOY) ? gradeGoals.MOY.core : null;
  const moyStrategic = (gradeGoals && gradeGoals.MOY && gradeGoals.MOY.strategic) ? gradeGoals.MOY.strategic : null;
  const eoyTarget = (gradeGoals && gradeGoals.EOY) ? gradeGoals.EOY.core : null;

  const expectedMoyRise = (boyTarget !== null && moyTarget !== null) ? (moyTarget - boyTarget) : null;
  const expectedAnnualRise = (boyTarget !== null && eoyTarget !== null) ? (eoyTarget - boyTarget) : null;
  const moyTargetDiff = (moy.hasNumericScore && moyTarget !== null) ? Math.round((moy.score - moyTarget) * 10) / 10 : null;
  const ptsToEoyTarget = (moy.hasNumericScore && eoyTarget !== null) ? Math.max(0, Math.round((eoyTarget - moy.score) * 10) / 10) : null;

  const nearBenchmark = (
    nearPtsThreshold !== null && nearPtsThreshold > 0 && moy.hasNumericScore && moyTarget !== null &&
    moy.atBenchmark === false && (moyTarget - moy.score) >= 1 && (moyTarget - moy.score) <= nearPtsThreshold
  );

  const benchmarkPacePct = (scoreDelta !== null && expectedMoyRise !== null && expectedMoyRise > 0)
    ? Math.round((scoreDelta / expectedMoyRise) * 100)
    : null;

  let gapClosedPct = null;
  let personalMoyGoalPts = null;
  if (boy.hasNumericScore && moyTarget !== null) {
    personalMoyGoalPts = Math.max(0, Math.round((moyTarget - boy.score) * 10) / 10);
    if (moy.hasNumericScore && personalMoyGoalPts > 0) {
      gapClosedPct = Math.max(0, Math.min(150, Math.round(((moy.score - boy.score) / personalMoyGoalPts) * 100)));
    } else if (moy.hasNumericScore && personalMoyGoalPts === 0) {
      gapClosedPct = moy.score >= moyTarget ? 100 : 0;
    }
  }

  let eoyRunwayPct = null;
  if (moy.hasNumericScore && eoyTarget !== null && boyTarget !== null) {
    const base = boy.hasNumericScore ? Math.min(boy.score, boyTarget) : Math.max(0, boyTarget - 40);
    const denom = eoyTarget - base;
    if (denom > 0) eoyRunwayPct = Math.max(0, Math.min(100, Math.round(((moy.score - base) / denom) * 100)));
  }

  let quadrant = 'Not available';
  let growthStrong = null;
  if (boy.hasScore && moy.hasScore && moy.atBenchmark !== null) {
    if (moy.atBenchmark) {
      const heldPace = (expectedMoyRise !== null && scoreDelta !== null) ? (scoreDelta >= expectedMoyRise - paceTolerance_(expectedMoyRise) || moy.exactRank === 4) : (exactShift !== null && exactShift >= 0);
      quadrant = heldPace ? 'Extend' : 'Coasting';
      growthStrong = heldPace;
    } else {
      const closingGap = (exactShift !== null && exactShift > 0) || (expectedMoyRise !== null && scoreDelta !== null && scoreDelta > expectedMoyRise);
      quadrant = closingGap ? 'Working' : 'Change the plan';
      growthStrong = closingGap;
    }
  }

  const paceCat = classifyGrowthPace_(scoreDelta, expectedMoyRise, exactShift, type);

  return {
    boyLevel: boy.rawLevel, moyLevel: moy.rawLevel, boySpecTier: boy.specTier, moySpecTier: moy.specTier,
    boyScore: boy.score, moyScore: moy.score, boyHasScore: boy.hasScore, moyHasScore: moy.hasScore,
    boyHasNumericScore: boy.hasNumericScore, moyHasNumericScore: moy.hasNumericScore,
    boyAtBenchmark: boy.atBenchmark, moyAtBenchmark: moy.atBenchmark,
    scoreDelta: scoreDelta, tierShift: exactShift, specShift: specShift, slipped: slipped,
    nearBenchmark: nearBenchmark, quadrant: quadrant, growthStrong: growthStrong,
    growthGroupId: paceCat.id, growthGroup: paceCat.label,
    hasTargets: moyTarget !== null, boyTarget: boyTarget, moyStrategicTarget: moyStrategic,
    moyTarget: moyTarget, eoyTarget: eoyTarget, expectedMoyRise: expectedMoyRise,
    expectedAnnualRise: expectedAnnualRise, personalMoyGoalPts: personalMoyGoalPts,
    moyTargetDiff: moyTargetDiff, ptsToEoyTarget: ptsToEoyTarget,
    benchmarkPacePct: benchmarkPacePct, gapClosedPct: gapClosedPct, eoyRunwayPct: eoyRunwayPct
  };
}

/* ==========================================================================
   OPTIONAL ROLE FILTERING & PRIVACY SUPPRESSION
   ========================================================================== */

/**
 * True only when the signed-in user can edit the spreadsheet itself. getEditors() throws for
 * accounts without edit access, which is treated as "not an editor".
 */
function isSpreadsheetEditor_(ss, email) {
  if (!email) return false;
  try {
    const editors = ss.getEditors().map(function(u) { return String(u.getEmail() || '').trim().toLowerCase(); });
    if (editors.indexOf(email) !== -1) return true;
    // Editors through a group or shared drive may not be listed individually. If the script is running
    // as this user, getEditors() succeeding already proves they have edit access.
    return String(Session.getEffectiveUser().getEmail() || '').trim().toLowerCase() === email;
  } catch (e) {
    return false;
  }
}

/**
 * Roles come from the 'Staff' tab (email | role | grade | homeroom). Until that tab lists someone,
 * only people who can edit the spreadsheet get in (as admin); everyone else is refused.
 */
function resolveUserRole_(ss) {
  const email = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  const staffSheet = ss.getSheetByName('Staff');

  if (!staffSheet || staffSheet.getLastRow() < 2) {
    if (!isSpreadsheetEditor_(ss, email)) {
      return { authorized: false, reason: 'Staff access is not set up yet. Ask the spreadsheet owner to add a "Staff" tab with email, role, grade and homeroom columns, and list you on it.' };
    }
    return { authorized: true, email: email, role: 'admin', defaultView: 'CORE_CHECK', canSeeDemographics: true, allowedGrades: [], allowedHomerooms: [] };
  }
  if (!email) return { authorized: false, reason: 'Please sign in with your school Google account.' };

  const vals = staffSheet.getDataRange().getDisplayValues();
  const headers = vals[0].map(function(h) { return String(h || '').trim().toLowerCase(); });
  const eIdx = headers.indexOf('email'), rIdx = headers.indexOf('role'), gIdx = headers.indexOf('grade'), hIdx = headers.indexOf('homeroom');

  let role = null;
  const grades = {}, homerooms = {};
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][eIdx] || '').trim().toLowerCase() === email) {
      const r = String(vals[i][rIdx] || 'teacher').trim().toLowerCase();
      if (r === 'admin' || r === 'administrator') role = 'admin';
      else if ((r === 'grade team' || r === 'grade_team') && role !== 'admin') role = 'grade team';
      else if (!role) role = 'teacher';
      if (gIdx !== -1 && vals[i][gIdx]) grades[normalizeGrade_(vals[i][gIdx])] = true;
      if (hIdx !== -1 && vals[i][hIdx]) homerooms[String(vals[i][hIdx]).trim()] = true;
    }
  }
  if (!role) return { authorized: false, reason: 'Your email (' + email + ') is not listed on the Staff tab.' };

  return {
    authorized: true, email: email, role: role,
    defaultView: role === 'admin' ? 'CORE_CHECK' : 'MONDAY_LIST',
    canSeeDemographics: role === 'admin',
    allowedGrades: Object.keys(grades), allowedHomerooms: Object.keys(homerooms)
  };
}

function canAccessStudent_(userInfo, grade, homeroom) {
  if (userInfo.role === 'admin') return true;
  if (userInfo.role === 'grade team') return userInfo.allowedGrades.indexOf(grade) !== -1;
  if (userInfo.role === 'teacher') return userInfo.allowedHomerooms.indexOf(homeroom) !== -1;
  return false;
}

/**
 * Adds one student to the anonymous whole-school and grade counts used on teacher packets.
 * Field names match summarizeScope() in Index.html.
 */
function tallyComparison_(comparison, grade, assessments, visible) {
  Object.keys(comparison).forEach(function(subj) {
    const c = comparison[subj];
    const a = assessments[subj];
    if (!c.school) c.school = newScopeStats_();
    if (!c.grades[grade]) c.grades[grade] = newScopeStats_();
    [c.school, c.grades[grade]].forEach(function(t) {
      t.n++;
      if (visible) t.visible++;
      const key = a.boyLevel + '|' + a.moyLevel;
      t.pairs[key] = (t.pairs[key] || 0) + 1;
      if (a.moyHasScore) { t.moyTested++; if (a.moyAtBenchmark) t.moyAt++; }
      if (a.boyHasScore && a.moyHasScore) {
        t.both++;
        if (a.boyAtBenchmark) { t.holdDenom++; if (a.moyAtBenchmark) t.held++; }
      }
      if (a.nearBenchmark) t.near++;
    });
  });
}

function newScopeStats_() {
  return { n: 0, visible: 0, pairs: {}, moyTested: 0, moyAt: 0, both: 0, holdDenom: 0, held: 0, near: 0 };
}

/**
 * For non-admins, hides a scope when it adds only a few students beyond the ones they can already see,
 * because subtracting their own class would reveal those students' results.
 */
function finalizeComparison_(comparison, userInfo, minSize) {
  function clean(t) {
    if (!t) return null;
    const others = t.n - t.visible;
    if (userInfo.role !== 'admin' && others > 0 && others < minSize) return { suppressed: true };
    delete t.visible;
    return t;
  }
  Object.keys(comparison).forEach(function(subj) {
    const c = comparison[subj];
    c.school = clean(c.school);
    Object.keys(c.grades).forEach(function(g) {
      // Non-admins only need the grades they have students in
      if (userInfo.role !== 'admin' && c.grades[g].visible === 0) delete c.grades[g];
      else c.grades[g] = clean(c.grades[g]);
    });
  });
  return comparison;
}

function buildSuppressedDemographics_(students, minSize) {
  const dims = ['race', 'sped', 'el', 'disadvantaged', 'kaiapuni', 'plan504', 'gender'];
  const subjects = ['DIBELS', 'IXL'];
  const out = {};

  dims.forEach(function(dim) {
    out[dim] = {};
    subjects.forEach(function(subj) {
      const buckets = {};
      students.forEach(function(s) {
        if (!s.demographics) return;
        const k = s.demographics[dim] || 'Unspecified';
        if (!buckets[k]) buckets[k] = { label: k, total: 0, testedMoy: 0, atBm: 0, withTraj: 0, strongTraj: 0 };
        buckets[k].total++;
        const a = s.assessments[subj];
        if (a.moyHasScore) { buckets[k].testedMoy++; if (a.moyAtBenchmark) buckets[k].atBm++; }
        if (a.growthStrong !== null) { buckets[k].withTraj++; if (a.growthStrong === true) buckets[k].strongTraj++; }
      });

      const list = Object.keys(buckets).sort().map(function(k) { return buckets[k]; });
      const suppressedIdx = [];
      list.forEach(function(g, idx) { if (g.total > 0 && g.total < minSize) suppressedIdx.push(idx); });
      if (suppressedIdx.length === 1 && list.length > 1) {
        let nextIdx = -1, smallest = Infinity;
        list.forEach(function(g, idx) {
          if (suppressedIdx.indexOf(idx) === -1 && g.total > 0 && g.total < smallest) { smallest = g.total; nextIdx = idx; }
        });
        if (nextIdx !== -1) suppressedIdx.push(nextIdx);
      }

      out[dim][subj] = list.map(function(g, idx) {
        if (suppressedIdx.indexOf(idx) !== -1) return { label: g.label, suppressed: true };
        return {
          label: g.label, suppressed: false, total: g.total, testedMoy: g.testedMoy, atBm: g.atBm,
          atBmPct: g.testedMoy ? Math.round((g.atBm / g.testedMoy) * 100) : null,
          withTraj: g.withTraj, strongTraj: g.strongTraj,
          strongTrajPct: g.withTraj ? Math.round((g.strongTraj / g.withTraj) * 100) : null
        };
      });
    });
  });

  return out;
}
