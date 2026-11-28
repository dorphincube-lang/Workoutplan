/**
 * 5/3/1 FOR BEGINNERS - TRAINING LOG (Google Apps Script web app)
 * Program data is taken from "531_FOR_BEGINNERS.xlsx" (The Program + PR Sheet tabs).
 *
 * Setup: Extensions > Apps Script (or script.google.com) > paste this as Code.gs,
 * add Index.html next to it, then Deploy > New deployment > Web app
 * (Execute as: Me, Who has access: Only myself).
 */

const LOG_H = ['Timestamp', 'Date', 'Cycle', 'Week', 'Session', 'Lift', 'Training Max', 'Top Set kg',
  'Top Set Reps', 'E1RM', 'Volume kg', 'Sets Done', 'Assistance', 'Assist Reps', 'Bodyweight',
  'Sleep h', 'Energy 1-5', 'Notes'];
const PR_H = ['Date', 'Lift', 'Weight kg', 'Reps', 'E1RM', 'Cycle'];
const LIFTS = ['Squat', 'Bench', 'Deadlift', 'Press'];

// Straight from the spreadsheet. Sessions run in the order the sheet lays them out.
// (Sheet quirk: Week 3 Deadlift/Bench warm-up showed 0.6 x5; normalised to 0.6 x3 like every other block.)
const PROGRAM = {
  sessions: ['Squat', 'Deadlift', 'Bench', 'Bench', 'Press', 'Squat'],
  warm: [[0.4, 1, '5'], [0.5, 1, '5'], [0.6, 1, '3']],
  weeks: {
    1: { main: [[0.65, 1, '5'], [0.75, 1, '5'], [0.85, 1, '5+']], bbb: [0.65, 5, '5'] },
    2: { main: [[0.7, 1, '3'], [0.8, 1, '3'], [0.9, 1, '3+']], bbb: [0.7, 5, '5'] },
    3: { main: [[0.75, 1, '5'], [0.85, 1, '3'], [0.95, 1, '1+']], bbb: [0.75, 5, '5'] }
  },
  assist: {
    'Push': ['Dips', 'Push-ups', 'DB bench', 'DB incline', 'DB press', 'Triceps extensions', 'Pushdowns'],
    'Pull': ['Chin-ups', 'Pull-ups', 'Inverted rows', 'DB rows', 'Machine rows', 'BB rows', 'Face pulls',
      'Band pull-aparts', 'Lat pulldown', 'Curls'],
    'Legs + core': ['Abs', 'Back raises', 'Reverse hypers', 'Lunges', 'Step-ups', 'Bulgarian split squats',
      'KB snatches', 'KB swings']
  }
};

// After hosting the home-screen folder (see steps), paste the full https address of icon-192.png here.
// Example: 'https://yourname.github.io/531-log/icon-192.png'
const ICON_URL = '';

function doGet() {
  const out = HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('5/3/1 Log')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  if (ICON_URL) out.setFaviconUrl(ICON_URL); // browser tab icon
  return out;
}

/* ---------- storage helpers ---------- */

function ss_() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('SS_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) { /* recreate below */ } }
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) ss = SpreadsheetApp.create('5/3/1 Training Log');
  p.setProperty('SS_ID', ss.getId());
  return ss;
}

function sheet_(name, headers) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#0d0e10').setFontColor('#ff5a1f');
    sh.getRange('B:B').setNumberFormat('@'); // keep dates as plain text
    const blank = ss.getSheetByName('Sheet1');
    if (blank && ss.getSheets().length > 1 && blank.getLastRow() === 0) ss.deleteSheet(blank);
  }
  return sh;
}

function cfg_() {
  const raw = PropertiesService.getScriptProperties().getProperty('CFG');
  const base = {
    oneRM: { Squat: 0, Bench: 0, Deadlift: 0, Press: 0 },
    tm: { Squat: 0, Bench: 0, Deadlift: 0, Press: 0 },
    bump: { Squat: 5, Deadlift: 5, Bench: 2.5, Press: 2.5 },
    cycle: 1, week: 1, session: 0, cycleDone: false, ready: false
  };
  return raw ? Object.assign(base, JSON.parse(raw)) : base;
}

function saveCfg_(c) { PropertiesService.getScriptProperties().setProperty('CFG', JSON.stringify(c)); }
function mround_(x, m) { return Math.round(x / m) * m; }

/* ---------- API used by Index.html ---------- */

function getBootstrap() {
  sheet_('Log', LOG_H); sheet_('PRs', PR_H);
  return bootstrap_();
}

function bootstrap_() {
  const log = sheet_('Log', LOG_H);
  const rows = log.getLastRow() > 1 ? log.getRange(2, 1, log.getLastRow() - 1, LOG_H.length).getDisplayValues() : [];
  const history = rows.slice(-40).reverse().map(r => ({
    date: r[1], cycle: r[2], week: r[3], lift: r[5], topW: r[7], topR: r[8], e1: r[9],
    vol: r[10], assist: r[12], assistReps: r[13], bw: r[14], notes: r[17]
  }));
  const bw = rows.filter(r => r[14] !== '').slice(-30).map(r => ({ d: r[1], v: Number(r[14]) }));
  const ps = sheet_('PRs', PR_H);
  const prRows = ps.getLastRow() > 1 ? ps.getRange(2, 1, ps.getLastRow() - 1, PR_H.length).getDisplayValues() : [];
  const prs = prRows.map(r => ({ date: r[0], lift: r[1], w: Number(r[2]), reps: Number(r[3]), e1: Number(r[4]) }));
  return {
    cfg: cfg_(), program: PROGRAM, history: history, bw: bw, prs: prs,
    series: rows.slice(-400).map(r => ({ d: r[1], lift: r[5], e1: Number(r[9]) || 0, vol: Number(r[10]) || 0 })),
    dates: rows.map(r => r[1]), total: rows.length, sheetUrl: ss_().getUrl()
  };
}

/** Save 1RMs (-> 90% Training Max, rounded to 2.5 like the sheet's MROUND) and/or tweak the pointer. */
function saveSetup(p) {
  const c = cfg_();
  if (p.oneRM) {
    LIFTS.forEach(l => {
      const v = Number(p.oneRM[l]) || 0;
      if (v > 0 && (v !== c.oneRM[l] || !c.tm[l])) c.tm[l] = mround_(v * 0.9, 2.5);
      c.oneRM[l] = v;
    });
  }
  if (p.tm) LIFTS.forEach(l => { if (Number(p.tm[l]) > 0) c.tm[l] = Number(p.tm[l]); });
  if (p.bump) LIFTS.forEach(l => { if (Number(p.bump[l]) > 0) c.bump[l] = Number(p.bump[l]); });
  if (p.cycle) c.cycle = Number(p.cycle);
  if (p.week) c.week = Number(p.week);
  if (p.session !== undefined) c.session = Number(p.session);
  c.ready = LIFTS.every(l => c.tm[l] > 0);
  saveCfg_(c);
  return bootstrap_();
}

/** One daily entry -> one row in "Log". Detects PRs (best estimated 1RM per lift) and moves the program pointer. */
function saveEntry(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const c = cfg_();
    const log = sheet_('Log', LOG_H);
    const lift = e.lift || '';
    const topW = Number(e.topW) || 0, topR = Number(e.topR) || 0;
    // Same formula as the PR Sheet tab: reps * weight * 0.0333 + weight
    const e1 = lift && topW > 0 && topR > 0 ? Math.round((topW * topR * 0.0333 + topW) * 10) / 10 : '';

    log.appendRow([new Date(), String(e.date), e.cycle, e.week, e.session, lift || 'Rest day',
      lift ? c.tm[lift] : '', topW || '', topR || '', e1, Number(e.volume) || 0, e.setsDone || '',
      e.assist || '', Number(e.assistReps) || 0, e.bw || '', e.sleep || '', e.energy || '', e.notes || '']);

    let pr = null;
    if (e1 !== '') {
      const ps = sheet_('PRs', PR_H);
      const old = ps.getLastRow() > 1 ? ps.getRange(2, 1, ps.getLastRow() - 1, PR_H.length).getValues() : [];
      const best = old.filter(r => r[1] === lift).reduce((m, r) => Math.max(m, Number(r[4]) || 0), 0);
      if (e1 > best) {
        ps.appendRow([String(e.date), lift, topW, topR, e1, e.cycle]);
        pr = { lift: lift, e1: e1, prev: best, w: topW, reps: topR };
      }
    }

    if (lift && e.advance) {
      c.week = Number(e.week); c.session = Number(e.session) - 1; // follow what was actually trained
      c.session++;
      if (c.session >= PROGRAM.sessions.length) {
        c.session = 0; c.week++;
        if (c.week > 3) { c.week = 3; c.session = PROGRAM.sessions.length - 1; c.cycleDone = true; }
      }
      saveCfg_(c);
    }
    const out = bootstrap_();
    out.pr = pr;
    return out;
  } finally {
    lock.releaseLock();
  }
}

/** End of cycle: add weight to the Training Max (sheet: +2.5-5kg squat/deadlift, +1.25-2.5kg bench/press). */
function bumpCycle() {
  const c = cfg_();
  LIFTS.forEach(l => { c.tm[l] = c.tm[l] + c.bump[l]; });
  c.cycle++; c.week = 1; c.session = 0; c.cycleDone = false;
  saveCfg_(c);
  return bootstrap_();
}
