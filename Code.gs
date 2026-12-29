/**
 * College Pick 'Em: league engine.
 * Lives inside the league's Google Sheet. The website talks to doPost().
 */
const TABS = {
  Settings: ['key', 'value'],
  Players: ['id', 'name', 'email', 'token', 'active', 'admin', 'emailed'],
  Slates: ['id', 'season', 'name', 'status', 'order', 'lockedAt'],
  Games: ['slateId', 'gameId', 'pos', 'kickoff', 'timeTbd', 'away', 'awayAbbr', 'awayLogo', 'awayRank', 'home', 'homeAbbr', 'homeLogo', 'homeRank',
    'label', 'tv', 'line', 'state', 'detail', 'awayScore', 'homeScore', 'winner', 'override'],
  Picks: ['slateId', 'playerId', 'updatedAt', 'by', 'picks', 'readable'],
  Points: ['season', 'label', 'order', 'playerId', 'points'],
  Lines: ['week', 'home', 'away', 'spread'],
  Log: ['when', 'who', 'what']
};
const FEED = 'https://ncaa-api.henrygd.me/scoreboard/football/fbs/';
const LOGO = 'https://www.ncaa.com/sites/default/files/images/logos/schools/bgl/';
const LIVE_SECONDS = 60, IDLE_SECONDS = 600;

/* ---------- setup and menu ---------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("Pick 'Em").addItem('Set up / repair', 'setup').addItem('Refresh scores now', 'refreshNow').addToUi();
}

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(TABS).forEach(name => {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.getRange(1, 1, sh.getMaxRows(), TABS[name].length).setNumberFormat('@');
    sh.getRange(1, 1, 1, TABS[name].length).setValues([TABS[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  if (!read_('Settings').length) {
    append_('Settings', [{key: 'league', value: "College Pick 'Em"}, {key: 'season', value: '2026'}, {key: 'site', value: ''}]);
  }
  if (typeof seed_ === 'function' && !read_('Players').length) seed_();
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'tick') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('tick').timeBased().everyMinutes(5).create();
  bump_();
}

/** Runs every five minutes so scores and locks stay right even when nobody has the site open. */
function tick() { refreshAll_(false); }
function refreshNow() { refreshAll_(true); }

/* ---------- sheet helpers ---------- */
function sheet_(tab) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(tab);
  if (!sh) {
    sh = ss.insertSheet(tab);
    sh.getRange(1, 1, sh.getMaxRows(), TABS[tab].length).setNumberFormat('@');
    sh.getRange(1, 1, 1, TABS[tab].length).setValues([TABS[tab]]).setFontWeight('bold');
  }
  return sh;
}
function read_(tab) {
  const cols = TABS[tab], sh = sheet_(tab), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, cols.length).getValues().map((r, i) => {
    const o = {_row: i + 2};
    cols.forEach((c, j) => { o[c] = r[j] === null || r[j] === undefined ? '' : String(r[j]); });
    return o;
  }).filter(o => o[cols[0]] !== '');
}
function vals_(tab, o) { return TABS[tab].map(c => o[c] === undefined || o[c] === null ? '' : String(o[c])); }
function append_(tab, rows) {
  if (!rows.length) return;
  const sh = sheet_(tab), start = sh.getLastRow() + 1, need = start + rows.length - 1 - sh.getMaxRows();
  if (need > 0) sh.insertRowsAfter(sh.getMaxRows(), need + 50);
  sh.getRange(start, 1, rows.length, TABS[tab].length).setNumberFormat('@').setValues(rows.map(r => vals_(tab, r)));
}
function update_(tab, o) { sheet_(tab).getRange(o._row, 1, 1, TABS[tab].length).setValues([vals_(tab, o)]); }
function remove_(tab, test) {
  const sh = sheet_(tab);
  read_(tab).filter(test).map(r => r._row).sort((a, b) => b - a).forEach(r => sh.deleteRow(r));
}
function settings_() { const o = {}; read_('Settings').forEach(r => { o[r.key] = r.value; }); return o; }
function setSetting_(key, value) {
  const r = read_('Settings').find(x => x.key === key);
  if (r) { r.value = value; update_('Settings', r); } else append_('Settings', [{key: key, value: value}]);
}
function log_(who, what) { append_('Log', [{when: new Date().toISOString(), who: who, what: what}]); }
function locked_(fn) {
  const l = LockService.getScriptLock();
  l.waitLock(25000);
  try { return fn(); } finally { SpreadsheetApp.flush(); l.releaseLock(); }
}
function cache_() { return CacheService.getScriptCache(); }
function bump_() { cache_().put('ver', String(Date.now()), 21600); }
function token_(name) {
  const slug = name.toLowerCase().replace(/[^a-z0-9]+/g, '') || 'player';
  return slug + '-' + Utilities.getUuid().replace(/-/g, '').slice(0, 14);
}
function fail_(msg, code) { const e = new Error(msg); e.code = code || 'BAD'; throw e; }

/* ---------- scores: NCAA.com scoreboard, through the open ncaa-api project ---------- */
function etDay_(d) { return Utilities.formatDate(d, 'America/New_York', 'yyyy-MM-dd'); }
/** The feed is organized by season and week. Week 1 ends on Labor Day, and "P" holds the bowls and playoff. */
function weeksFor_(day) {
  const y = Number(day.slice(0, 4)), m = Number(day.slice(5, 7)), d = Date.parse(day + 'T12:00:00Z');
  if (m < 7) return [(y - 1) + '/P'];
  let labor = new Date(y + '-09-01T12:00:00Z');
  while (labor.getUTCDay() !== 1) labor = new Date(labor.getTime() + 86400000);
  const since = Math.round((d - labor.getTime()) / 86400000), n = since <= 0 ? 1 : Math.ceil(since / 7) + 1, out = [];
  if (n <= 15) out.push(y + '/' + ('0' + n).slice(-2));
  if (m === 12 && Number(day.slice(8)) >= 8) out.push(y + '/P');
  return out;
}
function fetchWeeks_(weeks) {
  const seen = {}, out = [];
  let good = 0, code = '';
  weeks.forEach((w, i) => {
    if (i) Utilities.sleep(400);     // the service allows three requests a second
    const res = UrlFetchApp.fetch(FEED + w + '/all-conf', {muteHttpExceptions: true});
    code = res.getResponseCode();
    if (code !== 200) return;
    good++;
    (JSON.parse(res.getContentText()).games || []).forEach(x => {
      const g = parseGame_(x.game);
      if (g && !seen[g.gameId]) { seen[g.gameId] = 1; out.push(g); }
    });
  });
  if (!good) fail_('The scoreboard is not answering right now (code ' + code + '). Try again in a few minutes.');
  return out;
}
function fullName_(n) {
  const known = {'Southern California': 'USC', 'Miami (FL)': 'Miami'};
  if (known[n]) return known[n];
  return n.replace(/ St\.$/, ' State').replace(/ Mich\.$/, ' Michigan').replace(/ Ky\.$/, ' Kentucky').replace(/ Tenn\.$/, ' Tennessee').replace(/ Ill\.$/, ' Illinois')
    .replace(/^Fla\. /, 'Florida ').replace(/^Ga\. /, 'Georgia ').replace(/^La\. /, 'Louisiana ').replace(/ Ala\.$/, ' Alabama').replace(/ Miss\.$/, ' Miss').replace(/ Fla\.$/, ' Florida').replace(/ Ariz\.$/, ' Arizona').replace(/ La\.$/, ' Louisiana').replace(/ Mo\. State$/, ' Missouri State');
}
function parseGame_(g) {
  if (!g || !g.away || !g.home || !g.away.names.short || !g.home.names.short) return null;
  const words = [g.gameState, g.finalMessage, g.currentPeriod, g.startTime].join(' ');
  const dead = /cancel|postpone|no contest/i.test(words);
  const state = dead ? 'void' : g.gameState === 'final' ? 'post' : g.gameState === 'live' ? 'in' : 'pre';
  const tbd = !/\d/.test(g.startTime || '') || !Number(g.startTimeEpoch), d = (g.startDate || '').split('/');
  if (tbd && d.length !== 3) return null;
  const kickoff = tbd ? new Date(d[2] + '-' + d[0] + '-' + d[1] + 'T17:00:00Z') : new Date(Number(g.startTimeEpoch) * 1000);
  const played = state === 'in' || state === 'post', a = Number(g.away.score), h = Number(g.home.score);
  const nice = t => String(t || '').replace(/^FINAL/, 'Final').replace(/^HALF(TIME)?$/i, 'Halftime');
  const side = t => ({name: fullName_(t.names.short), abbr: t.names.char6, logo: LOGO + t.names.seo + '.svg', rank: Number(t.rank) >= 1 && Number(t.rank) <= 25 ? t.rank : ''});
  const A = side(g.away), H = side(g.home);
  return {
    gameId: String(g.gameID), kickoff: kickoff.toISOString(), timeTbd: tbd ? 'yes' : '',
    away: A.name, awayAbbr: A.abbr, awayLogo: A.logo, awayRank: A.rank, home: H.name, homeAbbr: H.abbr, homeLogo: H.logo, homeRank: H.rank,
    label: '', tv: g.network || '', line: '', state: state,
    detail: dead ? 'No contest' : state === 'post' ? nice(g.finalMessage || 'Final') : state === 'in' ? (/half/i.test(g.currentPeriod) ? 'Halftime' : [g.contestClock, g.currentPeriod].filter(String).join(' ')) : '',
    awayScore: played ? String(g.away.score || 0) : '', homeScore: played ? String(g.home.score || 0) : '',
    winner: state !== 'post' ? '' : g.away.winner ? 'away' : g.home.winner ? 'home' : a > h ? 'away' : h > a ? 'home' : ''
  };
}

/* ---------- spreads: CollegeFootballData.com, with a free key the commissioner enters ---------- */
function nameKey_(n) {
  const k = String(n).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/^#\d+ /, '').replace(/ St\.?$/, ' State').toLowerCase().replace(/[^a-z0-9]/g, '');
  const same = {miamifl: 'miami', southerncalifornia: 'usc', umass: 'massachusetts', appalachianstate: 'appstate', ulmonroe: 'ulm', armywestpoint: 'army', cal: 'california', northernillinois: 'niu', floridainternational: 'fiu'};
  return same[k] || k;
}
function spreadText_(home, away, spread) {
  const n = Number(spread);
  if (spread === '' || spread === null || spread === undefined || isNaN(n)) return '';
  return n === 0 ? 'Even' : (n < 0 ? home : away) + ' -' + Math.abs(n);
}
/** Adds a spread to each game. A team plays once a week, so matching either side is enough. */
function addSpreads_(games, weeks) {
  const key = PropertiesService.getScriptProperties().getProperty('spreadKey');
  let rows = read_('Lines').filter(x => weeks.indexOf(x.week) >= 0), problem = '';
  if (key) weeks.forEach(w => {
    const hit = cache_().get('lines:' + w);
    if (hit) { rows = rows.concat(JSON.parse(hit)); return; }
    const parts = w.split('/'), q = 'year=' + parts[0] + (parts[1] === 'P' ? '&seasonType=postseason' : '&seasonType=regular&week=' + Number(parts[1]));
    const res = UrlFetchApp.fetch('https://api.collegefootballdata.com/lines?' + q, {muteHttpExceptions: true, headers: {Authorization: 'Bearer ' + key}});
    if (res.getResponseCode() !== 200) { problem = res.getResponseCode() === 401 ? 'The spread key was not accepted. Check it in League settings.' : 'Spreads are not available right now.'; return; }
    const got = JSON.parse(res.getContentText()).map(g => {
      const vals = (g.lines || []).map(l => l.spread).filter(v => v !== null && v !== undefined).map(Number).sort((a, b) => a - b);
      return vals.length ? {home: g.homeTeam, away: g.awayTeam, spread: vals[Math.floor((vals.length - 1) / 2)]} : null;
    }).filter(Boolean);
    rows = rows.concat(got);
    const text = JSON.stringify(got);
    if (text.length < 95000) cache_().put('lines:' + w, text, 1800);
  });
  const by = {};
  rows.forEach(x => { by[nameKey_(x.home)] = x; by[nameKey_(x.away)] = x; });
  games.forEach(g => {
    const h = nameKey_(g.home), a = nameKey_(g.away), x = by[h] || by[a];
    if (!x) return;
    const flipped = nameKey_(x.home) === a || nameKey_(x.away) === h;
    g.line = spreadText_(g.home, g.away, flipped ? -Number(x.spread) : x.spread);
  });
  return problem;
}

/* ---------- practice season: real games replayed on the commissioner's say-so ---------- */
function isPractice_(season) { return /practice/i.test(season); }
function isTry_(games) { return games.length > 0 && games.every(g => /^try-/.test(g.gameId)); }
function clearPractice_() {
  const ids = read_('Slates').filter(s => isPractice_(s.season)).map(s => s.id);
  ['Games', 'Picks'].forEach(t => remove_(t, x => ids.indexOf(x.slateId) >= 0));
  remove_('Slates', s => ids.indexOf(s.id) >= 0);
  remove_('Points', x => isPractice_(x.season));
}

/* ---------- locks and results ---------- */
/** What counts for scoring: a commissioner override beats the scoreboard. */
function eff_(g) {
  if (g.override === 'void') return {state: 'void', winner: ''};
  if (g.override === 'away' || g.override === 'home') return {state: 'post', winner: g.override};
  return {state: g.state || 'pre', winner: g.state === 'post' ? g.winner : ''};
}
function lockTime_(slate, games) {
  if (slate.lockedAt) return slate.lockedAt;
  const t = games.filter(g => g.timeTbd !== 'yes' && eff_(g).state !== 'void').map(g => g.kickoff).sort();
  return t[0] || '';
}
function isLocked_(slate, games, now) {
  if (slate.lockedAt) return true;
  if (isTry_(games)) return false;     // practice slates lock when the commissioner kicks them off
  if (games.some(g => g.state === 'in' || g.state === 'post')) return true;
  const t = lockTime_(slate, games);
  return !!t && now >= new Date(t).getTime();
}
function isDone_(games) {
  return games.length > 0 && games.every(g => { const e = eff_(g); return e.state === 'void' || (e.state === 'post' && e.winner); });
}

function refreshAll_(force) {
  const slates = read_('Slates').filter(s => s.status === 'open');
  const all = read_('Games');
  const todo = slates.filter(s => {
    const g = all.filter(x => x.slateId === s.id);
    if (!g.length || isTry_(g) || (!force && isDone_(g) && s.lockedAt)) return false;
    if (force) return true;
    if (cache_().get('fresh:' + s.id)) return false;
    return true;
  });
  if (!todo.length) return;
  const l = LockService.getScriptLock();
  if (!l.tryLock(force ? 20000 : 50)) return;
  try {
    const now = Date.now();
    todo.forEach(s => {
      const live = all.some(g => g.slateId === s.id && eff_(g).state !== 'void' && g.state !== 'post' && new Date(g.kickoff).getTime() - 120000 <= now);
      cache_().put('fresh:' + s.id, '1', live ? LIVE_SECONDS : IDLE_SECONDS);
    });
    const ids = todo.map(s => s.id), rows = read_('Games').filter(g => ids.indexOf(g.slateId) >= 0);
    const days = {};
    rows.filter(g => force || g.state !== 'post').forEach(g => weeksFor_(etDay_(new Date(g.kickoff))).forEach(d => { days[d] = 1; }));
    const list = Object.keys(days);
    let fresh = {};
    if (list.length) {
      try { fetchWeeks_(list).forEach(g => { fresh[g.gameId] = g; }); } catch (err) { console.warn('Scoreboard did not answer: ' + err); }
    }
    let changed = false;
    rows.forEach(g => {
      const f = fresh[g.gameId];
      if (!f) return;
      const before = vals_('Games', g).join('|');
      const keepLine = g.state === 'pre' && f.state === 'pre' && f.line ? f.line : g.line;
      Object.assign(g, f, {line: keepLine, label: g.label || f.label});
      if (vals_('Games', g).join('|') !== before) { update_('Games', g); changed = true; }
    });
    todo.forEach(s => {
      if (s.lockedAt) return;
      const mine = rows.filter(g => g.slateId === s.id);
      if (isLocked_(s, mine, Date.now())) { s.lockedAt = lockTime_(s, mine) || new Date().toISOString(); updateLock_(s); changed = true; }
    });
    if (changed) bump_();
    SpreadsheetApp.flush();
  } finally { l.releaseLock(); }
}
function updateLock_(s) {
  const r = read_('Slates').find(x => x.id === s.id);
  if (r) { r.lockedAt = s.lockedAt; update_('Slates', r); }
}

/* ---------- picks and scoring ---------- */
/** Stored as "gameId:away,gameId:home,..." from most to least confident. */
function parsePicks_(str, games) {
  const valid = {}, out = [];
  games.forEach(g => { valid[g.gameId] = 1; });
  String(str || '').split(',').forEach(p => {
    const [g, t] = p.split(':');
    if (valid[g] === 1) { valid[g] = 2; out.push({g: g, t: t === 'away' || t === 'home' ? t : ''}); }
  });
  games.forEach(g => { if (valid[g.gameId] === 1) out.push({g: g.gameId, t: ''}); });
  return out;
}
/**
 * League rules, all in one place:
 *  - right pick earns its confidence number, wrong pick earns zero
 *  - a canceled game drops out; the best pick left keeps the top number and the rest move up
 *  - every pick wrong ("perfectly imperfect") earns the same as every pick right
 *  - no picks in, no points
 */
function score_(picks, games) {
  const by = {}, n = games.length;
  games.forEach(g => { by[g.gameId] = eff_(g); });
  let c = n, pts = 0, w = 0, l = 0, pending = 0, full = 0, blank = 0, active = 0, open = 0;
  const detail = picks.map(p => {
    const e = by[p.g];
    if (e.state === 'void') return {g: p.g, t: p.t, c: 0, r: 'void'};
    const conf = c--;
    active++; full += conf;
    const settled = e.state === 'post' && e.winner;
    if (!settled) open++;
    let r = 'open';
    if (!p.t) { blank++; r = 'blank'; }
    else if (!settled) pending += conf;
    else if (e.winner === p.t) { r = 'win'; w++; pts += conf; }
    else { r = 'loss'; l++; }
    return {g: p.g, t: p.t, c: conf, r: r};
  });
  const has = picks.some(p => p.t);
  const perfect = has && active > 0 && w === active;
  const imperfect = has && active > 0 && l === active;
  if (imperfect) pts = full;
  let max = pts + pending;
  if (has && !blank && w === 0 && active > 0) max = full;
  return {has: has, complete: has && !picks.some(p => !p.t && by[p.g].state !== 'void'), pts: pts, w: w, l: l, max: max, perfect: perfect, imperfect: imperfect, done: open === 0, picks: detail};
}
function rank_(rows, key) {
  rows.sort((a, b) => b[key] - a[key] || a.name.localeCompare(b.name));
  rows.forEach((r, i) => { r.rank = i && rows[i - 1][key] === r[key] ? rows[i - 1].rank : i + 1; });
  return rows;
}

/* ---------- what the website reads ---------- */
function publicData_(slateId, view) {
  const ver = cache_().get('ver') || '0', key = ['pub', ver, slateId || '', view || ''].join(':');
  const hit = cache_().get(key);
  if (hit) return JSON.parse(hit);
  const cfg = settings_(), now = Date.now();
  const players = read_('Players').filter(p => p.active === 'yes');
  const allGames = read_('Games'), allPicks = read_('Picks');
  const slates = read_('Slates').filter(s => s.status === 'open' && s.season === cfg.season).sort((a, b) => a.order - b.order);
  slates.forEach(s => {
    s.games = allGames.filter(g => g.slateId === s.id).sort((a, b) => a.pos - b.pos);
    s.locked = isLocked_(s, s.games, now);
    s.done = isDone_(s.games);
    s.score = {};
    players.forEach(p => {
      const row = allPicks.find(x => x.slateId === s.id && x.playerId === p.id);
      s.score[p.id] = score_(parsePicks_(row && row.picks, s.games), s.games);
    });
  });
  const lockedOnes = slates.filter(s => s.locked);
  let cur = slates.find(s => s.id === slateId);
  if (!cur && view === 'picks') cur = slates.find(s => !s.locked);
  if (!cur) cur = lockedOnes.filter(s => !s.done)[0] || lockedOnes[lockedOnes.length - 1] || slates[0];

  let slate = null, board = [];
  if (cur) {
    slate = {id: cur.id, name: cur.name, lock: lockTime_(cur, cur.games), locked: cur.locked, done: cur.done, games: cur.games.map(pubGame_)};
    board = players.map(p => {
      const s = cur.score[p.id], base = {id: p.id, name: p.name, complete: s.complete};
      return cur.locked ? Object.assign(base, s) : base;     // picks never leave the sheet before the lock
    });
    if (cur.locked) rank_(board, 'pts'); else board.sort((a, b) => a.name.localeCompare(b.name));
  }
  const points = read_('Points').filter(r => r.season === cfg.season);
  const cols = {};
  points.forEach(r => { cols['p:' + r.label] = {key: 'p:' + r.label, label: r.label, order: Number(r.order)}; });
  lockedOnes.forEach(s => { cols['s:' + s.id] = {key: 's:' + s.id, label: s.name, order: Number(s.order), live: !s.done}; });
  const rows = players.map(p => {
    const by = {};
    points.filter(r => r.playerId === p.id).forEach(r => { by['p:' + r.label] = Number(r.points) || 0; });
    lockedOnes.forEach(s => { by['s:' + s.id] = s.score[p.id].pts; });
    return {id: p.id, name: p.name, by: by, total: Object.keys(by).reduce((t, k) => t + by[k], 0)};
  });
  const out = {
    league: cfg.league, seasonName: cfg.season,
    slates: slates.map(s => ({id: s.id, name: s.name, locked: s.locked, done: s.done})),
    slate: slate, board: board,
    season: {cols: Object.keys(cols).map(k => cols[k]).sort((a, b) => a.order - b.order), rows: rank_(rows, 'total')}
  };
  const text = JSON.stringify(out);
  if (text.length < 95000) cache_().put(key, text, secondsToLock_(slates, now));
  return out;
}
/** Never let a cached page outlive a lock by more than a moment. */
function secondsToLock_(slates, now) {
  let s = 20;
  slates.forEach(x => {
    if (x.locked) return;
    const t = lockTime_(x, x.games);
    if (t) s = Math.min(s, Math.max(1, Math.ceil((new Date(t).getTime() - now) / 1000)));
  });
  return s;
}
function pubGame_(g) {
  const e = eff_(g), o = {};
  ['gameId', 'kickoff', 'away', 'awayAbbr', 'awayLogo', 'awayRank', 'home', 'homeAbbr', 'homeLogo', 'homeRank', 'label', 'tv', 'line', 'detail', 'awayScore', 'homeScore', 'override'].forEach(k => { o[k] = g[k]; });
  o.timeTbd = g.timeTbd === 'yes'; o.state = e.state; o.winner = e.winner;
  return o;
}

/* ---------- web entry points ---------- */
function doGet() {
  const site = settings_().site;
  return HtmlService.createHtmlOutput(site ? '<p>The league site is at <a target="_top" href="' + site + '">' + site + '</a></p>' : "<p>College Pick 'Em is running.</p>");
}
function doPost(e) {
  let out;
  try {
    const q = JSON.parse(e.postData.contents);
    const me = q.token ? read_('Players').find(p => p.token === q.token && p.active === 'yes') : null;
    if (q.token && !me) fail_('This personal link is no longer active. Ask the commissioner for your current one.', 'AUTH');
    if (ACTIONS[q.action]) out = ACTIONS[q.action](q, me);
    else if (ADMIN[q.action]) {
      if (!me || me.admin !== 'yes') fail_('Only the commissioner can do that.', 'AUTH');
      out = ADMIN[q.action](q, me);
    } else fail_('Unknown request.');
    out = Object.assign({ok: true, now: new Date().toISOString()}, out);
  } catch (err) {
    out = {ok: false, error: err.message || String(err), code: err.code || 'ERR', now: new Date().toISOString()};
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

const ACTIONS = {
  load(q, me) {
    refreshAll_(false);
    const out = publicData_(q.slateId, q.view);
    if (me) {
      out.me = {id: me.id, name: me.name, admin: me.admin === 'yes'};
      if (out.slate) out.mine = myPicks_(out.slate.id, me.id);
    }
    return out;
  },
  save(q, me) {
    if (!me) fail_('Open your personal link to make picks.', 'AUTH');
    const forId = q.forPlayer || me.id, acting = forId !== me.id || q.override === true;
    if (acting && me.admin !== 'yes') fail_('You can only change your own picks.', 'AUTH');
    return locked_(() => {
      const slate = read_('Slates').find(s => s.id === q.slateId && s.status === 'open');
      if (!slate) fail_('That slate is not open.');
      const player = read_('Players').find(p => p.id === forId);
      if (!player) fail_('That player was not found.');
      const games = read_('Games').filter(g => g.slateId === slate.id).sort((a, b) => a.pos - b.pos);
      const isLate = isLocked_(slate, games, Date.now());
      if (isLate && !acting) fail_('This slate has locked. The first game has kicked off.', 'LOCKED');
      const picks = parsePicks_((q.picks || []).map(p => p.g + ':' + p.t).join(','), games);
      const by = {}; games.forEach(g => { by[g.gameId] = g; });
      const row = {
        slateId: slate.id, playerId: player.id, updatedAt: new Date().toISOString(), by: me.id,
        picks: picks.map(p => p.g + ':' + p.t).join(','),
        readable: player.name + ', ' + slate.name + ': ' + picks.map((p, i) => (games.length - i) + ' ' + (p.t ? by[p.g][p.t] : '(no pick)')).join(', ')
      };
      const old = read_('Picks').find(r => r.slateId === slate.id && r.playerId === player.id);
      if (old) { row._row = old._row; update_('Picks', row); } else append_('Picks', [row]);
      if (acting) log_(me.name, 'Entered picks for ' + player.name + ', ' + slate.name + (isLate ? ' (after the lock)' : ''));
      if (acting || !old) bump_();
      return {savedAt: row.updatedAt};
    });
  }
};
function myPicks_(slateId, playerId) {
  const games = read_('Games').filter(g => g.slateId === slateId).sort((a, b) => a.pos - b.pos);
  const row = read_('Picks').find(r => r.slateId === slateId && r.playerId === playerId);
  return {picks: parsePicks_(row && row.picks, games), savedAt: row ? row.updatedAt : ''};
}

/* ---------- commissioner ---------- */
const ADMIN = {
  admin() {
    const cfg = settings_(), games = read_('Games'), picks = read_('Picks'), now = Date.now();
    const players = read_('Players');
    return {
      settings: cfg, practice: isPractice_(cfg.season), hasSpreadKey: !!PropertiesService.getScriptProperties().getProperty('spreadKey'),
      players: players.map(p => ({id: p.id, name: p.name, email: p.email, token: p.token, active: p.active === 'yes', admin: p.admin === 'yes', emailed: p.emailed})),
      slates: read_('Slates').filter(s => s.season === cfg.season).sort((a, b) => b.order - a.order).map(s => {
        const g = games.filter(x => x.slateId === s.id).sort((a, b) => a.pos - b.pos);
        const inn = players.filter(p => {
          const row = picks.find(x => x.slateId === s.id && x.playerId === p.id);
          return row && score_(parsePicks_(row.picks, g), g).complete;
        }).map(p => p.id);
        return {id: s.id, name: s.name, status: s.status, lock: lockTime_(s, g), locked: isLocked_(s, g, now), done: isDone_(g), complete: inn, games: g.map(pubGame_)};
      }),
      points: read_('Points').filter(r => r.season === cfg.season),
      mailLeft: MailApp.getRemainingDailyQuota()
    };
  },
  findGames(q) {
    const weeks = {};
    let n = 0;
    for (let d = Date.parse(q.from + 'T12:00:00Z'); d <= Date.parse(q.to + 'T12:00:00Z') && n < 21; d += 86400000, n++) weeksFor_(new Date(d).toISOString().slice(0, 10)).forEach(w => { weeks[w] = 1; });
    if (!n) fail_('Pick a start date that comes before the end date.');
    const games = fetchWeeks_(Object.keys(weeks)).filter(g => { const d = etDay_(new Date(g.kickoff)); return d >= q.from && d <= q.to; });
    const problem = addSpreads_(games, Object.keys(weeks));
    if (isPractice_(settings_().season)) games.forEach(g => Object.assign(g, {gameId: 'try-' + g.gameId, state: 'pre', detail: '', awayScore: '', homeScore: '', winner: ''}));
    return {games: games.sort((a, b) => a.kickoff < b.kickoff ? -1 : 1), problem: problem};
  },
  saveSlate(q, me) {
    return locked_(() => {
      const name = String(q.name || '').trim();
      if (!name) fail_('Give the slate a name first.');
      const games = (q.games || []).slice().sort((a, b) => a.kickoff < b.kickoff ? -1 : a.kickoff > b.kickoff ? 1 : 0);
      const old = q.id ? read_('Slates').find(s => s.id === q.id) : null;
      const oldGames = old ? read_('Games').filter(g => g.slateId === old.id) : [];
      const frozen = old && old.status === 'open' && isLocked_(old, oldGames, Date.now());
      const same = old && games.length === oldGames.length && games.every(g => oldGames.some(o => o.gameId === String(g.gameId)));
      if (frozen && !same) fail_('This slate has locked, so its games cannot change. You can still rename it, or drop a game with "No contest."');
      if (!games.length) fail_('Pick at least one game.');
      const cfg = settings_(), id = old ? old.id : 's' + Date.now().toString(36);
      const status = q.open ? 'open' : old ? old.status : 'draft';
      if (old) update_('Slates', Object.assign(old, {name: name, status: status, order: frozen ? old.order : new Date(games[0].kickoff).getTime()}));
      else append_('Slates', [{id: id, season: cfg.season, name: name, status: status, order: new Date(games[0].kickoff).getTime(), lockedAt: ''}]);
      if (!frozen) {
        remove_('Games', g => g.slateId === id);
        append_('Games', games.map((g, i) => {
          const kept = oldGames.find(o => o.gameId === String(g.gameId));
          return Object.assign({}, kept || {}, kept ? {} : g, {slateId: id, gameId: String(g.gameId), pos: i + 1, timeTbd: (kept ? kept.timeTbd === 'yes' : g.timeTbd === true || g.timeTbd === 'yes') ? 'yes' : '', override: kept ? kept.override : ''});
        }));
      }
      log_(me.name, (old ? 'Updated ' : 'Created ') + name + ' (' + status + ', ' + games.length + ' games)');
      cache_().remove('fresh:' + id);
      bump_();
      return {id: id};
    });
  },
  deleteSlate(q, me) {
    return locked_(() => {
      const s = read_('Slates').find(x => x.id === q.id);
      if (!s) fail_('That slate is already gone.');
      if (read_('Picks').some(p => p.slateId === s.id)) fail_('People have picks on this slate, so it cannot be deleted.');
      remove_('Games', g => g.slateId === s.id);
      remove_('Slates', x => x.id === s.id);
      log_(me.name, 'Deleted ' + s.name); bump_();
      return {};
    });
  },
  override(q, me) {
    return locked_(() => {
      const g = read_('Games').find(x => x.slateId === q.slateId && x.gameId === q.gameId);
      if (!g) fail_('That game was not found.');
      g.override = ['away', 'home', 'void'].indexOf(q.value) >= 0 ? q.value : '';
      update_('Games', g);
      log_(me.name, 'Set ' + g.away + ' at ' + g.home + ' to ' + (g.override === 'void' ? 'no contest' : g.override ? g[g.override] + ' won' : 'automatic'));
      bump_();
      return {};
    });
  },
  playerPicks(q) { return myPicks_(q.slateId, q.playerId); },
  savePlayer(q, me) {
    return locked_(() => {
      const name = String(q.name || '').trim();
      if (!name) fail_('A player needs a name.');
      const all = read_('Players');
      if (all.some(p => p.id !== q.id && p.name.toLowerCase() === name.toLowerCase())) fail_('Someone is already using that name.');
      const old = all.find(p => p.id === q.id);
      if (old && old.id === me.id && q.active === false) fail_('You cannot remove yourself.');
      if (old) update_('Players', Object.assign(old, {name: name, email: String(q.email || '').trim(), active: q.active === false ? 'no' : 'yes'}));
      else append_('Players', [{id: 'p' + Date.now().toString(36), name: name, email: String(q.email || '').trim(), token: token_(name), active: 'yes', admin: '', emailed: ''}]);
      log_(me.name, (old ? 'Updated ' : 'Added ') + name); bump_();
      return {};
    });
  },
  newLink(q, me) {
    return locked_(() => {
      const p = read_('Players').find(x => x.id === q.id);
      if (!p) fail_('That player was not found.');
      p.token = token_(p.name); p.emailed = '';
      update_('Players', p); log_(me.name, 'Made a new link for ' + p.name);
      return {token: p.token};
    });
  },
  savePoints(q, me) {
    return locked_(() => {
      const label = String(q.label || '').trim(), season = settings_().season;
      if (!label) fail_('Give these points a name, like "Playoff."');
      const old = read_('Points').filter(r => r.season === season && r.label === label);
      const order = old.length ? old[0].order : Date.now();
      remove_('Points', r => r.season === season && r.label === label);
      const rows = Object.keys(q.points || {}).filter(id => q.points[id] !== '' && !isNaN(Number(q.points[id])))
        .map(id => ({season: season, label: label, order: order, playerId: id, points: Number(q.points[id])}));
      append_('Points', rows);
      log_(me.name, 'Saved points for ' + label); bump_();
      return {};
    });
  },
  saveSettings(q, me) {
    return locked_(() => {
      if (String(q.season || '').trim()) setSetting_('season', String(q.season).trim());
      if (String(q.spreadKey || '').trim()) { PropertiesService.getScriptProperties().setProperty('spreadKey', String(q.spreadKey).trim().replace(/^Bearer\s+/i, '')); }
      if (String(q.league || '').trim()) setSetting_('league', String(q.league).trim());
      log_(me.name, 'Changed settings'); bump_();
      return {};
    });
  },
  practiceMode(q, me) {
    return locked_(() => {
      const cfg = settings_(), real = cfg.realSeason || cfg.season.replace(/ *practice */i, '');
      clearPractice_();
      setSetting_('realSeason', real);
      setSetting_('season', q.on ? 'Practice' : real);
      log_(me.name, q.on ? 'Started a practice season' : 'Ended practice'); bump_();
      return {};
    });
  },
  /** step: start = lock and fill in sample picks for everyone else; next = finish one game; all = finish every game */
  practiceStep(q, me) {
    return locked_(() => {
      const s = read_('Slates').find(x => x.id === q.id), games = read_('Games').filter(g => g.slateId === q.id).sort((a, b) => a.pos - b.pos);
      if (!s || !isTry_(games) || s.status !== 'open') fail_('That is not an open practice slate.');
      if (q.step === 'start') {
        const have = read_('Picks').filter(p => p.slateId === s.id).map(p => p.playerId);
        append_('Picks', read_('Players').filter(p => p.active === 'yes' && p.id !== me.id && have.indexOf(p.id) < 0).map(p => {
          const mix = games.map(g => [Math.random(), g.gameId + ':' + (Math.random() < 0.6 ? 'home' : 'away')]).sort((a, b) => a[0] - b[0]).map(x => x[1]);
          return {slateId: s.id, playerId: p.id, updatedAt: new Date().toISOString(), by: 'practice', picks: mix.join(','), readable: 'Sample picks'};
        }));
        s.lockedAt = new Date().toISOString(); update_('Slates', s);
      } else {
        if (!s.lockedAt) fail_('Kick off the slate first.');
        const left = games.filter(g => eff_(g).state === 'pre').slice(0, q.step === 'all' ? 99 : 1), weeks = {};
        left.forEach(g => weeksFor_(etDay_(new Date(g.kickoff))).forEach(w => { weeks[w] = 1; }));
        if (left.length) {
          const real = fetchWeeks_(Object.keys(weeks));
          left.forEach(g => {
            const f = real.find(x => 'try-' + x.gameId === g.gameId);
            if (f) update_('Games', Object.assign(g, {state: f.state, detail: f.detail, awayScore: f.awayScore, homeScore: f.homeScore, winner: f.winner}));
          });
        }
      }
      bump_();
      return {};
    });
  },
  saveLines(q) {
    return locked_(() => {
      remove_('Lines', x => x.week === q.week);
      append_('Lines', (q.lines || []).map(x => ({week: q.week, home: x.home, away: x.away, spread: x.spread})));
      return {};
    });
  },
  email(q, me) {
    const cfg = settings_();
    if (!cfg.site) fail_('The site address is missing from the Settings tab.');
    const ids = q.ids || [], people = read_('Players').filter(p => ids.indexOf(p.id) >= 0 && p.active === 'yes' && /@/.test(p.email));
    const subject = String(q.subject || '').trim(), body = String(q.body || '').trim();
    if (!subject || !body) fail_('The email needs a subject and a message.');
    if (people.length > MailApp.getRemainingDailyQuota()) fail_('Gmail will not allow that many emails today. Try again tomorrow.');
    const failed = [];
    people.forEach(p => {
      const link = cfg.site + '#t=' + p.token;
      const text = body.replace(/\{name\}/g, p.name);
      const safe = text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\n/g, '<br>');
      try {
        MailApp.sendEmail({
          to: p.email, subject: subject, name: cfg.league, body: text + '\n\nYour personal link: ' + link,
          htmlBody: '<div style="font:16px/1.5 Arial,sans-serif;color:#14211b;max-width:520px"><p>' + safe + '</p><p style="margin:24px 0"><a href="' + link +
            '" style="background:#14563a;color:#fff;text-decoration:none;font-weight:bold;padding:13px 22px;border-radius:8px;display:inline-block">Open my picks</a></p>' +
            '<p style="font-size:13px;color:#5b6b63">This link is yours alone. Save it, because it works all season.</p></div>'
        });
        p.emailed = new Date().toISOString(); update_('Players', p);
      } catch (err) { failed.push(p.name); log_('system', 'Email failed for ' + p.name + ': ' + err); }
    });
    log_(me.name, 'Emailed ' + (people.length - failed.length) + ' people: ' + subject);
    return {sent: people.length - failed.length, failed: failed};
  }
};
