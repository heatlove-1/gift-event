/**
 * 선물 썰매 레이스 — Google Apps Script 서버
 * 구글 시트(확장 프로그램 > Apps Script)에 붙여 넣고, setup()을 한 번 실행한 뒤 웹 앱으로 배포하세요.
 */
const SH = { SET: '설정', P: '참가자', G: '선물', W: '당첨' };
const DEF = { title: '선물 썰매 레이스', cohorts: '1기,2기,3기', pin: '1234', phase: 'lobby', round: '', result: '', draw: '', trophies: '{}', format: '{"rounds":3,"points":[10,8,6,5,4,3,2,1]}', match: '',
  prizes: '[{"place":1,"gift":"특별 선물","count":1},{"place":2,"gift":"치킨 기프티콘","count":1},{"place":3,"gift":"커피 쿠폰","count":1}]', award: '', awarded: '', unit: '팀' };

/* ---------- 바깥(GitHub Pages) 화면이 부르는 창구 ----------
 * 화면은 GitHub Pages에서 열고, 이 스크립트는 데이터만 주고받습니다.
 * 그래서 휴대폰에 구글 계정이 여러 개 로그인돼 있어도 "파일을 열 수 없습니다"가 뜨지 않아요.
 * 배포: 실행 사용자 = 나, 액세스 권한 = 모든 사용자 (코드를 바꾸면 '새 버전'으로 다시 배포) */
const API = { getState, join, tap, adminCheck, adminSave, adminFormat, adminNewMatch, adminPrizes, adminAward, adminLobby, adminBattle, adminFinish, adminDraw, adminVoid, adminReset, adminPeople, adminKick };
function api_(fn, args) {
  let out;
  try {
    if (!Object.prototype.hasOwnProperty.call(API, fn)) throw new Error('알 수 없는 요청이에요.');
    out = { ok: true, data: API[fn].apply(null, Array.isArray(args) ? args : []) };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
function doPost(e) {
  let b = {};
  try { b = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (x) {}
  return api_(b.fn, b.args || []);
}

function doGet(e) {
  if (e && e.parameter && e.parameter.fn) return api_(e.parameter.fn, jp_(e.parameter.args, []));
  // 예전처럼 이 주소로 바로 열어도 화면이 나와요
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('선물 썰매 레이스')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** 처음 한 번 실행: 시트와 기본 설정을 만듭니다. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mk = (n, h) => {
    const s = ss.getSheetByName(n) || ss.insertSheet(n);
    if (s.getLastRow() === 0) { s.appendRow(h); s.setFrozenRows(1); }
    return s;
  };
  const set = mk(SH.SET, ['키', '값']);
  set.getRange('B:B').setNumberFormat('@');
  mk(SH.P, ['id', '이름', '기수', '입장시각', '라운드', '탭수', '당첨']).getRange('B:C').setNumberFormat('@');
  const g = mk(SH.G, ['선물명', '수량']);
  mk(SH.W, ['시각', '선물', '이름', '기수', 'id']);
  const cur = {}; rows_(SH.SET).forEach(r => { cur[String(r[0])] = 1; });
  Object.keys(DEF).forEach(k => { if (!(k in cur)) set.appendRow([k, DEF[k]]); });
  if (g.getLastRow() < 2) g.getRange(2, 1, 3, 2).setValues([['커피 쿠폰', 5], ['치킨 기프티콘', 2], ['특별 선물', 1]]);
  clear_();
}

/* ---------- 공통 ---------- */
function sh_(n) {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(n);
  if (!s) throw new Error('먼저 Apps Script에서 setup을 실행해 주세요.');
  return s;
}
function rows_(n) {
  const s = sh_(n), r = s.getLastRow();
  return r < 2 ? [] : s.getRange(2, 1, r - 1, s.getLastColumn()).getValues();
}
function settings_() {
  const o = {};
  rows_(SH.SET).forEach(r => { if (r[0] !== '') o[String(r[0])] = String(r[1]); });
  // 예전 버전으로 만든 시트에 새 설정 칸이 없어도 기본값으로 동작
  Object.keys(DEF).forEach(k => { if (!(k in o)) o[k] = DEF[k]; });
  return o;
}
function put_(obj) {
  const s = sh_(SH.SET);
  const keys = s.getRange(1, 1, Math.max(1, s.getLastRow()), 1).getValues().map(r => String(r[0]));
  Object.keys(obj).forEach(k => {
    const v = typeof obj[k] === 'string' ? obj[k] : JSON.stringify(obj[k]);
    const i = keys.indexOf(k);
    if (i < 0) { s.appendRow([k, v]); keys.push(k); } else s.getRange(i + 1, 2).setValue(v);
  });
}
function jp_(s, d) { try { return s ? JSON.parse(s) : d; } catch (e) { return d; } }
function clean_(s, n) { return String(s == null ? '' : s).replace(/\s+/g, ' ').trim().replace(/^[=+\-@]+/, '').slice(0, n); }
function shuffle_(a) { a = a.slice(); for (let i = a.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); [a[i], a[j]] = [a[j], a[i]]; } return a; }
function clear_() { CacheService.getScriptCache().remove('st'); }
function locked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ---------- 상태 ---------- */
function build_() {
  const st = settings_();
  const cohorts = (st.cohorts || '').split(',').map(x => x.trim()).filter(Boolean);
  const round = jp_(st.round, null), tro = jp_(st.trophies, {});
  const m = {};
  cohorts.forEach((c, i) => { m[c] = { name: c, i: i, present: 0, taps: 0, wins: tro[c] || 0 }; });
  const P = rows_(SH.P), p = {}, ppl = [];
  P.forEach((r, k) => {
    const id = String(r[0]);
    if (!id) return;
    const key = 'p' + (k + 2), taps = round && String(r[4]) === round.id ? Number(r[5]) || 0 : 0;
    p[id] = [String(r[1]), String(r[2]), String(r[6] || ''), k + 2, key];
    ppl.push({ key: key, name: String(r[1]), cohort: String(r[2]), taps: taps });
    const c = m[String(r[2])];
    if (!c) return;
    c.present++;
    c.taps += taps;
  });
  ppl.sort((a, b) => b.taps - a.taps);
  const rank = {}; let pl = 0;
  ppl.forEach((x, i) => { if (!i || x.taps !== ppl[i - 1].taps) pl = i + 1; if (x.taps > 0) rank[x.key] = [pl, x.taps]; });
  const W = rows_(SH.W), used = {};
  W.forEach(w => { used[String(w[1])] = (used[String(w[1])] || 0) + 1; });
  return {
    title: st.title || DEF.title,
    unit: st.unit || DEF.unit,
    phase: st.phase || 'lobby',
    url: ScriptApp.getService().getUrl() || '',
    cohorts: cohorts.map(c => { const x = m[c]; x.avg = x.present ? Math.round(x.taps / x.present * 10) / 10 : 0; return x; }),
    total: Object.keys(p).length,
    round: round,
    result: jp_(st.result, null),
    draw: jp_(st.draw, null),
    format: fmt_(st),
    indiv: ppl.filter(x => x.taps > 0).slice(0, 12),
    match: jp_(st.match, null),
    prizes: prizes_(st),
    award: jp_(st.award, null),
    awarded: st.awarded || '',
    autoAward: st.autoAward !== '0',
    gifts: rows_(SH.G).filter(r => String(r[0]) !== '').map(r => {
      const q = Number(r[1]) || 0, n = String(r[0]);
      return { name: n, qty: q, left: Math.max(0, q - (used[n] || 0)) };
    }),
    winners: W.slice(-80).reverse().map(w => ({ gift: String(w[1]), name: String(w[2]), cohort: String(w[3]) })),
    _p: p,
    _ppl: ppl,
    _rank: rank
  };
}
function state_() {
  const c = CacheService.getScriptCache(), h = c.get('st');
  if (h) return JSON.parse(h);
  const s = build_();
  try { c.put('st', JSON.stringify(s), 2); } catch (e) {}
  return s;
}
function out_(s, pid) {
  const me = pid ? s._p[pid] : null;
  const o = Object.assign({}, s);
  delete o._p; delete o._ppl; delete o._rank;
  o.now = Date.now();
  const rk = me ? s._rank[me[4]] : null;
  o.me = me ? { name: me[0], cohort: me[1], won: me[2], key: me[4], rank: rk ? rk[0] : 0, taps: rk ? rk[1] : 0 } : null;
  return o;
}

/* ---------- 참가자 ---------- */
function getState(pid) {
  const s = state_();
  if (autoFinish_(s)) return out_(build_(), pid);
  return out_(s, pid);
}

function join(name, cohort) {
  name = clean_(name, 20); cohort = String(cohort || '');
  if (!name) throw new Error('이름을 입력해 주세요.');
  return locked_(() => {
    const s = build_();
    const solo = s.format.type === 'solo';
    if (!(solo && !cohort) && !s.cohorts.some(c => c.name === cohort)) throw new Error('팀을 골라 주세요.');
    let id = Object.keys(s._p).find(k => s._p[k][0] === name && s._p[k][1] === cohort);
    if (!id) {
      id = Utilities.getUuid().replace(/-/g, '').slice(0, 12);
      sh_(SH.P).appendRow([id, name, cohort, new Date(), '', 0, '']);
      SpreadsheetApp.flush();
    }
    clear_();
    const o = out_(build_(), id);
    o.myId = id;
    return o;
  });
}

/** 탭 수는 누적값으로 보냅니다(중복 전송해도 안전). */
function tap(pid, rid, n) {
  const s = state_(), r = s.round, me = s._p[pid];
  if (me && s.phase === 'battle' && r && r.id === rid) {
    const t = Date.now();
    if (t <= r.endAt + 4000) {
      const lim = Math.max(0, Math.floor((Math.min(t, r.endAt) - r.startAt) / 1000 * 15)) + 10;
      n = Math.max(0, Math.min(Math.floor(Number(n) || 0), lim));
      sh_(SH.P).getRange(me[3], 5, 1, 2).setValues([[rid, n]]);
    }
  }
  if (autoFinish_(s)) return out_(build_(), pid);
  return out_(s, pid);
}

/* ---------- 진행자 ---------- */
function auth_(pin) {
  if (String(pin) !== String(settings_().pin || DEF.pin)) throw new Error('진행자 PIN이 맞지 않아요.');
}
function done_() { SpreadsheetApp.flush(); clear_(); return out_(build_(), ''); }

function adminCheck(pin) { auth_(pin); return out_(build_(), ''); }

function adminSave(pin, cfg) {
  auth_(pin);
  cfg = cfg || {};
  const seen = {};
  const cohorts = (cfg.cohorts || []).map(x => clean_(x, 12).replace(/,/g, ' ')).filter(x => x && !seen[x] && (seen[x] = 1)).slice(0, 20);
  if (!cohorts.length) throw new Error('팀을 1개 이상 입력해 주세요.');
  const unit = clean_(cfg.unit, 6).replace(/[,\s]/g, '');
  put_(Object.assign({ title: clean_(cfg.title, 40) || DEF.title, cohorts: cohorts.join(',') }, unit ? { unit: unit } : {}));
  const g = sh_(SH.G);
  if (g.getLastRow() > 1) g.getRange(2, 1, g.getLastRow() - 1, 2).clearContent();
  const gs = (cfg.gifts || []).map(x => [clean_(x.name, 30), Math.max(0, Math.min(999, Math.floor(Number(x.qty)) || 1))]).filter(x => x[0]).slice(0, 50);
  if (gs.length) g.getRange(2, 1, gs.length, 2).setValues(gs);
  return done_();
}

function adminLobby(pin) { auth_(pin); put_({ phase: 'lobby' }); return done_(); }

/* ---------- 경기 방식(단판·여러 판) ---------- */
function fmt_(st) {
  const f = jp_(st.format, null) || jp_(DEF.format, {});
  const pts = (f.points || []).map(n => Math.max(0, Math.floor(Number(n)) || 0)).slice(0, 20);
  return { type: f.type === 'solo' ? 'solo' : 'team', rounds: Math.max(1, Math.min(10, Math.floor(Number(f.rounds)) || 1)), points: pts.length ? pts : [10, 8, 6, 5, 4, 3, 2, 1] };
}
function newMatch_(f) { return { id: 'm' + Date.now(), type: f.type, rounds: f.rounds, points: f.points, results: [], totals: {}, names: {}, done: false, winner: '', winnerKey: '' }; }

/** 경기 방식 저장 + 새 경기 시작 (type: team 기수 대항 / solo 개인전, rounds: 판 수, points: 1위부터 등수별 점수) */
function adminFormat(pin, rounds, points, type) {
  auth_(pin);
  const f = fmt_({ format: JSON.stringify({ rounds: rounds, points: points, type: type }) });
  put_({ format: f, match: newMatch_(f), phase: 'lobby', round: '', result: '', draw: '' });
  return done_();
}
function adminNewMatch(pin) {
  auth_(pin);
  put_({ match: newMatch_(fmt_(settings_())), phase: 'lobby', round: '', result: '', draw: '' });
  return done_();
}

function adminBattle(pin, secs) {
  auth_(pin);
  return locked_(() => {
    secs = Math.max(5, Math.min(120, Math.floor(Number(secs)) || 20));
    const st = settings_();
    let m = jp_(st.match, null);
    if (!m || m.done) m = newMatch_(fmt_(st));
    const t = Date.now();
    const round = { id: 'r' + t, secs: secs, startAt: t + 4000, endAt: t + 4000 + secs * 1000, no: m.results.length + 1, of: m.rounds, matchId: m.id, type: m.type || 'team' };
    put_({ phase: 'battle', round: round, result: '', draw: '', match: m });
    return done_();
  });
}

/** 진행자가 직접 누르는 '지금 결과 확정' (보통은 배틀이 끝나면 자동으로 확정돼요) */
function adminFinish(pin) {
  auth_(pin);
  return locked_(() => { finish_(); return done_(); });
}

/** 배틀이 끝나고 4초가 지나면 누가 상태를 묻든 한 번만 자동 확정 */
const AUTO_MS = 4000;
function autoFinish_(s) {
  if (s.phase !== 'battle' || !s.round || Date.now() < s.round.endAt + AUTO_MS) return false;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(4000)) return false;
  try {
    if (settings_().phase !== 'battle') return true;
    finish_();
    SpreadsheetApp.flush(); clear_();
    return true;
  } catch (e) { return false; } finally { lock.releaseLock(); }
}

function finish_() {
  {
    const s = build_();
    if (s.phase !== 'battle' || !s.round) throw new Error('진행 중인 응원 배틀이 없어요.');
    const st = settings_();
    let m = jp_(st.match, null);
    if (!m || m.id !== s.round.matchId) m = newMatch_(fmt_(st));
    if ((m.type || 'team') === 'solo') { finishSolo_(s, m); afterFinish_(); return; }
    const ranking = s.cohorts.filter(c => c.present)
      .map(c => ({ name: c.name, avg: c.avg, taps: c.taps, present: c.present }))
      .sort((a, b) => b.avg - a.avg || b.taps - a.taps);
    ranking.forEach((x, i) => {
      const prev = ranking[i - 1];
      x.place = prev && prev.avg === x.avg && prev.taps === x.taps ? prev.place : i + 1;
      x.pts = x.taps > 0 ? (m.points[x.place - 1] || 0) : 0;
      m.totals[x.name] = (m.totals[x.name] || 0) + x.pts;
    });
    const winner = ranking.length && ranking[0].taps > 0 ? ranking[0].name : '';
    m.results.push({ no: m.results.length + 1, roundId: s.round.id, winner: winner, ranking: ranking.map(x => ({ name: x.name, place: x.place, pts: x.pts })) });
    const tro = jp_(st.trophies, {});
    if (winner) tro[winner] = (tro[winner] || 0) + 1;
    // 누적 순위: 총점 → 판 우승 횟수 → 이번 판 순위
    const wins = {};
    m.results.forEach(r => { if (r.winner) wins[r.winner] = (wins[r.winner] || 0) + 1; });
    const lastPlace = {}; ranking.forEach(x => { lastPlace[x.name] = x.place; });
    const standings = s.cohorts.map(c => ({ name: c.name, total: m.totals[c.name] || 0, wins: wins[c.name] || 0, last: lastPlace[c.name] || 99 }))
      .sort((a, b) => b.total - a.total || b.wins - a.wins || a.last - b.last);
    const final = m.results.length >= m.rounds;
    if (final) { m.done = true; m.winner = standings.length && standings[0].total > 0 ? standings[0].name : ''; }
    put_({ phase: 'result', match: m, trophies: tro,
      result: { roundId: s.round.id, at: Date.now(), no: m.results.length, of: m.rounds, winner: winner, ranking: ranking, standings: standings, final: final, champion: final ? m.winner : '',
        members: members_(s, final && m.rounds > 1 ? m.winner : winner) } });
    afterFinish_();
  }
}
/** 우승 기수 화면에 띄울 멤버 이름(최대 40명) */
function members_(s, cohort) {
  if (!cohort) return [];
  return s._ppl.filter(x => x.cohort === cohort).sort((a, b) => b.taps - a.taps).slice(0, 40).map(x => x.name);
}
/** 최종 결과면 순위별 선물 자동 지급 (설정에서 켜 둔 경우) */
function afterFinish_() {
  const st = settings_();
  if (st.autoAward === '0') return;
  const s = build_();
  if (!s.result || !s.result.final || !s.prizes.length || s.awarded === s.result.roundId) return;
  try { award_(s, 6500); } catch (e) { /* 지급할 대상이 없으면 조용히 넘어감 */ }
}

/** 개인전 결과: 개인별 탭 수 순위로 점수를 줍니다. */
function finishSolo_(s, m) {
  m.names = m.names || {};
  const list = s._ppl.filter(x => x.taps > 0).map(x => ({ key: x.key, name: x.name, cohort: x.cohort, taps: x.taps }));
  list.forEach((x, i) => {
    const prev = list[i - 1];
    x.place = prev && prev.taps === x.taps ? prev.place : i + 1;
    x.pts = m.points[x.place - 1] || 0;
    if (x.pts) m.totals[x.key] = (m.totals[x.key] || 0) + x.pts;
    m.names[x.key] = [x.name, x.cohort];
  });
  const top = list[0];
  m.results.push({ no: m.results.length + 1, roundId: s.round.id, winner: top ? top.key : '', ranking: list.slice(0, 20).map(x => ({ key: x.key, place: x.place, pts: x.pts })) });
  const wins = {};
  m.results.forEach(r => { if (r.winner) wins[r.winner] = (wins[r.winner] || 0) + 1; });
  const lastPlace = {}; list.forEach(x => { lastPlace[x.key] = x.place; });
  const standings = Object.keys(m.totals).map(k => ({ key: k, name: m.names[k][0], cohort: m.names[k][1], total: m.totals[k], wins: wins[k] || 0, last: lastPlace[k] || 999 }))
    .sort((a, b) => b.total - a.total || b.wins - a.wins || a.last - b.last).slice(0, 20);
  const final = m.results.length >= m.rounds;
  if (final && standings.length) { m.done = true; m.winnerKey = standings[0].key; m.winner = standings[0].name; }
  else if (final) m.done = true;
  const nm = x => x ? x.name + (x.cohort ? ' (' + x.cohort + ')' : '') : '';
  put_({ phase: 'result', match: m,
    result: { solo: true, roundId: s.round.id, at: Date.now(), no: m.results.length, of: m.rounds, winner: nm(top), winnerKey: top ? top.key : '',
      ranking: list.slice(0, 10), total: list.length, standings: standings.slice(0, 10), final: final,
      champion: final && standings.length ? nm(standings[0]) : '', championKey: final && standings.length ? standings[0].key : '' } });
}

function adminDraw(pin, gift, mode) {
  auth_(pin);
  return locked_(() => {
    const s = build_();
    const g = s.gifts.find(x => x.name === gift);
    if (!g) throw new Error('선물을 골라 주세요.');
    if (g.left < 1) throw new Error('이 선물은 남은 수량이 없어요.');
    const res = s.result, ra = {}, ok = {};
    s.cohorts.forEach(c => { ok[c.name] = 1; });
    const m = s.match, useTot = m && m.results && m.results.length;
    if (useTot) Object.keys(m.totals).forEach(k => { ra[k] = m.totals[k]; });
    else ((res && res.ranking) || []).forEach(x => { ra[x.name] = x.avg; });
    const mx = Math.max(1, ...Object.keys(ra).map(k => ra[k]));
    const solo = m && m.type === 'solo';
    let cand = Object.keys(s._p).map(id => ({ id: id, name: s._p[id][0], cohort: s._p[id][1], won: s._p[id][2], row: s._p[id][3], key: s._p[id][4] }))
      .filter(x => !x.won && (solo || ok[x.cohort]));
    if (solo) {
      // 개인전: champ = 상위 10명 안에서, weighted = 개인 점수만큼 가중
      const pts = {};
      if (useTot) Object.keys(m.totals).forEach(k => { pts[k] = m.totals[k]; });
      else ((res && res.ranking) || []).forEach(x => { pts[x.key] = x.taps; });
      if (mode === 'champ') {
        const keys = {};
        (m.done ? (res && res.standings) || [] : (res && res.ranking) || []).slice(0, 10).forEach(x => { keys[x.key] = 1; });
        if (!Object.keys(keys).length) throw new Error('먼저 배틀 결과를 확정해 주세요.');
        cand = cand.filter(x => keys[x.key]);
      }
      const px = Math.max(1, ...Object.keys(pts).map(k => pts[k]));
      cand.forEach(x => { x.w = mode === 'weighted' ? 1 + 3 * ((pts[x.key] || 0) / px) : 1; });
    } else if (mode === 'champ') {
      const champ = (m && m.done && m.winner) || (res && res.winner);
      if (!champ) throw new Error('먼저 응원 배틀 결과를 확정해 주세요.');
      cand = cand.filter(x => x.cohort === champ);
    }
    if (!cand.length) throw new Error('추첨할 사람이 없어요. 모두 당첨됐거나 참가자가 없어요.');
    if (!cand.length) throw new Error('추첨할 사람이 없어요. 모두 당첨됐거나 대상이 없어요.');
    const w = cand.map(x => x.w || (mode === 'weighted' ? 1 + 2 * ((ra[x.cohort] || 0) / mx) : 1));
    let r = Math.random() * w.reduce((a, b) => a + b, 0), k = 0;
    for (; k < cand.length - 1; k++) { r -= w[k]; if (r <= 0) break; }
    const win = cand[k];
    sh_(SH.P).getRange(win.row, 7).setValue(gift);
    sh_(SH.W).appendRow([new Date(), gift, win.name, win.cohort, win.id]);
    const pool = shuffle_(cand.filter(x => x !== win)).slice(0, 24).map(x => [x.name, x.cohort]);
    const t = Date.now();
    put_({ phase: 'draw', draw: { id: 'd' + t, gift: gift, name: win.name, cohort: win.cohort, startAt: t + 1500, pool: pool, mode: mode } });
    return done_();
  });
}

/* ---------- 순위별 선물 지급 ---------- */
function prizes_(st) {
  return (jp_(st.prizes, []) || []).map(x => ({ place: Math.max(1, Math.min(100, Math.floor(Number(x.place)) || 1)), gift: clean_(x.gift, 30), count: Math.max(1, Math.min(50, Math.floor(Number(x.count)) || 1)) }))
    .filter(x => x.gift).sort((a, b) => a.place - b.place).slice(0, 30);
}
/** 순위별 선물 저장: [{place:1, gift:'치킨', count:1}, ...] */
function adminPrizes(pin, list, auto) {
  auth_(pin);
  const pz = prizes_({ prizes: JSON.stringify(list || []) });
  put_({ prizes: pz, autoAward: auto === false ? '0' : '1' });
  // 순위에 적은 선물이 선물 목록에 없거나 모자라면 자동으로 채움
  const need = {}; pz.forEach(z => { need[z.gift] = (need[z.gift] || 0) + z.count; });
  const g = sh_(SH.G), rows = rows_(SH.G), used = {};
  rows_(SH.W).forEach(w => { used[String(w[1])] = (used[String(w[1])] || 0) + 1; });
  Object.keys(need).forEach(n => {
    const i = rows.findIndex(r => String(r[0]) === n);
    if (i < 0) { g.appendRow([n, need[n]]); rows.push([n, need[n]]); }
    else if ((Number(rows[i][1]) || 0) - (used[n] || 0) < need[n]) g.getRange(i + 2, 2).setValue((used[n] || 0) + need[n]);
  });
  return done_();
}
/** 확정된 결과(여러 판이면 최종 총점)대로 선물을 지급합니다. 기수 대항은 그 기수 안에서 받을 사람을 무작위로 뽑습니다. */
function adminAward(pin) {
  auth_(pin);
  return locked_(() => { award_(build_(), 1500); return done_(); });
}
function award_(s, delay) {
  {
    const res = s.result;
    if (!res || s.phase === 'battle') throw new Error('먼저 배틀 결과를 확정해 주세요.');
    if (s.awarded === res.roundId) throw new Error('이 결과로는 이미 선물을 지급했어요.');
    if (!s.prizes.length) throw new Error('순위별 선물을 먼저 정하고 저장해 주세요.');
    const useFinal = !!(res.final && res.of > 1), solo = !!res.solo;
    const order = (useFinal ? res.standings : res.ranking) || [];
    const left = {}; s.gifts.forEach(g => { left[g.name] = g.left; });
    const people = Object.keys(s._p).map(id => ({ id: id, name: s._p[id][0], cohort: s._p[id][1], won: s._p[id][2], row: s._p[id][3], key: s._p[id][4] }));
    const items = [], skipped = [], took = {};
    s.prizes.forEach(z => {
      const o = order[z.place - 1];
      if (!o) { skipped.push(z.place + '위 대상 없음'); return; }
      let cand;
      if (solo) { const per = people.find(x => x.key === o.key); cand = per ? Array(z.count).fill(per) : []; }
      else {
        const inC = people.filter(x => x.cohort === o.name && x.won !== '(불참)');
        cand = shuffle_(inC.filter(x => !x.won && !took[x.row])).concat(shuffle_(inC.filter(x => x.won || took[x.row])));
      }
      for (let i = 0; i < z.count; i++) {
        const per = cand[i];
        if (!per) { skipped.push((solo ? z.place + '위' : o.name) + ' 인원 부족'); break; }
        if ((left[z.gift] || 0) < 1) { skipped.push(z.gift + ' 수량 부족'); break; }
        left[z.gift]--; took[per.row] = 1;
        items.push({ place: z.place, gift: z.gift, name: per.name, cohort: per.cohort, team: solo ? '' : o.name, id: per.id, row: per.row, won: per.won, key: per.key });
      }
    });
    if (!items.length) throw new Error('지급할 대상이 없어요. ' + skipped.join(', '));
    const W = sh_(SH.W), P = sh_(SH.P), wonNow = {};
    items.forEach(it => {
      W.appendRow([new Date(), it.gift, it.name, it.cohort, it.id]);
      const cur = wonNow[it.row] !== undefined ? wonNow[it.row] : (it.won === '(불참)' ? '' : it.won || '');
      wonNow[it.row] = cur ? cur + ', ' + it.gift : it.gift;
    });
    Object.keys(wonNow).forEach(r => P.getRange(Number(r), 7).setValue(wonNow[r]));
    const t = Date.now();
    put_({ phase: 'award', awarded: res.roundId,
      award: { id: 'a' + t, startAt: t + delay, final: useFinal, solo: solo, skipped: skipped,
        items: items.map(it => ({ place: it.place, gift: it.gift, name: it.name, cohort: it.cohort, team: it.team, key: solo ? it.key : '' })) } });
  }
}

/** 직전 당첨자가 자리에 없을 때: 당첨을 취소하고 그 사람은 이후 추첨에서 빠집니다. */
function adminVoid(pin) {
  auth_(pin);
  return locked_(() => {
    const W = sh_(SH.W), n = W.getLastRow();
    if (n < 2) throw new Error('취소할 당첨이 없어요.');
    const last = W.getRange(n, 1, 1, 5).getValues()[0];
    W.deleteRows(n, 1);
    const s = build_(), me = s._p[String(last[4])];
    if (me) sh_(SH.P).getRange(me[3], 7).setValue('(불참)');
    const d = s.draw;
    if (d) { d.voided = true; put_({ draw: d }); }
    return done_();
  });
}

/* ---------- 참가자 관리 ---------- */
/** 참가자 목록(진행자용) */
function adminPeople(pin) {
  auth_(pin);
  return rows_(SH.P).filter(r => String(r[0])).map(r => ({
    id: String(r[0]), name: String(r[1]), cohort: String(r[2]),
    at: r[3] instanceof Date ? r[3].getTime() : (Date.parse(r[3]) || 0), won: String(r[6] || '')
  }));
}
/** 참가자 내보내기: ids(한 명 또는 여러 명)를 참가자 시트에서 지웁니다. 당첨 기록은 남아요. */
function adminKick(pin, ids) {
  auth_(pin);
  return locked_(() => {
    const set = {}; [].concat(ids || []).forEach(i => { set[String(i)] = 1; });
    const P = sh_(SH.P), R = rows_(SH.P);
    let n = 0;
    for (let k = R.length - 1; k >= 0; k--) if (set[String(R[k][0])]) { P.deleteRow(k + 2); n++; }
    if (!n) throw new Error('지울 참가자를 찾지 못했어요. 이미 나갔을 수 있어요.');
    return done_();
  });
}

function adminReset(pin, what) {
  auth_(pin);
  return locked_(() => {
    if (what === 'all') {
      [SH.P, SH.W].forEach(n => { const s = sh_(n); if (s.getLastRow() > 1) s.deleteRows(2, s.getLastRow() - 1); });
      put_({ phase: 'lobby', round: '', result: '', draw: '', trophies: {}, match: '', award: '', awarded: '' });
    } else {
      put_({ trophies: {}, result: '', match: '', phase: 'lobby', round: '' });
    }
    return done_();
  });
}
