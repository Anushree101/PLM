/* Berrylush PLM — core backend (Apps Script). Database = the bound Google Sheet. */
const TZ = 'Asia/Kolkata', DAY = 864e5, WIN = 60; // WIN = 30-day sell-through % that counts as a "winning" style
const SHEETS = {
  Styles: ['style_id','style_name','category','drop_month','fabric','priority','stage','stage_since','target_launch','target_cost','cogs','vendor','status','hold_reason','hold_review','reject_reason','mood_url','brief','po_number','po_qty','qc_result','live_date','sell_through_30d','trend_source','created_by','created_at'],
  Stage_History: ['style_id','from_stage','to_stage','entered_at','exited_at','moved_by','comment'],
  Approvals: ['approval_id','style_id','stage','approver_role','status','requested_by','requested_at','decided_by','decided_at','comment'],
  Audit_Log: ['timestamp','user','role','style_id','action','field','old_value','new_value','note'],
  Trend_Inputs: ['style_id','source_type','keyword','trend_direction','interest_score','competitor_brand','reference_url','added_by','added_at'],
  Users: ['email','name','role','active'],
  Config: ['key','value'],
  Automation_Runs: ['run_id','automation','trigger','started_at','status','recipients','summary']
};
// n=stage, o=owner role, sla=days allowed, ap=needs approval, back=stage a rejection returns to, req=fields needed to leave stage
const STAGES = [
  {n:'Idea', o:'Designer', sla:3, req:['mood_url','trend_source']},
  {n:'Design brief', o:'Designer', sla:4, req:['brief','fabric','target_cost','target_launch']},
  {n:'Brief approval', o:'Head of Design', sla:2, ap:1, back:'Design brief', req:[]},
  {n:'Sampling', o:'Production', sla:14, req:['vendor']},
  {n:'Sample approval', o:'Head of Design', sla:3, ap:1, back:'Sampling', req:[]},
  {n:'Costing', o:'Production', sla:5, req:['cogs']},
  {n:'Costing approval', o:'Finance', sla:3, ap:1, back:'Costing', req:[]},
  {n:'PO', o:'Production', sla:4, req:['po_number','po_qty']},
  {n:'In production', o:'Production', sla:25, req:[]},
  {n:'QC', o:'Production', sla:4, req:['qc_result']},
  {n:'Ready to launch', o:'Growth', sla:5, req:['live_date']},
  {n:'Live', o:'Growth', sla:0, req:[]}
];
const DATECOLS = ['stage_since','target_launch','hold_review','live_date'];
const NUM = ['target_cost','cogs','po_qty','sell_through_30d'];
const DES = ['Designer','Head of Design'];
const FR = { // who may edit which field (Founder may edit all)
  style_name:DES, category:DES, drop_month:DES, priority:DES, fabric:DES, brief:DES, mood_url:DES,
  target_cost:[...DES,'Finance'], target_launch:[...DES,'Growth'], vendor:['Production'], cogs:['Production','Finance'],
  po_number:['Production'], po_qty:['Production'], qc_result:['Production'], live_date:['Growth'], sell_through_30d:['Growth']
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('Berrylush PLM')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------- data helpers ---------- */
let _ss;
const ssx = () => _ss || (_ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('DB')));
const sh = n => ssx().getSheetByName(n);
const D = s => s ? Utilities.parseDate(String(s).slice(0, 10), TZ, 'yyyy-MM-dd') : '';
const fmt = d => { const t = Utilities.formatDate(d, TZ, 'yyyy-MM-dd HH:mm'); return t.endsWith(' 00:00') ? t.slice(0, 10) : t; };
const today = () => D(Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'));
const CACHED = ['Styles', 'Approvals', 'Users'];
function rows(n) {
  const c = CacheService.getScriptCache();
  const hit = CACHED.includes(n) && c.get('c:' + n);
  if (hit) return JSON.parse(hit);
  const v = sh(n).getDataRange().getValues(), h = v[0];
  const out = v.slice(1).map((r, i) => { const o = {_row: i + 2}; h.forEach((k, j) => o[k] = r[j] instanceof Date ? fmt(r[j]) : r[j]); return o; });
  if (CACHED.includes(n)) { try { c.put('c:' + n, JSON.stringify(out), 300); } catch (e) {} }
  return out;
}
function add(n, o) {
  sh(n).appendRow(SHEETS[n].map(k => { let v = o[k]; if (v === undefined) return ''; if (DATECOLS.includes(k) && typeof v === 'string') v = D(v); return v; }));
  CacheService.getScriptCache().remove('c:' + n);
}
function patch(n, row, o) { // one write per row instead of one per cell
  const h = SHEETS[n], r = sh(n).getRange(row, 1, 1, h.length), v = r.getValues()[0];
  Object.keys(o).forEach(k => { let x = o[k]; if (DATECOLS.includes(k) && typeof x === 'string') x = D(x); v[h.indexOf(k)] = x; });
  r.setValues([v]);
  CacheService.getScriptCache().remove('c:' + n);
}
const log = (u, id, a, f, o, n, note) => add('Audit_Log', {timestamp: new Date(), user: u.email, role: u.role, style_id: id, action: a, field: f || '', old_value: o === undefined ? '' : o, new_value: n === undefined ? '' : n, note: note || ''});
const sty = id => { const s = rows('Styles').find(x => x.style_id === id); if (!s) throw new Error('Style not found'); return s; };
const sIdx = s => STAGES.findIndex(x => x.n === s.stage);

/* ---------- auth (hashes live in Script Properties, never in the shared sheet) ---------- */
const hash = (salt, pw) => Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + pw));
function login(email, pw) {
  email = String(email || '').trim().toLowerCase();
  const c = JSON.parse(PropertiesService.getScriptProperties().getProperty('CRED') || '{}')[email];
  const u = rows('Users').find(x => String(x.email).toLowerCase() === email && x.active !== false);
  if (!c || !u || hash(c.s, String(pw)) !== c.h) throw new Error('Wrong email or password. Check the test logins and try again.');
  const t = Utilities.getUuid();
  CacheService.getScriptCache().put('s:' + t, email, 21600);
  return boot({email: u.email, name: u.name, role: u.role}, t);
}
function auth(t, roles) {
  const e = CacheService.getScriptCache().get('s:' + t);
  if (!e) throw new Error('Session expired. Log in again.');
  const u = rows('Users').find(x => x.email === e);
  if (!u) throw new Error('User not found');
  if (roles && !roles.includes(u.role)) throw new Error(u.role + ' cannot do this action.');
  return {email: u.email, name: u.name, role: u.role};
}
function W(tok, roles, fn) { // every write: authorised, locked, then returns fresh data
  const u = auth(tok, roles), l = LockService.getScriptLock();
  l.waitLock(20000);
  try { fn(u); } finally { l.releaseLock(); }
  return boot(u, tok);
}

/* ---------- computed numbers (the single source of truth for UI, alerts and sheet) ---------- */
function enrich(s, pend) {
  const i = sIdx(s), st = STAGES[i], t = today(), active = s.status === 'Active';
  const days = s.stage_since ? Math.floor((t - D(s.stage_since)) / DAY) : 0;
  let rem = 0;
  if (active && i < 11) { rem = Math.max(st.sla - days, 0); for (let j = i + 1; j <= 10; j++) rem += STAGES[j].sla; }
  const proj = active && i < 11 ? new Date(t.getTime() + rem * DAY) : null, tl = s.target_launch ? D(s.target_launch) : null;
  s.days_in_stage = days; s.sla = st.sla; s.stuck = active && st.sla > 0 && days > st.sla;
  s.projected_launch = proj ? fmt(proj) : '';
  s.launch_flag = !active || i === 11 ? '' : !tl ? 'Date not set' : proj > tl ? 'At risk' : 'On track';
  s.variance_pct = (s.target_cost !== '' && s.cogs !== '' && Number(s.target_cost) > 0) ? Math.round((s.cogs - s.target_cost) / s.target_cost * 1000) / 10 : null;
  s.cogs_flag = s.variance_pct === null ? '' : s.variance_pct > 10 ? 'red' : s.variance_pct > 0 ? 'amber' : 'green';
  const p = (pend || []).find(a => a.style_id === s.style_id);
  s.waiting_on = s.status === 'Rejected' || s.status === 'Live' ? '-' : s.status === 'On hold' ? 'On hold' : p ? p.approver_role : st.o;
  return s;
}
function approverFor(stage, s) {
  if (stage === 'Brief approval') return s.priority === 'Hero' ? 'Founder' : 'Head of Design';
  if (stage === 'Sample approval') return 'Head of Design';
  const v = enrich(Object.assign({}, s), []).variance_pct;
  return v !== null && v > 10 ? 'Founder' : 'Finance'; // costing: >10% over target escalates to the Founder
}
function boot(u, tok) {
  const pend = rows('Approvals').filter(a => a.status === 'Pending');
  const st = rows('Styles').map(s => enrich(s, pend));
  if (['Designer', 'Growth'].includes(u.role)) st.forEach(s => { delete s.cogs; delete s.vendor; s.variance_pct = null; s.cogs_flag = ''; });
  const by = {};
  st.filter(s => s.status === 'Live' && s.sell_through_30d !== '').forEach(s => {
    const k = s.trend_source || 'Unknown'; by[k] = by[k] || {source: k, n: 0, wins: 0}; by[k].n++; if (s.sell_through_30d >= WIN) by[k].wins++;
  });
  return {token: tok, user: u, styles: st, approvals: pend, stats: Object.values(by), cfg: {stages: STAGES, fr: FR, win: WIN},
    runs: ['Founder', 'Growth'].includes(u.role) ? rows('Automation_Runs').slice(-12).reverse() : []};
}
function getStyle(tok, id) {
  const u = auth(tok), f = n => rows(n).filter(x => x.style_id === id);
  let audit = f('Audit_Log').reverse().slice(0, 40);
  if (['Designer', 'Growth'].includes(u.role)) audit = audit.filter(a => !['cogs', 'vendor'].includes(a.field));
  return {history: f('Stage_History'), approvals: f('Approvals'), trends: f('Trend_Inputs'), audit};
}

/* ---------- workflow ---------- */
function moveTo(s, to, u, comment) {
  const now = new Date(), h = rows('Stage_History').filter(x => x.style_id === s.style_id && !x.exited_at).pop();
  if (h) patch('Stage_History', h._row, {exited_at: now});
  add('Stage_History', {style_id: s.style_id, from_stage: s.stage, to_stage: to, entered_at: now, moved_by: u.email, comment: comment || ''});
  const up = {stage: to, stage_since: now}; if (to === 'Live') up.status = 'Live';
  patch('Styles', s._row, up); log(u, s.style_id, 'Stage move', 'stage', s.stage, to, comment);
  Object.assign(s, up);
  if (STAGES.find(x => x.n === to).ap) {
    const ar = approverFor(to, s);
    add('Approvals', {approval_id: 'A' + Utilities.getUuid().slice(0, 6), style_id: s.style_id, stage: to, approver_role: ar, status: 'Pending', requested_by: u.email, requested_at: now});
    notifyApproval(s, to, ar);
  }
}
function addStyle(tok, p) {
  return W(tok, DES, u => {
    if (!p.style_name || !p.category) throw new Error('Style name and category are required.');
    const mx = Math.max(0, ...rows('Styles').filter(s => /^SS27-/.test(s.style_id)).map(s => +s.style_id.slice(5)));
    const id = 'SS27-' + ('00' + (mx + 1)).slice(-3), now = new Date();
    add('Styles', {style_id: id, style_name: String(p.style_name).trim(), category: p.category, drop_month: p.drop_month || '', fabric: p.fabric || '', priority: p.priority || 'Core', stage: 'Idea', stage_since: now, status: 'Active', created_by: u.email, created_at: now});
    add('Stage_History', {style_id: id, from_stage: '', to_stage: 'Idea', entered_at: now, moved_by: u.email, comment: 'Style created'});
    log(u, id, 'Style created', '', '', 'Idea');
  });
}
function updateFields(tok, id, p) {
  return W(tok, null, u => {
    const s = sty(id), up = {};
    if (!['Active', 'Live'].includes(s.status)) throw new Error('Style is ' + s.status + '. Revive it before editing.');
    Object.keys(p).forEach(k => {
      if (!FR[k]) throw new Error('Field not editable: ' + k);
      if (u.role !== 'Founder' && !FR[k].includes(u.role)) throw new Error(u.role + ' cannot edit ' + k + '.');
      let v = p[k];
      if (NUM.includes(k) && v !== '' && v !== null) { v = Number(v); if (isNaN(v) || v < 0) throw new Error(k + ' must be a positive number.'); if (k === 'sell_through_30d' && v > 100) throw new Error('Sell-through cannot exceed 100%.'); }
      if (k === 'qc_result' && v && !['Pass', 'Fail'].includes(v)) throw new Error('QC result must be Pass or Fail.');
      if (k === 'mood_url' && v && !/^https?:\/\//.test(v)) throw new Error('Mood board link must start with http(s)://');
      if (String(s[k]) !== String(v)) { up[k] = v === null ? '' : v; log(u, id, 'Field edit', k, s[k], v); }
    });
    patch('Styles', s._row, up);
    if ('cogs' in up || 'target_cost' in up) { const t = enrich(Object.assign({}, s, up), []); if (t.variance_pct > 10) notifyOverrun(t); }
  });
}
function advance(tok, id) {
  return W(tok, null, u => {
    const s = sty(id), i = sIdx(s), st = STAGES[i];
    if (s.status !== 'Active') throw new Error('Style is ' + s.status + '.');
    if (st.ap) throw new Error('This stage moves only through an approval decision.');
    if (i >= 11) throw new Error('Style is already live.');
    if (!(u.role === st.o || u.role === 'Founder' || (st.o === 'Designer' && u.role === 'Head of Design'))) throw new Error('Only ' + st.o + ' can move a style out of ' + st.n + '.');
    const miss = st.req.filter(k => s[k] === '' || s[k] == null);
    if (miss.length) throw new Error('Fill these before moving: ' + miss.join(', '));
    if (st.n === 'QC' && s.qc_result === 'Fail') { patch('Styles', s._row, {qc_result: ''}); return moveTo(s, 'In production', u, 'QC failed, sent back for rework'); }
    if (st.n === 'QC' && s.qc_result !== 'Pass') throw new Error('QC result must be Pass to move on.');
    moveTo(s, STAGES[i + 1].n, u, '');
  });
}
function decide(tok, aid, decision, comment) {
  return W(tok, null, u => {
    const a = rows('Approvals').find(x => x.approval_id === aid);
    if (!a || a.status !== 'Pending') throw new Error('This approval is no longer pending.');
    if (u.role !== a.approver_role && u.role !== 'Founder') throw new Error('Only ' + a.approver_role + ' can decide this.');
    if (decision === 'Rejected' && !String(comment || '').trim()) throw new Error('A reason is required to reject.');
    patch('Approvals', a._row, {status: decision, decided_by: u.email, decided_at: new Date(), comment: comment || ''});
    const s = sty(a.style_id), st = STAGES[sIdx(s)];
    log(u, s.style_id, decision === 'Approved' ? 'Approved' : 'Rejected', 'stage', a.stage, decision, comment);
    moveTo(s, decision === 'Approved' ? STAGES[sIdx(s) + 1].n : st.back, u, decision + (comment ? ': ' + comment : ''));
    notifyDecision(s, a.stage, decision, comment, u);
  });
}
function hold(tok, id, reason, review) {
  return W(tok, ['Designer', 'Head of Design', 'Production', 'Finance', 'Founder'], u => {
    if (!reason || !review) throw new Error('Hold needs a reason and a review date.');
    const s = sty(id); if (s.status !== 'Active') throw new Error('Only active styles can be held.');
    patch('Styles', s._row, {status: 'On hold', hold_reason: reason, hold_review: review}); log(u, id, 'Put on hold', 'status', 'Active', 'On hold', reason);
  });
}
function drop(tok, id, reason) {
  return W(tok, ['Head of Design', 'Finance', 'Founder'], u => {
    if (!reason) throw new Error('A reason is required to drop a style.');
    const s = sty(id); patch('Styles', s._row, {status: 'Rejected', reject_reason: reason}); log(u, id, 'Dropped', 'status', s.status, 'Rejected', reason);
  });
}
function revive(tok, id) {
  return W(tok, ['Head of Design', 'Founder'], u => {
    const s = sty(id); if (!['On hold', 'Rejected'].includes(s.status)) throw new Error('Style is not on hold or dropped.');
    patch('Styles', s._row, {status: 'Active', stage_since: new Date(), hold_reason: '', hold_review: '', reject_reason: ''}); log(u, id, 'Revived', 'status', s.status, 'Active');
  });
}
function addTrend(tok, id, p) {
  return W(tok, ['Designer', 'Head of Design', 'Growth', 'Founder'], u => {
    if (!['Google Trends', 'Competitor', 'Pinterest'].includes(p.source_type)) throw new Error('Pick a trend source.');
    if (!p.reference_url || !/^https?:\/\//.test(p.reference_url)) throw new Error('Add the source link (http/https).');
    const sc = p.interest_score === '' ? '' : Number(p.interest_score);
    if (sc !== '' && (isNaN(sc) || sc < 0 || sc > 100)) throw new Error('Interest score must be 0 to 100.');
    const s = sty(id);
    add('Trend_Inputs', {style_id: id, source_type: p.source_type, keyword: p.keyword || '', trend_direction: p.trend_direction || '', interest_score: sc, competitor_brand: p.competitor_brand || '', reference_url: p.reference_url, added_by: u.email, added_at: new Date()});
    const up = {}; if (!s.trend_source) up.trend_source = p.source_type; if (p.source_type === 'Pinterest' && !s.mood_url) up.mood_url = p.reference_url;
    if (Object.keys(up).length) patch('Styles', s._row, up);
    log(u, id, 'Trend input added', 'source', '', p.source_type, p.keyword);
  });
}
