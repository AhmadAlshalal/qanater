// ===== متابعة القناطر - الجزء الخلفي (Apps Script) =====
// أسماء الأوراق يجب أن تطابق هذه الأسماء تماماً
const SH = {C: 'القناطر', Q: 'الكميات', P: 'التقدم', U: 'المستخدمين', S: 'الإعدادات', T: 'الجلسات'};
const YEAR = 365 * 24 * 3600 * 1000;

function sheet(n) { return SpreadsheetApp.getActive().getSheetByName(n); }
function rows(n) {
  const s = sheet(n); if (!s) return [];
  const v = s.getDataRange().getValues(); v.shift();
  return v.filter(r => String(r[0]).trim() !== '');
}

// ---------- القائمة وتشفير كلمات المرور ----------
function onOpen() {
  SpreadsheetApp.getUi().createMenu('المتابعة')
    .addItem('تشفير كلمات المرور', 'encryptPasswords')
    .addItem('إلغاء كل الجلسات (تسجيل خروج للجميع)', 'clearSessions')
    .addToUi();
}
function hex(b) { return b.map(x => ('0' + (x & 255).toString(16)).slice(-2)).join(''); }
function hash(pw, salt) {
  return hex(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + pw, Utilities.Charset.UTF_8));
}
function encryptPasswords() {
  const s = sheet(SH.U), v = s.getDataRange().getValues(); let n = 0;
  for (let i = 1; i < v.length; i++) {
    const p = String(v[i][2]);
    if (p && p.indexOf('h:') !== 0) {
      const salt = Utilities.getUuid().slice(0, 8);
      s.getRange(i + 1, 3).setValue('h:' + salt + ':' + hash(p, salt));
      n++;
    }
  }
  SpreadsheetApp.getUi().alert('تم تشفير ' + n + ' كلمة مرور.');
}
function clearSessions() {
  const s = sheet(SH.T);
  if (s && s.getLastRow() > 1) s.deleteRows(2, s.getLastRow() - 1);
}
function verify(pw, stored) {
  const p = String(stored).split(':');
  return p.length === 3 && p[0] === 'h' && hash(pw, p[1]) === p[2];
}

// ---------- المستخدمون والجلسات ----------
function roleOf(x) {
  const t = String(x).trim();
  return t.indexOf('مسؤول') === 0 ? 'admin' : t.indexOf('مدخل') === 0 ? 'entry' : t.indexOf('مشاهد') === 0 ? 'viewer' : null;
}
function findUser(un) {
  un = String(un).trim().toLowerCase();
  const r = rows(SH.U).filter(r => String(r[1]).trim().toLowerCase() === un)[0];
  if (!r) return null;
  return {name: String(r[0]), un: String(r[1]).trim(), pw: r[2], role: roleOf(r[3]), active: String(r[4]).trim() === 'فعّال' || String(r[4]).trim() === 'فعال'};
}
function login(b) {
  const u = findUser(b.u || '');
  if (!u || !u.active || !u.role || !verify(String(b.p || ''), u.pw)) return {ok: false};
  let s = sheet(SH.T);
  if (!s) { s = SpreadsheetApp.getActive().insertSheet(SH.T); s.appendRow(['الرمز', 'المستخدم', 'التاريخ']); s.hideSheet(); }
  const token = Utilities.getUuid() + Utilities.getUuid();
  s.appendRow([token, u.un, Date.now()]);
  return {ok: true, token: token, role: u.role, name: u.name};
}
function auth(token) {
  if (!token) return null;
  const s = sheet(SH.T); if (!s) return null;
  const v = s.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (v[i][0] === token) {
      if (Date.now() - Number(v[i][2]) > YEAR) return null;
      const u = findUser(v[i][1]);
      return u && u.active && u.role ? u : null;
    }
  }
  return null;
}

// ---------- الحساب بالأوزان (كمية الخرسانة) ----------
function frac(x) { x = Number(x); if (isNaN(x)) return 0; return x > 1 ? x / 100 : x; }
function settings() {
  const s = sheet(SH.S); if (!s) return {e: 0.05, b: 0.05};
  const v = s.getRange(2, 1, 1, 2).getValues()[0];
  return {e: v[0] === '' ? 0.05 : frac(v[0]), b: v[1] === '' ? 0.05 : frac(v[1])};
}
function pct(a, d) { return d > 0 ? Math.round(a / d * 100) : 0; }

function build(role) {
  const cs = rows(SH.C), qs = {}, ps = {};
  rows(SH.Q).forEach(r => qs[String(r[0])] = [+r[1] || 0, +r[2] || 0, +r[3] || 0]);
  rows(SH.P).forEach(r => ps[String(r[0])] = [1, 2, 3, 4, 5].map(k => +r[k] || 0));
  const st = settings(), e = st.e, b = st.b, k = Math.max(1 - e - b, 0.0001);
  const showP = role !== 'entry';
  const culverts = [], tot = {a: 0, d: 0}, g = {b: {n: 0, a: 0, d: 0}, p: {n: 0, a: 0, d: 0}};
  let full = 0;
  cs.forEach(r => {
    const id = String(r[0]), type = String(r[2]).indexOf('صندوق') >= 0 ? 'b' : 'p';
    const s = ps[id] || [0, 0, 0, 0, 0], q = qs[id] || [0, 0, 0], Q = q[0] + q[1] + q[2];
    let w;
    if (Q > 0) { const W = Q / k; w = [W * e, q[0], q[1], q[2], W * b]; }
    else { w = [e, k / 3, k / 3, k / 3, b]; }
    const W = w.reduce((a, x) => a + x, 0);
    let dn = 0; w.forEach((x, i) => { if (s[i] === 2) dn += x; });
    const all = s.every(x => x === 2);
    const p = all ? 100 : Math.min(99, pct(dn, W));
    if (all) full++;
    tot.a += dn; tot.d += W; g[type].n++; g[type].a += dn; g[type].d += W;
    culverts.push({id: r[0], st: String(r[1]), type: type, o: r[3], s: s, p: showP ? p : null});
  });
  const out = {ok: true, role: role, culverts: culverts};
  if (showP) out.sum = {p: pct(tot.a, tot.d), done: full, total: cs.length,
    box: {n: g.b.n, p: pct(g.b.a, g.b.d)}, pipe: {n: g.p.n, p: pct(g.p.a, g.p.d)}};
  return out;
}

// ---------- حفظ العلامات ----------
// قيم المراحل: 0 غير منجز، 1 قيد الإنجاز، 2 منجز
// الأعمدة G..K تحفظ وقت آخر تعديل للمسؤول لكل مرحلة (تعديل المسؤول له الأولوية)
function save(b, u) {
  if (u.role === 'viewer') return {ok: false, error: 'perm'};
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const s = sheet(SH.P), v = s.getDataRange().getValues(), idx = {};
    for (let i = 1; i < v.length; i++) idx[String(v[i][0])] = i;
    const known = {}; rows(SH.C).forEach(r => known[String(r[0])] = 1);
    (b.changes || []).forEach(c => {
      const id = String(c.id), k = +c.k, val = +c.v, t = +c.t || Date.now();
      if (!known[id] || !(k >= 0 && k < 5) || !(val >= 0 && val <= 2)) return;
      let i = idx[id];
      if (i === undefined) { s.appendRow([c.id, 0, 0, 0, 0, 0]); i = s.getLastRow() - 1; idx[id] = i; }
      const row = i + 1;
      const ts = Number(s.getRange(row, 7 + k).getValue()) || 0;
      if (u.role === 'admin') { s.getRange(row, 2 + k).setValue(val); s.getRange(row, 7 + k).setValue(t); }
      else if (t >= ts) { s.getRange(row, 2 + k).setValue(val); }
    });
    return {ok: true};
  } finally { lock.releaseLock(); }
}

// ---------- نقطة الدخول ----------
function doPost(e) {
  let out;
  try {
    const b = JSON.parse(e.postData.contents || '{}');
    if (b.action === 'login') out = login(b);
    else {
      const u = auth(b.token);
      if (!u) out = {ok: false, error: 'auth'};
      else if (b.action === 'data') out = build(u.role);
      else if (b.action === 'save') out = save(b, u);
      else out = {ok: false};
    }
  } catch (err) { out = {ok: false, error: 'server'}; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() { return ContentService.createTextOutput('OK'); }
