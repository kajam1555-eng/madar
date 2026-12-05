/*MADAR-SRV*/
const PROPS = PropertiesService.getScriptProperties();
const CACHE = CacheService.getScriptCache();
let MEM = null;
/* ---------- التخزين ---------- */
function sheet_() {
  let ss = null;
  const id = PROPS.getProperty('SHEET_ID');
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('بيانات برنامج تكاليف المعلمين');
    PROPS.setProperty('SHEET_ID', ss.getId());
    const s0 = ss.getSheets()[0];
    s0.setName('data');
    s0.getRange(1, 1, 1, 3).setValues([['path', 'json', 'updated']]);
    s0.setFrozenRows(1);
  }
  return ss.getSheetByName('data');
}
function load_() {
  if (MEM) return MEM;
  const sh = sheet_();
  const v = sh.getDataRange().getValues();
  MEM = { sh: sh, rows: {} };
  for (let i = 1; i < v.length; i++) {
    if (v[i][0]) MEM.rows[v[i][0]] = row_(i + 1, v[i][1]);
  }
  return MEM;
}
/* تحليل JSON عند الحاجة فقط (تسريع كل طلب) */
function row_(r, raw) { return { r: r, s: raw, _d: undefined, get d() { if (this._d === undefined) { try { this._d = JSON.parse(this.s || '{}'); } catch (e) { this._d = {}; } } return this._d; }, set d(v) { this._d = v; } }; }
function get_(p) { const m = load_(); return m.rows[p] ? m.rows[p].d : null; }
function coll_(c) {
  const m = load_(), o = {};
  Object.keys(m.rows).forEach(function (k) { const a = k.split('/'); if (a[0] === c && a[1] && a.length === 2) o[a[1]] = m.rows[k].d; });
  return o;
}
function put_(p, d) {
  const m = load_(), j = JSON.stringify(d);
  if (j.length > 49000) throw new Error('حجم البيانات أكبر من المسموح، صغّر الصورة.');
  if (m.rows[p]) { m.sh.getRange(m.rows[p].r, 2, 1, 2).setValues([[j, new Date()]]); m.rows[p].d = d; }
  else { m.sh.appendRow([p, j, new Date()]); m.rows[p] = row_(m.sh.getLastRow(), j); m.rows[p].d = d; }
}
function putMany_(entries) {
  const m = load_(), add = [];
  entries.forEach(function (e) { if (m.rows[e[0]]) put_(e[0], e[1]); else add.push([e[0], JSON.stringify(e[1]), new Date()]); });
  if (add.length) m.sh.getRange(m.sh.getLastRow() + 1, 1, add.length, 3).setValues(add);
  MEM = null;
}
function del_(p) { const m = load_(); if (m.rows[p]) { m.sh.deleteRow(m.rows[p].r); MEM = null; } }

/* الإعدادات: الصور الكبيرة في صفوف مستقلة */
const BIG = ['stampImg', 'principalSig'];
function cfg_() {
  const c = Object.assign({}, get_('config/school') || {});
  BIG.forEach(function (k) { const v = get_('config/' + k); if (v && v.v) c[k] = v.v; });
  c.catsReady = catsReady_();
  return c;
}
function putCfg_(d) {
  d = Object.assign({}, d || {});
  ['catsReady', 'catHash', 'mailKey', 'mailUrl'].forEach(function (k) { delete d[k]; });
  BIG.forEach(function (k) {
    if (k in d) { const v = String(d[k] || ''); if (v) put_('config/' + k, { v: v }); else del_('config/' + k); delete d[k]; }
  });
  put_('config/school', d);
}

/* ---------- أدوات ---------- */
function hash_(s) { return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8).map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join(''); }
function rnd_(n, chars) { let o = ''; while (o.length < n) { const u = Utilities.getUuid().replace(/-/g, ''); for (let i = 0; i < u.length && o.length < n; i += 2) o += chars[parseInt(u.substr(i, 2), 16) % chars.length]; } return o; }
function catCode_() { const A = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789'; for (;;) { const c = rnd_(8, A); if (/\d/.test(c) && /[A-Z]/.test(c)) return c; } }
function pin_() { return String(10000 + (parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 8), 16) % 90000)); }
function mask_(m) { const p = String(m || '').split('@'); return p[1] ? p[0].slice(0, 2) + '•••@' + p[1] : ''; }
function validMail_(m) { return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(m || ''); }
function limit_(key, max, sec, msg) { const n = Number(CACHE.get('L' + key) || 0); if (n >= max) throw new Error(msg || 'محاولات كثيرة، انتظر قليلًا ثم أعد المحاولة.'); CACHE.put('L' + key, String(n + 1), sec); }
/* الدخول مرة واحدة: رمز جهاز دائم (سنة) محفوظ مُجزّأً في الجدول، ويُلغى تلقائيًا عند تغيير رمز المنسوب أو إيقافه أو تغيير كلمة مرور المدير */
const DEV_MS = 365 * 86400000;
function devKey_(t) { return 'devs/' + hash_('dev:' + t).slice(0, 40); }
function admVer_() { return String(PROPS.getProperty('ADMIN_HASH') || '').slice(0, 12); }
function stamp_(o) {
  if (o.role === 'admin') o.v = admVer_();
  else if (o.role === 'w') o.k = (cwOf_(o.wid) || {}).code || '';
  else if (o.sid) o.k = (get_('secrets/' + o.sid) || {}).key || '';
  else if (o.st) o.k = ((get_('skey/' + o.cls) || {})[o.st] || {})[o.role === 'p' ? 'pk' : 'k'] || '';
  return o;
}
function valid_(o) {
  if (!o) return false;
  if (o.role === 'admin') return o.v === admVer_();
  if (o.role === 'w') { const w = cwOf_(o.wid); return !!w && w.code === o.k; }
  if (o.role === 's' || o.role === 'p') { const x = (get_('skey/' + o.cls) || {})[o.st]; return !!x && (o.role === 'p' ? x.pk : x.k) === o.k; }
  const s = get_('staff/' + o.sid); if (!s || !active_(s)) return false;
  const k = (get_('secrets/' + o.sid) || {}).key || '';
  return !o.k || !k || o.k === k;
}
/* حد الأجهزة لكل حساب: الجهاز الأقدم يُسجَّل خروجه تلقائيًا عند تجاوز الحد */
const DEV_CAP = { admin: 3, p: 3, s: 2, w: 2, staff: 2 };
function acct_(o) { return o.role === 'admin' ? 'admin' : o.role === 's' || o.role === 'p' ? o.role + ':' + o.st : o.role === 'w' ? 'w:' + o.wid : 'staff:' + o.sid; }
function devCap_(o) { return DEV_CAP[o.role === 'admin' || o.role === 's' || o.role === 'p' || o.role === 'w' ? o.role : 'staff']; }
function token_(o) {
  const t = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  stamp_(o); CACHE.put('T' + t, JSON.stringify(o), 21600);
  try { const dk = devKey_(t); put_(dk, { o: o, at: Date.now() });
    const lk = 'devl/' + hash_('acct:' + acct_(o)).slice(0, 40), L = (get_(lk) || { l: [] }).l.filter(function (x) { const d = get_(x.k); return d && !d.out; });
    L.push({ k: dk, at: Date.now() }); const cap = devCap_(o);
    while (L.length > cap) { const old = L.shift(); put_(old.k, { out: true, at: 0 }); CACHE.put('R' + old.k, '1', 21600); }
    put_(lk, { l: L }); } catch (e) {}
  return t;
}
function who_(t) {
  if (!t) return null;
  let o = null; const v = CACHE.get('T' + t);
  if (v) { if (CACHE.get('R' + devKey_(t))) { CACHE.remove('T' + t); return null; } o = JSON.parse(v); }
  else { const d = get_(devKey_(t)); if (d && !d.out && Date.now() - (d.at || 0) < DEV_MS) o = d.o; }
  if (!valid_(o)) return null;
  CACHE.put('T' + t, JSON.stringify(o), 21600);
  return o;
}
function logout_(t) { if (!t) return; CACHE.remove('T' + t); const k = devKey_(t); if (get_(k)) put_(k, { out: true, at: 0 }); }
function active_(s) { return s.active !== undefined && s.active !== null ? !!s.active : !s.outside; }
const CATKEY = { principal: 'lead', deputy_school: 'dep', deputy_students: 'dep', counselor: 'guide', health: 'guide', activity: 'guide', teacher: 'teach', sped: 'teach' };
function catKey_(s) { return CATKEY[(s.roles || [])[0]] || 'admin'; }
const CATNAME = { lead: 'القيادة', dep: 'الوكلاء', guide: 'التوجيه والنشاط', teach: 'المعلمون', admin: 'الإداريون والخدمات' };
function catsReady_() { return Object.keys(CATNAME).every(function (k) { return !!get_('secrets/cat-' + k); }); }
function lock_(fn) { const l = LockService.getScriptLock(); l.waitLock(25000); try { MEM = null; return fn(); } finally { l.releaseLock(); } }

function pubStaff_(full) {
  const all = coll_('staff'), o = {};
  Object.keys(all).forEach(function (id) {
    const s = all[id];
    const p = { name: s.name, job: s.job, roles: s.roles || [], order: s.order || 0, active: s.active, outside: !!s.outside };
    if (full) ['subject', 'supervisorId', 'supervisorExt', 'releasedAt', 'tasks', 'startDate', 'duration'].forEach(function (k) { p[k] = s[k]; });
    o[id] = p;
  });
  return o;
}
function checkCat_(sid, cat) {
  limit_('c' + sid, 10, 900);
  const s = get_('staff/' + sid);
  if (!s || !active_(s)) throw new Error('هذا الاسم غير متاح للدخول، راجع مدير المدرسة.');
  const mine = get_('secrets/' + sid) || {}, v = String(cat || '').toUpperCase().replace(/\s/g, '');
  if (mine.key) { if (v !== mine.key) throw new Error('رمز الدخول غير صحيح. تأكد من رمزك الشخصي (8 خانات).'); return s; }
  const sec = get_('secrets/cat-' + catKey_(s));
  if (!sec) throw new Error('لم يُولَّد رمز دخولك بعد، راجع مدير المدرسة.');
  if (v !== sec.code) throw new Error('رمز الدخول غير صحيح.');
  return s;
}
/* رمز دخول شخصي فريد (8 خانات) — للمنسوبين، ومستقبلًا للطلاب وأولياء الأمور */
function usedKeys_() { const sc = coll_('secrets'), u = {}; Object.keys(sc).forEach(function (k) { if (sc[k].key) u[sc[k].key] = 1; if (sc[k].code && k.indexOf('cat-') === 0) u[sc[k].code] = 1; }); return u; }
function newKey_(used) { for (;;) { const c = catCode_(); if (!used[c]) { used[c] = 1; return c; } } }


/* ---------- اللجان والفرق ---------- */
function comMembersIds_(c) { return [c.headId].concat((c.members || []).filter(function (m) { return m.t === 's'; }).map(function (m) { return m.id; })).filter(String); }
function isMem_(c, sid) { return !!sid && (c.headId === sid || (c.members || []).some(function (m) { return m.t === 's' && m.id === sid; })); }
function cleanMembers_(arr, headId) {
  const staff = coll_('staff'), out = [], seen = {};
  (arr || []).slice(0, 30).forEach(function (m) {
    const role = String(m.role || 'عضو').slice(0, 60);
    if (m.t === 's' && staff[m.id] && m.id !== headId && !seen['s' + m.id]) { seen['s' + m.id] = 1; out.push({ t: 's', id: String(m.id), role: role }); }
    else if (m.t === 'm' && String(m.name || '').trim()) { out.push({ t: 'm', name: String(m.name).trim().slice(0, 80), role: role }); }
  });
  return out;
}
function cleanMtg_(d, cid) {
  const L = function (a, n) { return (a || []).slice(0, n || 40).map(function (x) { return String(x || '').slice(0, 600); }).filter(String); };
  return {
    cid: cid, no: Math.max(1, Number(d.no) || 1), title: String(d.title || '').slice(0, 160), type: ['مجدول', 'طارئ', 'عن بعد'].indexOf(d.type) >= 0 ? d.type : 'مجدول',
    date: /^\d{4}-\d{2}-\d{2}$/.test(d.date || '') ? d.date : '', time: String(d.time || '').slice(0, 10), place: String(d.place || '').slice(0, 80),
    agenda: L(d.agenda), points: L(d.points, 60),
    recs: (d.recs || []).slice(0, 40).map(function (r) { return { text: String(r.text || '').slice(0, 600), owner: String(r.owner || '').slice(0, 80), due: String(r.due || '').slice(0, 60) }; }).filter(function (r) { return r.text; }),
    attendees: (d.attendees || []).slice(0, 40).map(function (x) { return String(x).slice(0, 90); }), approvedAt: 0, updatedAt: Date.now()
  };
}
function seedCom_() {
  if (Object.keys(coll_('committees')).length) return false;
  putMany_(COMMITTEES.map(function (c) { const d = JSON.parse(JSON.stringify(c)); const id = d.id; delete d.id; return ['committees/' + id, d]; }));
  return true;
}
function sigOk_(sig) { sig = String(sig || ''); return /^data:image\/png;base64,[A-Za-z0-9+/=]+$/.test(sig) && sig.length < 40000 ? sig : ''; }

/* ---------- الواجهة البرمجية ---------- */
function api(action, a) {
  a = a || {};
  try {
    const t = who_(a.tt), adm = who_(a.ta);
    if (action === 'dBatch') return { r: (a.calls || []).slice(0, 16).map(function (c) { return api(c[0], Object.assign({}, c[1] || {}, { ta: a.ta, tt: a.tt })); }) };
    if (/^d[A-Z]/.test(action)) return dApi_(action, a, t && t.role !== 'admin' ? t : null, adm && adm.role === 'admin' ? adm : null);
    if (action === 'stuLogin') return { token: stuLogin_(a.code, a.as) };
    if (/^stu(Fam|Switch|FamAdd|FamPh)$/.test(action)) return famApi_(action, a, t);
    if (action === 'stuMe') { if (t && t.role === 'w') return workerMe_(t); return stuMe_(t && (t.role === 's' || t.role === 'p') ? t : null); }
    if (action === 'wDone') return workerDone_(t, a);
    if (action === 'stuClean') return stuClean_(t, a);
    if (action === 'stuVoice') return stuVoice_(t, a);
    if (action === 'stuPre') return stuPre_(t, a);
    if (action === 'stuLive') return stuLive_(t, a);
    if (action === 'stuProf') return stuProf_(t, a);
    if (action === 'stuQz') return stuQz_(t, a);
    if (action === 'stuEt') return stuEt_(t, a);
    switch (action) {
      case 'logout':
        logout_(a.tt); logout_(a.ta); return { ok: true };
      case 'boot':
        return { staff: pubStaff_(false), cfg: cfg_(), adminSet: !!PROPS.getProperty('ADMIN_HASH'), url: ScriptApp.getService().getUrl(), srv: SRC, ver: 9 };
      case 'adminSetup':
        return lock_(function () {
          if (PROPS.getProperty('ADMIN_HASH')) throw new Error('كلمة مرور المدير مُعدّة مسبقًا.');
          if (String(a.password || '').length < 8) throw new Error('كلمة المرور 8 أحرف على الأقل.');
          const salt = Utilities.getUuid(); PROPS.setProperty('ADMIN_SALT', salt); PROPS.setProperty('ADMIN_HASH', hash_(salt + a.password));
          return { token: token_({ role: 'admin' }) };
        });
      case 'adminLogin': {
        limit_('admin', 8, 900);
        const h = PROPS.getProperty('ADMIN_HASH');
        if (!h || hash_(PROPS.getProperty('ADMIN_SALT') + String(a.password || '')) !== h) throw new Error('كلمة المرور غير صحيحة.');
        return { token: token_({ role: 'admin' }) };
      }
      case 'checkCat': {
        checkCat_(a.sid, a.cat);
        const m = get_('mails/' + a.sid);
        return { mask: m ? mask_(m.email) : '' };
      }
      case 'sendOtp': {
        const s = checkCat_(a.sid, a.cat), email = String(a.email || '').trim().toLowerCase();
        if (!validMail_(email)) throw new Error('البريد الإلكتروني غير صحيح.');
        const bound = get_('mails/' + a.sid);
        if (bound && bound.email !== email) throw new Error('اسمك مرتبط ببريد آخر (' + mask_(bound.email) + '). استخدمه أو راجع مدير المدرسة.');
        limit_('s' + a.sid, 1, 45, 'أُرسل رمز قبل لحظات، انتظر دقيقة ثم أعد الإرسال.');
        limit_('day', 95, 86400, 'تجاوزنا حد الإرسال اليومي، استخدم الرمز الشخصي من المدير.');
        const code = pin_(), c = cfg_(), school = c.school || 'المدرسة';
        CACHE.put('O' + a.sid, JSON.stringify({ email: email, code: code, n: 0 }), 600);
        MailApp.sendEmail({
          to: email, name: 'مدار — ' + school, subject: 'رمز التحقق: ' + code + ' — مدار',
          htmlBody: '<div dir="rtl" style="font-family:Tahoma,Arial;font-size:16px;line-height:1.8">' +
            '<p>السلام عليكم ورحمة الله، الأستاذ/ ' + esc_(s.name) + '</p><p>رمز التحقق للدخول إلى «مدار» — مدرستك في مدار واحد:</p>' +
            '<p style="font-size:34px;font-weight:bold;letter-spacing:8px;color:#0f5257">' + code + '</p>' +
            '<p>صالح لمدة 10 دقائق. لا تشاركه مع أحد.</p><p>' + esc_(school) + '</p></div>'
        });
        return { mask: mask_(email) };
      }
      case 'verifyOtp': {
        limit_('v' + a.sid, 12, 900);
        const v = CACHE.get('O' + a.sid);
        if (!v) throw new Error('انتهت صلاحية الرمز، أعد الإرسال.');
        const o = JSON.parse(v), email = String(a.email || '').trim().toLowerCase();
        if (o.email !== email) throw new Error('البريد لا يطابق البريد الذي أُرسل إليه الرمز.');
        o.n++;
        if (o.n > 5) { CACHE.remove('O' + a.sid); throw new Error('محاولات كثيرة، أعد إرسال الرمز.'); }
        if (String(a.code) !== o.code) { CACHE.put('O' + a.sid, JSON.stringify(o), 600); throw new Error('رمز التحقق غير صحيح.'); }
        CACHE.remove('O' + a.sid);
        lock_(function () { if (!get_('mails/' + a.sid)) put_('mails/' + a.sid, { email: email, at: Date.now() }); });
        return { token: token_({ role: 't', sid: a.sid }) };
      }
      case 'pinLogin': {
        limit_('pall', 300, 900); checkCat_(a.sid, a.cat);
        const sec = get_('secrets/' + a.sid);
        if (!sec || String(a.pin) !== String(sec.code)) throw new Error('الرمز الشخصي غير صحيح.');
        return { token: token_({ role: 't', sid: a.sid }) };
      }
      case 'me': {
        if (!t || t.role !== 't') throw new Error('انتهت الجلسة، ادخل مرة أخرى.');
        const s = get_('staff/' + t.sid);
        if (!s || !active_(s)) throw new Error('الحساب غير متاح.');
        const staff = pubStaff_(true), acks = {};
        const ids = [t.sid, s.supervisorId].concat(Object.keys(staff).filter(function (k) { return (staff[k].roles || []).indexOf('principal') >= 0; }));
        ids.forEach(function (k) { if (k) { const x = get_('acks/' + k); if (x) acks[k] = x; } });
        const coms = coll_('committees'), mt = coll_('meetings'), cs = coll_('csig'), msg = coll_('msig'), mine = {}, mm = {}, csO = {}, msO = {};
        Object.keys(coms).forEach(function (k) { if (isMem_(coms[k], t.sid)) mine[k] = coms[k]; });
        Object.keys(mt).forEach(function (k) { if (mine[mt[k].cid]) mm[k] = mt[k]; });
        Object.keys(cs).forEach(function (k) { if (mine[k.split('__')[0]]) csO[k] = { at: cs[k].at }; });
        Object.keys(msg).forEach(function (k) { if (mm[k.split('__')[0]]) msO[k] = { at: msg[k].at }; });
        Object.keys(mine).forEach(function (k) { comMembersIds_(mine[k]).forEach(function (id) { if (!acks[id]) { const x = get_('acks/' + id); if (x && x.sig) acks[id] = { sig: x.sig }; } }); });
        return { sid: t.sid, staff: staff, acks: acks, cfg: cfg_(), committees: mine, meetings: mm, csig: csO, msig: msO };
      }
      case 'comSave': {
        if (!t || t.role !== 't') throw new Error('انتهت الجلسة، ادخل مرة أخرى.');
        return lock_(function () {
          const c = get_('committees/' + a.cid);
          if (!c || c.headId !== t.sid) throw new Error('هذا الإجراء لرئيس اللجنة فقط.');
          c.members = cleanMembers_(a.members, c.headId);
          c.rapId = c.members.some(function (m) { return m.t === 's' && m.id === a.rapId; }) ? String(a.rapId) : '';
          put_('committees/' + a.cid, c);
          return { com: c };
        });
      }
      case 'mtgSave': {
        if (!t || t.role !== 't') throw new Error('انتهت الجلسة، ادخل مرة أخرى.');
        return lock_(function () {
          const d = a.data || {}, c = get_('committees/' + d.cid);
          if (!c || (c.headId !== t.sid && c.rapId !== t.sid)) throw new Error('تحرير المحاضر لرئيس اللجنة ومقررها فقط.');
          let id = String(a.mid || '');
          if (id) { const old = get_('meetings/' + id); if (!old || old.cid !== d.cid) throw new Error('الاجتماع غير موجود.'); }
          else id = 'm' + Date.now().toString(36) + rnd_(3, 'abcdefghijkmnpqrstuvwxyz23456789');
          const m = cleanMtg_(d, d.cid); m.by = t.sid;
          if (!a.mid) { const all = coll_('meetings'); m.no = 1 + Object.keys(all).reduce(function (n, k) { return all[k].cid === d.cid ? Math.max(n, Number(all[k].no) || 0) : n; }, 0); }
          else m.no = Number((get_('meetings/' + id) || {}).no) || m.no;
          put_('meetings/' + id, m);
          return { id: id, mtg: m };
        });
      }
      case 'mtgOk': { /* اعتماد مدير المدرسة لمحضر الاجتماع */
        if (!t || t.role !== 't' || !isRole_(t, 'principal')) throw new Error('اعتماد المحضر لمدير المدرسة فقط.');
        return lock_(function () { const m = get_('meetings/' + a.mid); if (!m) throw new Error('الاجتماع غير موجود.');
          if (a.undo) { delete m.ok; delete m.okBy; } else { m.ok = Date.now(); m.okBy = t.sid; } put_('meetings/' + a.mid, m); return { id: a.mid, mtg: m }; });
      }
      case 'mtgDel': {
        if (!t || t.role !== 't') throw new Error('انتهت الجلسة، ادخل مرة أخرى.');
        return lock_(function () {
          const m = get_('meetings/' + a.mid); if (!m) return { ok: true };
          const c = get_('committees/' + m.cid);
          if (!c || c.headId !== t.sid) throw new Error('حذف الاجتماع لرئيس اللجنة فقط.');
          del_('meetings/' + a.mid); return { ok: true };
        });
      }
      case 'csign': {
        if (!t || t.role !== 't') throw new Error('انتهت الجلسة، ادخل مرة أخرى.');
        return lock_(function () {
          const c = get_('committees/' + a.cid);
          if (!c || !isMem_(c, t.sid)) throw new Error('لست عضوًا في هذه اللجنة.');
          const key = a.cid + '__' + t.sid, d = { at: Date.now() }, sg = sigOk_(a.sig);
          if (sg) { const x = get_('acks/' + t.sid) || {}; x.sig = sg; x.name = x.name || (get_('staff/' + t.sid) || {}).name; put_('acks/' + t.sid, x); }
          put_('csig/' + key, d);
          return { key: key, csig: d };
        });
      }
      case 'msign': {
        if (!t || t.role !== 't') throw new Error('انتهت الجلسة، ادخل مرة أخرى.');
        return lock_(function () {
          const m = get_('meetings/' + a.mid), c = m && get_('committees/' + m.cid);
          if (!c || !isMem_(c, t.sid)) throw new Error('لست عضوًا في هذه اللجنة.');
          const key = a.mid + '__' + t.sid, d = { at: Date.now() }, sg = sigOk_(a.sig);
          if (sg) { const x = get_('acks/' + t.sid) || {}; x.sig = sg; x.name = x.name || (get_('staff/' + t.sid) || {}).name; put_('acks/' + t.sid, x); }
          put_('msig/' + key, d);
          return { key: key, msig: d };
        });
      }
      case 'ack': {
        if (!t || t.role !== 't') throw new Error('انتهت الجلسة، ادخل مرة أخرى.');
        return lock_(function () {
          const s = get_('staff/' + t.sid), x = get_('acks/' + t.sid) || {};
          if (a.kind === 'task') { if (!s.releasedAt) throw new Error('لم يُرسل التكليف بعد.'); x.taskAt = Date.now(); x.taskRel = s.releasedAt; }
          else { const r = cfg_().ethicsReleasedAt; if (!r) throw new Error('لم يُنشر التعميم بعد.'); x.ethicsAt = Date.now(); x.ethicsRel = r; }
          const sig = String(a.sig || '');
          if (/^data:image\/png;base64,[A-Za-z0-9+/=]+$/.test(sig) && sig.length < 40000) x.sig = sig;
          x.name = s.name;
          put_('acks/' + t.sid, x);
          return { ack: x };
        });
      }
    }
    if (!adm || adm.role !== 'admin') throw new Error('انتهت جلسة المدير، ادخل مرة أخرى.');
    switch (action) {
      case 'adminData':
        return { staff: coll_('staff'), acks: coll_('acks'), secrets: coll_('secrets'), mails: coll_('mails'), committees: coll_('committees'), meetings: coll_('meetings'), csig: coll_('csig'), msig: coll_('msig'), cfg: cfg_(), url: ScriptApp.getService().getUrl() };
      case 'write':
        return lock_(function () {
          (a.ops || []).forEach(function (op) {
            const p = String(op.path || '');
            if (p === 'config/school') { if (op.op !== 'del') putCfg_(op.op === 'patch' ? Object.assign(cfg_(), op.data) : op.data); return; }
            if (!/^(staff|acks|secrets|mails|committees|meetings|csig|msig)\/[\w.\-]+$/.test(p)) throw new Error('مسار غير مسموح.');
            if (op.op === 'del') del_(p);
            else if (op.op === 'patch') put_(p, Object.assign(get_(p) || {}, op.data || {}));
            else put_(p, op.data || {});
          });
          return { ok: true };
        });
      case 'seedCom':
        return lock_(function () { if (!seedCom_()) throw new Error('اللجان مستوردة مسبقًا.'); return { ok: true }; });
      case 'genCats':
        return lock_(function () {
          const out = {}, keys = a.cat ? [a.cat] : Object.keys(CATNAME);
          keys.forEach(function (k) { if (!CATNAME[k]) return; const d = { code: catCode_(), cat: CATNAME[k] }; put_('secrets/cat-' + k, d); out['cat-' + k] = d; });
          return { secrets: out };
        });
      case 'newPin':
        return lock_(function () { const code = pin_(), x = get_('secrets/' + a.sid) || {}; x.code = code; put_('secrets/' + a.sid, x); return { code: code, key: x.key || '' }; });
      case 'genKeys':
        return lock_(function () {
          const staff = coll_('staff'), used = usedKeys_(), out = {}, e = [];
          const ids = a.sid ? [a.sid] : Object.keys(staff);
          ids.forEach(function (id) { if (!staff[id]) return; const x = get_('secrets/' + id) || {}; if (x.key && !a.force && !a.sid) return; x.key = newKey_(used); if (!x.code) x.code = pin_(); e.push(['secrets/' + id, x]); out[id] = x; });
          putMany_(e);
          return { secrets: out };
        });
      case 'addStaff':
        return lock_(function () {
          const all = coll_('staff'), d = Object.assign({}, a.data || {});
          const id = 's' + Date.now().toString(36) + rnd_(3, 'abcdefghijkmnpqrstuvwxyz23456789');
          d.order = d.order || (Math.max.apply(null, [0].concat(Object.keys(all).map(function (k) { return all[k].order || 0; }))) + 1);
          d.releasedAt = d.releasedAt || 0;
          put_('staff/' + id, d); const code = pin_(), key = newKey_(usedKeys_()); put_('secrets/' + id, { code: code, key: key });
          return { id: id, code: code, key: key };
        });
      case 'delStaff':
        return lock_(function () { ['staff/', 'secrets/', 'acks/', 'mails/'].forEach(function (p) { del_(p + a.sid); }); return { ok: true }; });
      case 'seed':
        return lock_(function () {
          if (Object.keys(coll_('staff')).length) throw new Error('يوجد منسوبون مسبقًا.');
          const e = [], used = usedKeys_();
          SEED.forEach(function (s) { const d = Object.assign({}, s); const id = d.id; delete d.id; e.push(['staff/' + id, d]); e.push(['secrets/' + id, { code: pin_(), key: newKey_(used) }]); });
          Object.keys(CATNAME).forEach(function (k) { if (!get_('secrets/cat-' + k)) e.push(['secrets/cat-' + k, { code: catCode_(), cat: CATNAME[k] }]); });
          putMany_(e);
          seedCom_();
          if (!get_('config/school')) putCfg_({ school: 'ثانوية القدس', edu: 'الإدارة العامة للتعليم بالمنطقة الشرقية', year: '1448هـ' });
          return { ok: true, n: SEED.length };
        });
    }
    throw new Error('عملية غير معروفة.');
  } catch (err) {
    return { error: String((err && err.message) || err) };
  }
}
/* =====================================================================
   شؤون الطلاب والجداول: الطلاب والفصول، التحضير، التأخر، الاستئذان،
   الاستدعاء، حضور المعلمين والانتظار، المناوبة، الإحصائيات، التنبيهات
   ===================================================================== */
const TZ = 'Asia/Riyadh';
const DCAPS = ['late', 'perm', 'duty', 'tabs', 'call', 'guard', 'view', 'circ', 'maint', 'canteen', 'exc', 'beh', 'nabs', 'nlate', 'clean', 'budget', 'oplan', 'line', 'rec', 'live'];
const ABS_TYPES = ['مرضي', 'اضطراري', 'إجازة استثنائية', 'ولادة', 'وفاة', 'مهمة رسمية', 'أخرى'];
const DEF_SCHED = [{ l: 'دخول الطلاب', f: '06:40', t: '07:00' }, { l: 'الطابور', f: '07:00', t: '07:15' }, { l: 'الحصة 1', f: '07:15', t: '08:05', p: 1 }, { l: 'الحصة 2', f: '08:05', t: '08:55', p: 2 }, { l: 'الحصة 3', f: '08:55', t: '09:45', p: 3 }, { l: 'الفسحة', f: '09:45', t: '10:05' }, { l: 'الحصة 4', f: '10:05', t: '10:55', p: 4 }, { l: 'الحصة 5', f: '10:55', t: '11:40', p: 5 }, { l: 'الحصة 6', f: '11:40', t: '12:25', p: 6 }, { l: 'فسحة الصلاة', f: '12:25', t: '12:40' }, { l: 'الحصة 7', f: '12:40', t: '13:25', p: 7 }];
const DEF_TIMES = DEF_SCHED.filter(function (x) { return x.p; }).map(function (x) { return [x.f, x.t]; });
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function nowHM_() { return Utilities.formatDate(new Date(), TZ, 'HH:mm'); }
function dow_(d) { const p = String(d).split('-').map(Number); return new Date(Date.UTC(p[0], p[1] - 1, p[2])).getUTCDay(); } /* 0 الأحد */
function okDate_(d) { if (!/^\d{4}-\d{2}-\d{2}$/.test(String(d || ''))) throw new Error('تاريخ غير صحيح.'); return String(d); }
function nA_(s) { return String(s || '').replace(/[أإآٱ]/g, 'ا').replace(/ة/g, 'ه').replace(/ى/g, 'ي').replace(/ؤ/g, 'و').replace(/ئ/g, 'ي').replace(/[ًٌٍَُِّْـ]/g, '').replace(/\s+/g, ' ').trim(); }

function dcfg_() {
  const c = get_('dcfg/main') || {};
  const d = defDcfg_();
  DCAPS.forEach(function (k) { if (!Array.isArray(c[k])) c[k] = d[k]; });
  if (!Array.isArray(c.sched) || !c.sched.length) c.sched = DEF_SCHED;
  if (!Array.isArray(c.times) || c.times.length !== 7) c.times = DEF_TIMES;
  c.sched.forEach(function (x) { if (x.p >= 1 && x.p <= 7) c.times[x.p - 1] = [x.f, x.t]; });
  if (!Array.isArray(c.exempt)) c.exempt = defExempt_();
  if (!c.res) c.res = defRes_();
  if (!c.dayStart) c.dayStart = '06:40';
  if (!c.lateAfter) c.lateAfter = '07:15';
  return c;
}
function defDcfg_() {
  const sf = coll_('staff'), o = {}; DCAPS.forEach(function (k) { o[k] = []; });
  const add = function (id, ks) { ks.forEach(function (k) { if (o[k].indexOf(id) < 0) o[k].push(id); }); };
  Object.keys(sf).forEach(function (id) {
    const s = sf[id]; if (!active_(s)) return;
    const r = s.roles || [], n = nA_(s.name), j = nA_(s.job);
    if (r.indexOf('principal') >= 0) add(id, ['perm', 'tabs', 'view', 'call', 'late', 'duty', 'circ', 'maint', 'exc', 'beh', 'nabs']);
    if (/زهير/.test(n) || /سكرتير/.test(j)) add(id, ['circ']);
    if (r.indexOf('health') >= 0) add(id, ['canteen']);
    if (r.indexOf('deputy_students') >= 0) add(id, ['perm', 'view', 'call', 'exc', 'beh', 'nabs']);
    if (r.indexOf('deputy_school') >= 0) add(id, ['tabs', 'view', 'call', 'duty']);
    if (r.indexOf('counselor') >= 0) add(id, ['view', 'call']);
    if (r.indexOf('activity') >= 0 || r.indexOf('health') >= 0) add(id, ['call']);
    if (r.indexOf('guard') >= 0 || /حارس/.test(j)) add(id, ['guard']);
    if (/باشا/.test(n)) add(id, ['late', 'perm', 'view', 'maint', 'canteen', 'nlate']);
    if (/العوسي/.test(n)) add(id, ['duty', 'perm', 'view', 'exc', 'beh']);
  });
  return o;
}
function capsOf_(t, adm) {
  if (adm) return DCAPS.slice().concat(['admin']);
  if (!t || t.role !== 't') return [];
  const c = dcfg_(); return DCAPS.filter(function (k) { return (c[k] || []).indexOf(t.sid) >= 0; });
}
function need_(caps, k) { if (caps.indexOf('admin') < 0 && caps.indexOf(k) < 0) throw new Error('ليست لديك صلاحية لهذه العملية.'); }

/* ---------- الطلاب ---------- */
function classes_() { return coll_('cls'); }
function findStu_(id) {
  const cs = classes_(); for (const k in cs) { const l = cs[k].list || []; for (let i = 0; i < l.length; i++) if (l[i].i === id) return { s: l[i], c: cs[k] }; }
  return null;
}
function allKeys_() {
  const u = {}; Object.values(coll_('secrets')).forEach(function (x) { if (x && x.key) u[x.key] = 1; });
  Object.values(coll_('skey')).forEach(function (m) { Object.values(m || {}).forEach(function (x) { if (x.k) u[x.k] = 1; if (x.pk) u[x.pk] = 1; }); });
  return u;
}
function uKey_(u) { for (;;) { const k = catCode_(); if (!u[k]) { u[k] = 1; return k; } } }
function clsName_(g, n) { return ['', 'الأول', 'الثاني', 'الثالث'][g] + ' الثانوي / ' + n; }

/* ---------- الجدول ---------- */
function ttRaw_() { return get_('tt/main') || { t: {} }; }
function tt_() { /* الجدول بعد ربط أرقام فصوله بفصول الكشوف (ttmap/cfg) */
  const T = ttRaw_(), M = get_('ttmap/cfg') || {}; if (!Object.keys(M).length) return T;
  const o = { t: {}, at: T.at }; Object.keys(T.t || {}).forEach(function (k) { const x = T.t[k]; o.t[k] = { name: x.name, sid: x.sid, subj: x.subj, w: (x.w || []).map(function (d) { return (d || []).map(function (c) { return c && M[String(c)] ? M[String(c)] : c; }); }) }; }); return o; }
function mig305_() { /* لمرة واحدة: 307 في الجدول = فصل طلاب خالد الشرافي الدوسري، وحذف طلاب أول ثانوي/5 الثلاثة */
  if (get_('mig/m305')) return; return lock_(function () { if (get_('mig/m305')) return; const cs = classes_(), C = ttCodes_(); if (!Object.keys(C).length || !Object.keys(cs).length) return;
    const W = function (n) { return nA_(n).replace(/يحيي/g, 'يحي').split(' ').filter(function (w) { return w && w !== 'بن'; }); }, has = function (ws, t) { return ws.some(function (w) { return w.indexOf(t) >= 0; }); };
    const out = { at: Date.now(), del: [] };
    let k307 = ''; Object.keys(cs).forEach(function (k) { (cs[k].list || []).forEach(function (s) { const w = W(s.n); if (!k307 && w[0] === 'خالد' && has(w, 'دوسري') && (has(w, 'شراف') || has(w, 'شرف'))) k307 = k; }); });
    if (C['307'] && k307 && k307 !== '307') { const M = get_('ttmap/cfg') || {}; M['307'] = k307; put_('ttmap/cfg', M); out.map = '307>' + k307; }
    const T = [function (w) { return w[0] === 'تركي' && has(w, 'سماعيل'); }, function (w) { return w[0] === 'عبدالله' && has(w, 'يحي') && has(w, 'منصور') && has(w, 'حمد'); }, function (w) { return w[0] === 'علي' && w[1] === 'يحي' && has(w, 'حمد') && !has(w, 'منصور'); }];
    Object.keys(cs).forEach(function (k) { const c = cs[k]; if (Number(c.g) !== 1) return; const gone = (c.list || []).filter(function (s) { const w = W(s.n); return T.some(function (f) { return f(w); }); });
      if (!gone.length) return; const ids = gone.map(function (s) { return s.i; }); c.list = c.list.filter(function (s) { return ids.indexOf(s.i) < 0; });
      Object.keys(cs).forEach(function (k2) { const E = cs[k2].ext || []; if (E.some(function (i) { return ids.indexOf(i) >= 0; })) { cs[k2].ext = E.filter(function (i) { return ids.indexOf(i) < 0; }); if (k2 !== k) put_('cls/' + k2, cs[k2]); } });
      const K = get_('skey/' + k) || {}; ids.forEach(function (i) { delete K[i]; }); put_('skey/' + k, K);
      if (!c.list.length && !(c.ext || []).length && !C[k]) { del_('cls/' + k); del_('skey/' + k); out.rmCls = k; } else put_('cls/' + k, c);
      gone.forEach(function (s) { out.del.push(s.n); }); });
    put_('mig/m305', out); return out; }); }
function migDel3_() { /* لمرة واحدة: حذف علي بن سعيد الجراد ومحمد رياض الجرادي (الثالث الثانوي) */
  if (get_('mig/mdel3')) return; return lock_(function () { if (get_('mig/mdel3')) return; const cs = classes_(), C = ttCodes_(); if (!Object.keys(C).length || !Object.keys(cs).length) return;
    const W = function (n) { return nA_(n).split(' ').filter(function (w) { return w && w !== 'بن'; }); }, has = function (ws, t) { return ws.some(function (w) { return w.indexOf(t) >= 0; }); };
    const T = [function (w) { return w[0] === 'علي' && w[1] === 'سعيد' && has(w, 'مبارك') && has(w, 'جراد'); }, function (w) { return w[0] === 'محمد' && w[1] === 'رياض' && has(w, 'قايد') && has(w, 'جرادي'); }], out = { at: Date.now(), del: [] };
    Object.keys(cs).forEach(function (k) { const c = cs[k]; if (Number(c.g) !== 3) return; const gone = (c.list || []).filter(function (s) { return T.some(function (f) { return f(W(s.n)); }); });
      if (!gone.length) return; const ids = gone.map(function (s) { return s.i; }); c.list = c.list.filter(function (s) { return ids.indexOf(s.i) < 0; });
      Object.keys(cs).forEach(function (k2) { const E = cs[k2].ext || []; if (E.some(function (i) { return ids.indexOf(i) >= 0; })) { cs[k2].ext = E.filter(function (i) { return ids.indexOf(i) < 0; }); if (k2 !== k) put_('cls/' + k2, cs[k2]); } });
      const K = get_('skey/' + k) || {}; ids.forEach(function (i) { delete K[i]; }); put_('skey/' + k, K);
      if (!c.list.length && !(c.ext || []).length && !C[k]) { del_('cls/' + k); del_('skey/' + k); out.rmCls = k; } else put_('cls/' + k, c);
      gone.forEach(function (s) { out.del.push(s.n); }); });
    put_('mig/mdel3', out); return out; }); }
function exlTick_() { /* تكليف إعداد الأسئلة: إظهار من الأسبوع 15 + تذكير قبل الموعد بثلاثة أيام ثم بيوم */
  const E = get_('rec/exl'); if (!E || !E.iss) return; const d = today_(), M = get_('rec/map') || { items: [] }; let ch = false;
  const by = {}; M.items.forEach(function (x) { if (x.sid) { (by[x.sid] = by[x.sid] || []).push(x); } });
  if (!E.sent && (!E.show || E.show <= d)) { const aud = Object.keys(by).map(function (s) { return 'sid:' + s; }); if (aud.length) { const e = ev_(d); log_(e, 'rec', '📝 صدر تكليفك بإعداد أسئلة اختبار نهاية الفصل — اطّلع عليه في «سجلات المتابعة» — آخر موعد: ' + E.due, aud, {}); put_('ev/' + d, e); } E.sent = Date.now(); ch = true; }
  if (E.sent && E.dueD) { const left = Math.round((new Date(E.dueD + 'T12:00:00') - new Date(d + 'T12:00:00')) / 86400000); E.rem = E.rem || {};
    [3, 1].forEach(function (n) { if (left <= n && left >= 0 && !E.rem[n]) { const R = get_('rec/exr') || {}, G = { 1: 'أول ثانوي', 2: 'ثاني ثانوي', 3: 'ثالث ثانوي' };
      const late = Object.keys(by).filter(function (sid) { return by[sid].some(function (x) { const k = sid + '|' + x.subj + '|' + G[x.cls[0]]; return !(R[k] || {}).r1; }); });
      if (late.length) { const e = ev_(d); log_(e, 'rec', '⏰ تذكير: لم تُسلَّم أسئلة اختبار نهاية الفصل بعد — آخر موعد ' + E.due + ' (متبقٍ ' + (left === 0 ? 'اليوم' : left === 1 ? 'يوم واحد' : left + ' أيام') + ')', late.map(function (s) { return 'sid:' + s; }), {}); put_('ev/' + d, e); }
      E.rem[n] = Date.now(); ch = true; } }); }
  if (ch) put_('rec/exl', E); }

/* ===================== البث المباشر والاجتماعات ===================== */
function S_(v, n) { return String(v == null ? '' : v).trim().slice(0, n || 200); }
function lvId_() { let r = ''; try { r = Utilities.getUuid().replace(/-/g, ''); } catch (e) {} while (r.length < 20) r += Math.random().toString(36).slice(2); return r.slice(0, 20); }
function lvMe_(t, adm) { /* مفاتيح هوية المستخدم لمطابقة الجمهور */
  if (adm) return ['adm'];
  if (t.role === 's' || t.role === 'p') { const f = findStu_(t.st), c = f ? f.c.id : ''; return t.role === 's' ? ['s:' + t.st, 'sc:' + c, 'sall'] : ['p:' + t.st, 'pc:' + c, 'pall']; }
  const cm = coll_('committees'), o = ['sid:' + t.sid, 'tall']; Object.keys(cm).forEach(function (k) { if (cm[k] && isMem_(cm[k], t.sid)) o.push('com:' + k); }); return o;
}
function lvKey_(t, adm) { return adm ? 'adm' : t.role === 's' ? 's:' + t.st : t.role === 'p' ? 'p:' + t.st : 'sid:' + t.sid; }
function lvNameOf_(k) { const m = /^(sid|s|p):(.+)$/.exec(k); if (!m) return k === 'adm' ? 'مدير المدرسة' : k; if (m[1] === 'sid') return sname_(m[2]) || m[2]; const f = findStu_(m[2]); return f ? (m[1] === 'p' ? 'ولي أمر ' : '') + f.s.n : m[2]; }
function lvSees_(L, keys, t, adm) { if (adm || (t && t.sid && L.by === t.sid)) return true; if (t && t.sid && isRole_(t, 'principal')) return true; return (L.aud || []).some(function (k) { return keys.indexOf(k) >= 0; }); }
function lvAudLog_(aud) { /* تحويل جمهور البث إلى مفاتيح التنبيهات */
  const o = {}, cs = classes_();
  (aud || []).forEach(function (k) { const m = /^([a-z]+):?(.*)$/.exec(k); if (!m) return;
    if (k === 'tall') o.all = 1; else if (k === 'sall') o.students = 1; else if (k === 'pall') o.parents = 1;
    else if (m[1] === 'com') { const c = get_('committees/' + m[2]); if (c) comMembersIds_(c).forEach(function (x) { o['sid:' + x] = 1; }); }
    else if (m[1] === 'sid') o['sid:' + m[2]] = 1; else if (m[1] === 's') o['stu:' + m[2]] = 1; else if (m[1] === 'p') o['p:' + m[2]] = 1;
    else if (m[1] === 'sc' || m[1] === 'pc') ((cs[m[2]] || {}).list || []).forEach(function (x) { o[(m[1] === 'sc' ? 'stu:' : 'p:') + x.i] = 1; }); });
  return Object.keys(o);
}
function lvAudCount_(aud) { const cs = classes_(); let n = 0, all = 0; Object.keys(cs).forEach(function (c) { all += (cs[c].list || []).length; }); const has = function (k) { return (aud || []).indexOf(k) >= 0; };
  if (has('tall')) n += Object.keys(coll_('staff')).length; if (has('sall')) n += all; if (has('pall')) n += all;
  (aud || []).forEach(function (k) { const cm = /^com:(.+)$/.exec(k); if (cm) { const c = get_('committees/' + cm[1]); if (c && !has('tall')) n += comMembersIds_(c).length; return; } const m = /^(sc|pc):(.+)$/.exec(k); if (m) { if (!has(m[1] === 'sc' ? 'sall' : 'pall')) n += ((cs[m[2]] || {}).list || []).length; } else if (/^sid:/.test(k)) { if (!has('tall')) n++; } else if (/^(s|p):/.test(k)) n++; }); return n; }
function lvNotify_(L, msg, aud, xx) { const d = today_(), e = ev_(d); log_(e, 'live', msg, aud || lvAudLog_(L.aud), Object.assign({ live: L.id }, xx || {})); put_('ev/' + d, e); }
function lvSigners_(L) { /* المنسوبون المعنيون بتوقيع المحضر */
  const o = {}; (L.aud || []).forEach(function (k) { let m = /^sid:(.+)$/.exec(k); if (m) o[m[1]] = 1; m = /^com:(.+)$/.exec(k); if (m) { const c = get_('committees/' + m[1]); if (c) comMembersIds_(c).forEach(function (x) { o[x] = 1; }); } });
  Object.keys(L.joins || {}).forEach(function (k) { const m = /^sid:(.+)$/.exec(k); if (m) o[m[1]] = 1; }); Object.keys(L.sigs || {}).forEach(function (k) { o[k] = 1; });
  if (/^s\d|^[\w-]+$/.test(L.by || '') && L.by !== 'adm') delete o[L.by]; return Object.keys(o); }
function lvPub_(L, me) { /* ما يُرسل للعميل */
  const o = {}; ['id', 'kind', 'title', 'note', 'by', 'byN', 'plat', 'url', 'room', 'at', 'dur', 'aud', 'audN', 'st', 't0', 't1', 'notes', 'recs', 'pub', 'created', 'call'].forEach(function (k) { o[k] = L[k]; });
  o.dec = Object.keys(L.dec || {}).length; o.nJ = Object.keys(L.joins || {}).length; o.nA = Object.keys(L.ack || {}).length; const sg = lvSigners_(L); o.nS = sg.length; o.nSg = sg.filter(function (x) { return (L.sigs || {})[x]; }).length; o.needSig = /^sid:/.test(me) && sg.indexOf(me.slice(4)) >= 0; o.signed = !!(L.sigs || {})[me.slice(4)]; o.nAud = lvAudCount_(L.aud); o.joined = !!(L.joins || {})[me]; o.acked = !!(L.ack || {})[me];
  return o; }
function lvCan_(t, adm) { return !!adm || isDep_(t, adm) || isRole_(t, 'counselor') || isRole_(t, 'activity') || capsOf_(t, false).indexOf('live') >= 0; }
function lvAllowAud_(aud, t, adm) { /* المعلم: زملاؤه وطلاب فصوله وأولياء أمورهم فقط */
  if (lvCan_(t, adm)) return aud;
  const my = clsOfTeacher_(t.sid), cs = classes_();
  return aud.filter(function (k) { const m = /^([a-z]+):(.+)$/.exec(k); if (!m) return false; if (m[1] === 'sid') return true;
    if (m[1] === 'sc' || m[1] === 'pc') return my.indexOf(m[2]) >= 0;
    if (m[1] === 's' || m[1] === 'p') { const f = findStu_(m[2]); return !!f && my.indexOf(f.c.id) >= 0; } return false; });
}
function lvList_(t, adm, brief) {
  const keys = lvMe_(t, adm), me = lvKey_(t, adm), lim = new Date(Date.now() - 60 * 86400000).toISOString().slice(0, 10), now = vNow_(), d = today_();
  const all = coll_('live'); let items = Object.keys(all).map(function (k) { return all[k]; }).filter(function (L) { return L && L.id && String(L.at || '').slice(0, 10) >= lim && lvSees_(L, keys, t, adm); });
  if (brief) { const rec = new Date(Date.now() - 14 * 86400000).toISOString().slice(0, 10); items = items.filter(function (L) { if (L.st === 'live' || (L.st === 'sched' && String(L.at).slice(0, 10) === d)) return true; if (!L.pub || String(L.at).slice(0, 10) < rec) return false; if (t && t.sid) return lvSigners_(L).indexOf(t.sid) >= 0 && !(L.sigs || {})[t.sid]; return !adm && !(L.ack || {})[me]; }); }
  items.sort(function (a, b) { return String(b.at).localeCompare(String(a.at)); });
  return items.map(function (L) { const o = lvPub_(L, me); o.mine = !!(adm && L.by === 'adm') || !!(t && t.sid && L.by === t.sid); if (o.mine || adm || (t && t.sid && isRole_(t, 'principal'))) { o.att = Object.keys(L.joins || {}).map(function (k) { return { k: k, n: L.joins[k].n, at: L.joins[k].at }; }); o.ackL = Object.keys(L.ack || {}).map(function (k) { return { k: k, n: lvNameOf_(k), at: L.ack[k] }; }); } return o; });
}
function lvReqs_(me) { const all = coll_('livereq'), o = { inn: [], out: [] }; Object.keys(all).forEach(function (k) { const R = all[k]; if (!R || !R.id) return; if (R.from === me) o.out.push(R); else if ((R.to || []).indexOf(me) >= 0) o.inn.push(R); }); ['inn', 'out'].forEach(function (z) { o[z].sort(function (a, b) { return b.created - a.created; }); o[z] = o[z].slice(0, 40); }); return o; }
function lvAct_(a, t, adm) { /* العمليات المشتركة بين المنسوب والطالب وولي الأمر */
  const me = lvKey_(t, adm), keys = lvMe_(t, adm);
  if (a.join) { return lock_(function () { const L = get_('live/' + S_(a.join, 40)); if (!L || !lvSees_(L, keys, t, adm)) throw new Error('البث غير متاح لك.'); const org = (adm && L.by === 'adm') || (t && t.sid && L.by === t.sid); if (!a.ck && !org) throw new Error('أكّد إغلاق المايك والكاميرا أولًا.');
    L.joins = L.joins || {}; if (!L.joins[me]) { L.joins[me] = { n: lvNameOf_(me), at: vNow_().slice(11, 16), ck: 1 }; put_('live/' + L.id, L); } return { ok: true, room: L.room, url: L.url, plat: L.plat }; }); }
  if (a.decline) { return lock_(function () { const L = get_('live/' + S_(a.decline, 40)); if (!L || !lvSees_(L, keys, t, adm)) throw new Error('غير متاح.'); L.dec = L.dec || {}; L.dec[me] = Date.now(); put_('live/' + L.id, L); return { ok: true }; }); }
  if (a.ack) { return lock_(function () { const L = get_('live/' + S_(a.ack, 40)); if (!L || !L.pub || !lvSees_(L, keys, t, adm)) throw new Error('المحضر غير متاح.'); L.ack = L.ack || {}; if (!L.ack[me]) { L.ack[me] = Date.now(); put_('live/' + L.id, L); } return { ok: true }; }); }
  if (a.req) { limit_('lvr' + me, 15, 3600); const q = a.req, to = (q.to || []).map(function (x) { return S_(x, 40); }).filter(function (x) { return /^(sid:[\w-]+|adm)$/.test(x) || (!(t && (t.role === 's' || t.role === 'p')) && /^(s|p):[\w-]+$/.test(x)); }).slice(0, 40);
    if (!to.length) throw new Error('اختر من تطلب الاجتماع معه.'); if (t && t.role === 's') throw new Error('طلب الاجتماع لولي الأمر والمنسوبين.');
    const R = { id: lvId_().slice(0, 12), from: me, fromN: lvNameOf_(me), to: to, toN: to.map(lvNameOf_), title: S_(q.title, 120) || 'طلب اجتماع', note: S_(q.note, 600), pref: S_(q.pref, 60), st: 'new', created: Date.now() };
    put_('livereq/' + R.id, R); lvNotify_({ id: '' }, '🤝 طلب اجتماع من ' + R.fromN + ': ' + R.title, to.map(function (k) { return k === 'adm' ? 'admin' : k; })); return { ok: true, id: R.id }; }
  if (a.ans) { return lock_(function () { const R = get_('livereq/' + S_(a.ans.id, 20)); if (!R || (R.to || []).indexOf(me) < 0) throw new Error('الطلب غير متاح.'); if (R.st !== 'new') throw new Error('تمت الإجابة على الطلب سابقًا.');
    R.st = a.ans.ok ? 'acc' : 'rej'; R.reply = S_(a.ans.reply, 300); R.by = me; R.byN = lvNameOf_(me); R.at = Date.now();
    if (a.ans.ok) { const at = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/.test(a.ans.at || '') ? a.ans.at : vNow_().slice(0, 16);
      const L = { id: lvId_().slice(0, 14), kind: 'mt', title: R.title, note: R.note, by: t && t.sid ? t.sid : 'adm', byN: lvNameOf_(me), plat: 'madar', room: 'Madar-' + lvId_(), at: at, dur: 30, aud: [R.from].concat(R.to.filter(function (k) { return k !== me && k !== 'adm'; })), audN: R.fromN, st: 'sched', joins: {}, ack: {}, notes: [], recs: [], created: Date.now(), req: R.id };
      put_('live/' + L.id, L); R.live = L.id; lvNotify_(L, '✅ قُبل طلب اجتماعك «' + R.title + '» — الموعد ' + at.replace('T', ' ') + (R.reply ? ' — ' + R.reply : ''), [R.from === 'adm' ? 'admin' : R.from.replace(/^s:/, 'stu:')]); }
    else lvNotify_({ id: '' }, '❌ اعتذار عن طلب الاجتماع «' + R.title + '»' + (R.reply ? ' — ' + R.reply : ''), [R.from === 'adm' ? 'admin' : R.from.replace(/^s:/, 'stu:')]);
    put_('livereq/' + R.id, R); return { ok: true }; }); }
  return null;
}
function dLive_(a, t, adm) {
  if (!t && !adm) throw new Error('انتهت الجلسة، ادخل مرة أخرى.');
  const r0 = lvAct_(a, t, adm); if (r0) return r0;
  const me = lvKey_(t, adm), big = lvCan_(t, adm);
  const own = function (id) { const L = get_('live/' + S_(id, 40)); if (!L) throw new Error('غير موجود.'); if (!(adm || (t && L.by === t.sid) || isRole_(t, 'principal'))) throw new Error('للمنظّم فقط.'); return L; };
  if (a.call) { limit_('lvc' + me, 20, 3600); return lock_(function () { const to = S_(a.call.to, 40); if (!/^(sid|s|p):[\w-]+$/.test(to)) throw new Error('اختر الشخص.'); const ok = lvAllowAud_([to], t, adm); if (!ok.length) throw new Error('لا يمكنك الاتصال بهذا الشخص.');
    const L = { id: lvId_().slice(0, 14), kind: 'mt', call: 1, title: 'اتصال مباشر: ' + lvNameOf_(me) + ' ← ' + lvNameOf_(to), note: S_(a.call.note, 200), by: t && t.sid ? t.sid : 'adm', byN: lvNameOf_(me), plat: 'madar', room: 'Madar-' + lvId_(), at: vNow_().slice(0, 16), dur: 15, aud: [to], audN: lvNameOf_(to), st: 'live', t0: vNow_().slice(11, 16), joins: {}, ack: {}, notes: [], recs: [], created: Date.now() };
    put_('live/' + L.id, L); lvNotify_(L, '📞 اتصال مباشر من ' + L.byN + (L.note ? ' — ' + L.note : ''), null, { call: 1 }); return { ok: true, id: L.id, room: L.room }; }); }
  if (a.save && !big) throw new Error('إنشاء البث والاجتماعات للمدير والوكلاء والموجّهين ورائد النشاط ومن يمنحه المدير الصلاحية — ويمكنك «طلب اجتماع».');
  if (a.save) { return lock_(function () { const q = a.save, isNew = !q.id; const L = isNew ? { id: lvId_().slice(0, 14), by: t && t.sid ? t.sid : 'adm', byN: lvNameOf_(me), st: 'sched', joins: {}, ack: {}, notes: [], recs: [], created: Date.now() } : own(q.id);
    if (L.st === 'end' && !isNew) throw new Error('انتهى البث، يمكنك تعديل المحضر فقط.');
    L.kind = q.kind === 'bc' ? 'bc' : 'mt'; L.title = S_(q.title, 140); if (!L.title) throw new Error('اكتب عنوان البث أو الاجتماع.'); L.note = S_(q.note, 800);
    L.at = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/.test(q.at || '') ? q.at : vNow_().slice(0, 16); L.dur = Math.max(5, Math.min(240, +q.dur || 45));
    L.plat = q.plat === 'link' ? 'link' : 'madar'; if (L.plat === 'link') { const u = String(q.url || '').trim(); if (!/^https:\/\/(meet\.google\.com|teams\.microsoft\.com|teams\.live\.com|[\w.-]*zoom\.us|meet\.jit\.si)\//.test(u)) throw new Error('رابط غير مدعوم: Google Meet أو Teams أو Zoom.'); L.url = u.slice(0, 400); L.room = ''; } else { L.room = L.room || ('Madar-' + lvId_()); L.url = ''; }
    const aud = lvAllowAud_((q.aud || []).map(function (x) { return S_(x, 40); }).filter(function (x) { return /^(tall|sall|pall|(sid|s|p|sc|pc|com):[\w-]+)$/.test(x); }), t, adm);
    if (!aud.length) throw new Error('اختر الجمهور المستهدف.'); L.aud = aud.slice(0, 300); L.audN = S_(q.audN, 200);
    put_('live/' + L.id, L);
    if (isNew) lvNotify_(L, (L.kind === 'bc' ? '📡 دعوة لبث مباشر: ' : '🎥 دعوة لاجتماع: ') + L.title + ' — ' + L.at.replace('T', ' الساعة ') + ' — من ' + L.byN);
    return { ok: true, id: L.id }; }); }
  if (a.start) { return lock_(function () { const L = own(a.start); L.st = 'live'; L.t0 = L.t0 || vNow_().slice(11, 16); put_('live/' + L.id, L); lvNotify_(L, '🔴 ' + (L.kind === 'bc' ? 'بث مباشر' : 'اجتماع') + ' الآن: ' + L.title + ' — ادخل من «البث المباشر» بالمايك والكاميرا مغلقة'); return { ok: true }; }); }
  if (a.end) { return lock_(function () { const L = own(a.end); L.st = 'end'; L.t1 = vNow_().slice(11, 16); put_('live/' + L.id, L); return { ok: true }; }); }
  if (a.min) { return lock_(function () { const L = own(a.min.id); L.notes = (a.min.notes || []).map(function (x) { return S_(x, 500); }).filter(Boolean).slice(0, 40);
    L.recs = (a.min.recs || []).map(function (x) { return { t: S_(x.t, 400), w: S_(x.w, 80), d: /^\d{4}-\d{2}-\d{2}$/.test(x.d || '') ? x.d : '' }; }).filter(function (x) { return x.t; }).slice(0, 30);
    if (a.min.pub && !L.pub) { L.pub = Date.now(); lvNotify_(L, '📝 صدر محضر «' + L.title + '» — اطّلع على النقاط والتوصيات'); } else if (a.min.unpub) L.pub = 0;
    put_('live/' + L.id, L); return { ok: true }; }); }
  if (a.sign) { if (!t || !t.sid) throw new Error('التوقيع للمنسوبين.'); return lock_(function () { const L = get_('live/' + S_(a.sign, 40)); if (!L || !L.pub) throw new Error('المحضر غير منشور بعد.'); if (lvSigners_(L).indexOf(t.sid) < 0) throw new Error('لست من الموقّعين على هذا المحضر.');
    const sg = sigOk_(a.sig); if (sg) { const x = get_('acks/' + t.sid) || {}; x.sig = sg; x.name = x.name || sname_(t.sid); put_('acks/' + t.sid, x); }
    L.sigs = L.sigs || {}; L.sigs[t.sid] = { at: Date.now() }; L.ack = L.ack || {}; L.ack['sid:' + t.sid] = L.ack['sid:' + t.sid] || Date.now(); put_('live/' + L.id, L); return { ok: true }; }); }
  if (a.sheet) { const L = get_('live/' + S_(a.sheet, 40)), keys = lvMe_(t, adm); if (!L || !lvSees_(L, keys, t, adm)) throw new Error('غير متاح.');
    return { rows: lvSigners_(L).map(function (sid) { const sg = (L.sigs || {})[sid], ak = get_('acks/' + sid) || {}; return { sid: sid, n: sname_(sid) || sid, att: !!(L.joins || {})['sid:' + sid], at: sg ? sg.at : 0, sig: sg ? (ak.sig || '') : '' }; }), org: (function () { const ak = L.by && L.by !== 'adm' ? (get_('acks/' + L.by) || {}) : {}; return { n: L.byN, sig: ak.sig || '' }; })() }; }
  if (a.del) { return lock_(function () { const L = own(a.del); del_('live/' + L.id); return { ok: true }; }); }
  /* قائمة */
  const out = { items: lvList_(t, adm, !!a.brief), me: me, big: big, can: big };
  if (a.brief) return out;
  out.reqs = lvReqs_(me);
  const cs = classes_(), my = adm || big ? Object.keys(cs) : clsOfTeacher_(t.sid);
  out.cls = my.filter(function (c) { return cs[c]; }).sort().map(function (c) { return { id: c, n: cs[c].name || c, l: (cs[c].list || []).map(function (x) { return { i: x.i, n: x.n }; }) }; });
  const cm = coll_('committees'); out.coms = Object.keys(cm).filter(function (k) { return cm[k] && cm[k].name; }).map(function (k) { return { id: k, n: cm[k].name, k: cm[k].kind || 'لجنة', c: comMembersIds_(cm[k]).length }; });
  const sc = coll_('staff'); out.staff = Object.keys(sc).filter(function (k) { return sc[k] && sc[k].name && !sc[k].off; }).map(function (k) { return { id: k, n: sc[k].name }; }).sort(function (x, y) { return x.n.localeCompare(y.n, 'ar'); });
  return out;
}
function stuProf_(t, a) {
  if (!t || (t.role !== 's' && t.role !== 'p')) throw new Error('انتهت الجلسة، ادخل مرة أخرى.');
  const k = 'sprof/' + t.st, P = get_(k) || {};
  if (a.set) { if (t.role !== 's') throw new Error('الطالب فقط يعدّل ملفه.'); limit_('sp' + t.st, 30, 3600); return lock_(function () { const Q = get_(k) || {};
    if (a.photo !== undefined) { const v = String(a.photo || ''); if (v && (!/^data:image\/(jpeg|webp|png);base64,[A-Za-z0-9+/=]+$/.test(v) || v.length > 220000)) throw new Error('الصورة غير صالحة أو كبيرة.'); Q.photo = v; }
    if (a.sig !== undefined) { const v = String(a.sig || ''); Q.sig = v ? sigOk_(v) : ''; if (v && !Q.sig) throw new Error('التوقيع غير صالح.'); }
    Q.at = Date.now(); put_(k, Q); return { ok: true, prof: Q }; }); }
  return { prof: P };
}
function stuLive_(t, a) {
  if (!t || (t.role !== 's' && t.role !== 'p')) throw new Error('انتهت الجلسة، ادخل مرة أخرى.');
  const r0 = lvAct_(a, t, null); if (r0) return r0;
  const out = { items: lvList_(t, null, !!a.brief), me: lvKey_(t, null) };
  if (a.brief) return out;
  if (t.role === 'p') { const f = findStu_(t.st), c = f ? f.c.id : '', T = tt_().t || {}, o = {}; Object.keys(T).forEach(function (k) { const x = T[k]; if (x.sid && (x.w || []).some(function (dd) { return (dd || []).indexOf(c) >= 0; })) o[x.sid] = x.subj || ''; });
    const sc = coll_('staff'); Object.keys(sc).forEach(function (k) { const s = sc[k]; if (s && (s.roles || []).some(function (r) { return /principal|deputy_students|counselor/.test(r); })) o[k] = o[k] || ((s.roles || []).indexOf('principal') >= 0 ? 'مدير المدرسة' : (s.roles || []).indexOf('counselor') >= 0 ? 'الموجّه الطلابي' : 'وكيل شؤون الطلاب'); });
    out.staff = Object.keys(o).map(function (k) { return { id: k, n: sname_(k), r: o[k] }; }).filter(function (x) { return x.n; }); out.reqs = lvReqs_(out.me); }
  return out;
}
/* ===================== قيّم نفسك: القدرات والتحصيلي و STEP ===================== */
var QZB = {
 tn: [ /* التناظر اللفظي: [الزوج, خيارات (الأول صحيح), الشرح] */
  ['قلم : كتابة',['مقص : قص','ورقة : شجرة','طالب : مدرسة','باب : غرفة'],'أداة ووظيفتها.'],
  ['طبيب : مستشفى',['معلم : مدرسة','مريض : دواء','نجار : خشب','سائق : سيارة'],'صاحب مهنة ومكان عمله.'],
  ['ماء : عطش',['طعام : جوع','نوم : سهر','شمس : حرارة','مطر : غيم'],'الشيء وما يزيله.'],
  ['أسد : عرين',['طائر : عش','حصان : فارس','سمك : شبكة','نحل : عسل'],'الكائن ومسكنه.'],
  ['بذرة : شجرة',['طفل : رجل','ورقة : غصن','نهر : بحر','حجر : جبل'],'المرحلة الأولى وما تنمو إليه.'],
  ['كريم : بخيل',['شجاع : جبان','صادق : أمين','قوي : عظيم','سريع : عاجل'],'علاقة تضاد.'],
  ['الوزن : الميزان',['الطول : المسطرة','الحرارة : الصيف','السرعة : الطريق','الضوء : الشمس'],'الكمية وأداة قياسها.'],
  ['سطر : صفحة',['لبنة : جدار','قلم : دفتر','رأس : قبعة','نهر : ماء'],'جزء يتكرر ليكوّن الكل.'],
  ['صحراء : جفاف',['قطب : برودة','غابة : حطب','بحر : سفينة','جبل : صخر'],'المكان وصفته المناخية الغالبة.'],
  ['نحل : عسل',['بقرة : حليب','حصان : سرج','دجاجة : قمح','خروف : مرعى'],'الكائن وما ينتجه.'],
  ['ثلاثة : مثلث',['أربعة : مربع','خمسة : دائرة','ستة : سباعي','اثنان : نقطة'],'عدد الأضلاع والشكل.'],
  ['خياط : إبرة',['نجار : منشار','طبيب : مريض','شاعر : قصيدة','مزارع : محصول'],'صاحب المهنة وأداته.'],
  ['مقدمة : خاتمة',['بداية : نهاية','عنوان : كتاب','فصل : باب','شروق : نهار'],'أول الشيء وآخره.'],
  ['مظلة : مطر',['معطف : برد','نافذة : هواء','قارب : نهر','حذاء : طريق'],'وسيلة وقاية مما يؤذي.'],
  ['كلمة : حروف',['جملة : كلمات','كتاب : مكتبة','ورقة : شجرة','رقم : حساب'],'الكل والأجزاء التي يتكون منها.'],
  ['الذهب : المعادن',['الورد : الأزهار','القمح : الخبز','الماء : النهر','الحديد : الصدأ'],'فرد من فئة.'],
  ['سفينة : ميناء',['طائرة : مطار','سيارة : وقود','قطار : سكة','حافلة : راكب'],'وسيلة نقل ومكان توقفها.'],
  ['قاضٍ : عدل',['طبيب : شفاء','جندي : سلاح','تاجر : سوق','كاتب : قلم'],'صاحب المهنة والغاية من عمله.'],
  ['غيمة : مطر',['نار : دخان','ثلج : شتاء','ليل : قمر','بحر : رمل'],'الشيء وما ينتج عنه.'],
  ['قمر : ليل',['شمس : نهار','نجم : سماء','نور : مصباح','صباح : فجر'],'الجرم ووقت ظهوره.'],
  ['يد : أصابع',['شجرة : أغصان','رأس : قبعة','قدم : حذاء','عين : دمعة'],'الكل وأجزاؤه المتفرعة منه.'],
  ['ورقة : شجرة',['ريشة : طائر','كتاب : رف','سمكة : بحر','قلم : حبر'],'جزء من غطاء الكائن الحي.'],
  ['جائع : أكل',['ظمآن : شرب','متعب : عمل','مريض : طبيب','نائم : حلم'],'الحالة وما يسدّها.'],
  ['مدرسة : تعليم',['مستشفى : علاج','مكتبة : رفوف','ملعب : جمهور','مطعم : طاهٍ'],'المكان ووظيفته.'],
  ['سريع : بطيء',['عالٍ : منخفض','كبير : ضخم','جميل : حسن','قديم : عتيق'],'علاقة تضاد.']],
 km: [ /* إكمال الجمل */
  ['العلم في الصغر كالنقش على ....',['الحجر','الماء','الرمل','الهواء'],'مثل يدل على ثبات ما يُتعلّم صغيرًا.'],
  ['لا يُقاس النجاح بعدد المرات التي ....، بل بعدد المرات التي تنهض فيها.',['تسقط فيها','تنجح فيها','تفكر فيها','تبتسم فيها'],'«بل» تدل على المقابلة بين السقوط والنهوض.'],
  ['القراءة غذاء .... كما أن الطعام غذاء الجسد.',['العقل','القلب','العين','الوقت'],'المقابلة بين غذاء العقل وغذاء الجسد.'],
  ['من جدّ .... ومن زرع حصد.',['وجد','تعب','نام','سافر'],'مثل مشهور: من اجتهد نال.'],
  ['كلما ازداد الإنسان علمًا ازداد ....، لأنه يدرك اتساع ما يجهله.',['تواضعًا','غرورًا','كسلًا','خوفًا'],'إدراك اتساع المجهول يورث التواضع.'],
  ['يُعدّ الماء .... للحياة، فلا يستطيع كائن حي الاستغناء عنه.',['أساسًا','ترفًا','عائقًا','بديلًا'],'عدم الاستغناء يدل على أنه أساس.'],
  ['الوقت كالسيف إن لم .... قطعك.',['تقطعه','تحمله','تصنعه','تبعه'],'مثل يحث على اغتنام الوقت.'],
  ['على الرغم من صعوبة الاختبار، فإن الطالب .... بثقة لأنه استعد جيدًا.',['أجاب','تردد','انسحب','غاب'],'الاستعداد الجيد يقود إلى الإجابة بثقة.'],
  ['الصديق الحقيقي هو من .... في وقت الشدة.',['يقف معك','يبتعد عنك','ينساك','يلومك'],'الصديق يُعرف عند الشدائد.'],
  ['الإسراف في استهلاك الكهرباء يؤدي إلى .... الموارد.',['استنزاف','تنمية','حماية','زيادة'],'الإسراف يستنزف الموارد.'],
  ['تتميز المملكة العربية السعودية بموقع .... يربط بين ثلاث قارات.',['استراتيجي','منعزل','صغير','بارد'],'الربط بين القارات يجعل الموقع استراتيجيًا.'],
  ['لم يكن نجاحه وليد ....، بل ثمرة سنوات من العمل المتواصل.',['الصدفة','الجهد','المثابرة','التخطيط'],'«بل» تقابل بين الصدفة والعمل المتواصل.'],
  ['الصبر مفتاح ....',['الفرج','الحزن','الكسل','العجلة'],'مثل مشهور.'],
  ['يجب أن تكون القرارات المهمة .... لا متسرعة.',['مدروسة','عشوائية','سريعة','مؤجلة'],'المقابلة بين الدراسة والتسرع.'],
  ['كان الجو .... فخرج الناس إلى الحدائق للاستمتاع به.',['معتدلًا','عاصفًا','شديد الحرارة','ممطرًا بغزارة'],'الخروج للاستمتاع يناسب الجو المعتدل.'],
  ['إذا أردت أن تُطاع فاطلب ....',['المستطاع','المستحيل','الكثير','الصعب'],'مثل: لا تكلّف الناس فوق طاقتهم.'],
  ['التعاون بين أفراد الفريق .... فرص النجاح.',['يزيد','يقلل','يلغي','يؤخر'],'التعاون يعزز النجاح.'],
  ['بالرغم من .... الطريق، وصل المسافرون في الموعد المحدد.',['طول','قصر','سهولة','وضوح'],'«بالرغم من» تتطلب أمرًا معاكسًا للوصول في الموعد.'],
  ['خير الكلام ما قلّ و....',['دلّ','طال','كثر','غمض'],'قول مأثور في البلاغة.'],
  ['ليس الغنى عن كثرة العرض، ولكن الغنى غنى ....',['النفس','المال','الأهل','الجاه'],'حديث شريف: الغنى الحقيقي غنى النفس.']],
 kh: [ /* الخطأ السياقي: [الجملة, الكلمات (الأولى هي الخطأ), الصواب] */
  ['يحرص الطالب المجتهد على إهمال واجباته وتنظيم وقته',['إهمال','المجتهد','تنظيم','وقته'],'إنجاز'],
  ['تساعد الرياضة المنتظمة على إضعاف الجسم وتحسين المزاج',['إضعاف','الرياضة','المنتظمة','تحسين'],'تقوية'],
  ['الأمانة صفة ذميمة يحبها الناس ويثقون بصاحبها',['ذميمة','الأمانة','يحبها','يثقون'],'حميدة'],
  ['أطفأ الطالب المصباح ليتمكن من القراءة بوضوح',['أطفأ','الطالب','القراءة','بوضوح'],'أضاء'],
  ['يتسبب التلوث في نقاء الهواء وانتشار الأمراض',['نقاء','التلوث','الهواء','انتشار'],'فساد'],
  ['من علامات الصديق الوفي أنه يخذلك عند الحاجة',['يخذلك','علامات','الوفي','الحاجة'],'ينصرك'],
  ['قلة النوم تزيد التركيز وتضعف الذاكرة',['تزيد','قلة','النوم','تضعف'],'تقلل'],
  ['ارتفعت درجة الحرارة فارتدى الناس الملابس الصوفية الثقيلة',['ارتفعت','درجة','الصوفية','الثقيلة'],'انخفضت'],
  ['يُعرف الجمل بسفينة البحر لقدرته على تحمل العطش',['البحر','الجمل','تحمل','العطش'],'الصحراء'],
  ['يقرأ المتفوق كثيرًا فيقلّ رصيده من المعرفة',['يقلّ','يقرأ','المتفوق','المعرفة'],'يزداد'],
  ['السرعة الزائدة سبب رئيس في تقليل الحوادث المرورية',['تقليل','السرعة','الزائدة','الحوادث'],'وقوع'],
  ['يضيء القمر في النهار بنور يعكسه من الشمس',['النهار','يضيء','يعكسه','الشمس'],'الليل'],
  ['الادخار عادة سيئة تحمي الأسرة من تقلبات الظروف',['سيئة','الادخار','تحمي','تقلبات'],'حسنة'],
  ['شعر المتسابق بالحزن الشديد عندما فاز بالمركز الأول',['الحزن','المتسابق','فاز','الأول'],'الفرح'],
  ['يلجأ الناس إلى الظل هربًا من برودة الشمس في الظهيرة',['برودة','الظل','هربًا','الظهيرة'],'حرارة']],
 sh: [ /* المفردة الشاذة: [الخيارات (الأولى الشاذة), السبب] */
  [['جزر','تفاح','برتقال','موز'],'الجزر من الخضار والبقية فواكه.'],
  [['غزال','أسد','نمر','فهد'],'الغزال ليس من الحيوانات المفترسة.'],
  [['القاهرة','الرياض','جدة','الدمام'],'القاهرة ليست مدينة سعودية.'],
  [['دائرة','مثلث','مربع','مستطيل'],'الدائرة ليست مضلعًا.'],
  [['حزين','سعيد','مسرور','فرح'],'البقية مترادفات تدل على الفرح.'],
  [['ملعقة','قلم','مسطرة','ممحاة'],'الملعقة ليست من الأدوات المدرسية.'],
  [['القمر','عطارد','الزهرة','المريخ'],'القمر تابع وليس كوكبًا.'],
  [['خشب','ذهب','فضة','نحاس'],'الخشب ليس فلزًا.'],
  [['كتاب','يكتب','يقرأ','يدرس'],'«كتاب» اسم والبقية أفعال.'],
  [['خفاش','صقر','نسر','حمامة'],'الخفاش من الثدييات والبقية طيور.'],
  [['رمضان','يناير','فبراير','مارس'],'رمضان شهر هجري والبقية ميلادية.'],
  [['أكسجين','حديد','ألمنيوم','نحاس'],'الأكسجين لا فلز والبقية فلزات.'],
  [['المستشفى','الطب','الهندسة','المحاماة'],'المستشفى مكان والبقية مهن.'],
  [['صحراء','نهر','بحيرة','محيط'],'الصحراء ليست مسطحًا مائيًا.'],
  [['بخيل','كريم','شجاع','صادق'],'البخل صفة مذمومة والبقية صفات محمودة.']],
 ai: [ /* استيعاب المقروء: [النص, السؤال, الخيارات, الشرح] */
  ['النحل كائن اجتماعي يعيش في خلايا منظمة، تتوزع فيها الأدوار بدقة؛ فالملكة تضع البيض، والشغالات تجمع الرحيق وتبني الأقراص وتحرس الخلية، أما الذكور فدورها التلقيح.','من يتولى حراسة الخلية بحسب النص؟',['الشغالات','الملكة','الذكور','جميع النحل'],'نص النص على أن الشغالات تحرس الخلية.'],
  ['يرى علماء التغذية أن وجبة الإفطار من أهم وجبات اليوم، لأنها تمد الجسم بالطاقة بعد ساعات النوم الطويلة، وتساعد الطلاب على التركيز في الحصص الأولى.','ما سبب أهمية وجبة الإفطار وفق النص؟',['تمد الجسم بالطاقة بعد النوم','تقلل الوزن','تمنع النعاس طوال اليوم','تغني عن الغداء'],'ذكر النص أنها تمد الجسم بالطاقة بعد النوم.'],
  ['اكتشف العالم ألكسندر فليمنغ البنسلين عام 1928م مصادفةً، عندما لاحظ أن عفنًا نما في طبق مخبري أوقف نمو البكتيريا حوله، فكان ذلك بداية عصر المضادات الحيوية.','ما الذي يدل عليه اكتشاف البنسلين في النص؟',['أن الملاحظة الدقيقة قد تقود إلى اكتشاف عظيم','أن البكتيريا تنمو في العفن','أن العلماء لا يخطئون','أن الاكتشافات لا تحدث مصادفة'],'ملاحظة فليمنغ الدقيقة لما حدث صدفة قادته إلى الاكتشاف.'],
  ['تغطي الصحارى مساحات واسعة من اليابسة، وعلى الرغم من قسوة ظروفها تعيش فيها كائنات تكيفت مع ندرة الماء، كالجمل الذي يستطيع البقاء أيامًا دون شرب.','ما الفكرة الرئيسة للنص؟',['تكيّف الكائنات مع ظروف الصحراء','مساحة الصحارى في العالم','أنواع الجمال','أسباب ندرة الماء'],'النص يدور حول تكيف الكائنات مع قسوة الصحراء.'],
  ['القراءة السريعة لا تعني إهمال الفهم، بل تعني تدريب العين على التقاط مجموعات من الكلمات دفعة واحدة، مع التركيز على الأفكار الرئيسة دون الوقوف عند كل كلمة.','يُفهم من النص أن القراءة السريعة:',['تجمع بين السرعة والفهم','تقوم على تخطي الأفكار المهمة','تناسب الكتب السهلة فقط','تعتمد على قراءة كل كلمة بتمعن'],'«لا تعني إهمال الفهم» مع التركيز على الأفكار.'],
  ['تعد الشعاب المرجانية من أغنى البيئات البحرية بالتنوع الحيوي، لكنها مهددة بارتفاع حرارة المياه والتلوث، مما دفع دولًا كثيرة إلى إنشاء محميات بحرية لحمايتها.','لماذا أنشأت الدول محميات بحرية؟',['لحماية الشعاب المرجانية من المخاطر','لزيادة حرارة المياه','لتسهيل الصيد','لدراسة التلوث فقط'],'«لحمايتها» من الحرارة والتلوث.'],
  ['لم يعد التعلم مقتصرًا على قاعات الدراسة؛ فالمنصات الرقمية أتاحت للطالب أن يتعلم في أي وقت ومن أي مكان، غير أن ذلك يتطلب منه قدرًا كبيرًا من الانضباط الذاتي.','ما الشرط الذي يذكره النص لنجاح التعلم الرقمي؟',['الانضباط الذاتي','وجود معلم دائمًا','الحضور إلى المدرسة','امتلاك حاسب حديث'],'«يتطلب منه قدرًا كبيرًا من الانضباط الذاتي».'],
  ['سُمّي الجمل سفينة الصحراء لقدرته على قطع المسافات الطويلة في الرمال حاملًا الأثقال، كما تفعل السفينة في البحر.','ما وجه الشبه بين الجمل والسفينة؟',['نقل الأثقال لمسافات طويلة','السرعة العالية','العيش في الماء','الحجم الكبير'],'كلاهما يقطع مسافات طويلة حاملًا الأثقال.'],
  ['عندما تتعب العضلات من التمرين تتكون فيها تمزقات دقيقة، ثم يعيد الجسم بناءها أثناء الراحة أقوى مما كانت؛ لذا فإن الراحة جزء أساسي من برنامج التدريب.','يُستنتج من النص أن:',['العضلات تقوى خلال فترة الراحة','الراحة تضعف العضلات','التمرين المستمر دون راحة أفضل','التمزقات تضر العضلات دائمًا'],'الجسم يعيد بناء العضلات أثناء الراحة أقوى.'],
  ['ابتكر العرب قديمًا أنظمة ري متقنة مثل الأفلاج، وهي قنوات تنقل المياه الجوفية إلى المزارع بالجاذبية دون الحاجة إلى مضخات.','ما الميزة التي يبرزها النص في الأفلاج؟',['نقل الماء دون مضخات','تخزين مياه الأمطار','تحلية مياه البحر','حفر الآبار العميقة'],'«بالجاذبية دون الحاجة إلى مضخات».']],
 ch: [ /* كيمياء: [السؤال, الخيارات (الأول صحيح), الشرح] */
  ['العدد الذري لعنصر الكربون هو:',['6','12','8','14'],'العدد الذري = عدد البروتونات = 6؛ أما 12 فهو العدد الكتلي.'],
  ['نوع الرابطة في كلوريد الصوديوم NaCl:',['أيونية','تساهمية','فلزية','هيدروجينية'],'انتقال إلكترون من فلز (Na) إلى لافلز (Cl).'],
  ['الرقم الهيدروجيني pH لمحلول متعادل عند 25°C:',['7','0','14','1'],'المحلول المتعادل pH = 7.'],
  ['الغاز الناتج من تفاعل الخارصين مع حمض الهيدروكلوريك:',['الهيدروجين','الأكسجين','ثاني أكسيد الكربون','النيتروجين'],'Zn + 2HCl → ZnCl₂ + H₂'],
  ['عدد مولات 36 g من الماء (الكتلة المولية 18 g/mol):',['2','1','0.5','18'],'n = 36 ÷ 18 = 2 mol'],
  ['قيمة عدد أفوجادرو تقريبًا:',['6.02 × 10²³','3 × 10⁸','9.8','1.6 × 10⁻¹⁹'],'عدد الجسيمات في المول الواحد.'],
  ['العنصر الأعلى في السالبية الكهربائية:',['الفلور','الأكسجين','الصوديوم','الكلور'],'الفلور أعلى العناصر سالبية كهربائية.'],
  ['الصيغة الكيميائية للميثان:',['CH₄','C₂H₆','CO₂','CH₃OH'],'أبسط الألكانات: ذرة كربون وأربع ذرات هيدروجين.'],
  ['التفاعل الذي يطلق حرارة إلى المحيط يسمى:',['طاردًا للحرارة','ماصًا للحرارة','تفاعل تعادل','تفاعل ترسيب'],'التفاعل الطارد يطلق طاقة حرارية.'],
  ['الإلكترونات الموجودة في المستوى الخارجي للذرة تسمى:',['إلكترونات التكافؤ','النيوترونات','النظائر','الأيونات'],'هي المسؤولة عن تكوين الروابط.'],
  ['تختلف نظائر العنصر الواحد في عدد:',['النيوترونات','البروتونات','الإلكترونات في الذرة المتعادلة','العدد الذري'],'النظائر لها العدد الذري نفسه وتختلف في النيوترونات.'],
  ['الرقم الهيدروجيني للمحلول الحمضي:',['أقل من 7','يساوي 7','أكبر من 7','يساوي 14'],'الأحماض pH < 7.'],
  ['أي مما يلي غاز نبيل؟',['الأرجون','الكلور','النيتروجين','الهيدروجين'],'الأرجون من عناصر المجموعة 18.'],
  ['حالة المادة التي لها حجم ثابت وشكل غير ثابت:',['السائلة','الصلبة','الغازية','البلازما'],'السائل يأخذ شكل الإناء ويحافظ على حجمه.'],
  ['وفق قانون بويل عند ثبات درجة الحرارة، إذا تضاعف ضغط غاز فإن حجمه:',['يقل إلى النصف','يتضاعف','لا يتغير','يزيد أربع مرات'],'P₁V₁ = P₂V₂ → علاقة عكسية.'],
  ['المجموعة الوظيفية في الكحولات:',['-OH','-COOH','-CHO','-NH₂'],'مجموعة الهيدروكسيل.'],
  ['عدد الإلكترونات في أيون الصوديوم Na⁺ (العدد الذري 11):',['10','11','12','9'],'فقدت الذرة إلكترونًا واحدًا: 11 − 1 = 10'],
  ['المادة التي تزيد سرعة التفاعل دون أن تُستهلك:',['العامل المحفّز','المادة المتفاعلة','الناتج','المذيب'],'المحفز يخفض طاقة التنشيط.'],
  ['الكتلة المولية لـ CO₂ (C = 12، O = 16):',['44 g/mol','28 g/mol','32 g/mol','40 g/mol'],'12 + 2×16 = 44'],
  ['التفاعل: حمض + قاعدة ← ملح + ماء يسمى:',['تعادلًا','احتراقًا','تحللًا','إحلالًا بسيطًا'],'تفاعل التعادل.'],
  ['الأكسدة تعني:',['فقد إلكترونات','كسب إلكترونات','كسب بروتونات','فقد نيوترونات'],'الأكسدة فقد، والاختزال كسب.'],
  ['أي الجزيئات التالية قطبي؟',['H₂O','CO₂','CH₄','O₂'],'الماء منحني الشكل فتختلف الشحنات على طرفيه.'],
  ['التركيز المولاري لمحلول يحوي 2 mol من المذاب في 4 L من المحلول:',['0.5 M','2 M','8 M','0.25 M'],'M = n ÷ V = 2 ÷ 4 = 0.5'],
  ['الهيدروكربون الذي يحتوي رابطة ثنائية بين ذرتي كربون:',['الألكين','الألكان','الألكاين','الكحول'],'الألكينات تحوي رابطة C=C.'],
  ['تُرتَّب العناصر في الجدول الدوري الحديث حسب:',['العدد الذري','الكتلة الذرية','عدد النيوترونات','الكثافة'],'ترتيب موزلي حسب العدد الذري.']],
 bi: [ /* أحياء */
  ['العضية المسؤولة عن إنتاج معظم طاقة الخلية:',['الميتوكوندريا','الرايبوسوم','جهاز جولجي','الفجوة'],'موقع التنفس الخلوي الهوائي.'],
  ['تحدث عملية البناء الضوئي في:',['البلاستيدات الخضراء','الميتوكوندريا','النواة','الرايبوسوم'],'تحتوي الكلوروفيل.'],
  ['عدد الكروموسومات في الخلية الجسمية للإنسان:',['46','23','44','48'],'23 زوجًا = 46 كروموسومًا.'],
  ['نوع الانقسام الذي ينتج الأمشاج:',['الانقسام المنصّف','الانقسام المتساوي','الانشطار الثنائي','التبرعم'],'يختزل عدد الكروموسومات إلى النصف.'],
  ['وحدة بناء البروتينات:',['الأحماض الأمينية','السكريات الأحادية','الأحماض الدهنية','النيوكليوتيدات'],'ترتبط بروابط ببتيدية.'],
  ['القاعدة النيتروجينية الموجودة في RNA ولا توجد في DNA:',['اليوراسيل','الثايمين','الأدينين','الجوانين'],'يحل اليوراسيل محل الثايمين في RNA.'],
  ['خلايا الدم المسؤولة عن نقل الأكسجين:',['الخلايا الحمراء','الخلايا البيضاء','الصفائح الدموية','البلازما'],'تحتوي الهيموجلوبين.'],
  ['الإنزيم الذي يبدأ هضم النشا في الفم:',['الأميليز','الببسين','الليبيز','التربسين'],'يفرز في اللعاب.'],
  ['العضو المسؤول عن تنقية الدم وتكوين البول:',['الكلية','الكبد','الرئة','الطحال'],'وحدتها الوظيفية النفرون.'],
  ['عند تلقيح نباتين نقيين لصفتين متضادتين تظهر في الجيل الأول الصفة:',['السائدة','المتنحية','الوسطية دائمًا','الأحدث'],'قانون مندل الأول.'],
  ['نسبة الطرز المظهرية الناتجة من تلقيح Aa × Aa (سيادة تامة):',['3 : 1','1 : 1','1 : 2 : 1','9 : 3 : 3 : 1'],'AA + 2Aa تظهر السائدة، و aa تظهر المتنحية.'],
  ['المستهلك الأولي في السلسلة الغذائية هو:',['آكل الأعشاب','النبات','آكل اللحوم','المحلل'],'يتغذى مباشرة على المنتجات.'],
  ['نواتج التنفس الخلوي الهوائي:',['ثاني أكسيد الكربون وماء وطاقة','أكسجين وجلوكوز','حمض اللاكتيك فقط','نيتروجين وماء'],'C₆H₁₂O₆ + 6O₂ → 6CO₂ + 6H₂O + طاقة'],
  ['جزء الدماغ المسؤول عن التوازن وتنسيق الحركة:',['المخيخ','المخ','النخاع المستطيل','الوطاء'],'المخيخ مركز التوازن.'],
  ['الهرمون الذي يخفض مستوى السكر في الدم:',['الأنسولين','الجلوكاجون','الأدرينالين','الثيروكسين'],'يفرزه البنكرياس.'],
  ['من أمثلة الكائنات بدائية النوى:',['البكتيريا','الفطريات','الطلائعيات','النباتات'],'لا تحتوي نواة محاطة بغشاء.'],
  ['النسيج الذي ينقل الماء والأملاح في النبات:',['الخشب','اللحاء','البشرة','الكامبيوم'],'اللحاء ينقل الغذاء.'],
  ['موقع تبادل الغازات في الرئتين:',['الحويصلات الهوائية','القصبة الهوائية','الحنجرة','البلعوم'],'جدرانها رقيقة ومحاطة بالشعيرات.'],
  ['المناعة الناتجة عن التطعيم تسمى:',['مناعة مكتسبة نشطة','مناعة سلبية طبيعية','مناعة سلبية صناعية','مناعة فطرية'],'الجسم ينتج الأجسام المضادة بنفسه.'],
  ['عدد حجرات قلب الإنسان:',['4','2','3','5'],'أذينان وبطينان.'],
  ['وحدة التصنيف الأساسية:',['النوع','الجنس','الفصيلة','الرتبة'],'أفراده يتزاوجون وينجبون أفرادًا خصبة.'],
  ['التركيب الذي ينظم دخول المواد إلى الخلية وخروجها:',['الغشاء البلازمي','الجدار الخلوي','السيتوبلازم','النواة'],'غشاء اختياري النفاذية.'],
  ['ناتج تضاعف جزيء DNA واحد:',['جزيئان متطابقان','جزيء RNA','بروتين','أربعة جزيئات مختلفة'],'تضاعف شبه محافظ.'],
  ['تتكاثر الفيروسات:',['داخل الخلايا الحية فقط','بالانشطار الثنائي','بالتبرعم','بالأبواغ'],'تحتاج إلى خلية عائل.'],
  ['أي مما يلي عامل غير حيوي في النظام البيئي؟',['درجة الحرارة','البكتيريا','النباتات','الحيوانات'],'العوامل غير الحيوية: حرارة، ماء، ضوء، تربة.']],
 ph: [ /* فيزياء مفاهيم */
  ['وحدة قياس القوة في النظام الدولي:',['نيوتن','جول','واط','باسكال'],'N = kg·m/s²'],
  ['وحدة قياس الشغل:',['جول','نيوتن','واط','أمبير'],'الشغل = القوة × الإزاحة.'],
  ['تسارع الجاذبية الأرضية تقريبًا:',['9.8 m/s²','3 × 10⁸ m/s²','1.6 m/s²','98 m/s²'],'قيمته قرب سطح الأرض ≈ 9.8'],
  ['يُعرف قانون نيوتن الأول بقانون:',['القصور الذاتي','الفعل ورد الفعل','الجذب العام','حفظ الطاقة'],'الجسم يحافظ على حالته ما لم تؤثر فيه قوة.'],
  ['سرعة الضوء في الفراغ تقريبًا:',['3 × 10⁸ m/s','3 × 10⁵ m/s','340 m/s','9.8 m/s'],'340 m/s تقريبًا سرعة الصوت في الهواء.'],
  ['وحدة قياس المقاومة الكهربائية:',['أوم','أمبير','فولت','واط'],'R = V ÷ I'],
  ['أي مما يلي كمية متجهة؟',['السرعة المتجهة','الكتلة','الزمن','الطاقة'],'لها مقدار واتجاه.'],
  ['ينكسر الضوء عند انتقاله بين وسطين بسبب:',['تغير سرعته','انعكاسه','امتصاصه','ثبات سرعته'],'تختلف سرعة الضوء باختلاف الوسط.'],
  ['لا ينتقل الصوت في:',['الفراغ','الماء','الحديد','الهواء'],'الصوت موجة ميكانيكية تحتاج وسطًا.'],
  ['عند سقوط جسم سقوطًا حرًا تتحول طاقته من:',['وضع إلى حركة','حركة إلى وضع','حرارية إلى كيميائية','كهربائية إلى ضوئية'],'تنقص طاقة الوضع وتزداد الحركية.'],
  ['العدسة التي تجمع الأشعة الضوئية:',['المحدبة','المقعرة','المستوية','المرآة المحدبة'],'العدسة المحدبة لامة.'],
  ['وحدة قياس القدرة:',['واط','جول','نيوتن','فولت'],'القدرة = الشغل ÷ الزمن.'],
  ['الشحنات الكهربائية المتشابهة:',['تتنافر','تتجاذب','لا تتأثر','تتعادل'],'المتشابهة تتنافر والمختلفة تتجاذب.'],
  ['كمية الحركة (الزخم) تساوي:',['الكتلة × السرعة','القوة × مربع الزمن','الكتلة × التسارع','الشغل ÷ الزمن'],'p = m v'],
  ['المقاومة المكافئة لمقاومتين موصلتين على التوالي:',['تساوي مجموعهما','أقل من أصغرهما','حاصل ضربهما','الفرق بينهما'],'R = R₁ + R₂']],
 gr: [ /* STEP Grammar: [sentence, options(first correct), explanation] */
  ['She ___ to school every day.',['goes','go','going','gone'],'Present simple with he/she/it adds -s.'],
  ['If I ___ more time, I would travel the world.',['had','have','will have','having'],'Second conditional: If + past simple, would + verb.'],
  ['They have lived here ___ 2015.',['since','for','from','at'],'"since" + a point in time.'],
  ['This is the ___ book I have ever read.',['most interesting','more interesting','interesting','interestingest'],'Superlative of long adjectives: the most + adjective.'],
  ['The letter ___ by the manager yesterday.',['was signed','signed','is signing','has sign'],'Passive voice in the past: was/were + past participle.'],
  ['He is good ___ mathematics.',['at','in','on','for'],'"good at" something.'],
  ['I look forward to ___ you.',['seeing','see','saw','be seen'],'"look forward to" is followed by -ing.'],
  ['Neither the students nor the teacher ___ ready.',['was','were','are','be'],'With neither…nor the verb agrees with the nearer subject (teacher).'],
  ['By the time we arrived, the movie ___.',['had started','has started','starts','will start'],'Past perfect for an action before another past action.'],
  ['She asked me where ___.',['I lived','did I live','do I live','I do live'],'Reported questions use statement word order.'],
  ['You ___ wear a seatbelt; it is the law.',['must','might','may','could'],'"must" expresses obligation.'],
  ['There isn\'t ___ milk left.',['much','many','a few','few'],'"much" with uncountable nouns in negatives.'],
  ['He speaks English ___ than his brother.',['better','good','best','more good'],'Comparative of "well/good" is "better".'],
  ['The man ___ car was stolen called the police.',['whose','who','which','whom'],'"whose" shows possession.'],
  ['I ___ my homework when the phone rang.',['was doing','did','have done','do'],'Past continuous for an action interrupted by another.'],
  ['___ it was raining, they played football.',['Although','Because','So','Despite'],'"Although" + clause shows contrast ("Despite" needs a noun).'],
  ['She has ___ finished her project.',['already','yet','ever','still'],'"already" in affirmative present perfect sentences.'],
  ['We need ___ information about the course.',['more','many','a','few'],'"information" is uncountable.'],
  ['If it rains tomorrow, we ___ at home.',['will stay','stayed','would stayed','stay will'],'First conditional: If + present, will + verb.'],
  ['The children enjoyed ___ at the party.',['themselves','them','their','they'],'Reflexive pronoun after "enjoy".'],
  ['He suggested ___ a taxi.',['taking','to take','take','took'],'"suggest" is followed by -ing.'],
  ['This bridge ___ in 1990.',['was built','built','has built','is building'],'Passive past simple.'],
  ['I wish I ___ taller.',['were','am','will be','being'],'"wish" + past subjunctive "were".'],
  ['She is interested ___ learning languages.',['in','on','at','for'],'"interested in".'],
  ['Each of the players ___ a uniform.',['has','have','are having','were'],'"Each" takes a singular verb.'],
  ['The more you practice, ___ you become.',['the better','better','the best','more better'],'"The more…, the + comparative…".'],
  ['He drove ___ to avoid an accident.',['carefully','careful','care','carefulness'],'An adverb describes the verb "drove".'],
  ['Not only ___ late, but he also forgot his books.',['was he','he was','he is','is he was'],'Inversion after "Not only" at the start.'],
  ['The meeting has been put ___ until next week.',['off','on','up','in'],'"put off" = postpone.'],
  ['She would have passed if she ___ harder.',['had studied','studied','has studied','would study'],'Third conditional: if + past perfect.'],
  ['Ahmed, ___ is my neighbor, is a doctor.',['who','which','whose','what'],'"who" for people in a relative clause.'],
  ['We have ___ homework today.',['a lot of','many','a few','several'],'"homework" is uncountable.'],
  ['It\'s time we ___ home.',['went','go','going','gone'],'"It\'s time + subject + past simple".'],
  ['They made him ___ the report again.',['write','to write','writing','written'],'"make someone do" without "to".'],
  ['The weather was ___ cold that we stayed inside.',['so','such','too','very'],'"so + adjective + that".'],
  ['How long ___ you been studying English?',['have','did','are','do'],'Present perfect continuous: have been + -ing.'],
  ['The museum is worth ___.',['visiting','visit','to visit','visited'],'"worth" is followed by -ing.'],
  ['She can\'t come to the party, ___?',['can she','can\'t she','does she','is she'],'Negative sentence → positive question tag.'],
  ['Either you or your brother ___ to attend.',['has','have','are','were'],'The verb agrees with the nearer subject (brother).'],
  ['I ___ in Jeddah for five years before moving to Riyadh.',['had lived','have lived','live','am living'],'Past perfect for a period before a past event.']],
 vo: [ /* STEP Vocabulary */
  ['"The instructions were very clear." The word "clear" means:',['easy to understand','dirty','expensive','quick'],'clear = easy to understand.'],
  ['Choose the synonym of "rapid":',['fast','slow','heavy','quiet'],'rapid = fast.'],
  ['Choose the opposite of "ancient":',['modern','old','historic','broken'],'ancient = very old; opposite = modern.'],
  ['"She was reluctant to leave." The word "reluctant" means:',['unwilling','eager','happy','quick'],'reluctant = not willing.'],
  ['"The company will expand next year." "expand" means:',['grow larger','close','move','sell'],'expand = become bigger.'],
  ['Choose the synonym of "essential":',['necessary','optional','rare','simple'],'essential = necessary.'],
  ['Choose the opposite of "generous":',['selfish','kind','rich','polite'],'generous = giving; opposite = selfish.'],
  ['"He made an accurate prediction." "accurate" means:',['correct','wrong','late','funny'],'accurate = exact, correct.'],
  ['"The test was challenging." "challenging" means:',['difficult','boring','short','easy'],'challenging = hard.'],
  ['Choose the synonym of "obtain":',['get','lose','give','break'],'obtain = get.'],
  ['"The results were significant." "significant" means:',['important','small','unknown','false'],'significant = important.'],
  ['Choose the opposite of "permanent":',['temporary','constant','fixed','stable'],'permanent = lasting; opposite = temporary.'],
  ['"Please indicate your answer." "indicate" means:',['show','hide','change','forget'],'indicate = show.'],
  ['"She is fluent in three languages." "fluent" means:',['able to speak easily','learning slowly','unable to speak','afraid'],'fluent = speaks smoothly and easily.'],
  ['Choose the synonym of "assist":',['help','stop','ask','follow'],'assist = help.'],
  ['"The museum displays ancient artifacts." "artifacts" are:',['objects made by people','animals','plants','buildings'],'artifacts = man-made objects of historical interest.'],
  ['Choose the opposite of "increase":',['decrease','raise','grow','add'],'increase ↔ decrease.'],
  ['"He was exhausted after the race." "exhausted" means:',['very tired','very happy','hungry','angry'],'exhausted = extremely tired.'],
  ['"The city is famous for its diverse culture." "diverse" means:',['varied','similar','small','new'],'diverse = including many different types.'],
  ['Choose the synonym of "purchase":',['buy','sell','borrow','return'],'purchase = buy.'],
  ['"We had a brief meeting." "brief" means:',['short','long','important','late'],'brief = short.'],
  ['Choose the opposite of "accept":',['refuse','receive','agree','take'],'accept ↔ refuse.'],
  ['"The scientist conducted an experiment." "conducted" means:',['carried out','stopped','wrote','bought'],'conduct = carry out.'],
  ['"Water is scarce in the desert." "scarce" means:',['limited','plentiful','cold','clean'],'scarce = not enough, limited.'],
  ['Choose the synonym of "frequently":',['often','rarely','never','quickly'],'frequently = often.']],
 rd: [ /* STEP Reading: [passage, question, options, explanation] */
  ['Ali wakes up at 5:30 every morning. He prays, has a light breakfast, and walks to school, which is only ten minutes away. He likes arriving early to review his notes.','Why does Ali arrive early?',['To review his notes','To play football','To meet the principal','Because the bus is early'],'"He likes arriving early to review his notes."'],
  ['Camels can survive for long periods without water. They store fat, not water, in their humps. This fat can be broken down for energy when food is scarce.','What do camels store in their humps?',['fat','water','milk','air'],'"They store fat, not water, in their humps."'],
  ['Libraries today are not only places to borrow books. Many offer free internet, study rooms, and workshops for students and families.','What is the main idea?',['Libraries offer many services','Libraries are closing','Books are expensive','The internet is dangerous'],'The text lists services beyond borrowing books.'],
  ['Sara wanted to improve her English, so she started watching short videos with English subtitles and writing five new words in her notebook every day. After three months, she noticed a big difference.','What helped Sara improve?',['Daily practice with videos and new words','Traveling abroad','Taking a private course','Reading novels only'],'She practiced every day with videos and new words.'],
  ['The Red Sea is home to many species of fish, many of which live near its coral reefs. Divers from around the world visit to see its colorful marine life.','Why do divers visit the Red Sea?',['To see its marine life','To fish commercially','To build reefs','To study deserts'],'"to see its colorful marine life."'],
  ['Regular exercise strengthens the heart, improves sleep, and reduces stress. Experts recommend at least 30 minutes of activity on most days of the week.','How much exercise do experts recommend?',['At least 30 minutes on most days','Two hours daily','Once a month','Only on weekends'],'"at least 30 minutes … most days of the week."'],
  ['Before the invention of the printing press, books were copied by hand. This made them rare and expensive, so only a few people could own them.','Why were books rare before the printing press?',['They were copied by hand','People did not read','Paper was banned','Libraries kept them'],'Copying by hand made them rare.'],
  ['Many students feel nervous before exams. Getting enough sleep, eating well, and reviewing a little each day can reduce this anxiety.','The word "anxiety" is closest in meaning to:',['worry','happiness','energy','intelligence'],'anxiety = nervous worry.'],
  ['The new bus service runs every fifteen minutes from 6 a.m. to 10 p.m. Students can ride for half price if they show their school ID.','Who can ride for half price?',['Students with a school ID','Everyone after 10 p.m.','Teachers only','Children under five'],'"Students … if they show their school ID."'],
  ['Recycling paper reduces the number of trees that are cut down and saves the water and energy used in making new paper.','According to the text, recycling paper:',['saves trees, water, and energy','increases pollution','makes paper more expensive','uses more water'],'The text lists trees, water and energy.'],
  ['Omar planned to visit his grandparents on Friday, but heavy rain closed the main road. He called them and promised to come the following week.','What happened to Omar\'s plan?',['He postponed his visit','He visited on Friday','His grandparents visited him','He canceled it forever'],'He promised to come the following week.'],
  ['Bees play an important role in agriculture. While collecting nectar, they carry pollen from flower to flower, helping plants produce fruits and seeds.','How do bees help plants?',['By carrying pollen','By eating leaves','By making soil','By drinking water'],'They carry pollen between flowers.'],
  ['Smartphones make communication easy, but using them late at night can affect sleep because their light keeps the brain alert.','Why can phones affect sleep?',['Their light keeps the brain alert','They are too heavy','They are expensive','They have no apps'],'"their light keeps the brain alert."'],
  ['The school announced that the science fair will be held on March 10. Students must register their projects with their teachers by March 1.','What is the deadline for registration?',['March 1','March 10','February 10','March 11'],'"register … by March 1."'],
  ['Dates are rich in natural sugars, fiber, and minerals such as potassium. That is why many people eat them to regain energy quickly.','Why do people eat dates to regain energy?',['They contain natural sugars','They are salty','They are cold','They contain no minerals'],'Natural sugars give quick energy.']],
 ls: [ /* STEP Listening: [script, question, options, explanation] */
  ['Woman: Excuse me, what time does the library close today? Man: Usually at eight, but today it closes early, at five, because of maintenance.','When does the library close today?',['At 5:00','At 8:00','At 6:00','At 9:00'],'"today it closes early, at five".'],
  ['Man: I would like a large coffee, please. Woman: Sure. That is twelve riyals. Man: Here you are, fifteen. Woman: Thank you, here is your change.','How much change does the man get?',['3 riyals','12 riyals','15 riyals','5 riyals'],'15 − 12 = 3'],
  ['Announcement: The flight to Riyadh has been delayed by forty-five minutes. Passengers should go to gate twelve.','Which gate should passengers go to?',['Gate 12','Gate 45','Gate 2','Gate 20'],'"go to gate twelve". 45 is the delay in minutes.'],
  ['Teacher: Do not forget, your project is due next Tuesday, not Monday, because Monday is a holiday.','When is the project due?',['Tuesday','Monday','Wednesday','Sunday'],'"due next Tuesday, not Monday".'],
  ['Student: I studied for three hours yesterday, but I still do not understand chapter four. Friend: Why don\'t you ask the teacher after class?','What does the friend suggest?',['Asking the teacher','Studying more hours','Skipping chapter four','Reading chapter five'],'"ask the teacher after class".'],
  ['Man: Is the pharmacy near here? Woman: Yes, go straight, turn left at the bank, and it is next to the bakery.','Where is the pharmacy?',['Next to the bakery','Inside the bank','Opposite the school','Behind the mosque'],'"it is next to the bakery".'],
  ['Weather report: Tomorrow will be sunny in the morning, with strong winds and dust in the afternoon. Temperatures will reach thirty-eight degrees.','What will the weather be like in the afternoon?',['Windy and dusty','Rainy','Snowy','Cloudy and cool'],'"strong winds and dust in the afternoon".'],
  ['Woman: Did you buy the blue shirt? Man: No, it was too small, so I bought the white one instead.','Why didn\'t he buy the blue shirt?',['It was too small','It was expensive','He did not like the color','It was sold out'],'"it was too small".'],
  ['Coach: Practice starts at four, so please be here fifteen minutes early to warm up.','What time should players arrive?',['3:45','4:00','4:15','3:30'],'15 minutes before 4:00 = 3:45'],
  ['Man: How long have you been learning English? Woman: About two years. I started when I joined university.','When did the woman start learning English?',['When she joined university','In primary school','Last month','Five years ago'],'"I started when I joined university".'],
  ['Receptionist: The doctor is busy now. Can you come back at half past ten?','What time should the patient come back?',['10:30','10:00','11:30','9:30'],'"half past ten" = 10:30'],
  ['Student: Can I borrow your notes? Friend: Sure, but I need them back before Thursday\'s exam.','When does the friend need the notes back?',['Before Thursday','After the exam','On Friday','Next week'],'"before Thursday\'s exam".'],
  ['Man: The train ticket costs eighty riyals, but students get a twenty-five percent discount.','How much does a student pay?',['60 riyals','80 riyals','55 riyals','20 riyals'],'25% of 80 = 20 → 80 − 20 = 60'],
  ['Woman: I can\'t come to the meeting because my car broke down. Could you send me the notes?','Why can\'t the woman attend?',['Her car broke down','She is sick','She is traveling','She forgot'],'"my car broke down".'],
  ['Guide: The museum has three floors. Ancient history is on the first floor, science on the second, and art on the top floor.','Where is the art section?',['On the top floor','On the first floor','On the second floor','In the basement'],'"art on the top floor".'],
  ['Man: I usually go to the gym three times a week, but this week I only went once because of exams.','How many times did he go to the gym this week?',['Once','Three times','Twice','Never'],'"this week I only went once".'],
  ['Woman: Let\'s meet in front of the main entrance at seven. Man: Seven is too early. How about seven thirty? Woman: Fine.','What time will they meet?',['7:30','7:00','8:00','6:30'],'They agreed on seven thirty.'],
  ['Announcement: The school will be closed on Sunday for the national holiday. Classes will resume on Monday.','When will classes resume?',['Monday','Sunday','Tuesday','Saturday'],'"Classes will resume on Monday".'],
  ['Man: Which do you prefer, tea or coffee? Woman: Coffee in the morning, but tea in the evening.','What does the woman drink in the evening?',['Tea','Coffee','Juice','Water'],'"tea in the evening".'],
  ['Teacher: Read pages twenty to thirty-five and answer the questions on page thirty-six.','Which page are the questions on?',['Page 36','Page 20','Page 35','Page 30'],'"questions on page thirty-six".'],
  ['Woman: My brother is taller than me, but my sister is the tallest in our family.','Who is the tallest?',['Her sister','Her brother','The woman','Her father'],'"my sister is the tallest".'],
  ['Man: I\'m sorry, I\'m going to be late. There is heavy traffic on the highway.','Why will the man be late?',['Heavy traffic','He overslept','His car broke down','He missed the bus'],'"heavy traffic on the highway".'],
  ['Librarian: You can borrow up to four books for two weeks.','How long can books be borrowed?',['Two weeks','Four weeks','One week','Four days'],'"for two weeks". Four is the number of books.'],
  ['Woman: I bought three notebooks for five riyals each and a pen for two riyals.','How much did she spend?',['17 riyals','15 riyals','10 riyals','7 riyals'],'3 × 5 + 2 = 17'],
  ['Man: The restaurant is closed on Fridays until one in the afternoon.','When does the restaurant open on Fridays?',['At 1 p.m.','In the early morning','It is closed all day','At 11 a.m.'],'"closed … until one in the afternoon".'],
  ['Student: I failed the first quiz, but after studying with a group, I got ninety percent on the second one.','What helped the student improve?',['Studying with a group','A private tutor','Sleeping more','Changing schools'],'"after studying with a group".'],
  ['Woman: The hotel is fifteen minutes by taxi or forty minutes on foot.','How long does it take to walk to the hotel?',['40 minutes','15 minutes','25 minutes','55 minutes'],'"forty minutes on foot".'],
  ['Man: I would like to book a table for four people at eight o\'clock tonight.','How many people is the table for?',['Four','Eight','Two','Six'],'"a table for four people". Eight is the time.'],
  ['Teacher: Please turn off your phones and put them in your bags before the test begins.','What should students do before the test?',['Turn off their phones','Charge their phones','Call their parents','Bring extra phones'],'"turn off your phones".'],
  ['Woman: I have lost my keys. I had them in the car, so maybe they fell under the seat.','Where does she think the keys are?',['Under the car seat','At home','In her bag','At the office'],'"maybe they fell under the seat".']]
};
function qzRng_(seed) { let h = 1779033703 ^ seed.length; for (let i = 0; i < seed.length; i++) { h = Math.imul(h ^ seed.charCodeAt(i), 3432918353); h = h << 13 | h >>> 19; }
  return function () { h = Math.imul(h ^ h >>> 16, 2246822507); h = Math.imul(h ^ h >>> 13, 3266489909); h ^= h >>> 16; return (h >>> 0) / 4294967296; }; }
function qzPick_(r, arr) { return arr[Math.floor(r() * arr.length)]; }
function qzInt_(r, a, b) { return a + Math.floor(r() * (b - a + 1)); }
function qzShuf_(r, arr) { const a = arr.slice(); for (let i = a.length - 1; i > 0; i--) { const j = Math.floor(r() * (i + 1)); const t = a[i]; a[i] = a[j]; a[j] = t; } return a; }
function qzMk_(r, q, opts, ex, extra) { /* opts[0] صحيح → خلط حتمي */ const idx = qzShuf_(r, [0, 1, 2, 3]); const o = idx.map(function (i) { return String(opts[i]); }); return Object.assign({ q: q, o: o, a: idx.indexOf(0), ex: ex }, extra || {}); }
function qzUniq_(c, ds) { const out = [c], seen = {}; seen[String(c)] = 1; ds.forEach(function (d) { if (out.length < 4 && !seen[String(d)]) { seen[String(d)] = 1; out.push(d); } }); let k = 1; while (out.length < 4) { const v = (typeof c === 'number' ? c + k * 3 : c + k); if (!seen[String(v)]) { seen[String(v)] = 1; out.push(v); } k++; } return out; }
var QZ_CMP = ['القيمة الأولى أكبر', 'القيمة الثانية أكبر', 'القيمتان متساويتان', 'المعطيات غير كافية'];
var QZ_GEN = { /* القسم الكمي */
  pct: function (r) { const b = qzPick_(r, [40, 50, 80, 120, 200, 250, 400]), p = qzPick_(r, [10, 20, 25, 30, 40, 50]), n = b * (100 + p) / 100;
    return qzMk_(r, 'ارتفع سعر سلعة من ' + b + ' ريالًا إلى ' + n + ' ريالًا. ما نسبة الزيادة؟', qzUniq_(p + '%', [(p + 5) + '%', (n - b) + '%', Math.round((n - b) / n * 100) + '%', (p * 2) + '%']), 'الزيادة = ' + (n - b) + '، ونسبتها = ' + (n - b) + ' ÷ ' + b + ' × 100 = ' + p + '%، ونقسم دائمًا على السعر الأصلي.'); },
  avg: function (r) { let m, x; do { m = qzInt_(r, 6, 30); x = qzInt_(r, 5, 60); } while ((4 * m + x) % 5); const v = (4 * m + x) / 5;
    return qzMk_(r, 'متوسط أربعة أعداد يساوي ' + m + '. إذا أُضيف إليها العدد ' + x + '، فما المتوسط الجديد؟', qzUniq_(v, [Math.round((m + x) / 2), v + 1, v - 2, m]), 'المجموع = 4 × ' + m + ' = ' + (4 * m) + '، والمجموع الجديد = ' + (4 * m + x) + '، والمتوسط = ' + (4 * m + x) + ' ÷ 5 = ' + v + '.'); },
  ratio: function (r) { const a = qzInt_(r, 2, 7), b = qzInt_(r, 1, 4), k = qzInt_(r, 3, 9), N = (a + b) * k;
    return qzMk_(r, 'النسبة بين عدد الطلاب والمعلمين في رحلة ' + a + ' : ' + b + '، ومجموعهم ' + N + ' شخصًا. كم عدد الطلاب؟', qzUniq_(a * k, [b * k, N - b, a * (k + 1), Math.round(N / 2)]), 'مجموع الأجزاء = ' + (a + b) + '، قيمة الجزء = ' + N + ' ÷ ' + (a + b) + ' = ' + k + '، الطلاب = ' + a + ' × ' + k + ' = ' + (a * k) + '.'); },
  lin: function (r) { const x = qzInt_(r, 2, 12), a = qzInt_(r, 2, 7), b = qzInt_(r, 1, 20), c = a * x + b, k = qzInt_(r, 2, 4);
    return qzMk_(r, 'إذا كان ' + a + 'س + ' + b + ' = ' + c + '، فما قيمة ' + k + 'س؟', qzUniq_(k * x, [x, k * x + k, k * (x - 1), c - b]), a + 'س = ' + c + ' − ' + b + ' = ' + (c - b) + '، إذن س = ' + x + '، و' + k + 'س = ' + (k * x) + '. انتبه: المطلوب ' + k + 'س وليس س.'); },
  spd: function (r) { const v = qzPick_(r, [60, 80, 90, 100, 120]), t = qzPick_(r, [1.5, 2, 2.5, 3, 4]), d = v * t;
    return qzMk_(r, 'تقطع سيارة مسافة ' + d + ' كم بسرعة ثابتة ' + v + ' كم/ساعة. كم ساعة تستغرق الرحلة؟', qzUniq_(t, [t + 0.5, t - 0.5 > 0 ? t - 0.5 : t + 1, t * 2, t + 1.5]), 'الزمن = المسافة ÷ السرعة = ' + d + ' ÷ ' + v + ' = ' + t + ' ساعة.'); },
  seq: function (r) { if (r() < .5) { const a = qzInt_(r, 2, 20), d = qzInt_(r, 3, 9), s = [a, a + d, a + 2 * d, a + 3 * d];
      return qzMk_(r, 'ما العدد التالي في المتتابعة: ' + s.join(' ، ') + ' ، ؟', qzUniq_(a + 4 * d, [a + 4 * d + 1, a + 3 * d + 2, a + 5 * d, a + 4 * d - d + 1]), 'نضيف ' + d + ' في كل مرة: ' + (a + 3 * d) + ' + ' + d + ' = ' + (a + 4 * d) + '.'); }
    const a = qzInt_(r, 1, 5), q = qzPick_(r, [2, 3]), s = [a, a * q, a * q * q, a * q * q * q];
    return qzMk_(r, 'ما العدد التالي في المتتابعة: ' + s.join(' ، ') + ' ، ؟', qzUniq_(s[3] * q, [s[3] + (s[3] - s[2]), s[3] * q + q, s[3] * (q + 1)]), 'نضرب في ' + q + ' كل مرة: ' + s[3] + ' × ' + q + ' = ' + (s[3] * q) + '.'); },
  rect: function (r) { const L = qzInt_(r, 5, 15), W = qzInt_(r, 2, L - 1), P = 2 * (L + W);
    return qzMk_(r, 'مستطيل محيطه ' + P + ' سم وطوله ' + L + ' سم. ما مساحته؟', qzUniq_(L * W + ' سم²', [L * (P / 2) + ' سم²', P + ' سم²', L * (W + 1) + ' سم²', (L + W) * 2 + ' سم²']), 'العرض = ' + P + ' ÷ 2 − ' + L + ' = ' + W + '، والمساحة = ' + L + ' × ' + W + ' = ' + (L * W) + ' سم².'); },
  frac: function (r) { const den = qzPick_(r, [3, 4, 5, 6, 8]), num = qzInt_(r, 1, den - 1), k = qzInt_(r, 3, 12), N = den * k, v = num * k;
    return qzMk_(r, 'إذا كان ' + num + '/' + den + ' عددٍ ما يساوي ' + v + '، فما هذا العدد؟', qzUniq_(N, [v * den, v + den, N + k, N - k]), 'الجزء الواحد = ' + v + ' ÷ ' + num + ' = ' + k + '، والعدد = ' + k + ' × ' + den + ' = ' + N + '.'); },
  pow: function (r) { const a = qzInt_(r, 2, 6), b = qzInt_(r, 2, 6), c = qzInt_(r, 1, a + b - 1), e = a + b - c;
    return qzMk_(r, 'ما قيمة: (2^' + a + ' × 2^' + b + ') ÷ 2^' + c + ' ؟', qzUniq_('2^' + e, ['2^' + (a * b - c), '2^' + (a + b + c), '4^' + e, '2^' + (a * b)]), 'عند ضرب الأساسات المتساوية نجمع الأسس، وعند القسمة نطرحها: ' + a + ' + ' + b + ' − ' + c + ' = ' + e + '.'); },
  cmp: function (r) { const t = qzInt_(r, 0, 3); let q, a, ex;
    if (t === 0) { const k = qzInt_(r, 3, 15); q = 'القيمة الأولى: (' + k + ' + 1)²\nالقيمة الثانية: ' + k + '² + ' + (2 * k); a = 0; ex = '(' + k + '+1)² = ' + (k * k + 2 * k + 1) + '، والثانية = ' + (k * k + 2 * k) + '؛ الأولى أكبر بواحد.'; }
    else if (t === 1) { const n = qzInt_(r, 3, 9); q = 'القيمة الأولى: 2^' + (n + 1) + '\nالقيمة الثانية: 2^' + n + ' + 2^' + n; a = 2; ex = '2^' + n + ' + 2^' + n + ' = 2 × 2^' + n + ' = 2^' + (n + 1) + '؛ متساويتان.'; }
    else if (t === 2) { const X = qzPick_(r, [40, 60, 80, 120, 200]); q = 'القيمة الأولى: ¾ العدد ' + X + '\nالقيمة الثانية: 70% من العدد ' + X; a = 0; ex = '¾ = 75% وهي أكبر من 70% للعدد نفسه.'; }
    else { q = 'إذا كان س عددًا حقيقيًا\nالقيمة الأولى: س²\nالقيمة الثانية: س'; a = 3; ex = 'إذا كان س = 2 فالأولى أكبر، وإذا كان س = ½ فالثانية أكبر؛ لذا المعطيات غير كافية.'; }
    return { q: 'قارن بين القيمتين:\n' + q, o: QZ_CMP.slice(), a: a, ex: ex, cmp: 1 }; } };
var QZ_TGEN = { /* التحصيلي: رياضيات وفيزياء */
  der: function (r) { const a = qzInt_(r, 1, 5), b = qzInt_(r, -6, 6), c = qzInt_(r, 1, 9), k = qzInt_(r, 1, 4), v = 2 * a * k + b;
    const co = function (v, sym) { return v === 0 ? '' : (v < 0 ? ' − ' : ' + ') + (Math.abs(v) === 1 ? '' : Math.abs(v)) + sym; };
    return qzMk_(r, 'إذا كان ق(س) = ' + (a === 1 ? '' : a) + 'س²' + co(b, 'س') + ' + ' + c + '، فما قيمة قَ(' + k + ')؟ (رياضيات)', qzUniq_(v, [a * k * k + b * k + c, 2 * a * k, v + c, a * k + b]), 'قَ(س) = ' + (2 * a) + 'س' + (b ? (b < 0 ? ' − ' + (-b) : ' + ' + b) : '') + '، وعند س = ' + k + ': ' + v + '.'); },
  root: function (r) { const r1 = qzInt_(r, 1, 7), r2 = qzInt_(r, 1, 8), S = r1 + r2, P = r1 * r2;
    return qzMk_(r, 'ما مجموع جذري المعادلة: س² − ' + S + 'س + ' + P + ' = 0 ؟ (رياضيات)', qzUniq_(S, [P, -S, S + 1, r1 * 2]), 'مجموع الجذرين = −ب ÷ أ = ' + S + '، والجذران هما ' + r1 + ' و' + r2 + '.'); },
  log: function (r) { const b = qzPick_(r, [2, 3, 10]), n = qzInt_(r, 2, 5), v = Math.pow(b, n);
    return qzMk_(r, 'ما قيمة لو' + (b === 10 ? '' : '_' + b) + '(' + v + ')؟ (رياضيات)', qzUniq_(n, [v / b, n + 1, b * n, n - 1]), b + '^' + n + ' = ' + v + '، إذن اللوغاريتم = ' + n + '.'); },
  slope: function (r) { const x1 = qzInt_(r, -3, 3), y1 = qzInt_(r, -4, 4), m = qzPick_(r, [-3, -2, 2, 3, 4]), dx = qzInt_(r, 1, 4), x2 = x1 + dx, y2 = y1 + m * dx;
    return qzMk_(r, 'ميل المستقيم المار بالنقطتين (' + x1 + '، ' + y1 + ') و(' + x2 + '، ' + y2 + '): (رياضيات)', qzUniq_(m, [-m, dx, m * dx, (x2 - x1) ? Math.round((x2 - x1) / (y2 - y1 || 1) * 10) / 10 : 1]), 'الميل = (ص₂ − ص₁) ÷ (س₂ − س₁) = ' + (y2 - y1) + ' ÷ ' + dx + ' = ' + m + '.'); },
  fma: function (r) { const m = qzInt_(r, 2, 20), a = qzInt_(r, 2, 10);
    return qzMk_(r, 'جسم كتلته ' + m + ' kg يتسارع بمقدار ' + a + ' m/s². ما القوة المحصلة المؤثرة فيه؟ (فيزياء)', qzUniq_(m * a + ' N', [(m + a) + ' N', Math.round(m / a * 10) / 10 + ' N', m * a * 2 + ' N', (m * a + 10) + ' N']), 'F = m × a = ' + m + ' × ' + a + ' = ' + (m * a) + ' N.'); },
  ke: function (r) { const m = qzPick_(r, [2, 4, 6, 8, 10]), v = qzInt_(r, 2, 10), E = m * v * v / 2;
    return qzMk_(r, 'جسم كتلته ' + m + ' kg يتحرك بسرعة ' + v + ' m/s. ما طاقته الحركية؟ (فيزياء)', qzUniq_(E + ' J', [m * v + ' J', m * v * v + ' J', m * v / 2 + ' J', (E + m) + ' J']), 'KE = ½ m v² = ½ × ' + m + ' × ' + (v * v) + ' = ' + E + ' J.'); },
  ohm: function (r) { const R = qzPick_(r, [2, 3, 4, 5, 6, 10, 12]), I = qzInt_(r, 1, 6), V = I * R;
    return qzMk_(r, 'مقاومة ' + R + ' Ω وُصلت بفرق جهد ' + V + ' V. ما شدة التيار المار فيها؟ (فيزياء)', qzUniq_(I + ' A', [V * R + ' A', (V + R) + ' A', R + ' A', (I + 1) + ' A']), 'I = V ÷ R = ' + V + ' ÷ ' + R + ' = ' + I + ' A.'); },
  dens: function (r) { const V = qzPick_(r, [2, 4, 5, 10, 20]), d = qzPick_(r, [0.5, 1, 2, 2.5, 8]), m = V * d;
    return qzMk_(r, 'جسم كتلته ' + m + ' g وحجمه ' + V + ' cm³. ما كثافته؟ (فيزياء)', qzUniq_(d + ' g/cm³', [m * V + ' g/cm³', V / m === d ? (d + 1) + ' g/cm³' : Math.round(V / m * 100) / 100 + ' g/cm³', (m + V) + ' g/cm³', d * 2 + ' g/cm³']), 'الكثافة = الكتلة ÷ الحجم = ' + m + ' ÷ ' + V + ' = ' + d + ' g/cm³.'); } };
var QZ_SEC = { qd: { n: 'القدرات', parts: [['km', 'كمي', 5], ['lf', 'لفظي', 5]] }, th: { n: 'التحصيلي', parts: [['th', 'تحصيلي', 5]] }, st: { n: 'STEP', parts: [['st', 'English', 5]] } };
var QZ_BASE = '2026-08-30';
function qzDay_(iso) { return Math.round((Date.parse(iso + 'T12:00:00Z') - Date.parse(QZ_BASE + 'T12:00:00Z')) / 86400000); }
function qzKey_(today) { /* آخر اثنين أو أربعاء */ const t = Date.parse(today + 'T12:00:00Z'); for (let i = 0; i < 7; i++) { const d = new Date(t - i * 86400000), w = d.getUTCDay(); if (w === 1 || w === 3) return d.toISOString().slice(0, 10); } return today; }
function qzNext_(key) { const t = Date.parse(key + 'T12:00:00Z'); for (let i = 1; i < 8; i++) { const d = new Date(t + i * 86400000), w = d.getUTCDay(); if (w === 1 || w === 3) return d.toISOString().slice(0, 10); } return key; }
function qzNo_(key) { const D = qzDay_(key); return Math.floor(D / 7) * 2 + ((D % 7 + 7) % 7 >= 3 ? 1 : 0); }
function qzFromBank_(r, bank, i, kind) { const it = bank[i % bank.length];
  if (kind === 'tn') return qzMk_(r, 'اختر الزوج الذي تماثل العلاقة بين كلمتيه العلاقة بين:\n«' + it[0] + '»', it[1], it[2], { t: 'تناظر لفظي' });
  if (kind === 'km') return qzMk_(r, 'اختر ما يُكمل الفراغ:\n' + it[0], it[1], it[2], { t: 'إكمال جمل' });
  if (kind === 'kh') return qzMk_(r, 'اختر الكلمة التي لا يتفق معناها مع سياق الجملة:\n«' + it[0] + '»', it[1], 'الصواب: «' + it[2] + '» بدل «' + it[1][0] + '».', { t: 'الخطأ السياقي' });
  if (kind === 'sh') return qzMk_(r, 'اختر الكلمة المختلفة عن البقية:', it[0], it[1], { t: 'المفردة الشاذة' });
  if (kind === 'ai') return qzMk_(r, it[1], it[2], it[3], { t: 'استيعاب المقروء', p: it[0] });
  if (kind === 'ch' || kind === 'bi' || kind === 'ph') return qzMk_(r, it[0], it[1], it[2], { t: { ch: 'كيمياء', bi: 'أحياء', ph: 'فيزياء' }[kind] });
  if (kind === 'gr') return qzMk_(r, it[0], it[1], it[2], { t: 'Grammar', en: 1 });
  if (kind === 'vo') return qzMk_(r, it[0], it[1], it[2], { t: 'Vocabulary', en: 1 });
  if (kind === 'rd') return qzMk_(r, it[1], it[2], it[3], { t: 'Reading', en: 1, p: it[0] });
  if (kind === 'ls') return qzMk_(r, it[1], it[2], it[3], { t: 'Listening', en: 1, au: it[0] }); }
function qzOrd_(kind) { const b = QZB[kind]; return qzShuf_(qzRng_('ord-' + kind), b.map(function (_, i) { return i; })); }
function qzBuild_(sec, key) { /* أسئلة الجلسة — حتمية لكل مفتاح */
  const n = qzNo_(key), r = qzRng_(sec + '|' + key), out = [], O = {}, ord = function (k) { return O[k] || (O[k] = qzOrd_(k)); }, B = function (k, j) { const o = ord(k); return qzFromBank_(r, QZB[k], o[j % o.length], k); };
  if (sec === 'qd') { const G = qzShuf_(qzRng_('g|' + key), Object.keys(QZ_GEN)).slice(0, 5); G.forEach(function (g) { const x = QZ_GEN[g](r); x.t = 'كمي'; out.push(x); });
    out.push(B('tn', n), B('km', n), B('kh', n), B('sh', n), B('ai', n)); }
  else if (sec === 'th') { const m = Object.keys(QZ_TGEN).slice(0, 4), p = Object.keys(QZ_TGEN).slice(4);
    const a = QZ_TGEN[m[n % m.length]](r); a.t = 'رياضيات'; const b = QZ_TGEN[p[n % p.length]](r); b.t = 'فيزياء'; out.push(a, b, B('ch', n), B('bi', n), n % 2 ? B('ph', Math.floor(n / 2)) : B(n % 4 ? 'ch' : 'bi', n + 13)); }
  else { out.push(B('ls', 2 * n), B('ls', 2 * n + 1), B('gr', n), B('vo', n), B('rd', n)); }
  return out.map(function (x, i) { x.i = i; return x; });
}
function qzPublic_(items) { return items.map(function (x) { const o = { i: x.i, q: x.q, o: x.o, t: x.t }; if (x.p) o.p = x.p; if (x.au) o.au = x.au; if (x.en) o.en = 1; return o; }); }
function qzSecKeys_() { return Object.keys(QZ_SEC); }
function qzScoreOf_(R) { const o = {}; qzSecKeys_().forEach(function (s) { if (R && R[s]) o[s] = { s: R[s].s, n: R[s].n, km: R[s].km, lf: R[s].lf }; }); return o; }
function stuQz_(t, a) {
  if (!t || (t.role !== 's' && t.role !== 'p')) throw new Error('انتهت الجلسة، ادخل مرة أخرى.');
  const today = today_(), key = qzKey_(today), k = 'qz/' + t.st, H = get_(k) || {}, cur = H[key] || {};
  if (a.start || a.submit || a.review) { const sec = String(a.start || a.submit || a.review); if (!QZ_SEC[sec]) throw new Error('قسم غير معروف.'); const kk = /^\d{4}-\d{2}-\d{2}$/.test(a.key || '') ? a.key : key, R = (H[kk] || {})[sec];
    if (a.review || R) { if (!R) throw new Error('لم تُجب على هذا الاختبار.'); const items = qzBuild_(sec, kk); return { sec: sec, key: kk, done: 1, res: R, items: items }; }
    if (t.role !== 's') throw new Error('الاختبار للطالب.');
    if (a.start) return { sec: sec, key: key, items: qzPublic_(qzBuild_(sec, key)) };
    return lock_(function () { const H2 = get_(k) || {}; H2[key] = H2[key] || {}; if (H2[key][sec]) throw new Error('أجبت على هذا الاختبار مسبقًا.'); const items = qzBuild_(sec, key), ans = (a.ans || []).slice(0, items.length).map(function (v) { return v === null || v === undefined || v === '' ? -1 : +v; });
      let s = 0, km = 0, lf = 0; items.forEach(function (x, i) { if (ans[i] === x.a) { s++; if (sec === 'qd') { if (i < 5) km++; else lf++; } } });
      const R2 = { s: s, n: items.length, ans: ans, t: Math.max(0, Math.min(7200, +a.secs || 0)), at: Date.now() }; if (sec === 'qd') { R2.km = km; R2.lf = lf; }
      H2[key][sec] = R2; const ks = Object.keys(H2).sort(); while (ks.length > 80) delete H2[ks.shift()]; put_(k, H2); return { sec: sec, key: key, done: 1, res: R2, items: items }; }); }
  const hist = Object.keys(H).sort().reverse().slice(0, 16).map(function (kk) { return { k: kk, r: qzScoreOf_(H[kk]) }; });
  return { key: key, next: qzNext_(key), cur: qzScoreOf_(cur), hist: hist, secs: QZ_SEC };
}
function qzSummary_(st) { const H = get_('qz/' + st) || {}, key = qzKey_(today_()); const ks = Object.keys(H).sort().reverse().slice(0, 6); return { key: key, cur: qzScoreOf_(H[key] || {}), last: ks.map(function (kk) { return { k: kk, r: qzScoreOf_(H[kk]) }; }) }; }
function dQz_(a, t, adm) { /* إحصائية أسبوعية للموجه والإدارة */
  if (!adm && !(isDep_(t, adm) || isRole_(t, 'counselor') || isRole_(t, 'principal'))) throw new Error('للموجه الطلابي والإدارة.');
  const d0 = /^\d{4}-\d{2}-\d{2}$/.test(a.week || '') ? a.week : (function () { const t0 = Date.parse(today_() + 'T12:00:00Z'), w = new Date(t0).getUTCDay(); return new Date(t0 - w * 86400000).toISOString().slice(0, 10); })();
  const d1 = new Date(Date.parse(d0 + 'T12:00:00Z') + 6 * 86400000).toISOString().slice(0, 10);
  const all = coll_('qz'), cs = classes_(), cls = {}, nm = {}; Object.keys(cs).forEach(function (c) { (cs[c].list || []).forEach(function (x) { cls[x.i] = c; nm[x.i] = x.n; }); });
  const S = {}, C = {}, top = {}; qzSecKeys_().forEach(function (s) { S[s] = { n: 0, sum: 0, tot: 0, stu: 0 }; top[s] = []; });
  let part = 0; Object.keys(all).forEach(function (st) { const H = all[st] || {}; let any = false; const best = {};
    Object.keys(H).forEach(function (kk) { if (kk < d0 || kk > d1) return; qzSecKeys_().forEach(function (s) { const R = (H[kk] || {})[s]; if (!R) return; any = true; S[s].n++; S[s].sum += R.s; S[s].tot += R.n; best[s] = best[s] || { s: 0, n: 0 }; best[s].s += R.s; best[s].n += R.n;
      const c = cls[st] || '—'; C[c] = C[c] || {}; C[c][s] = C[c][s] || { sum: 0, tot: 0, n: 0, stu: {} }; C[c][s].sum += R.s; C[c][s].tot += R.n; C[c][s].n++; C[c][s].stu[st] = 1; }); });
    if (any) { part++; Object.keys(best).forEach(function (s) { S[s].stu++; top[s].push({ n: nm[st] || st, c: cls[st] || '', p: Math.round(best[s].s / best[s].n * 100), a: best[s].n }); }); } });
  const out = { from: d0, to: d1, part: part, total: Object.keys(cls).length, sec: {}, cls: [], top: {} };
  qzSecKeys_().forEach(function (s) { out.sec[s] = { n: S[s].n, stu: S[s].stu, avg: S[s].tot ? Math.round(S[s].sum / S[s].tot * 100) : null }; top[s].sort(function (x, y) { return y.p - x.p || y.a - x.a; }); out.top[s] = top[s].slice(0, 5); });
  Object.keys(C).sort().forEach(function (c) { const row = { c: c, n: (cs[c] || {}).name || c, size: ((cs[c] || {}).list || []).length }; qzSecKeys_().forEach(function (s) { const z = C[c][s]; row[s] = z ? { avg: Math.round(z.sum / z.tot * 100), stu: Object.keys(z.stu).length } : null; }); out.cls.push(row); });
  return out;
}


/* ===================== الاختبارات: تنبيهات الغياب + الاختبارات الإلكترونية ===================== */
function exCfg_() { const c = get_('exm/cfg') || {}; const y = Number(c.days) || 180; let from = c.from; if (!/^\d{4}-\d{2}-\d{2}$/.test(from || '')) { const d = today_(), yy = Number(d.slice(0, 4)), mm = Number(d.slice(5, 7)); from = (mm >= 8 ? yy : yy - 1) + '-08-01'; } return { days: y, from: from }; }
function absLv_(days) { return [[5, Math.ceil(days * 0.05)], [8, Math.ceil(days * 0.08)], [10, Math.floor(days * 0.10)]]; }
function absCount_() { /* أيام الغياب بلا عذر منذ بداية العام: يُعد اليوم غيابًا إذا غاب نصف حصصه المرصودة فأكثر */
  const C = exCfg_(), m = load_(), okX = {}, cnt = {};
  Object.keys(m.rows).forEach(function (k) { const pr = k.split('/'); if (pr[0] === 'pex' && pr.length === 2) (m.rows[k].d.list || []).forEach(function (x) { if (x.st === 'ok' && x.d) (okX[pr[1]] = okX[pr[1]] || {})[x.d] = 1; }); });
  Object.keys(m.rows).forEach(function (k) { const pr = k.split('/'); if (pr[0] !== 'att' || pr.length !== 2 || pr[1] < C.from || pr[1] > today_()) return; const A = m.rows[k].d.c || {};
    Object.keys(A).forEach(function (c) { const P = A[c], n = Object.keys(P).length, ab = {}; Object.keys(P).forEach(function (p) { const x = P[p].x || {}; Object.keys(x).forEach(function (s) { if (x[s] === 'A') ab[s] = (ab[s] || 0) + 1; }); });
      Object.keys(ab).forEach(function (s) { if (ab[s] * 2 >= n && !((okX[s] || {})[pr[1]])) cnt[s] = (cnt[s] || 0) + 1; }); }); });
  return { cnt: cnt, cfg: C };
}
function absTick_() {
  const R = absCount_(), L = absLv_(R.cfg.days), W = get_('absw/main') || {}, e = ev_(today_()); let sent = 0;
  Object.keys(R.cnt).forEach(function (s) { const n = R.cnt[s]; let top = 0; L.forEach(function (x) { if (n >= x[1]) top = x[0]; }); if (!top) return; const w = W[s] || {}; if (w[top]) return;
    L.forEach(function (x) { if (x[0] <= top) w[x[0]] = w[x[0]] || today_(); }); W[s] = w; const f = findStu_(s); if (!f) return; const nm = f.s.n, lim = L[2][1];
    const msg = top === 10 ? '🚨 تنبيه مواظبة عاجل: بلغ غياب ' + nm + ' بدون عذر ' + n + ' يومًا، وهو حد 10% من أيام العام. أي غياب إضافي بدون عذر يترتب عليه الحرمان من دخول الاختبار وإعادة الصف (الإجراءات التنفيذية 4-21).'
      : '⚠️ تنبيه مواظبة: بلغ غياب ' + nm + ' بدون عذر ' + n + ' أيام (' + top + '% من أيام العام). عند تجاوز ' + lim + ' يومًا بدون عذر يُحرم من دخول الاختبار ويعيد الصف (الإجراءات التنفيذية 4-21).';
    log_(e, 'abs', msg, ['p:' + s, 'stu:' + s]); sent++; });
  if (sent) { log_(e, 'abs', '📋 تنبيهات المواظبة: أُرسل ' + sent + ' تنبيهًا لأولياء الأمور اليوم (5% / 8% / 10%).', ['admin', 'view', 'exc']); put_('ev/' + today_(), e); }
  put_('absw/main', W); return sent;
}
function mySubj_(sid) { /* مواد المعلم من سجلات «نور» والجدول */
  const o = {}, add = function (s, c) { s = String(s || '').trim(); if (!s) return; (o[s] = o[s] || {})[c] = 1; };
  ((get_('rec/map') || {}).items || []).forEach(function (x) { if (x.sid === sid) add(x.subj, x.cls); });
  const tt = tt_(); Object.keys(tt.t || {}).forEach(function (k) { const x = tt.t[k]; if (x.sid === sid && x.subj) x.w.forEach(function (d) { d.forEach(function (c) { if (c) add(x.subj, String(c)); }); }); });
  return Object.keys(o).map(function (s) { return { subj: s, cls: Object.keys(o[s]) }; });
}
function dExm_(a, t, adm) {
  const pr = adm || isRole_(t, 'principal'), dep = isDep_(t, adm);
  if (a.cfg) { if (!pr) throw new Error('لمدير المدرسة.'); return lock_(function () { const d = Math.max(100, Math.min(260, Number(a.cfg.days) || 180)), f = /^\d{4}-\d{2}-\d{2}$/.test(a.cfg.from || '') ? a.cfg.from : ''; const O = get_('exm/cfg') || {}, ok = function (L) { return (Array.isArray(L) ? L : []).map(function (x) { return String(x).slice(0, 20); }).slice(0, 30); }; put_('exm/cfg', { days: d, from: f, ctl: a.cfg.ctl ? ok(a.cfg.ctl) : (O.ctl || []), com: a.cfg.com ? ok(a.cfg.com) : (O.com || []) }); return { ok: true }; }); }
  if (a.absw) { if (!pr && !dep && !isRole_(t, 'counselor')) throw new Error('ليست لديك صلاحية.'); const R = absCount_(), L = absLv_(R.cfg.days), W = get_('absw/main') || {}, cs = classes_(), out = [];
    Object.keys(R.cnt).forEach(function (s) { const n = R.cnt[s]; if (n < L[0][1]) return; const f = findStu_(s); if (!f) return; out.push({ i: s, n: f.s.n, c: f.c.name, d: n, w: W[s] || {} }); }); out.sort(function (p, q) { return q.d - p.d; });
    return { list: out, lv: L, cfg: R.cfg }; }
  if (a.team || a.teamSave || a.teamAp || a.teamUn) { /* تشكيل الكنترول ولجنة الاختبار */
    const TM = get_('exm/team') || { members: [], st: 'draft' }, me = t && t.sid ? t.sid : '', S_ = function (v, n) { return String(v == null ? '' : v).slice(0, n); };
    if (a.teamSave) { if (!pr && !dep) throw new Error('لمدير المدرسة أو الوكيل.'); return lock_(function () { const X = a.teamSave, SF = coll_('staff');
      const mem = (Array.isArray(X.members) ? X.members : []).slice(0, 60).filter(function (m) { return m && SF[m.sid] && (m.grp === 'ctl' || m.grp === 'com' || m.grp === 'tah'); }).map(function (m) { return { sid: S_(m.sid, 20), n: (SF[m.sid] || {}).name || '', job: (SF[m.sid] || {}).job || '', grp: m.grp, role: S_(m.role, 60) || 'عضو', tasks: (Array.isArray(m.tasks) ? m.tasks : []).map(function (x) { return S_(x, 220).trim(); }).filter(Boolean).slice(0, 14) }; });
      const N = { members: mem, term: S_(X.term, 80), from: /^\d{4}-\d{2}-\d{2}$/.test(X.from || '') ? X.from : '', to: /^\d{4}-\d{2}-\d{2}$/.test(X.to || '') ? X.to : '', st: 'draft', ap: null, by: me ? sname_(me) : 'مدير المدرسة', at: Date.now(), prev: TM.st === 'ok' ? 1 : (TM.prev || 0) };
      put_('exm/team', N); return { ok: true }; }); }
    if (a.teamAp) { if (!pr) throw new Error('الاعتماد لمدير المدرسة.'); return lock_(function () { const N = get_('exm/team'); if (!N || !N.members.length) throw new Error('أضف الأعضاء أولًا.');
      N.st = 'ok'; N.ap = { by: me ? sname_(me) : 'مدير المدرسة', at: Date.now() }; put_('exm/team', N); put_('exm/teamok', N);
      const C = get_('exm/cfg') || {}; C.ctl = N.members.filter(function (m) { return m.grp === 'ctl'; }).map(function (m) { return m.sid; }); C.com = N.members.filter(function (m) { return m.grp === 'com'; }).map(function (m) { return m.sid; }); put_('exm/cfg', C);
      const e = ev_(today_()); N.members.forEach(function (m) { log_(e, 'tabs', '📌 تكليف: ' + m.role + ' في ' + (m.grp === 'ctl' ? 'الكنترول (لجنة التحكم والضبط)' : m.grp === 'tah' ? 'لجنة التحصيل الدراسي' : 'لجنة الاختبار') + (N.term ? ' — ' + N.term : '') + '. مهامك في «الاختبارات» ← «الكنترول واللجان».', ['sid:' + m.sid]); });
      log_(e, 'circ', '👥 اعتمد مدير المدرسة تشكيل الكنترول ولجنة الاختبار' + (N.term ? ' — ' + N.term : '') + '. الاطلاع والطباعة من «الاختبارات» ← «الكنترول واللجان».', ['all']); put_('ev/' + today_(), e); return { ok: true }; }); }
    if (a.teamUn) { if (!pr) throw new Error('لمدير المدرسة.'); return lock_(function () { const N = get_('exm/team'); if (N) { N.st = 'draft'; N.ap = null; put_('exm/team', N); } del_('exm/teamok'); return { ok: true }; }); }
    if (!pr && !dep) { const OK = get_('exm/teamok'); return { team: OK || null, pending: !OK, can: { edit: false, ap: false } }; }
    return { team: TM, live: !!get_('exm/teamok'), can: { edit: pr || dep, ap: pr }, staff: (pr || dep) ? (function () { const SF = coll_('staff'); return Object.keys(SF).map(function (k) { return { sid: k, n: (SF[k] || {}).name || k, job: (SF[k] || {}).job || '', roles: (SF[k] || {}).roles || [] }; }).sort(function (p2, q2) { return p2.n < q2.n ? -1 : 1; }); })() : null };
  }
  if (a.tick) { if (!pr) throw new Error('لمدير المدرسة.'); return lock_(function () { return { sent: absTick_() }; }); }
  const C0 = get_('exm/cfg') || {}, W = etApW_(t, adm); let apq = 0; try { const all = coll_('et'); Object.keys(all).forEach(function (id) { const T = all[id]; if (T && etCanAp_(T, t, adm, T.by === (t && t.sid ? t.sid : 'adm') || adm)) apq++; }); } catch (e) {}
  const out = { cfg: exCfg_(), mysub: t && t.sid ? mySubj_(t.sid) : [], apq: apq, ctl: C0.ctl || [], com: C0.com || [], w: W };
  if (W.p) { const S = coll_('staff'); out.staff = Object.keys(S).map(function (k) { return { sid: k, n: (S[k] || {}).name || k }; }).sort(function (p, q) { return p.n < q.n ? -1 : 1; }); }
  return out;
}
/* ---------- الاختبارات الإلكترونية ---------- */
function etNow_() { return vNow_(); }
function etState_(T) { const n = etNow_(); return T.st !== 'pub' ? 'draft' : n < T.from ? 'soon' : n <= T.to ? 'open' : 'done'; }
function etApW_(t, adm) { const C = get_('exm/cfg') || {}, me = t && t.sid; return { p: !!adm || isRole_(t, 'principal'), c: !!me && (C.ctl || []).indexOf(me) >= 0, g: !!me && (C.com || []).indexOf(me) >= 0 }; }
function etNext_(T) { const A = T.ap || {}; return !A.t ? 't' : !A.c ? 'c' : !A.g ? 'g' : !A.p ? 'p' : ''; }
function etCanAp_(T, t, adm, own) { if (T.kind !== 'final' || T.st !== 'pub' || etState_(T) !== 'done') return ''; const n = etNext_(T), W = etApW_(t, adm); if (!n) return ''; return (n === 't' && own) || (n === 'c' && (W.c || W.p)) || (n === 'g' && (W.g || W.p)) || (n === 'p' && W.p) ? n : ''; }
function etRel_(T, my) { if (T.kind === 'final') return !!(T.ap && T.ap.p); if (T.rel === 'manual') return !!T.relOn; if (T.rel === 'now') return !!(my && my.at); return etState_(T) === 'done' || !!T.relOn; }
function etShuf_(arr, seed) { const o = arr.map(function (x, i) { return i; }); let h = 0; for (let i = 0; i < seed.length; i++) h = (h * 31 + seed.charCodeAt(i)) >>> 0; for (let i = o.length - 1; i > 0; i--) { h = (h * 1103515245 + 12345) >>> 0; const j = h % (i + 1); const x = o[i]; o[i] = o[j]; o[j] = x; } return o; }
function etGrade_(T, ans) { let got = 0, tot = 0; const per = T.q.map(function (q, i) { const p = Number(q.pts) || 1, v = ans[i]; tot += p; let ok = false;
    if (q.t === 'mcq') ok = v !== '' && v != null && Number(v) === Number(q.a);
    else if (q.t === 'tf') ok = v !== '' && v != null && String(v) === String(q.a);
    else if (q.t === 'num') { const x = Number(String(v).replace(/[٠-٩]/g, function (d) { return '٠١٢٣٤٥٦٧٨٩'.indexOf(d); }).replace('٫', '.')); ok = v !== '' && v != null && !isNaN(x) && Math.abs(x - Number(q.a)) <= (Number(q.tol) || 0) + 1e-9; }
    if (ok) got += p; return ok ? 1 : 0; });
  const sc = tot ? Math.round(got / tot * T.max * 4) / 4 : 0; return { sc: sc, got: got, tot: tot, per: per };
}
function etPub_(T, seed) { const ord = T.shuf ? etShuf_(T.q, seed) : T.q.map(function (x, i) { return i; });
  return ord.map(function (i) { const q = T.q[i]; return { i: i, t: q.t, x: q.x, o: q.t === 'mcq' ? q.o : null, pts: q.pts || 1 }; }); }
function etClean_(x, me, mine) { const S = function (v, n) { return String(v == null ? '' : v).slice(0, n); }, dt = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/;
  const q = (Array.isArray(x.q) ? x.q : []).slice(0, 60).map(function (q) { const t2 = ['mcq', 'tf', 'num'].indexOf(q.t) >= 0 ? q.t : 'mcq', o = { t: t2, x: S(q.x, 1200), pts: Math.max(0.25, Math.min(20, Number(q.pts) || 1)) };
    if (t2 === 'mcq') { o.o = (Array.isArray(q.o) ? q.o : []).slice(0, 6).map(function (v) { return S(v, 300); }).filter(function (v) { return v.trim(); }); o.a = Math.max(0, Math.min(o.o.length - 1, Number(q.a) || 0)); if (o.o.length < 2) throw new Error('كل سؤال اختيار من متعدد يحتاج خيارين على الأقل.'); }
    else if (t2 === 'tf') o.a = String(q.a) === 'false' || q.a === false ? 'false' : 'true';
    else { o.a = Number(q.a); o.tol = Math.max(0, Number(q.tol) || 0); if (isNaN(o.a)) throw new Error('أدخل الإجابة الرقمية الصحيحة.'); }
    if (!o.x.trim()) throw new Error('يوجد سؤال بلا نص.'); return o; });
  const cls = (Array.isArray(x.cls) ? x.cls : []).map(function (c) { return S(c, 6); }).filter(function (c) { return mine.indexOf(c) >= 0 || me.any; });
  const T = { title: S(x.title, 120), subj: S(x.subj, 60), cls: cls, kind: ['short', 'final', 'prac'].indexOf(x.kind) >= 0 ? x.kind : 'short', part: x.part === 'p2' ? 'p2' : 'p1', max: Math.max(1, Math.min(100, Number(x.max) || 20)), from: dt.test(x.from || '') ? x.from : '', to: dt.test(x.to || '') ? x.to : '', dur: Math.max(3, Math.min(240, Number(x.dur) || 20)), rel: ['after', 'now', 'manual'].indexOf(x.rel) >= 0 ? x.rel : 'after', shuf: x.shuf ? 1 : 0, code: /^\d{4}$/.test(x.code || '') ? x.code : '', st: x.st === 'pub' ? 'pub' : 'draft', q: q };
  if (!T.title) throw new Error('اكتب عنوان الاختبار.'); if (T.st === 'pub') { if (!T.cls.length) throw new Error('اختر فصلًا واحدًا على الأقل.'); if (!T.from || !T.to || T.to <= T.from) throw new Error('حدد وقت البداية والنهاية بشكل صحيح.'); if (!q.length) throw new Error('أضف سؤالًا واحدًا على الأقل.'); }
  return T;
}
function etStus_(T) { const cs = classes_(), o = []; T.cls.forEach(function (c) { ((cs[c] || {}).list || []).forEach(function (s) { o.push({ i: s.i, n: s.n, c: c, cn: (cs[c] || {}).name || c }); }); }); return o; }
function dEt_(a, t, adm) {
  if (!t || !t.sid) { if (!adm) throw new Error('للمعلمين.'); }
  const me = t && t.sid ? t.sid : 'adm', dep = isDep_(t, adm) || adm || isRole_(t, 'principal'), mineCls = adm ? Object.keys(classes_()) : (function () { const o = {}; clsOfTeacher_(me).forEach(function (c) { o[c] = 1; }); mySubj_(me).forEach(function (s) { s.cls.forEach(function (c) { o[c] = 1; }); }); return Object.keys(o); })();
  const own = function (T) { return T && (T.by === me || adm); };
  if (a.list) { const all = coll_('et'), out = []; Object.keys(all).forEach(function (id) { const T = all[id]; const W0 = etApW_(t, adm); if (!T || (!own(T) && !((dep || W0.c || W0.g) && T.st === 'pub'))) return; const A = get_('eta/' + id) || {}; out.push({ ap: T.ap || {}, can: etCanAp_(T, t, adm, own(T)), id: id, title: T.title, subj: T.subj, cls: T.cls, kind: T.kind, max: T.max, from: T.from, to: T.to, dur: T.dur, st: etState_(T), nq: T.q.length, by: T.by, byN: T.byN, mine: own(T), done: Object.keys(A).filter(function (k) { return A[k].at; }).length, n: etStus_(T).length, relOn: !!T.relOn, rel: T.rel }); });
    out.sort(function (p, q) { return (q.from || '') < (p.from || '') ? -1 : 1; }); return { list: out, cls: mineCls, subs: t && t.sid ? mySubj_(t.sid) : [] }; }
  if (a.get) { const T = get_('et/' + a.get); if (!own(T)) throw new Error('الاختبار لمعلم المادة.'); return { it: Object.assign({ id: a.get }, T) }; }
  if (a.save) return lock_(function () { const id = a.save.id && /^e[a-z0-9]{6,14}$/.test(a.save.id) ? a.save.id : 'e' + rnd_(10, 'abcdefghijklmnopqrstuvwxyz0123456789'), O = get_('et/' + id);
    if (O && !own(O)) throw new Error('الاختبار لمعلم المادة.'); if (O && etState_(O) !== 'draft' && etState_(O) !== 'soon' && Object.keys(get_('eta/' + id) || {}).length) throw new Error('بدأ الطلاب هذا الاختبار، لا يمكن تعديله.');
    const T = etClean_(a.save, { any: adm }, mineCls); T.by = O ? O.by : me; T.byN = O ? O.byN : (t && t.sid ? sname_(t.sid) : 'مدير المدرسة'); T.at = Date.now(); T.relOn = O ? !!O.relOn : false; put_('et/' + id, T);
    if (T.st === 'pub' && !(O && O.st === 'pub')) { const e = ev_(today_()), aud = []; etStus_(T).forEach(function (s) { aud.push('stu:' + s.i, 'p:' + s.i); }); log_(e, 'rec', '📝 اختبار إلكتروني جديد: «' + T.title + '» — ' + T.subj + ' — يبدأ ' + T.from.replace('T', ' الساعة ') + ' ولمدة ' + T.dur + ' دقيقة.', aud); put_('ev/' + today_(), e); }
    return { ok: true, id: id }; });
  if (a.del) return lock_(function () { const T = get_('et/' + a.del); if (!own(T)) throw new Error('الحذف لمعلم المادة.'); if (Object.keys(get_('eta/' + a.del) || {}).length && !a.force) throw new Error('يوجد طلاب أجابوا، أكّد الحذف.'); del_('et/' + a.del); del_('eta/' + a.del); return { ok: true }; });
  if (a.rel) return lock_(function () { const T = get_('et/' + a.rel.id); if (!own(T)) throw new Error('لمعلم المادة.'); T.relOn = !!a.rel.on; put_('et/' + a.rel.id, T);
    if (T.relOn) { const e = ev_(today_()), aud = []; etStus_(T).forEach(function (s) { aud.push('stu:' + s.i, 'p:' + s.i); }); log_(e, 'rec', '📊 ظهرت نتيجة «' + T.title + '» — ' + T.subj + '.', aud); put_('ev/' + today_(), e); } return { ok: true }; });
  if (a.res) { const T = get_('et/' + a.res); const W1 = etApW_(t, adm); if (!T || (!own(T) && !dep && !W1.c && !W1.g)) throw new Error('ليست لديك صلاحية.'); const A = get_('eta/' + a.res) || {}, S = etStus_(T);
    const rows = S.map(function (s) { const r = A[s.i] || {}; return { i: s.i, n: s.n, c: s.c, cn: s.cn, sc: r.at ? r.sc : null, at: r.at || 0, s: r.s || 0, vis: r.vis || 0, per: r.at ? r.per : null }; });
    const items = T.q.map(function (q, i) { let ok = 0, n = 0; rows.forEach(function (r) { if (r.per) { n++; ok += r.per[i]; } }); return { x: q.x, t: q.t, pts: q.pts, pc: n ? Math.round(ok / n * 100) : null }; });
    const recs = ((get_('rec/map') || {}).items || []).filter(function (x) { return (x.sid === me || adm) && T.cls.indexOf(x.cls) >= 0; }).map(function (x) { return { id: x.id, cls: x.cls, subj: x.subj, tpl: x.tpl }; });
    return { it: { id: a.res, title: T.title, subj: T.subj, kind: T.kind, max: T.max, from: T.from, to: T.to, dur: T.dur, part: T.part, byN: T.byN, st: etState_(T), relOn: !!T.relOn, rel: T.rel, ap: T.ap || {}, can: etCanAp_(T, t, adm, own(T)), next: etNext_(T) }, rows: rows, items: items, recs: recs }; }
  if (a.ap) return lock_(function () { /* اعتماد نتائج اختبار نهاية الفترة: المعلم ← الكنترول ← لجنة الاختبار ← مدير المدرسة */
    const ids = Array.isArray(a.ap.ids) ? a.ap.ids : [a.ap.id], done = [], e = ev_(today_()), C = get_('exm/cfg') || {}, nm = t && t.sid ? sname_(t.sid) : 'مدير المدرسة', STG = { t: 'معلم المادة', c: 'الكنترول', g: 'لجنة الاختبار', p: 'مدير المدرسة' };
    if (a.ap.undo) { const T = get_('et/' + a.ap.id); if (!T || !etApW_(t, adm).p) throw new Error('لمدير المدرسة.'); T.ap = {}; put_('et/' + a.ap.id, T); return { ok: true }; }
    ids.slice(0, 50).forEach(function (id) { const T = get_('et/' + id); if (!T) return; const st2 = etCanAp_(T, t, adm, own(T)); if (!st2) return; T.ap = T.ap || {}; T.ap[st2] = { by: nm, at: Date.now() };
      if (st2 === 'p') { /* اعتماد سريع من المدير يُكمل ما قبله */ ['t', 'c', 'g'].forEach(function (k) { if (!T.ap[k]) T.ap[k] = { by: nm + ' (ضمن الاعتماد النهائي)', at: Date.now() }; }); }
      put_('et/' + id, T); done.push(id); const nx = etNext_(T);
      if (!nx) { const aud = []; etStus_(T).forEach(function (s) { aud.push('stu:' + s.i, 'p:' + s.i); }); log_(e, 'rec', '📊 اعتُمدت نتيجة «' + T.title + '» — ' + T.subj + '، وتظهر الآن في حسابك.', aud); log_(e, 'rec', '✅ اعتُمدت نتائج «' + T.title + '» نهائيًا وظهرت للطلاب.', ['sid:' + T.by]); }
      else { const to = nx === 'c' ? (C.ctl || []) : nx === 'g' ? (C.com || []) : [], aud = to.map(function (x) { return 'sid:' + x; }); if (nx === 'p') aud.push('admin'); if (nx === 'p') { const SS = coll_('staff'); Object.keys(SS).forEach(function (k) { if (((SS[k] || {}).roles || []).indexOf('principal') >= 0) aud.push('sid:' + k); }); }
        log_(e, 'rec', '🗂️ بانتظار اعتمادك (' + STG[nx] + '): نتائج «' + T.title + '» — ' + T.subj + '. اعتمدها ' + STG[st2] + ': ' + nm + '.', aud.length ? aud : ['admin']); } });
    if (done.length) put_('ev/' + today_(), e); return { ok: true, n: done.length }; });
  if (a.post) return lock_(function () { /* ترحيل الدرجات إلى «التقويمات التحريرية» في سجل المتابعة */
    const T = get_('et/' + a.post.id); if (!own(T)) throw new Error('لمعلم المادة.'); const A = get_('eta/' + a.post.id) || {}, M = (get_('rec/map') || {}).items || [];
    const fmx = Math.max(1, Math.min(60, Number(a.post.fmax) || 20)); let n = 0; const part = a.post.part === 'p2' ? 'p2' : 'p1';
    (a.post.rids || []).forEach(function (rid) { const it = M.filter(function (x) { return x.id === rid; })[0]; if (!it || (it.sid !== me && !adm) || T.cls.indexOf(it.cls) < 0) return; const D0 = get_('rec/' + rid) || {}; D0[part] = D0[part] || {};
      ((classes_()[it.cls] || {}).list || []).forEach(function (s) { const r = A[s.i]; if (!r || !r.at) return; const q = D0[part][s.i] || {}; q.wri = Math.round(r.sc / T.max * fmx * 4) / 4; D0[part][s.i] = q; n++; }); D0.at = Date.now(); put_('rec/' + rid, D0); });
    return { ok: true, n: n }; });
  throw new Error('طلب غير معروف.');
}
function stuEt_(t, a) {
  if (!t || (t.role !== 's' && t.role !== 'p')) throw new Error('انتهت الجلسة، ادخل مرة أخرى.');
  const f = findStu_(t.st); if (!f) throw new Error('الحساب غير متاح.'); const myc = [f.c.id].concat(extOf_(t.st)), all = coll_('et');
  const vis = function (T) { return T && T.st === 'pub' && T.cls.some(function (c) { return myc.indexOf(c) >= 0; }); };
  if (a.list) { const out = []; Object.keys(all).forEach(function (id) { const T = all[id]; if (!vis(T)) return; const my = (get_('eta/' + id) || {})[t.st] || null, rel = etRel_(T, my);
      out.push({ id: id, title: T.title, subj: T.subj, kind: T.kind, max: T.max, from: T.from, to: T.to, dur: T.dur, nq: T.q.length, st: etState_(T), code: !!T.code, done: !!(my && my.at), started: !!(my && my.s), sc: rel && my && my.at ? my.sc : null, rel: rel, by: T.byN, ap: T.kind === 'final' ? ['t', 'c', 'g', 'p'].filter(function (k) { return (T.ap || {})[k]; }).length : null }); });
    out.sort(function (p, q) { return p.from < q.from ? 1 : -1; }); return { list: out, now: etNow_(), ms: Date.now() }; }
  const id = a.start || a.sub || a.rev, T = get_('et/' + id); if (!vis(T)) throw new Error('الاختبار غير متاح.');
  if (a.rev) { const my = (get_('eta/' + id) || {})[t.st] || null; if (!etRel_(T, my)) throw new Error('لم تظهر النتيجة بعد.'); return { title: T.title, subj: T.subj, max: T.max, sc: my && my.at ? my.sc : null, q: T.q.map(function (q, i) { return { t: q.t, x: q.x, o: q.o || null, a: q.a, tol: q.tol || 0, pts: q.pts, me: my && my.a ? my.a[i] : null, ok: my && my.per ? my.per[i] : 0 }; }) }; }
  if (t.role !== 's') throw new Error('الاختبار يؤديه الطالب من حسابه.');
  return lock_(function () { const A = get_('eta/' + id) || {}, my = A[t.st] || {}, st = etState_(T);
    if (a.start) { if (st !== 'open') throw new Error(st === 'soon' ? 'لم يبدأ وقت الاختبار بعد.' : 'انتهى وقت الاختبار.'); if (my.at) throw new Error('سبق أن سلّمت هذا الاختبار.');
      if (T.code && String(a.code || '') !== T.code) throw new Error('رمز الدخول غير صحيح — يعلنه المعلم داخل الفصل.');
      if (!my.s) { my.s = Date.now(); A[t.st] = my; put_('eta/' + id, A); }
      const wl = Date.parse(T.to + ':59Z') - Date.parse(etNow_() + ':00Z'), left = Math.max(0, Math.min(my.s + T.dur * 60000 - Date.now(), wl));
      return { q: etPub_(T, t.st + id), left: Math.round(left / 1000), to: T.to, title: T.title, subj: T.subj, max: T.max }; }
    if (a.sub) { if (my.at) throw new Error('سبق أن سلّمت هذا الاختبار.'); if (!my.s) throw new Error('ابدأ الاختبار أولًا.');
      const ans = T.q.map(function (q, i) { const v = (a.ans || {})[i]; return v == null ? '' : String(v).slice(0, 40); }), G = etGrade_(T, ans);
      my.a = ans; my.at = Date.now(); my.sc = G.sc; my.per = G.per; my.vis = Math.min(99, Number(a.vis) || 0); my.late = Date.now() > my.s + T.dur * 60000 + 90000 ? 1 : 0; A[t.st] = my; put_('eta/' + id, A);
      const rel = etRel_(T, my); return { ok: true, rel: rel, sc: rel ? G.sc : null, max: T.max }; }
  });
}

function lineCfg_() { /* إعداد الطابور: المشرف الأستاذ عبدالوهاب العوسي، والمستثنون حسب توجيه المدير */
  const C = get_('line/cfg'); if (C && C.init) return C; const SS = coll_('staff'); if (!Object.keys(SS).length) return { sup: [], ex: [] };
  const W = function (n) { return nA_(n).split(' ').filter(function (w) { return w && w !== 'بن'; }); }, has = function (w, t) { return w.some(function (x) { return x.indexOf(t) >= 0; }); };
  const EX = [function (w) { return w[0] === nA_('زيد') && has(w, nA_('رشيد')); }, function (w) { return w[0] === nA_('رائد') && has(w, nA_('جعفري')); }, function (w) { return w[0] === nA_('حسين') && has(w, nA_('باشا')); }, function (w) { return w[0] === nA_('زهير'); }, function (w) { return (w[0] === nA_('ابراهيم')) && has(w, nA_('درهمي')); }, function (w) { return w[0] === nA_('علي') && has(w, nA_('عمري')); }, function (w) { return w[0] === nA_('عبدالله') && has(w, nA_('بلوشي')); }];
  const N = { sup: [], ex: [], init: true }; Object.keys(SS).forEach(function (k) { const w = W(SS[k].name || ''); if (!w.length) return; if (w[0] === nA_('عبدالوهاب') && has(w, nA_('عوسي'))) N.sup.push(k); if (EX.some(function (f) { return f(w); })) N.ex.push(k); });
  put_('line/cfg', N); return N; }
function mig206_() { /* إصلاح لمرة واحدة: 207 في الجدول = 205 في الكشوف، و206 شعبة نايف حسام الدين الملحق من 201 */
  if (get_('mig/m206')) return 'done:' + JSON.stringify(get_('mig/m206')); return lock_(function () { if (get_('mig/m206')) return; const cs = classes_(), C = ttCodes_(), out = { at: Date.now() }; if (!Object.keys(C).length || !Object.keys(cs).length) return 'nodata';
    if (C['207'] && !cs['207'] && cs['205']) { const M = get_('ttmap/cfg') || {}; if (!M['207']) { M['207'] = '205'; put_('ttmap/cfg', M); out.map = '207>205'; } }
    let nay = null; Object.keys(cs).forEach(function (k) { (cs[k].list || []).forEach(function (s) { if (!nay && /نايف حسام/.test(nA_(s.n))) nay = { i: s.i, c: k }; }); });
    if (nay && C['206'] && nay.c !== '206') { const c6 = cs['206'] || { id: '206', g: 2, n: 6, name: clsName_(2, 6), list: [] }; c6.ext = c6.ext || []; if (c6.ext.indexOf(nay.i) < 0) c6.ext.push(nay.i); put_('cls/206', c6); out.ext = nay.i + '@' + nay.c; }
    put_('mig/m206', out); return JSON.stringify(out) + ' C207=' + !!C['207'] + ' c205=' + !!cs['205'] + ' c207=' + !!cs['207'] + ' C206=' + !!C['206']; }); }
function ttCodes_() { const T = ttRaw_(), o = {}; Object.keys(T.t || {}).forEach(function (k) { (T.t[k].w || []).forEach(function (d) { (d || []).forEach(function (c) { if (c) o[String(c)] = (o[String(c)] || 0) + 1; }); }); }); return o; }
function slotsOf_(sid, dw) { /* حصص المعلم في يوم: [{p, cls}] */
  const tt = tt_(), o = []; if (dw > 4) return o;
  Object.keys(tt.t || {}).forEach(function (k) { const x = tt.t[k]; if (x.sid !== sid) return; (x.w[dw] || []).forEach(function (c, p) { if (c) o.push({ p: p + 1, cls: String(c) }); }); });
  return o;
}
function clsOfTeacher_(sid) { const tt = tt_(), o = {}; Object.keys(tt.t || {}).forEach(function (k) { const x = tt.t[k]; if (x.sid === sid) x.w.forEach(function (d) { d.forEach(function (c) { if (c) o[c] = 1; }); }); }); return Object.keys(o); }
function teacherAt_(cls, dw, p) { const tt = tt_(); for (const k in tt.t || {}) { const x = tt.t[k]; if (String((x.w[dw] || [])[p - 1] || '') === String(cls)) return { key: k, sid: x.sid || '', name: x.name, subj: x.subj || '' }; } return null; }

/* ---------- مستندات اليوم ---------- */
function att_(d) { return get_('att/' + d) || { c: {} }; }
function ev_(d) { const e = get_('ev/' + d) || {}; ['late', 'perm', 'tabs', 'fp', 'duty'].forEach(function (k) { e[k] = e[k] || {}; }); e.call = e.call || []; e.log = e.log || []; return e; }
function evOut_(e) { const o = Object.assign({}, e); delete o.log; return o; }
let HOLD_ = false;
function log_(e, ty, msg, aud, x) { const o = Object.assign({ id: Utilities.getUuid().slice(0, 8), t: Date.now(), ty: ty, msg: msg, aud: aud }, x || {}); if (HOLD_ && aud.some(function (k) { return /^p:|^parents$/.test(k); })) o.rel = nextOpen_(hcfg_()); e.log.push(o); if (e.log.length > 400) e.log = e.log.slice(-400); }
function sname_(sid) { const s = get_('staff/' + sid); return s ? s.name : ''; }
function shortN_(n) { const p = String(n || '').split(' ').filter(function (w) { return w && w !== 'بن' && w !== '-'; }); return p.length > 2 ? p[0] + ' ' + p[p.length - 1] : p.join(' '); }

/* ---------- الجمهور والتنبيهات ---------- */
function audOf_(t, adm) {
  if (adm) return null; /* الكل */
  if (!t) return [];
  if (t.role === 's') return ['stu:' + t.st, 's:' + t.st, 'students'];
  if (t.role === 'p') { const o = ['stu:' + t.st, 'p:' + t.st, 'parents']; try { famOf_(t.st).forEach(function (m) { if (m.i !== t.st) o.push('p:' + m.i); }); } catch (e) {} return o; }
  const a = ['all', 'sid:' + t.sid].concat(capsOf_(t, false)); if (isRole_(t, 'counselor')) a.push('counselor');
  clsOfTeacher_(t.sid).forEach(function (c) { a.push('cls:' + c); });
  return a;
}
function feed_(d, aud) {
  const e = ev_(d);
  const now = vNow_();
  return e.log.filter(function (x) { return (!x.rel || x.rel <= now) && (!aud || x.aud.some(function (k) { return aud.indexOf(k) >= 0; })); }).map(function (x) { const o = { id: x.id, t: x.t, ty: x.ty, msg: x.msg, d: d }; if (x.call) { o.call = 1; o.live = x.live; } return o; });
}

/* ---------- ملخص الطالب ---------- */
function waGet_() { const c = get_('wa/cfg') || {}; let tok = ''; try { if (typeof PropertiesService !== 'undefined') tok = PropertiesService.getScriptProperties().getProperty('WA_TOKEN') || ''; else tok = (get_('secrets/wa') || {}).t || ''; } catch (e) {} return { pid: c.pid, tpl: c.tpl, lang: c.lang, token: tok }; }
function waPut_(c, tok) { put_('wa/cfg', c); if (tok === null) return; try { if (typeof PropertiesService !== 'undefined') { const P = PropertiesService.getScriptProperties(); if (tok) P.setProperty('WA_TOKEN', tok); else P.deleteProperty('WA_TOKEN'); } else put_('secrets/wa', { t: tok }); } catch (e) {} }
/* ---------- ساعات الدوام ---------- */
const LOCK_ACT = ['dAtt', 'dLate', 'dPerm', 'dLeft', 'dCall', 'dTAbs', 'dSub', 'dDutyMark', 'dAbsDel', 'dNotify', 'dWaSend', 'dRegProc'];
function hcfg_() { const c = get_('hours/cfg') || {}; return { on: !!c.on, open: c.open || '06:00', close: c.close || '13:30', days: Array.isArray(c.days) ? c.days : [0, 1, 2, 3, 4], off: Array.isArray(c.off) ? c.off : [] }; }
function dowOf_(ds) { return new Date(ds + 'T12:00:00Z').getUTCDay(); }
function schoolDay_(c, ds) { return c.days.indexOf(dowOf_(ds)) >= 0 && c.off.indexOf(ds) < 0; }
function hoursNow_(c) { if (!c.on) return true; const n = vNow_(), d = n.slice(0, 10), hm = n.slice(11); return schoolDay_(c, d) && hm >= c.open && hm < c.close; }
function nextOpen_(c) { const n = vNow_(); let d = n.slice(0, 10); const hm = n.slice(11); if (schoolDay_(c, d) && hm < c.open) return d + 'T' + c.open;
  for (let i = 1; i <= 30; i++) { const x = Utilities.formatDate(new Date(new Date(d + 'T12:00:00Z').getTime() + i * 864e5), 'UTC', 'yyyy-MM-dd'); if (schoolDay_(c, x)) return x + 'T' + c.open; } return d + 'T' + c.open; }
function hoursInfo_(c) { return { on: c.on, open: c.open, close: c.close, days: c.days, off: c.off, now: hoursNow_(c), next: c.on && !hoursNow_(c) ? nextOpen_(c) : '' }; }
/* ---------- نمط الدوام: حضوري (الأصل) / عن بعد / تعليق ---------- */
const MODE_N = { in: 'حضوري', remote: 'عن بعد', off: 'تعليق الدراسة' };
function modes_() { return (get_('mode/cfg') || {}).list || []; }
function modeOf_(d, who, g) { let m = 'in'; modes_().forEach(function (x) { if (d >= x.from && d <= x.to && (x.who === 'all' || x.who === who) && (who === 't' || !x.g || !x.g.length || x.g.indexOf(Number(g)) >= 0)) m = x.m; }); return m; }
function modeToday_(d) { return { t: modeOf_(d, 't'), s: { 1: modeOf_(d, 's', 1), 2: modeOf_(d, 's', 2), 3: modeOf_(d, 's', 3) } }; }
function gOfCls_(c) { return Math.floor(Number(c) / 100) || 1; }
/* ---------- الإبلاغ المسبق بالغياب ---------- */
const PRE_R = ['مرض', 'موعد طبي', 'ظرف عائلي', 'سفر', 'أخرى'];
function preDates_() { const c = hcfg_(), o = [], d0 = today_(); for (let i = 0; i < 21 && o.length < 7; i++) { const x = Utilities.formatDate(new Date(new Date(d0 + 'T12:00:00Z').getTime() + i * 864e5), 'UTC', 'yyyy-MM-dd'); if (schoolDay_(c, x)) o.push(x); } return o; }
function stuPre_(t, a) { if (!t || t.role !== 'p') throw new Error('الإبلاغ المسبق من حساب ولي الأمر.'); const f = findStu_(t.st); if (!f) throw new Error('الطالب غير موجود.');
  const allowed = preDates_();
  if (a.add) { const d = String(a.date || ''); if (allowed.indexOf(d) < 0) throw new Error('اختر يومًا دراسيًا قادمًا.'); const r = PRE_R.indexOf(a.r) >= 0 ? a.r : 'أخرى';
    return lock_(function () { const P = get_('pre/' + d) || {}; if (P[t.st] && P[t.st].st !== 'p') throw new Error('سبق البتّ في إبلاغ هذا اليوم.'); P[t.st] = { r: r, n: String(a.n || '').slice(0, 300), at: nowHM_(), st: 'p' }; put_('pre/' + d, P);
      const e = ev_(today_()); log_(e, 'pre', '📩 إبلاغ مسبق بالغياب: ' + f.s.n + ' — ' + f.c.name + ' — ' + d + ' (' + r + ')', ['admin', 'exc', 'deputy_students'], { stu: t.st }); put_('ev/' + today_(), e); return { ok: true }; }); }
  if (a.del) { const d = String(a.del); return lock_(function () { const P = get_('pre/' + d) || {}; if (P[t.st] && P[t.st].st === 'p') { delete P[t.st]; put_('pre/' + d, P); } return { ok: true }; }); }
  const list = []; const d0 = today_(); for (let i = -7; i <= 21; i++) { const x = Utilities.formatDate(new Date(new Date(d0 + 'T12:00:00Z').getTime() + i * 864e5), 'UTC', 'yyyy-MM-dd'), P = get_('pre/' + x); if (P && P[t.st]) list.push(Object.assign({ d: x }, P[t.st])); }
  return { dates: allowed, reasons: PRE_R, list: list }; }
/* ---------- صوتك يصل: تقييم سري ---------- */
const VQ_DEF = { st: ['يشرح الدرس بوضوح ويتأكد من فهمنا', 'يحترمنا ويعاملنا بعدل', 'يستخدم أساليب وأنشطة متنوعة تشوّقنا للتعلم', 'يقدّم لنا ملاحظات تساعدنا على التحسن', 'يلتزم بوقت الحصة وتنظيمها'],
  sa: ['يتعامل معنا باحترام وعدل', 'يستمع لملاحظاتنا ومشكلاتنا', 'يسهم في جعل المدرسة بيئة آمنة ومحفزة'],
  ta: ['يتعامل مع المنسوبين باحترام وعدل', 'يتواصل بوضوح ويستجيب للاحتياجات في وقتها', 'يدعم المعلمين ويقدّر جهودهم', 'يتخذ قرارات عادلة ومناسبة', 'يسهم في تطوير بيئة العمل'] };
const V_MIN = 3, V_ADMR = ['principal', 'deputy_students', 'deputy_school', 'deputy', 'counselor', 'activity', 'admin'];
function vcfg_() { const c = get_('voice/cfg') || {}; c.q = c.q || VQ_DEF; c.tracks = c.tracks || { st: true, sa: true, ta: true }; c.hist = c.hist || []; return c; }
function vNow_() { const d = new Date(); return Utilities.formatDate(d, TZ, 'yyyy-MM-dd') + 'T' + Utilities.formatDate(d, TZ, 'HH:mm'); }
function vOpen_(c) { const n = vNow_(); return !!(c.rid && c.on && c.from && c.to && n >= c.from && n <= c.to); }
function vSalt_() { let x = get_('secrets/vsalt'); if (!x) { x = { s: rnd_(24, 'abcdefghijklmnopqrstuvwxyz0123456789') }; put_('secrets/vsalt', x); } return x.s; }
function vKey_(rid, who) { return 'vv/' + rid + '_' + hash_(rid + '|' + who + '|' + vSalt_()).slice(0, 20); }
function vAdmins_() { const S = coll_('staff'), o = []; Object.keys(S).forEach(function (id) { const v = S[id] || {}, r = (v.roles || []).filter(function (q) { return V_ADMR.indexOf(q) >= 0 || /^deputy/.test(q); }); if (r.length) o.push({ sid: id, n: v.name, job: v.job || '', role: r[0] }); }); return o; }
function vTeachersOf_(clsList) { const T = tt_().t || {}, S = coll_('staff'), o = {}; Object.keys(T).forEach(function (k) { const x = T[k]; if (!x.sid || !S[x.sid]) return; let hit = false;
    (x.w || []).forEach(function (day) { (day || []).forEach(function (c) { if (clsList.indexOf(String(c || '')) >= 0) hit = true; }); }); if (hit) o[x.sid] = { sid: x.sid, n: S[x.sid].name, subj: x.subj || subjOf_(S[x.sid].job) || '' }; }); return Object.keys(o).map(function (k) { return o[k]; }); }
function vSave_(c, who, g, a, allowed) { const sid = String(a.sid || ''), tr = allowed[sid]; if (!tr) throw new Error('لا يمكنك تقييم هذا الشخص.'); const Q = c.q[tr] || [];
  const r = (a.r || []).slice(0, Q.length).map(function (v) { return Math.max(0, Math.min(5, Math.round(Number(v) || 0))); }); if (r.length !== Q.length || r.some(function (v) { return !v; })) throw new Error('أجب عن جميع العبارات.');
  const k = vKey_(c.rid, who); return lock_(function () { const V = get_(k) || { g: g, a: {} }; V.a[sid] = { tr: tr, r: r, c: c.cm ? String(a.c || '').slice(0, 300) : '' }; V.at = today_(); put_(k, V); return { ok: true, done: Object.keys(V.a) }; }); }
function vDone_(c, who) { const V = c.rid ? get_(vKey_(c.rid, who)) : null; return V ? Object.keys(V.a) : []; }
function vResults_(rid, sids, c) { const pre = rid + '_', all = coll_('vv'), out = {};
  sids.forEach(function (sid) { out[sid] = { s: { n: 0, q: [], c: [] }, t: { n: 0, q: [], c: [] } }; });
  Object.keys(all).forEach(function (k) { if (k.indexOf(pre) !== 0) return; const V = all[k] || {}, g = V.g === 't' ? 't' : 's';
    sids.forEach(function (sid) { const x = (V.a || {})[sid]; if (!x) return; const R = out[sid][g]; R.n++; R.tr = x.tr; x.r.forEach(function (v, i) { R.q[i] = R.q[i] || [0, 0]; R.q[i][0] += v; R.q[i][1]++; }); if (x.c) R.c.push(x.c); }); });
  sids.forEach(function (sid) { ['s', 't'].forEach(function (g) { const R = out[sid][g]; if (R.n < V_MIN) { out[sid][g] = { n: R.n, hidden: true }; return; }
    R.qs = (c.q[R.tr] || []).map(function (q, i) { return { q: q, av: R.q[i] ? Math.round(R.q[i][0] / R.q[i][1] * 100) / 100 : 0 }; }); delete R.q; R.c.sort(function () { return Math.random() - .5; }); }); });
  return out; }
/* ---------- النظافة: العمال والمقيّم المتغير ---------- */
const CL_AR = { wc: 'دورات المياه', cls: 'الفصول الدراسية', cor: 'الممرات', off: 'المكاتب', inn: 'الساحة الداخلية', out: 'الساحة الخارجية', gym: 'الصالة الرياضية', fld: 'الملعب', chem: 'معمل الكيمياء', phy: 'معمل الفيزياء', bio: 'معمل الأحياء', lrc: 'مصادر التعلم', pc: 'معمل الحاسب' }, CL_LV = ['', 'ضعيف', 'مقبول', 'جيد', 'جيد جدًا', 'ممتاز'];
function cwOf_(id) { return ((get_('cleanw/main') || {}).list || []).filter(function (w) { return w.id === id; })[0] || null; }
function schoolDayIdx_(d) { const x = new Date(d + 'T12:00:00Z'); let n = 0; const base = Date.UTC(2025, 0, 5); for (let ms = base; ms <= x.getTime(); ms += 864e5) { const wd = new Date(ms).getUTCDay(); if (wd <= 4) n++; } return n; }
function cleanEvalToday_() { const P = (get_('cleanp/main') || {}).list || [], d = today_(), wd = new Date(d + 'T12:00:00Z').getUTCDay(); if (!P.length || wd > 4) return null; return P[schoolDayIdx_(d) % P.length]; }
function cleanEvalFor_(t) { const e = cleanEvalToday_(); return !!(e && t && t.st === e.st && t.role === e.who); }
function cleanSave_(a, who, sid, src) {
  const d = today_(), k = 'clean/' + d, it = {};
  Object.keys(CL_AR).forEach(function (z) { const x = (a.items || {})[z]; if (!x) return; const sc = Math.round(Number(x.s)); if (!(sc >= 1 && sc <= 5)) return;
    it[z] = { s: sc, n: String(x.n || '').slice(0, 300), ph: (Array.isArray(x.ph) ? x.ph : []).map(String).filter(function (f) { return /^f[0-9a-f]{14}$/.test(f); }).slice(0, 4) }; });
  if (!Object.keys(it).length) throw new Error('قيّم مرفقًا واحدًا على الأقل.');
  return lock_(function () { const C = get_(k) || { rounds: [] }, r = { id: 'c' + Date.now().toString(36), t: nowHM_(), rn: String(a.rn || '').slice(0, 30), fl: String(a.fl || '').slice(0, 30), by: who, sid: sid || '', src: src || '', items: it }; C.rounds.push(r); put_(k, C);
    const bad = Object.keys(it).filter(function (z) { return it[z].s <= 2; }); if (bad.length) { const e = ev_(d); log_(e, 'clean', '🧹 تنبيه نظافة (' + (r.fl ? r.fl + ' — ' : '') + (r.rn || r.t) + '): ' + bad.map(function (z) { return CL_AR[z] + ' — ' + CL_LV[it[z].s]; }).join('، '), ['admin', 'clean'], {}); put_('ev/' + d, e); }
    return { ok: true }; });
}
function workerItems_(w) {
  const o = [], base = new Date(today_() + 'T12:00:00');
  for (let i = 0; i < 7; i++) { const ds = Utilities.formatDate(new Date(base.getTime() - i * 864e5), TZ, 'yyyy-MM-dd'), C = get_('clean/' + ds); if (!C) continue;
    (C.rounds || []).forEach(function (r) { if (r.fl && r.fl !== w.fl && r.fl !== 'كل الأدوار') return;
      Object.keys(r.items).forEach(function (z) { const x = r.items[z]; if (x.s > 3 && !x.n) return; o.push({ id: ds + '|' + r.id + '|' + z, d: ds, t: r.t, rn: r.rn, fl: r.fl, a: CL_AR[z], z: z, s: x.s, lv: CL_LV[x.s], n: x.n, ph: x.ph || [], dn: (x.dn || {})[w.id] || '' }); }); }); }
  return o;
}
function workerMe_(t) { const w = cwOf_(t.wid); if (!w) throw new Error('انتهت الجلسة، ادخل مرة أخرى.'); return { role: 'w', name: w.n, fl: w.fl, school: cfg_().school || '', items: workerItems_(w) }; }
function workerDone_(t, a) { if (!t || t.role !== 'w') throw new Error('انتهت الجلسة، ادخل مرة أخرى.'); const w = cwOf_(t.wid); if (!w) throw new Error('الحساب غير متاح.');
  const p = String(a.id || '').split('|'); if (p.length !== 3) throw new Error('ملاحظة غير صالحة.'); const d = okDate_(p[0]);
  return lock_(function () { const C = get_('clean/' + d) || { rounds: [] }, r = (C.rounds || []).filter(function (x) { return x.id === p[1]; })[0]; if (!r || !r.items[p[2]]) throw new Error('الملاحظة غير موجودة.');
    r.items[p[2]].dn = r.items[p[2]].dn || {}; r.items[p[2]].dn[w.id] = nowHM_(); put_('clean/' + d, C);
    const e = ev_(today_()); log_(e, 'clean', '✅ العامل ' + w.n + ' (' + w.fl + '): تمت معالجة ملاحظة ' + CL_AR[p[2]], ['admin', 'clean'], {}); put_('ev/' + today_(), e);
    return { ok: true, items: workerItems_(w) }; }); }
function stuClean_(t, a) { if (!t || (t.role !== 's' && t.role !== 'p')) throw new Error('انتهت الجلسة، ادخل مرة أخرى.'); if (!cleanEvalFor_(t)) throw new Error('لست مقيّم النظافة اليوم.');
  const f = findStu_(t.st), nm = (t.role === 'p' ? 'ولي أمر الطالب ' : 'الطالب ') + (f ? f.s.n : '');
  if (a.save) return cleanSave_(a, nm, '', t.role);
  const W = (get_('cleanw/main') || {}).list || []; return { floors: W.map(function (w) { return w.fl; }).filter(function (x, i, A) { return x && A.indexOf(x) === i; }), done: ((get_('clean/' + today_()) || {}).rounds || []).some(function (r) { return r.src === t.role && r.by === nm; }) };
}
function stuVoice_(t, a) { if (!t || t.role !== 's') throw new Error('التقييم للطلاب من حساب الطالب.'); const c = vcfg_(); if (!vOpen_(c)) return { open: false };
  const f = findStu_(t.st); if (!f) throw new Error('الطالب غير موجود.'); const allowed = {}, list = [];
  if (c.tracks.st) vTeachersOf_([String(f.c.id)].concat(extOf_(f.s.i))).forEach(function (x) { allowed[x.sid] = 'st'; list.push({ sid: x.sid, n: x.n, sub: x.subj, k: 'st' }); });
  if (c.tracks.sa) vAdmins_().forEach(function (x) { if (allowed[x.sid]) return; allowed[x.sid] = 'sa'; list.push({ sid: x.sid, n: x.n, sub: x.job, k: 'sa' }); });
  const who = 'st:' + t.st; if (a.save) return vSave_(c, who, 's', a, allowed);
  return { open: true, name: c.name || 'صوتك يصل', to: c.to, q: { st: c.q.st, sa: c.q.sa }, cm: !!c.cm, list: list, done: vDone_(c, who) }; }
function visHostIds_(t, adm) { const o = []; if (t && t.sid) o.push(t.sid); if (adm) { const S = coll_('staff'); Object.keys(S).forEach(function (id) { if (((S[id] || {}).roles || []).indexOf('principal') >= 0) o.push(id); }); } return o; }
function myVis_(t, adm) { const H = visHostIds_(t, adm); if (!H.length) return []; return ((get_('vis/' + today_()) || {}).items || []).filter(function (x) { return H.indexOf(x.hs) >= 0 && !x.out; }).map(function (x) { return { id: x.id, n: x.n, r: x.r, rd: x.rd, t: x.t, met: x.met || '' }; }); }
function extOf_(stu) { const cs = classes_(), o = []; Object.keys(cs).forEach(function (k) { if ((cs[k].ext || []).indexOf(stu) >= 0) o.push(k); }); return o; }
function stuDay_(stu, cls, d) {
  const a = att_(d), e = ev_(d), per = {};
  [cls].concat(extOf_(stu)).forEach(function (cl, j) { const c = (a.c || {})[cl] || {}; Object.keys(c).forEach(function (p) { const v = (c[p].x || {})[stu]; if (!j) per[p] = v || 'P'; else if (v || !per[p]) per[p] = v || 'P'; }); });
  const calls = e.call.filter(function (x) { return x.stu === stu; });
  return { per: per, late: e.late[stu] || null, perm: e.perm[stu] || null, calls: calls };
}

function dApi_(action, a, t, adm) {
  const caps = capsOf_(t, adm), staff = adm || (t && t.role === 't');
  const mustStaff = function () { if (!staff) throw new Error('انتهت الجلسة، ادخل مرة أخرى.'); };
  const HC = hcfg_(), inH = hoursNow_(HC), ovr = adm || isDep_(t, adm); HOLD_ = HC.on && !inH && !ovr;
  const MT = modeToday_(today_());
  if (['dLate', 'dPerm', 'dLeft', 'dVisit'].indexOf(action) >= 0 && (a.add || a.stu) && MT.s[1] !== 'in' && MT.s[2] !== 'in' && MT.s[3] !== 'in') throw new Error('الدراسة اليوم ' + MODE_N[MT.s[1]] + ' — هذه الأداة متوقفة.');
  if (action === 'dAtt' && a.cls && modeOf_(okDate_(a.date || today_()), 's', gOfCls_(a.cls)) === 'off') throw new Error('الدراسة معلّقة لهذا الصف — لا يُسجَّل حضور.');
  if (['dTAbs', 'dSub', 'dDutyMark'].indexOf(action) >= 0 && MT.t === 'off') throw new Error('الدوام معلّق للمنسوبين اليوم.');
  if (HC.on && !inH && !ovr && LOCK_ACT.indexOf(action) >= 0) throw new Error('⏰ خارج وقت الدوام — الاطلاع متاح، ويُفتح التسجيل والإرسال تلقائيًا ' + nextOpen_(HC).replace('T', ' الساعة '));
  switch (action) {
    case 'dMode': {
      if (a.add || a.del) { if (!ovr) throw new Error('تغيير نمط الدوام للمدير والوكلاء.'); return lock_(function () { const C = get_('mode/cfg') || { list: [] };
          if (a.del) C.list = C.list.filter(function (x) { return x.id !== a.del; });
          else { const x = a.add, okD = function (v) { return /^\d{4}-\d\d-\d\d$/.test(v || ''); }; if (!okD(x.from) || !okD(x.to) || x.from > x.to) throw new Error('حدّد فترة صحيحة.'); if (!MODE_N[x.m] || x.m === 'in' && false) throw new Error('نمط غير صالح.');
            const who = ['all', 's', 't'].indexOf(x.who) >= 0 ? x.who : 'all', g = (x.g || []).map(Number).filter(function (n) { return n >= 1 && n <= 3; });
            const it = { id: 'm' + Date.now().toString(36), from: x.from, to: x.to, m: x.m, who: who, g: who === 't' ? [] : g, note: String(x.note || '').slice(0, 200), link: /^https?:\/\//.test(x.link || '') ? String(x.link).slice(0, 300) : '', by: adm ? 'مدير المدرسة' : sname_(t.sid), at: today_() };
            C.list.push(it);
            const per = it.from === it.to ? it.from : 'من ' + it.from + ' إلى ' + it.to, gs = it.g.length && it.g.length < 3 ? ' (' + it.g.map(function (n) { return ['', 'أول', 'ثاني', 'ثالث'][n] + ' ثانوي'; }).join('، ') + ')' : '';
            const msg = (it.m === 'remote' ? '🖥️ الدراسة عن بعد' : it.m === 'off' ? '⛔ تعليق الدراسة' : '🏫 العودة للدوام الحضوري') + ' — ' + per + gs + (it.note ? ' — ' + it.note : '');
            const aud = who === 't' ? ['all'] : who === 's' ? ['parents', 'students'] : ['all', 'parents', 'students'], e = ev_(today_()); const h = HOLD_; HOLD_ = false; log_(e, 'mode', msg, aud, {}); HOLD_ = h; put_('ev/' + today_(), e); }
          put_('mode/cfg', C); return { ok: true, list: C.list, today: modeToday_(today_()) }; }); }
      return { list: modes_(), today: modeToday_(today_()), can: !!ovr };
    }
    case 'dBudget': { /* الميزانية التشغيلية */
      const canB = adm || caps.indexOf('budget') >= 0 || isRole_(t, 'principal'); if (!canB) throw new Error('الميزانية التشغيلية للمدير ومن يملك صلاحيتها.');
      const yk = 'budget/' + String(a.y || cfg_().year || '1448').replace(/\D/g, '').slice(0, 4), who = adm ? 'مدير المدرسة' : sname_(t.sid), fid = function (f) { return /^f[0-9a-f]{14}$/.test(f || '') ? f : ''; };
      if (a.inv || a.del || a.alloc || a.form || a.fdel) return lock_(function () { const B = get_(yk) || { alloc: {}, inv: [], forms: [] };
          if (a.alloc) { B.total = Math.max(0, Number(a.alloc.total) || 0); B.alloc = {}; Object.keys(a.alloc.cats || {}).slice(0, 20).forEach(function (k) { B.alloc[String(k).slice(0, 40)] = Math.max(0, Number(a.alloc.cats[k]) || 0); }); }
          if (a.inv) { const x = a.inv, amt = Math.round((Number(x.amt) || 0) * 100) / 100, vat = Math.round((Number(x.vat) || 0) * 100) / 100; if (!(amt > 0)) throw new Error('أدخل مبلغ الفاتورة.'); if (!/^\d{4}-\d\d-\d\d$/.test(x.d || '')) throw new Error('أدخل تاريخ الفاتورة.');
            const o = { id: x.id || ('i' + Date.now().toString(36)), d: x.d, no: String(x.no || '').slice(0, 40), ven: String(x.ven || '').slice(0, 80), desc: String(x.desc || '').slice(0, 200), cat: String(x.cat || 'أخرى').slice(0, 40), amt: amt, vat: vat, pay: String(x.pay || '').slice(0, 30), f: (x.f || []).map(fid).filter(Boolean).slice(0, 5), by: who, at: today_() };
            const i = B.inv.findIndex(function (y) { return y.id === o.id; }); if (i >= 0) B.inv[i] = o; else B.inv.push(o); }
          if (a.del) B.inv = B.inv.filter(function (y) { return y.id !== a.del; });
          if (a.form) { const f = fid(a.form.f); if (!f) throw new Error('ارفع ملف الاستمارة.'); B.forms.push({ id: 'm' + Date.now().toString(36), t: String(a.form.t || 'استمارة').slice(0, 80), f: f, fn: String(a.form.fn || '').slice(0, 80), by: who, at: today_() }); }
          if (a.fdel) B.forms = B.forms.filter(function (y) { return y.id !== a.fdel; });
          put_(yk, B); return { ok: true, b: B }; });
      return { b: get_(yk) || { alloc: {}, inv: [], forms: [] }, y: yk.slice(7) };
    }
    case 'dRec': { /* سجلات متابعة المعلمين (نور) + تكليف إعداد أسئلة الاختبار */
      const isPr = adm || isRole_(t, 'principal'), me = t && t.sid ? t.sid : '', dep = isDep_(t, adm), view = isPr || dep || caps.indexOf('rec') >= 0;
      const M = get_('rec/map') || { items: [] }, mine = M.items.filter(function (x) { return me && x.sid === me; });
      const S_ = function (v, n) { return String(v == null ? '' : v).slice(0, n || 200); };
      const can = function (it) { return isPr || (me && it.sid === me); };
      if (a.imp) { if (!isPr) throw new Error('الاستيراد لمدير المدرسة.'); return lock_(function () { const X = a.imp; if (!X || X.kind !== 'madar-records' || !Array.isArray(X.items)) throw new Error('الملف ليس ملف سجلات المتابعة.');
          const cs = classes_(), old = {}; M.items.forEach(function (x) { old[x.cls + '|' + x.subj] = x; });
          const items = X.items.slice(0, 400).map(function (x) { const cls = S_(x.cls, 6), subj = S_(x.subj, 60), o = old[cls + '|' + subj]; return { id: o ? o.id : 'r' + hash_(cls + '|' + subj).slice(0, 10), cls: cls, subj: subj, tn: S_(x.t, 80), sid: S_((a.map || {})[x.t] || (o && o.sid) || '', 20), tpl: ['A', 'B', 'C', 'D'].indexOf(x.tpl) >= 0 ? x.tpl : 'B' }; }).filter(function (x) { return cs[x.cls]; });
          put_('rec/map', { items: items, year: S_(X.year, 10), term: S_(X.term, 40), at: Date.now() }); return { ok: true, n: items.length, skip: X.items.length - items.length }; }); }
      if (a.link) { if (!isPr) throw new Error('لمدير المدرسة.'); return lock_(function () { const N = get_('rec/map'); N.items.forEach(function (x) { if (a.link[x.tn] !== undefined) x.sid = S_(a.link[x.tn], 20); if (a.tpl && a.tpl[x.id]) x.tpl = ['A', 'B', 'C', 'D'].indexOf(a.tpl[x.id]) >= 0 ? a.tpl[x.id] : x.tpl; }); put_('rec/map', N); return { ok: true }; }); }
      if (a.get) { const it = M.items.filter(function (x) { return x.id === a.get; })[0]; if (!it) throw new Error('السجل غير موجود.'); if (!can(it) && !view) throw new Error('هذا السجل لمعلم المادة.'); return { it: it, d: get_('rec/' + it.id) || {}, ed: can(it), tname: it.sid ? sname_(it.sid) : it.tn }; }
      if (a.save) { const it = M.items.filter(function (x) { return x.id === a.save.id; })[0]; if (!it || !can(it)) throw new Error('الحفظ لمعلم المادة.');
        const P = a.save.part; if (['p1', 'p2', 'fin', 'hw', 'pr'].indexOf(P) < 0) throw new Error('جزء غير صالح.');
        return lock_(function () { const D0 = get_('rec/' + it.id) || {}, v = a.save.v, num = function (x, mx) { if (x === '' || x == null) return ''; const n = Number(x); return isNaN(n) ? '' : Math.max(0, Math.min(mx, Math.round(n * 4) / 4)); };
          if (P === 'hw' || P === 'pr') D0[P] = (Array.isArray(v) ? v : []).slice(0, 40).map(function (r) { return { d: S_(r.d, 20), t: S_(r.t, 160), k: S_(r.k, 40), s: S_(r.s, 40) }; });
          else if (P === 'fin') { const o = {}; Object.keys(v || {}).forEach(function (s) { o[S_(s, 20)] = num(v[s], 100); }); D0.fin = o; }
          else { const o = {}; Object.keys(v || {}).forEach(function (s) { const r = v[s] || {}, q = {}; ['w', 'r', 'm', 'a'].forEach(function (k) { q[k] = (Array.isArray(r[k]) ? r[k] : []).slice(0, 10).map(function (x) { return num(x, 10); }); }); ['prac', 'wri', 'oral'].forEach(function (k) { q[k] = num(r[k], 60); }); o[S_(s, 20)] = q; }); D0[P] = o; }
          D0.at = Date.now(); put_('rec/' + it.id, D0); return { ok: true }; }); }
      if (a.exl) { if (!isPr) throw new Error('لمدير المدرسة.'); return lock_(function () { const O = get_('rec/exl') || {}, dd = /^\d{4}-\d{2}-\d{2}$/; const E = { due: S_(a.exl.due, 60), to: S_(a.exl.to, 60), num: S_(a.exl.num, 30), date: S_(a.exl.date, 30), show: dd.test(a.exl.show || '') ? a.exl.show : '', dueD: dd.test(a.exl.dueD || '') ? a.exl.dueD : '', iss: a.exl.iss ? (O.iss || Date.now()) : 0, sent: a.exl.iss && O.iss && O.show === a.exl.show ? O.sent : 0, rem: O.dueD === a.exl.dueD ? (O.rem || {}) : {} }; put_('rec/exl', E); exlTick_();
          return { ok: true }; }); }
      if (a.exr) { if (!isPr && !dep) throw new Error('كشف استلام الأسئلة لوكيل شؤون المعلمين ومدير المدرسة.'); const k = S_(a.exr.k, 120), f = a.exr.f; if (['r1', 'r2', 't'].indexOf(f) < 0) throw new Error('حقل غير صالح.');
        return lock_(function () { const R = get_('rec/exr') || {}; R[k] = R[k] || {}; if (a.exr.v) R[k][f] = { at: Date.now(), by: adm ? 'مدير المدرسة' : sname_(me) }; else delete R[k][f]; put_('rec/exr', R); return { ok: true }; }); }
      if (a.cfg) { if (!isPr) throw new Error('لمدير المدرسة.'); return lock_(function () { put_('rec/cfg', { hide: !!a.cfg.hide }); return { ok: true }; }); }
      if (a.exack) { if (!mine.length) throw new Error('لا يوجد تكليف لك.'); return lock_(function () { const K = get_('rec/exack') || {}; K[me] = Date.now(); put_('rec/exack', K); return { ok: true }; }); }
      if (!view && !mine.length) throw new Error('سجلات المتابعة لمعلمي المواد ومدير المدرسة.');
      const out = { items: view ? M.items : mine, mine: mine.map(function (x) { return x.id; }), isPr: !!isPr, view: !!view, year: M.year || '', term: M.term || '', exl: (function () { const X = get_('rec/exl'); return X && (view || (X.iss && (!X.show || X.show <= today_()))) ? X : null; })(), exack: get_('rec/exack') || {}, exr: (view ? get_('rec/exr') : null) || {}, dep: !!dep, cfg: get_('rec/cfg') || {}, today: today_(), none: !M.items.length };
      if (view) { const SS = coll_('staff'); out.names = {}; M.items.forEach(function (x) { if (x.sid && SS[x.sid]) out.names[x.sid] = SS[x.sid].name; }); out.prog = {}; M.items.forEach(function (x) { const d = get_('rec/' + x.id) || {}; out.prog[x.id] = { p1: Object.keys(d.p1 || {}).length, p2: Object.keys(d.p2 || {}).length, hw: (d.hw || []).length, at: d.at || 0 }; }); }
      if (isPr) { const SS2 = coll_('staff'); out.staff = Object.keys(SS2).filter(function (k) { return SS2[k].name; }).map(function (k) { return { sid: k, n: SS2[k].name }; }); }
      return out;
    }
    case 'dLine': { /* متابعة الطابور الصباحي */
      const C = lineCfg_(), me = t && t.sid ? t.sid : '', isPr = adm || isRole_(t, 'principal'), sup = !!me && C.sup.indexOf(me) >= 0, dep = isDep_(t, adm);
      if (!isPr && !sup && !dep && caps.indexOf('line') < 0) throw new Error('متابعة الطابور لمشرف الطابور ومدير المدرسة والوكلاء.');
      const canEd = isPr || sup, SS = coll_('staff'), ok = function (d) { return /^\d{4}-\d{2}-\d{2}$/.test(d || '') && d <= today_(); };
      const list = function () { return Object.keys(SS).filter(function (k) { return SS[k].name && C.ex.indexOf(k) < 0; }).map(function (k) { return { sid: k, n: SS[k].name }; }).sort(function (a, b) { return a.n.localeCompare(b.n, 'ar'); }); };
      if (a.cfg) { if (!isPr) throw new Error('الإعدادات لمدير المدرسة.'); return lock_(function () { const N = { sup: (a.cfg.sup || []).filter(function (k) { return SS[k]; }).slice(0, 3), ex: (a.cfg.ex || []).filter(function (k) { return SS[k]; }), init: true }; put_('line/cfg', N); return { ok: true }; }); }
      if (a.save) { if (!canEd) throw new Error('التسجيل لمشرف الطابور.'); const d = a.save.date; if (!ok(d)) throw new Error('تاريخ غير صالح.');
        return lock_(function () { const L = list(), ids = L.map(function (x) { return x.sid; }), R = get_('line/' + d) || { s: {}, n: {} }, s = {}, n = {};
          Object.keys(a.save.s || {}).forEach(function (k) { const v = a.save.s[k]; if (ids.indexOf(k) >= 0 && ['p', 'a', 'e'].indexOf(v) >= 0) s[k] = v; });
          Object.keys(a.save.n || {}).forEach(function (k) { if (s[k] && a.save.n[k]) n[k] = String(a.save.n[k]).slice(0, 200); });
          const first = !R.at; R.s = s; R.n = n; R.by = adm ? 'مدير المدرسة' : sname_(me); R.at = Date.now(); put_('line/' + d, R);
          const cnt = { p: 0, a: 0, e: 0 }; Object.keys(s).forEach(function (k) { cnt[s[k]]++; });
          if (first && d === today_()) { const e = ev_(d); log_(e, 'line', '🌅 الطابور الصباحي: حضر ' + cnt.p + ' · لم يحضر ' + cnt.a + ' · مستأذن ' + cnt.e + ' — ' + R.by, ['admin'], {}); put_('ev/' + d, e); }
          return { ok: true, cnt: cnt }; }); }
      if (a.rep) { const f = a.rep.from, to = a.rep.to; if (!ok(f) || !ok(to) || f > to) throw new Error('فترة غير صالحة.'); const L = list(), agg = {}, days = [];
        L.forEach(function (x) { agg[x.sid] = { n: x.n, p: 0, a: 0, e: 0, ad: [] }; });
        let dt = new Date(f + 'T12:00:00'); const end = new Date(to + 'T12:00:00'); let g = 0;
        while (dt <= end && g++ < 200) { const ds = Utilities.formatDate(dt, TZ, 'yyyy-MM-dd'), R = get_('line/' + ds); if (R && R.s) { days.push(ds); Object.keys(R.s).forEach(function (k) { if (agg[k]) { agg[k][R.s[k]]++; if (R.s[k] !== 'p') agg[k].ad.push(ds + (R.s[k] === 'e' ? 'ع' : '')); } }); } dt.setDate(dt.getDate() + 1); }
        return { days: days, rows: Object.keys(agg).map(function (k) { return Object.assign({ sid: k }, agg[k]); }) }; }
      const d = ok(a.date) ? a.date : today_(), out = { date: d, list: list(), rec: get_('line/' + d) || null, canEd: canEd, isPr: !!isPr, sup: C.sup.map(function (k) { return { sid: k, n: (SS[k] || {}).name || '' }; }) };
      if (isPr) { out.all = Object.keys(SS).filter(function (k) { return SS[k].name; }).map(function (k) { return { sid: k, n: SS[k].name }; }).sort(function (x, y) { return x.n.localeCompare(y.n, 'ar'); }); out.ex = C.ex; }
      return out;
    }
    case 'dOPlan': { /* تكاليف الخطة التشغيلية */
      const isPr = adm || isRole_(t, 'principal'), me = t && t.sid ? t.sid : '', who = adm ? 'مدير المدرسة' : sname_(me);
      const P = get_('oplan/main'), M = (P && P.map) || {}, mine = Object.keys(M).filter(function (k) { return me && M[k] === me; });
      if (!isPr && caps.indexOf('oplan') < 0 && !mine.length) throw new Error('الخطة التشغيلية لمدير المدرسة والمكلَّفين ببرامجها.');
      const S_ = function (v, n) { return String(v == null ? '' : v).slice(0, n || 300); }, now = Date.now();
      const LOG = function (n, kind, text) { const L = get_('oplan/log') || { l: [] }; L.l.unshift({ n: n || 0, at: now, kind: kind, text: S_(text, 400) }); L.l = L.l.slice(0, 400); put_('oplan/log', L); };
      const NOTE = function (msg, aud) { const e = ev_(today_()); log_(e, 'oplan', msg, aud, {}); put_('ev/' + today_(), e); };
      const prog = function (n) { return ((P && P.programs) || []).filter(function (p) { return p.n === Number(n); })[0]; };
      if (a.imp) { if (!isPr) throw new Error('استيراد الخطة لمدير المدرسة.'); return lock_(function () { const x = a.imp, O = get_('oplan/main') || {};
          if (!x || !Array.isArray(x.programs) || !x.programs.length || !x.people) throw new Error('الملف لا يحتوي بيانات الخطة (programs / people).');
          const K = ['name', 'd', 'sub', 'code', 'sg', 'og', 'kpi', 'base', 'target', 'src', 'owner', 'sup', 'type', 'cat', 'num', 'sem', 'from', 'to', 'place', 'req', 'cost', 'ev'];
          const pr = x.programs.slice(0, 200).map(function (p) { const o = { n: Number(p.n) || 0, act: !!p.act }; K.forEach(function (k) { o[k] = S_(p[k], 600); }); return o; }).filter(function (p) { return p.n && p.name && /^\d{4}\/\d{1,2}\/\d{1,2}$/.test(p.from) && /^\d{4}\/\d{1,2}\/\d{1,2}$/.test(p.to); });
          if (!pr.length) throw new Error('لم يُعثر على برامج صالحة في الملف.');
          const pe = {}; Object.keys(x.people).slice(0, 40).forEach(function (k) { const v = x.people[k] || {}; pe[S_(k, 20)] = { name: S_(v.name, 80), role: S_(v.role, 80) }; });
          const map = {}; Object.keys(pe).forEach(function (k) { const v = (a.map || {})[k] || (O.map || {})[k] || ''; if (/^[\w-]{1,20}$/.test(v)) map[k] = v; });
          const N = { school: S_(x.school, 80), year: S_(x.year, 30), people: pe, order: (x.order || Object.keys(pe)).map(String).filter(function (k) { return pe[k]; }), domains: x.domains || {}, sg: x.strategicGoals || x.sg || {}, programs: pr, map: map, iss: O.iss || null, tpl: O.tpl || null, at: now };
          Object.keys(N.domains).forEach(function (k) { N.domains[k] = S_(N.domains[k], 80); }); Object.keys(N.sg).forEach(function (k) { N.sg[k] = S_(N.sg[k], 160); });
          put_('oplan/main', N); LOG(0, 'imp', who + ' استورد الخطة التشغيلية (' + pr.length + ' برنامجًا)'); return { ok: true }; }); }
      if (a.tpl) { if (!isPr) throw new Error('لمدير المدرسة.'); return lock_(function () { const O = get_('oplan/main'); if (!O) throw new Error('استورد الخطة أولًا.'); const v = a.tpl.variables || {}, tp = a.tpl.template || {};
          O.tpl = { region: S_((tp.header || [])[2] || '', 120), principal: S_(v.principal, 80), duties: (tp.duties || []).slice(0, 12).map(function (s) { return S_(s, 400); }), third: S_(tp.third, 500), fourth: S_(tp.fourth, 400) }; put_('oplan/main', O); return { ok: true }; }); }
      const STL = function () { const SS = coll_('staff'); return Object.keys(SS).map(function (k) { return { sid: k, n: SS[k].name || '', r: SS[k].roles || [] }; }).filter(function (s) { return s.n; }); };
      if (!P) return { none: true, isPr: !!isPr, staff: isPr ? STL() : [] };
      if (a.map) { if (!isPr) throw new Error('لمدير المدرسة.'); return lock_(function () { const O = get_('oplan/main'); Object.keys(a.map).forEach(function (k) { if (!O.people[k]) return; const v = String(a.map[k] || ''); if (!v) delete O.map[k]; else if (/^[\w-]{1,20}$/.test(v)) O.map[k] = v; }); put_('oplan/main', O); return { ok: true }; }); }
      if (a.iss) { if (!isPr) throw new Error('إصدار القرارات لمدير المدرسة.'); return lock_(function () { const O = get_('oplan/main');
          if (a.iss.undo) { O.iss = null; put_('oplan/main', O); return { ok: true }; }
          O.iss = { at: now, num: S_(a.iss.num, 40), date: S_(a.iss.date, 20) }; put_('oplan/main', O); LOG(0, 'iss', 'أصدر مدير المدرسة قرارات التكليف واعتمدها');
          const aud = Object.keys(O.map).filter(function (k) { return k !== 'dir'; }).map(function (k) { return 'sid:' + O.map[k]; });
          if (aud.length) NOTE('📜 صدر قرار تكليفك بتنفيذ برامج الخطة التشغيلية — اطّلع عليه واضغط «استلمت التكليف»', aud); return { ok: true }; }); }
      if (a.ack) { const k = String(a.ack); if (mine.indexOf(k) < 0) throw new Error('هذا القرار ليس لك.'); if (!P.iss) throw new Error('لم يصدر القرار بعد.'); return lock_(function () { const A = get_('oplan/ack') || {}; if (!A[k]) { A[k] = { at: now, by: me }; put_('oplan/ack', A); LOG(0, 'ack', P.people[k].name + ' استلم قرار التكليف'); NOTE('📜 ' + P.people[k].name + ' استلم قرار تكليف الخطة التشغيلية', ['admin']); } return { ok: true }; }); }
      if (a.upd) { const x = a.upd, p = prog(x.n); if (!p) throw new Error('برنامج غير موجود.'); if (!isPr && mine.indexOf(p.owner) < 0) throw new Error('تحديث البرنامج للمكلَّف به ومدير المدرسة.');
        const ev = S_(x.evidence, 500).trim(); if (ev && !/^https:\/\//.test(ev)) throw new Error('رابط الشواهد يجب أن يبدأ بـ https://');
        if (['ns', 'ip', 'done', 'late', 'no'].indexOf(x.status) < 0) throw new Error('حالة غير صالحة.');
        return lock_(function () { const U = get_('oplan/upd') || {}, pg = Math.max(0, Math.min(100, Math.round(Number(x.progress) || 0)));
          U['p' + p.n] = { status: x.status, progress: pg, kpi: S_(x.kpi, 200), evidence: ev, files: (x.files || []).map(function (q) { return { f: /^f[0-9a-f]{14}$/.test(q.f || '') ? q.f : '', n: S_(q.n, 80) }; }).filter(function (q) { return q.f; }).slice(0, 10), impact: S_(x.impact, 2000), issues: S_(x.issues, 2000), recs: S_(x.recs, 2000), rev: now, by: who, person: isPr && mine.indexOf(p.owner) < 0 ? 'dir' : p.owner };
          put_('oplan/upd', U); const STT = { ns: 'لم يبدأ', ip: 'جارٍ التنفيذ', done: 'منفذ', late: 'متأخر', no: 'لم يُنفذ' };
          LOG(p.n, 'update', who + ': ' + STT[x.status] + ' بنسبة ' + pg + '%');
          if (!isPr) NOTE('🎯 تحديث على برنامج «' + p.name + '» من ' + who + ' بانتظار اعتمادكم (' + pg + '%)', ['admin']); return { ok: true }; }); }
      if (a.apr) { if (!isPr) throw new Error('الاعتماد لمدير المدرسة.'); const p = prog(a.apr.n); if (!p) throw new Error('برنامج غير موجود.');
        return lock_(function () { const U = (get_('oplan/upd') || {})['p' + p.n]; if (!U) throw new Error('لا يوجد تحديث للاعتماد.'); const st = a.apr.state === 'approved' ? 'approved' : 'returned', note = S_(a.apr.note, 1000);
          if (st === 'returned' && !note) throw new Error('اكتب سبب الإعادة.'); const A = get_('oplan/apr') || {}; A['p' + p.n] = { state: st, note: note, rev: U.rev, at: now }; put_('oplan/apr', A);
          LOG(p.n, st, st === 'approved' ? 'اعتمد مدير المدرسة التحديث' + (note ? ': ' + note : '') : 'أعاد مدير المدرسة التحديث: ' + note);
          const sid = P.map[p.owner]; if (sid && p.owner !== 'dir') NOTE((st === 'approved' ? '✅ اعتُمد تحديثك على برنامج «' : '↩️ أُعيد تحديثك على برنامج «') + p.name + '»' + (note ? ' — ' + note : ''), ['sid:' + sid]); return { ok: true }; }); }
      const out = { plan: P, upd: get_('oplan/upd') || {}, apr: get_('oplan/apr') || {}, ack: get_('oplan/ack') || {}, log: ((get_('oplan/log') || {}).l || []).slice(0, 120), mine: mine, isPr: !!isPr, now: now };
      if (isPr) out.staff = STL();
      const SS2 = coll_('staff'); out.names = {}; Object.keys(P.map || {}).forEach(function (k) { out.names[k] = (SS2[P.map[k]] || {}).name || ''; }); return out;
    }
    case 'dAPlan': { /* خطة النشاط */
      const isAct = adm || isRole_(t, 'activity'), isPr = adm || isRole_(t, 'principal'), me = t && t.sid ? t.sid : '';
      const P = get_('aplan/main') || { items: [], st: 'draft' }, tcls = function (sid) { const T = tt_().t || {}, o = {}; Object.keys(T).forEach(function (k) { if (T[k].sid !== sid) return; (T[k].w || []).forEach(function (d) { (d || []).forEach(function (c) { if (c) o[String(c)] = 1; }); }); }); return Object.keys(o).sort(); };
      const fid = function (f) { return /^f[0-9a-f]{14}$/.test(f || '') ? f : ''; }, who = adm ? 'مدير المدرسة' : sname_(t.sid);
      if (a.plan) { if (!isAct) throw new Error('رفع خطة النشاط لرائد النشاط.'); return lock_(function () { const X = get_('aplan/main') || { items: [] }, x = a.plan;
          if (x.items) X.items = x.items.slice(0, 80).map(function (it, i) { return { id: it.id || ('a' + Date.now().toString(36) + i), t: String(it.t || '').slice(0, 120), goal: String(it.goal || '').slice(0, 300), dom: String(it.dom || '').slice(0, 40), from: String(it.from || '').slice(0, 10), to: String(it.to || '').slice(0, 10), g: (it.g || []).map(Number).filter(function (n) { return n >= 1 && n <= 3; }), cls: (it.cls || []).map(String).slice(0, 40), all: !!it.all }; }).filter(function (it) { return it.t; });
          if ('file' in x) { X.file = fid(x.file); X.fn = String(x.fn || '').slice(0, 80); } if (x.title) X.title = String(x.title).slice(0, 120);
          if (x.send) { X.st = 'sent'; X.sentAt = today_(); const e = ev_(today_()); log_(e, 'aplan', '🎨 خطة النشاط بانتظار اعتمادكم — ' + who, ['admin'], {}); put_('ev/' + today_(), e); } else if (X.st !== 'ok') X.st = X.st === 'sent' ? 'sent' : 'draft';
          put_('aplan/main', X); return { ok: true }; }); }
      if (a.appr) { if (!isPr) throw new Error('الاعتماد لمدير المدرسة.'); return lock_(function () { const X = get_('aplan/main') || {}; if (a.appr === 'ok') { X.st = 'ok'; X.okAt = today_(); X.note = ''; } else { X.st = 'ret'; X.note = String(a.note || '').slice(0, 300); }
          put_('aplan/main', X); const e = ev_(today_()); log_(e, 'aplan', a.appr === 'ok' ? '✅ اعتُمدت خطة النشاط — اطّلع على البرامج المرتبطة بفصولك وأضف برامجك المقترحة' : '↩️ أُعيدت خطة النشاط للتعديل: ' + X.note, a.appr === 'ok' ? ['all'] : ['activity'], {}); put_('ev/' + today_(), e); return { ok: true }; }); }
      if (a.prop) { if (!me) throw new Error('من حساب المعلم.'); if (P.st !== 'ok') throw new Error('لم تُعتمد خطة النشاط بعد.'); return lock_(function () { const L = get_('aprop/' + me) || { list: [] }, x = a.prop;
          if (x.del) L.list = L.list.filter(function (y) { return y.id !== x.del || y.st === 'ok'; });
          else { const o = { id: x.id || ('q' + Date.now().toString(36)), t: String(x.t || '').slice(0, 120), desc: String(x.desc || '').slice(0, 600), d: String(x.d || '').slice(0, 10), cls: (x.cls || []).map(String).slice(0, 20), link: String(x.link || '').slice(0, 20), f: (x.f || []).map(function (q) { return { f: fid(q.f), n: String(q.n || '').slice(0, 80) }; }).filter(function (q) { return q.f; }).slice(0, 8), st: x.send ? 's' : 'd', at: today_() };
            if (!o.t) throw new Error('اكتب اسم البرنامج.'); const i = L.list.findIndex(function (y) { return y.id === o.id; }); if (i >= 0) { if (L.list[i].st === 'ok') throw new Error('البرنامج معتمد.'); L.list[i] = o; } else L.list.push(o);
            if (x.send) { const e = ev_(today_()); log_(e, 'aplan', '📤 ' + who + ' أرسل برنامج «' + o.t + '» مع الشواهد', ['activity'], {}); put_('ev/' + today_(), e); } }
          put_('aprop/' + me, L); return { ok: true }; }); }
      if (a.rev) { if (!isAct && !isPr) throw new Error('للرائد والمدير.'); return lock_(function () { const L = get_('aprop/' + a.rev.sid) || { list: [] }, it = L.list.filter(function (y) { return y.id === a.rev.id; })[0]; if (!it) throw new Error('غير موجود.');
          it.st = a.rev.v === 'ok' ? 'ok' : 'ret'; it.rep = String(a.rev.rep || '').slice(0, 300); it.revBy = who; put_('aprop/' + a.rev.sid, L);
          const e = ev_(today_()); log_(e, 'aplan', (it.st === 'ok' ? '✅ قُبل برنامجك «' : '↩️ أُعيد برنامجك «') + it.t + '»' + (it.rep ? ' — ' + it.rep : ''), ['sid:' + a.rev.sid], {}); put_('ev/' + today_(), e); return { ok: true }; }); }
      const S = coll_('staff'), out = { st: P.st || 'draft', title: P.title || 'خطة النشاط', file: P.file || '', fn: P.fn || '', note: P.note || '', okAt: P.okAt || '', isAct: !!isAct, isPr: !!isPr };
      if (isAct || isPr) { out.items = P.items || []; const A = coll_('aprop'); out.props = Object.keys(A).map(function (sid) { return { sid: sid, n: (S[sid] || {}).name || '', list: (A[sid].list || []).filter(function (y) { return y.st !== 'd'; }) }; }).filter(function (x) { return x.list.length; }); }
      if (me) { const C = tcls(me); out.myCls = C; out.mine = P.st === 'ok' ? (P.items || []).filter(function (it) { return it.all || it.cls.some(function (c) { return C.indexOf(c) >= 0; }) || it.g.some(function (g) { return C.some(function (c) { return Math.floor(Number(c) / 100) === g; }); }); }) : []; out.myProps = (get_('aprop/' + me) || { list: [] }).list; }
      if (!isAct && !isPr && P.st !== 'ok') { out.items = []; }
      return out;
    }
    case 'dHours': { if (!adm) throw new Error('للمدير فقط.'); if (a.set) { const x = a.set, okT = function (v, dv) { return /^\d\d:\d\d$/.test(v || '') ? v : dv; };
        put_('hours/cfg', { on: !!x.on, open: okT(x.open, '06:00'), close: okT(x.close, '13:30'), days: (x.days || []).map(Number).filter(function (n) { return n >= 0 && n <= 6; }), off: (x.off || []).map(String).filter(function (v) { return /^\d{4}-\d\d-\d\d$/.test(v); }).slice(0, 60) }); }
      return hoursInfo_(hcfg_()); }
    case 'dPre': { const can = adm || caps.indexOf('exc') >= 0 || isDep_(t, adm); if (!can) throw new Error('للوكيل ومن لديه صلاحية الأعذار.');
      if (a.set) { const x = a.set, d = String(x.date || ''), stu = String(x.stu || ''); return lock_(function () { const P = get_('pre/' + d) || {}, r = P[stu]; if (!r) throw new Error('الإبلاغ غير موجود.'); const f = findStu_(stu);
          if (x.nd && x.nd !== d) { if (!/^\d{4}-\d\d-\d\d$/.test(x.nd)) throw new Error('تاريخ غير صالح.'); const Q = get_('pre/' + x.nd) || {}; Q[stu] = r; delete P[stu]; put_('pre/' + x.nd, Q); }
          if (x.r && PRE_R.indexOf(x.r) >= 0) r.r = x.r; if (x.st) { r.st = x.st === 'ok' ? 'ok' : x.st === 'no' ? 'no' : 'p'; r.rep = String(x.rep || '').slice(0, 300); r.by2 = adm ? 'مدير المدرسة' : sname_(t.sid); r.at2 = nowHM_(); }
          put_('pre/' + d, P); if (x.st && f) { const e = ev_(today_()); log_(e, 'pre', (r.st === 'ok' ? '✅ قُبل' : r.st === 'no' ? '❌ لم يُقبل' : 'تحديث') + ' الإبلاغ المسبق بغياب ابنكم ' + f.s.n + ' يوم ' + (x.nd || d) + (r.rep ? ' — ' + r.rep : ''), ['p:' + stu], { stu: stu }); put_('ev/' + today_(), e); }
          return { ok: true }; }); }
      const o = [], d0 = today_(); for (let i = -7; i <= 21; i++) { const x = Utilities.formatDate(new Date(new Date(d0 + 'T12:00:00Z').getTime() + i * 864e5), 'UTC', 'yyyy-MM-dd'), P = get_('pre/' + x); if (!P) continue; Object.keys(P).forEach(function (stu) { const f = findStu_(stu); if (f) o.push(Object.assign({ d: x, stu: stu, n0: f.s.n, c: f.c.id }, P[stu])); }); }
      return { list: o, reasons: PRE_R }; }
    case 'dLive': return dLive_(a, t, adm);
    case 'dQz': return dQz_(a, t, adm);
    case 'dEt': return dEt_(a, t, adm);
    case 'dExm': return dExm_(a, t, adm);
    case 'dMyDay': { /* حصص المعلم اليوم: الحالية والقادمة */
      if (!t || !t.sid) throw new Error('انتهت الجلسة، ادخل مرة أخرى.');
      const d = today_(), now = vNow_().slice(11), dw = new Date(d + 'T12:00:00Z').getUTCDay(), c = dcfg_(), T = tt_().t || {}, cs = classes_(), L = [];
      if (dw <= 4) Object.keys(T).forEach(function (k) { const x = T[k]; if (x.sid !== t.sid) return; ((x.w || [])[dw] || []).forEach(function (cl, i) { if (cl && c.times[i]) L.push({ p: i + 1, cls: String(cl), name: (cs[cl] || {}).name || String(cl), subj: x.subj || '', f: c.times[i][0], to: c.times[i][1] }); }); });
      L.sort(function (a, b) { return a.p - b.p; }); return { d: d, now: now, dw: dw, list: L };
    }
    case 'dBoot': { try { mig206_(); } catch (e) {} try { mig305_(); } catch (e) {} try { migDel3_(); } catch (e) {} /* كل ما يحتاجه المنسوب أو المدير */
      mustStaff();
      const d = a.date ? okDate_(a.date) : today_(), cs = classes_(), pub = {};
      const fullPh = adm || caps.indexOf('nabs') >= 0 || caps.indexOf('nlate') >= 0;
      const mask = function (v) { v = String(v || '').replace(/\D/g, ''); return v.length < 6 ? (v ? '••••' : '') : v.slice(0, 2) + '••••' + v.slice(-4); };
      Object.keys(cs).forEach(function (k) { pub[k] = fullPh ? cs[k] : Object.assign({}, cs[k], { list: (cs[k].list || []).map(function (x) { return Object.assign({}, x, { ph: mask(x.ph) }); }) }); });
      const out = { phFull: fullPh, today: today_(), now: nowHM_(), date: d, cls: pub, tt: tt_(), ttmap: get_('ttmap/cfg') || {}, ttc: ttCodes_(), extra: extras_(), wstat: wstat_(), duty: dutyFix_(), cfg: dcfg_(), caps: caps, att: att_(d), ev: Object.assign({}, ev_(d)), types: ABS_TYPES };
      out.ev.log = feed_(d, audOf_(t, adm)); out.msgt = get_('msgt/main') || {}; out.wa = { on: !!waGet_().token }; out.sevPub = !!((get_('seval/main') || {}).pub || ((get_('seval/main') || {}).plan || {}).pub); out.hours = hoursInfo_(hcfg_()); out.mode = modeToday_(d); out.modes = modes_().filter(function (x) { return x.to >= today_(); }); out.pre = get_('pre/' + d) || {}; out.recm = !!(t && t.sid && ((get_('rec/map') || {}).items || []).some(function (x) { return x.sid === t.sid; })); try { if (CACHE.get('exlT') !== today_()) { exlTick_(); CACHE.put('exlT', today_(), 21600); } } catch (e) {} try { if (CACHE.get('absT') !== today_()) { CACHE.put('absT', today_(), 21600); lock_(absTick_); } } catch (e) {} { const EX = get_('rec/exl'); out.exl = out.recm && EX && EX.iss && (!EX.show || EX.show <= today_()) && !((get_('rec/exack') || {})[t.sid]) ? 1 : 0; } const LCF = lineCfg_(); out.lsup = !!(t && t.sid && LCF.sup.indexOf(t.sid) >= 0); const OPM = (get_('oplan/main') || {}).map || {}; out.opm = !!(t && t.sid && Object.keys(OPM).some(function (k2) { return OPM[k2] === t.sid; }));
      return out;
    }
    case 'dDay': { mustStaff(); const d = okDate_(a.date); const e = Object.assign({}, ev_(d)); e.log = feed_(d, audOf_(t, adm)); return { date: d, att: att_(d), ev: e, now: nowHM_(), today: today_() }; }
    case 'dFeed': {
      const aud = audOf_(t, adm); if (!adm && (!aud || !aud.length)) throw new Error('انتهت الجلسة، ادخل مرة أخرى.');
      const d = today_(), since = Number(a.since || 0);
      return { today: d, now: nowHM_(), items: feed_(d, aud).filter(function (x) { return x.t > since; }), ann: annFor_(t, adm), circ: circUnread_(t), vis: myVis_(t, adm) };
    }
    case 'dAtt': { /* تحضير حصة */
      mustStaff();
      const d = okDate_(a.date), cls = String(a.cls), p = Number(a.p), dw = dow_(d);
      if (!(p >= 1 && p <= 7)) throw new Error('رقم الحصة غير صحيح.');
      let ok = caps.indexOf('admin') >= 0 || caps.indexOf('view') >= 0;
      const T = teacherAt_(cls, dw, p);
      const ev = ev_(d);
      if (!ok && t && T && T.sid === t.sid) ok = true;
      if (!ok && t && T && T.sid && ev.tabs[T.sid] && (ev.tabs[T.sid].subs || {})[p] === t.sid) ok = true;
      if (!ok) throw new Error('هذه الحصة ليست في جدولك أو انتظارك.');
      const C = classes_()[cls]; if (!C) throw new Error('الفصل غير موجود.');
      const valid = {}; (C.list || []).forEach(function (s) { valid[s.i] = 1; }); (C.ext || []).forEach(function (i) { valid[i] = 1; });
      const x = {}; Object.keys(a.x || {}).forEach(function (k) { const v = a.x[k]; if (valid[k] && /^[LAE]$/.test(v)) x[k] = v; });
      return lock_(function () {
        const A = att_(d), e = ev_(d); A.c[cls] = A.c[cls] || {};
        const prev = (A.c[cls][p] || {}).x || {};
        A.c[cls][p] = { by: adm ? 'admin' : t.sid, at: Date.now(), x: x, rm: modeOf_(d, 's', gOfCls_(cls)) === 'remote' ? 1 : 0 };
        put_('att/' + d, A);
        const nm = {}; (C.list || []).forEach(function (s) { nm[s.i] = s.n; }); (C.ext || []).forEach(function (i) { const f = findStu_(i); if (f) nm[i] = f.s.n; });
        const PRE = get_('pre/' + d) || {};
        Object.keys(x).forEach(function (k) {
          if (prev[k] === x[k]) return;
          if (x[k] === 'A' && PRE[k] && PRE[k].st !== 'no') return;
          const rem = modeOf_(d, 's', gOfCls_(cls)) === 'remote', lbl = rem ? { A: 'لم يحضر الحصة الافتراضية (عن بعد)', L: 'تأخر عن الحصة الافتراضية (عن بعد)', E: 'مستأذن (عن بعد)' }[x[k]] : { A: 'غائب', L: 'متأخر عن الحصة', E: 'مستأذن' }[x[k]];
          log_(e, 'att' + x[k], lbl + ': ' + nm[k] + ' — ' + C.name + ' — الحصة ' + p, ['p:' + k], { stu: k });
        });
        put_('ev/' + d, e);
        return { ok: true, rec: A.c[cls][p] };
      });
    }
    case 'dLate': {
      if (!(a.del && isDep_(t, adm))) need_(caps, 'late'); const d = okDate_(a.date || today_()), f = findStu_(a.stu); if (!f) throw new Error('الطالب غير موجود.');
      return lock_(function () {
        const e = ev_(d);
        if (a.del) { delete e.late[a.stu]; put_('ev/' + d, e); return { ok: true, ev: evOut_(e) }; }
        const tm = /^\d{2}:\d{2}$/.test(a.time || '') ? a.time : nowHM_();
        e.late[a.stu] = { t: tm, by: adm ? 'admin' : t.sid, at: Date.now(), note: String(a.note || '').slice(0, 200) };
        log_(e, 'late', 'تأخر صباحي: ' + f.s.n + ' — ' + f.c.name + ' — دخل الساعة ' + tm, ['p:' + a.stu], { stu: a.stu });
        put_('ev/' + d, e); return { ok: true, ev: evOut_(e) };
      });
    }
    case 'dPerm': {
      if (!(a.del && isDep_(t, adm))) need_(caps, 'perm'); const d = okDate_(a.date || today_()), f = findStu_(a.stu); if (!f) throw new Error('الطالب غير موجود.');
      return lock_(function () {
        const e = ev_(d);
        if (a.del) { delete e.perm[a.stu]; put_('ev/' + d, e); return { ok: true, ev: evOut_(e) }; }
        const tm = /^\d{2}:\d{2}$/.test(a.time || '') ? a.time : nowHM_();
        e.perm[a.stu] = Object.assign(e.perm[a.stu] || {}, { t: tm, by: adm ? 'admin' : t.sid, byN: adm ? 'مدير المدرسة' : sname_(t.sid), at: Date.now(), reason: String(a.reason || '').slice(0, 200), who: String(a.who || '').slice(0, 120) });
        log_(e, 'perm', 'استئذان: ' + f.s.n + ' — ' + f.c.name + ' — الساعة ' + tm + (a.reason ? ' (' + a.reason + ')' : ''), ['p:' + a.stu, 'guard'], { stu: a.stu });
        put_('ev/' + d, e); return { ok: true, ev: evOut_(e) };
      });
    }
    case 'dLeft': {
      need_(caps, 'guard'); const d = today_(), f = findStu_(a.stu); if (!f) throw new Error('الطالب غير موجود.');
      return lock_(function () {
        const e = ev_(d), P = e.perm[a.stu]; if (!P) throw new Error('لا يوجد استئذان لهذا الطالب اليوم.');
        if (a.undo) { delete P.left; put_('ev/' + d, e); return { ok: true, ev: evOut_(e) }; }
        P.left = { t: nowHM_(), by: adm ? 'admin' : t.sid, byN: adm ? 'مدير المدرسة' : sname_(t.sid), id: !!a.idOk };
        log_(e, 'left', 'غادر المدرسة: ' + f.s.n + ' — ' + f.c.name + ' — الساعة ' + P.left.t + ' (تحقق الحارس من الهوية)', ['p:' + a.stu], { stu: a.stu });
        put_('ev/' + d, e); return { ok: true, ev: evOut_(e) };
      });
    }
    case 'dRecv': { /* ولي الأمر يؤكد الاستلام */
      if (!t || t.role !== 'p') throw new Error('هذه العملية لولي الأمر.');
      const d = today_(), f = findStu_(t.st); if (!f) throw new Error('الطالب غير موجود.');
      return lock_(function () {
        const e = ev_(d), P = e.perm[t.st]; if (!P) throw new Error('لا يوجد استئذان اليوم.');
        P.recv = { t: nowHM_() };
        log_(e, 'recv', 'استلم ولي الأمر ابنه: ' + f.s.n + ' — الساعة ' + P.recv.t, ['perm', 'guard'], { stu: t.st });
        put_('ev/' + d, e); return { ok: true };
      });
    }
    case 'dCall': {
      need_(caps, 'call'); const d = okDate_(a.date || today_());
      return lock_(function () {
        const e = ev_(d);
        if (a.del) { e.call = e.call.filter(function (x) { return x.id !== a.del; }); put_('ev/' + d, e); return { ok: true, ev: evOut_(e) }; }
        const c = a.call || {}, f = findStu_(c.stu); if (!f) throw new Error('الطالب غير موجود.');
        const rec = { id: c.id || Utilities.getUuid().slice(0, 8), stu: c.stu, by: adm ? 'admin' : t.sid, byN: adm ? 'مدير المدرسة' : sname_(t.sid), kind: c.kind === 'out' ? 'out' : 'in', from: String(c.from || ''), to: String(c.to || ''), purpose: String(c.purpose || '').slice(0, 200), atype: String(c.atype || '').slice(0, 60), needP: !!c.needP, pdate: String(c.pdate || ''), ptime: String(c.ptime || ''), at: Date.now() };
        const i = e.call.findIndex(function (x) { return x.id === rec.id; }); if (i >= 0) e.call[i] = rec; else e.call.push(rec);
        log_(e, 'call', 'استدعاء: ' + f.s.n + ' — ' + f.c.name + ' — ' + rec.byN + ' — ' + (rec.kind === 'out' ? 'خارج المدرسة' : 'داخل المدرسة') + ' ' + rec.from + '–' + rec.to + (rec.atype ? ' — ' + rec.atype : '') + (rec.purpose ? ' (' + rec.purpose + ')' : '') + (rec.needP ? ' — مطلوب حضور ولي الأمر ' + rec.pdate + ' ' + rec.ptime : ''), ['p:' + c.stu], { stu: c.stu });
        put_('ev/' + d, e); return { ok: true, ev: evOut_(e) };
      });
    }
    case 'dTAbs': { /* غياب معلم */
      need_(caps, 'tabs'); const d = okDate_(a.date || today_());
      return lock_(function () {
        const e = ev_(d);
        if (a.del) { delete e.tabs[a.sid]; put_('ev/' + d, e); return { ok: true, ev: evOut_(e) }; }
        if (ABS_TYPES.indexOf(a.type) < 0) throw new Error('اختر نوع الغياب.');
        e.tabs[a.sid] = Object.assign(e.tabs[a.sid] || { subs: {} }, { type: a.type, note: String(a.note || '').slice(0, 200), by: adm ? 'admin' : t.sid, at: Date.now() });
        log_(e, 'tabs', 'غياب معلم (' + a.type + '): ' + sname_(a.sid), ['tabs', 'view'], {});
        put_('ev/' + d, e); return { ok: true, ev: evOut_(e) };
      });
    }
    case 'dSub': { /* إسناد حصة انتظار */
      need_(caps, 'tabs'); const d = okDate_(a.date || today_()), p = String(Number(a.p));
      return lock_(function () {
        const e = ev_(d), T = e.tabs[a.sid]; if (!T) throw new Error('سجّل غياب المعلم أولًا.');
        T.subs = T.subs || {};
        if (!a.sub) { delete T.subs[p]; put_('ev/' + d, e); return { ok: true, ev: evOut_(e) }; }
        T.subs[p] = a.sub;
        const sl = slotsOf_(a.sid, dow_(d)).filter(function (x) { return String(x.p) === p; })[0];
        const C = sl ? classes_()[sl.cls] : null;
        log_(e, 'sub', 'حصة انتظار: الحصة ' + p + (C ? ' — ' + C.name : '') + ' بدل ' + shortN_(sname_(a.sid)) + ' — المنتظر: ' + shortN_(sname_(a.sub)), ['sid:' + a.sub, 'tabs'], {});
        put_('ev/' + d, e); return { ok: true, ev: evOut_(e) };
      });
    }
    case 'dFP': { need_(caps, 'tabs'); const d = okDate_(a.date || today_()); return lock_(function () { const e = ev_(d); if (a.v) e.fp[a.key] = { at: nowHM_() }; else delete e.fp[a.key]; put_('ev/' + d, e); return { ok: true, ev: evOut_(e) }; }); }
    case 'dDutyMark': { if (caps.indexOf('tabs') < 0) need_(caps, 'duty'); const d = okDate_(a.date || today_()); if (a.v && ['P', 'L', 'A', 'E'].indexOf(a.v) < 0) throw new Error('حالة غير صحيحة.'); return lock_(function () { const e = ev_(d); if (a.v) e.duty[a.key] = { v: a.v, at: nowHM_() }; else delete e.duty[a.key]; put_('ev/' + d, e); return { ok: true, ev: evOut_(e) }; }); }
    case 'dDuty': { if (caps.indexOf('tabs') < 0) need_(caps, 'duty'); return lock_(function () { const x = a.duty || {}; if (!Array.isArray(x.cols) || !Array.isArray(x.rows)) throw new Error('بيانات غير صحيحة.'); const col = {}; Object.keys(x.colors || {}).slice(0, 12).forEach(function (k) { if (/^#[0-9a-fA-F]{6}$/.test(x.colors[k])) col[String(k).slice(0, 40)] = x.colors[k]; }); put_('duty/main', { cols: x.cols.slice(0, 12), rows: x.rows.slice(0, 7), sup: String(x.sup || ''), note: String(x.note || ''), colors: col }); return { ok: true }; }); }
    case 'dStats': {
      mustStaff(); if (caps.indexOf('admin') < 0 && !caps.some(function (k) { return ['view', 'tabs', 'perm', 'late', 'duty'].indexOf(k) >= 0; })) throw new Error('ليست لديك صلاحية للإحصائيات.');
      const from = okDate_(a.from), to = okDate_(a.to), m = load_(), days = {};
      Object.keys(m.rows).forEach(function (k) {
        const pr = k.split('/'); if ((pr[0] === 'att' || pr[0] === 'ev') && pr[1] >= from && pr[1] <= to) { days[pr[1]] = days[pr[1]] || {}; days[pr[1]][pr[0]] = m.rows[k].d; }
      });
      return { days: days };
    }
    case 'dCfg': { if (!adm) throw new Error('للمدير فقط.'); return lock_(function () { const c = dcfg_(), x = a.cfg || {}; DCAPS.forEach(function (k) { if (Array.isArray(x[k])) c[k] = x[k].map(String); }); if (Array.isArray(x.times) && x.times.length === 7) c.times = x.times; if (Array.isArray(x.sched)) { const hm = /^\d{2}:\d{2}$/; const sc = x.sched.slice(0, 24).filter(function (r) { return r && hm.test(r.f) && hm.test(r.t) && String(r.l || '').trim(); }).map(function (r) { const o = { l: String(r.l).trim().slice(0, 40), f: r.f, t: r.t }; const n = Number(r.p); if (n >= 1 && n <= 7) o.p = n; return o; }); if (!sc.length) throw new Error('أضف فترة واحدة على الأقل.'); c.sched = sc; sc.forEach(function (r) { if (r.p) c.times[r.p - 1] = [r.f, r.t]; }); } ['dayStart', 'lateAfter'].forEach(function (k) { if (x[k]) c[k] = String(x[k]); }); if (Array.isArray(x.exempt)) c.exempt = x.exempt.map(String); if (x.res && typeof x.res === 'object') Object.keys(c.res).forEach(function (k) { if (x.res[k] && 'sup' in x.res[k]) c.res[k].sup = String(x.res[k].sup || ''); }); put_('dcfg/main', c); return { ok: true, cfg: c }; }); }
    case 'dCallAck': { /* ولي الأمر يؤكد حضوره للاستدعاء */
      if (!t || t.role !== 'p') throw new Error('هذه العملية لولي الأمر.');
      const d = okDate_(a.date);
      return lock_(function () { const e = ev_(d), c = e.call.filter(function (x) { return x.id === a.id && x.stu === t.st; })[0]; if (!c) throw new Error('الاستدعاء غير موجود.'); c.pconf = { at: Date.now(), t: nowHM_(), v: a.v === 'no' ? 'no' : 'yes', note: String(a.note || '').slice(0, 200) }; const f = findStu_(t.st); log_(e, 'pconf', (c.pconf.v === 'yes' ? 'ولي الأمر أكّد الحضور: ' : 'ولي الأمر يعتذر عن الحضور: ') + (f ? f.s.n : ''), ['sid:' + c.by, 'view'], { stu: t.st }); put_('ev/' + d, e); return { ok: true }; });
    }
    case 'dUpload': {
      if (!t && !adm) throw new Error('انتهت الجلسة، ادخل مرة أخرى.');
      return { file: fput_(a, t, adm) };
    }
    case 'dFile': {
      const m = fmeta_(a.id); if (!m) throw new Error('الملف غير موجود.');
      const okS = caps.indexOf('admin') >= 0 || caps.indexOf('view') >= 0 || caps.indexOf('call') >= 0;
      const okP = t && (t.role === 'p' || t.role === 's') && m.st === t.st;
      const okC = (m.pub && t && t.role === 't') || (m.ann && (t || adm)) || (m.cl && (caps.indexOf('clean') >= 0 || isDep_(t, adm) || (t && t.role === 'w'))) || (m.bg && (caps.indexOf('budget') >= 0 || isRole_(t, 'principal')));
      if (!okS && !okP && !okC && !(t && t.sid && m.sid === t.sid)) throw new Error('ليست لديك صلاحية لهذا الملف.');
      return fget_(a.id);
    }
    case 'dExcuse': {
      if (!t || t.role !== 'p') throw new Error('هذه العملية لولي الأمر.');
      return lock_(function () { const k = 'pex/' + t.st, L = get_(k) || { list: [] }; const r = { id: Utilities.getUuid().slice(0, 8), d: okDate_(a.d), kind: String(a.kind || '').slice(0, 160), note: String(a.note || '').slice(0, 500), file: a.file || null, at: Date.now(), st: 'new' }; L.list.unshift(r); L.list = L.list.slice(0, 60); put_(k, L); const f = findStu_(t.st); const e = ev_(today_()); log_(e, 'exc', 'عذر غياب من ولي الأمر: ' + (f ? f.s.n + ' — ' + f.c.name : '') + ' عن يوم ' + r.d, ['view'], { stu: t.st }); put_('ev/' + today_(), e); return { ok: true }; });
    }
    case 'dHealth': {
      if (!t || t.role !== 'p') throw new Error('هذه العملية لولي الأمر.');
      return lock_(function () { const k = 'hlth/' + t.st, H = get_(k) || {}; H.note = String(a.note || '').slice(0, 800); if (a.file) H.file = a.file; if (a.delFile) delete H.file; H.at = Date.now(); put_(k, H); const f = findStu_(t.st); const e = ev_(today_()); log_(e, 'health', 'تحديث الحالة الصحية: ' + (f ? f.s.n + ' — ' + f.c.name : ''), ['call', 'view'], { stu: t.st }); put_('ev/' + today_(), e); return { ok: true }; });
    }
    case 'dFamData': { /* للمنسوبين: الأعذار والحالات الصحية والشهادات وبرامج الأسرة */
      mustStaff(); if (!caps.some(function (k) { return ['admin', 'view', 'call', 'exc'].indexOf(k) >= 0; }) && !isRole_(t, 'health')) throw new Error('ليست لديك صلاحية.');
      const m = load_(), exc = [], hl = [], ce = [];
      Object.keys(m.rows).forEach(function (k) { const pr = k.split('/'), d = m.rows[k].d; if (pr.length !== 2) return;
        if (pr[0] === 'pex') (d.list || []).forEach(function (x) { exc.push(Object.assign({ stu: pr[1] }, x)); });
        if (pr[0] === 'hlth' && (d.note || d.file)) hl.push(Object.assign({ stu: pr[1] }, d));
        if (pr[0] === 'cert') (d.list || []).forEach(function (x) { ce.push(Object.assign({ stu: pr[1] }, x)); }); });
      exc.sort(function (p, q) { return q.at - p.at; }); ce.sort(function (p, q) { return q.at - p.at; });
      return { exc: exc.slice(0, 400), health: hl, certs: ce.slice(0, 400), fam: (get_('fam/main') || { list: [] }).list };
    }
    case 'dExcSet': { need_(caps, 'exc'); if (a.st !== 'ok' && !String(a.reply || '').trim()) throw new Error('اذكر سبب الرفض.'); return lock_(function () { const k = 'pex/' + a.stu, L = get_(k) || { list: [] }, r = L.list.filter(function (x) { return x.id === a.id; })[0]; if (!r) throw new Error('غير موجود.'); r.st = a.st === 'ok' ? 'ok' : 'no'; r.reply = String(a.reply || '').slice(0, 300); r.by = adm ? 'مدير المدرسة' : sname_(t.sid); put_(k, L); const e = ev_(today_()); log_(e, 'excr', (r.st === 'ok' ? 'قُبل عذر الغياب ليوم ' : 'لم يُقبل عذر الغياب ليوم ') + r.d + (r.reply ? ' — ' + r.reply : ''), ['p:' + a.stu], { stu: a.stu }); put_('ev/' + today_(), e); return { ok: true }; }); }
    case 'dArch': { /* أرشيف الطلاب المنقولين والمنسوبين */
      if (!adm) throw new Error('الأرشيف لمدير المدرسة.');
      if (a.list) { const S = coll_('arcs'), T = coll_('arct'); return { stu: Object.keys(S).map(function (k) { return Object.assign({ id: k }, S[k]); }).sort(function (p, q) { return q.at - p.at; }), staff: Object.keys(T).map(function (k) { const x = T[k]; return { id: k, name: (x.rec || {}).name, job: (x.rec || {}).job, at: x.at, reason: x.reason }; }).sort(function (p, q) { return q.at - p.at; }) }; }
      return lock_(function () { const why = String(a.reason || '').slice(0, 200);
        if (a.arch === 'stu') { const f = findStu_(a.id); if (!f) throw new Error('الطالب غير موجود.'); const K = get_('skey/' + f.c.id) || {};
          put_('arcs/' + a.id, { rec: f.s, cls: f.c.id, cn: f.c.name, keys: K[a.id] || null, reason: why, at: Date.now() });
          f.c.list = f.c.list.filter(function (x) { return x.i !== a.id; }); put_('cls/' + f.c.id, f.c); delete K[a.id]; put_('skey/' + f.c.id, K); MEM.fam = null; return { ok: true }; }
        if (a.restore === 'stu') { const A = get_('arcs/' + a.id); if (!A) throw new Error('غير موجود في الأرشيف.'); const to = String(a.cls || A.cls), cs = classes_(); if (!cs[to]) throw new Error('الفصل غير موجود، اختر فصلًا آخر.');
          const C = cs[to]; C.list = (C.list || []).filter(function (x) { return x.i !== a.id; }); C.list.push(A.rec); C.list.sort(function (p, q) { return p.n.localeCompare(q.n, 'ar'); }); put_('cls/' + to, C);
          const K = get_('skey/' + to) || {}; K[a.id] = A.keys || { k: uKey_(allKeys_()), pk: uKey_(allKeys_()) }; put_('skey/' + to, K); del_('arcs/' + a.id); return { ok: true }; }
        if (a.purge === 'stu') { ['arcs/', 'beh/', 'pex/', 'hlth/', 'cert/', 'regp/'].forEach(function (pfx) { del_(pfx + a.id); }); return { ok: true }; }
        if (a.arch === 'staff') { const r = get_('staff/' + a.id); if (!r) throw new Error('المنسوب غير موجود.'); put_('arct/' + a.id, { rec: r, sec: get_('secrets/' + a.id), prof: get_('prof/' + a.id), reason: why, at: Date.now() }); ['staff/', 'secrets/', 'prof/'].forEach(function (pfx) { del_(pfx + a.id); }); return { ok: true }; }
        if (a.restore === 'staff') { const A = get_('arct/' + a.id); if (!A) throw new Error('غير موجود في الأرشيف.'); put_('staff/' + a.id, A.rec); if (A.sec) put_('secrets/' + a.id, A.sec); if (A.prof) put_('prof/' + a.id, A.prof); del_('arct/' + a.id); return { ok: true }; }
        if (a.purge === 'staff') { ['arct/', 'acks/', 'mails/', 'certt/'].forEach(function (pfx) { del_(pfx + a.id); }); return { ok: true }; }
        throw new Error('عملية غير معروفة.'); });
    }
    case 'dFamRev': { /* مراجعة طلبات ربط الأسر برقم ثانٍ */
      if (!adm && caps.indexOf('exc') < 0 && !isDep_(t, adm)) throw new Error('مراجعة ربط الأسر لوكيل شؤون الطلاب.');
      if (a.list) { const L = famLinks_().links; return { list: L.map(function (l) { const A = findStu_(l.a), B = findStu_(l.b); return Object.assign({}, l, { an: A ? A.s.n : '', ac: A ? A.c.name : '', ap: A ? A.s.p : '', bn: B ? B.s.n : '', bc: B ? B.c.name : '', bp: B ? B.s.p : '' }); }).sort(function (p, q) { return (p.ok || p.no ? 1 : 0) - (q.ok || q.no ? 1 : 0) || q.at - p.at; }) }; }
      return lock_(function () { const L = famLinks_(), l = L.links.filter(function (x) { return x.id === a.id; })[0]; if (!l) throw new Error('غير موجود.');
        if (a.del) L.links = L.links.filter(function (x) { return x.id !== a.id; }); else if (a.ok) { l.ok = Date.now(); l.no = 0; } else { l.no = Date.now(); l.ok = 0; }
        put_('pfam/main', L); MEM.fam = null; return { ok: true }; });
    }
    case 'dAbsDel': { /* حذف غياب طالب في يوم: للمدير والوكلاء */
      if (!isDep_(t, adm)) throw new Error('حذف الغياب لمدير المدرسة والوكلاء.'); const d = okDate_(a.date || today_());
      return lock_(function () { const k = 'att/' + d, A = get_(k) || { c: {} }; let n = 0; Object.keys(A.c || {}).forEach(function (c) { Object.keys(A.c[c]).forEach(function (p) { const x = A.c[c][p].x || {}; if (x[a.stu] && (!a.p || String(a.p) === p)) { delete x[a.stu]; n++; } }); }); put_(k, A); return { ok: true, n: n, att: A }; });
    }
    case 'dNotify': { /* إرسال الغياب/التأخر/الاستئذان لأولياء الأمور: فردي أو جماعي */
      const kind = a.kind === 'abs' ? 'abs' : a.kind === 'perm' ? 'perm' : 'late'; need_(caps, kind === 'abs' ? 'nabs' : 'nlate'); const d = okDate_(a.date || today_());
      return lock_(function () { const e = ev_(d); e.sent = e.sent || {}; e.sent[kind] = e.sent[kind] || {}; let n = 0;
        (a.list || []).slice(0, 400).forEach(function (stu) { const f = findStu_(stu); if (!f) return; const txt = kind === 'abs' ? 'نفيدكم بغياب ابنكم ' + f.s.n + ' (' + f.c.name + ') اليوم' + (a.ps && a.ps[stu] ? ' عن الحصص: ' + a.ps[stu] : '') + '. نأمل تقديم العذر خلال ثلاثة أيام عمل.' : kind === 'late' ? 'نفيدكم بتأخر ابنكم ' + f.s.n + ' صباحًا' + (e.late[stu] ? '، ودخوله المدرسة الساعة ' + e.late[stu].t : '') + '.' : 'نفيدكم باستئذان ابنكم ' + f.s.n + (e.perm[stu] ? ' الساعة ' + e.perm[stu].t : '') + '.'; log_(e, 'n' + kind, txt, ['p:' + stu], { stu: stu }); e.sent[kind][stu] = Date.now(); n++; });
        put_('ev/' + d, e); return { ok: true, n: n, ev: evOut_(e) }; });
    }
    case 'dMsgT': { /* قوالب رسائل أولياء الأمور المشتركة */
      if (!adm && caps.indexOf('nabs') < 0 && caps.indexOf('nlate') < 0) throw new Error('لا تملك صلاحية تعديل الرسائل.');
      return lock_(function () { const M = get_('msgt/main') || {}, k = String(a.kind || ''); if (!/^(abs|late|perm)$/.test(k)) throw new Error('نوع غير صالح.');
        if (a.reset) delete M[k]; else { const v = String(a.text || '').slice(0, 1500); if (!v.trim()) throw new Error('نص الرسالة فارغ.'); M[k] = v; }
        put_('msgt/main', M); return { ok: true, msgt: M }; });
    }
    case 'dWaCfg': { /* ربط واتساب الأعمال (WhatsApp Cloud API) — المدير فقط، والرمز لا يُعاد أبدًا */
      if (!adm) throw new Error('للمدير فقط.');
      if (a.set) { const c = { pid: String(a.pid || '').replace(/\D/g, ''), tpl: String(a.tpl || '').trim().replace(/[^a-z0-9_]/g, ''), lang: String(a.lang || 'ar').trim().replace(/[^A-Za-z_]/g, '') || 'ar' };
        const tok = String(a.token || '').trim(); waPut_(c, a.clear ? '' : (tok || null)); }
      const w = waGet_(); return { on: !!w.token, pid: w.pid || '', tpl: w.tpl || '', lang: w.lang || 'ar' };
    }
    case 'dWaSend': { /* إرسال واتساب جماعي آلي عبر WhatsApp Cloud API */
      const kind = a.kind === 'abs' ? 'abs' : a.kind === 'perm' ? 'perm' : 'late'; need_(caps, kind === 'abs' ? 'nabs' : 'nlate');
      const w = waGet_(); if (!w.token || !w.pid || !w.tpl) throw new Error('واتساب الأعمال غير مربوط بعد — يربطه المدير من «الإعدادات».');
      if (typeof UrlFetchApp === 'undefined') throw new Error('الإرسال الآلي يعمل على الخادم فقط.');
      const sch = String(cfg_().school || 'المدرسة'), res = { ok: [], fail: [] };
      (a.items || []).slice(0, 60).forEach(function (it) { const f = findStu_(String(it.stu || '')); if (!f) return;
        let ph = String(f.s.ph || '').replace(/\D/g, ''); if (/^05\d{8}$/.test(ph)) ph = '966' + ph.slice(1); else if (/^5\d{8}$/.test(ph)) ph = '966' + ph;
        if (ph.length < 11) { res.fail.push({ stu: f.s.i, e: 'لا يوجد رقم جوال' }); return; }
        const txt = String(it.text || '').replace(/\s*\n+\s*/g, ' — ').replace(/\s{4,}/g, '   ').slice(0, 900);
        try { const r = UrlFetchApp.fetch('https://graph.facebook.com/v21.0/' + w.pid + '/messages', { method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + w.token },
            payload: JSON.stringify({ messaging_product: 'whatsapp', to: ph, type: 'template', template: { name: w.tpl, language: { code: w.lang || 'ar' }, components: [{ type: 'body', parameters: [{ type: 'text', text: sch }, { type: 'text', text: f.s.n }, { type: 'text', text: txt }] }] } }) });
          const c = r.getResponseCode(); if (c >= 200 && c < 300) res.ok.push(f.s.i); else { let m = ''; try { m = JSON.parse(r.getContentText()).error.message; } catch (x) {} res.fail.push({ stu: f.s.i, e: m || ('خطأ ' + c) }); } }
        catch (x) { res.fail.push({ stu: f.s.i, e: String(x.message || x) }); } });
      const d = okDate_(a.date || today_()); if (res.ok.length) lock_(function () { const e = ev_(d); e.wa = e.wa || {}; e.wa[kind] = e.wa[kind] || {}; res.ok.forEach(function (i) { e.wa[kind][i] = nowHM_(); }); put_('ev/' + d, e); });
      return res;
    }
    case 'dVisit': { /* زيارات المدرسة — يسجّلها حارس المدرسة */
      mustStaff();
      if (a.met) { const H = visHostIds_(t, adm); return lock_(function () { const k0 = 'vis/' + today_(), V = get_(k0) || { items: [] }; let ok = false; V.items.forEach(function (x) { if (x.id === a.met && H.indexOf(x.hs) >= 0 && !x.met) { x.met = nowHM_(); ok = true; } }); if (!ok) throw new Error('الزيارة غير موجودة.'); put_(k0, V); return { ok: true, vis: myVis_(t, adm) }; }); }
      const canW = adm || caps.indexOf('guard') >= 0 || isRole_(t, 'guard'), canR = canW || isDep_(t, adm) || isRole_(t, 'counselor');
      if (!canR) throw new Error('سجل الزوار من صلاحيات حارس المدرسة.');
      const d = okDate_(a.date || today_()), k = 'vis/' + d, who = adm ? 'مدير المدرسة' : sname_(t.sid);
      const HR = { principal: 'مدير المدرسة', deputy_students: 'وكيل شؤون الطلاب', deputy_school: 'وكيل الشؤون المدرسية', counselor: 'الموجه الطلابي' };
      const hosts = function () { const o = [], S = coll_('staff'); Object.keys(S).forEach(function (id) { const v = S[id] || {}, r = (v.roles || []).filter(function (q) { return HR[q]; })[0]; if (r) o.push({ id: id, n: v.name, r: HR[r], o: Object.keys(HR).indexOf(r) }); }); return o.sort(function (p, q) { return p.o - q.o; }); };
      if (a.add || a.out || a.del) { if (!canW) throw new Error('تسجيل الزوار من صلاحيات حارس المدرسة.'); if (d !== today_()) throw new Error('يُسجَّل الزائر في يومه فقط.'); }
      if (a.add) return lock_(function () { const V = get_(k) || { items: [] }, n = String(a.n || '').trim().replace(/\s+/g, ' ').slice(0, 80), ph = String(a.ph || '').replace(/\D/g, '');
        if (n.split(' ').length < 3) throw new Error('اكتب اسم الزائر الثلاثي.'); if (!/^05\d{8}$/.test(ph)) throw new Error('رقم الجوال 10 أرقام يبدأ بـ 05.');
        if (!a.ver) throw new Error('تأكّد من بيانات الزائر (مطابقة الاسم لإثبات الهوية) قبل التسجيل.');
        const h = hosts().filter(function (x) { return x.id === String(a.hs || ''); })[0]; if (!h) throw new Error('اختر من يزوره: المدير أو الوكيل أو الموجه الطلابي.');
        const tm = nowHM_(), it = { id: 'v' + Date.now().toString(36), n: n, ph: ph, r: String(a.r || 'أخرى').slice(0, 40), rd: String(a.rd || '').slice(0, 200), hs: h.id, h: h.n, hr: h.r, t: tm, out: '', ver: who, by: who };
        V.items.push(it); put_(k, V);
        const e = ev_(d); log_(e, 'visit', 'زائر لكم: ' + n + ' — ' + it.r + (it.rd ? ' (' + it.rd + ')' : '') + ' — وصل الساعة ' + tm, ['sid:' + h.id], {}); put_('ev/' + d, e);
        return { ok: true }; });
      if (a.out) return lock_(function () { const V = get_(k) || { items: [] }; let nm = '', hs = ''; V.items.forEach(function (x) { if (x.id === a.out && !x.out) { x.out = nowHM_(); x.outBy = who; nm = x.n; hs = x.hs; } }); put_(k, V); return { ok: true }; });
      if (a.del) { if (!adm && !isRole_(t, 'principal')) throw new Error('الحذف لمدير المدرسة فقط.'); return lock_(function () { const V = get_(k) || { items: [] }; V.items = V.items.filter(function (x) { return x.id !== a.del; }); put_(k, V); return { ok: true }; }); }
      return { items: (get_(k) || { items: [] }).items, can: canW, del: !!adm || isRole_(t, 'principal'), hosts: canW ? hosts() : [] };
    }
    case 'dClean': { /* متابعة نظافة المدرسة */
      mustStaff(); const can = adm || caps.indexOf('clean') >= 0 || isDep_(t, adm); if (!can) throw new Error('ليست لديك صلاحية متابعة النظافة.');
      const mgr = adm || isDep_(t, adm);
      const d = okDate_(a.date || today_()), k = 'clean/' + d, who = adm ? 'مدير المدرسة' : sname_(t.sid);
      if (a.save) { if (d !== today_()) throw new Error('يُسجَّل التقييم في يومه فقط.'); return cleanSave_(a, who, t && t.sid ? t.sid : '', 'staff'); }
      if (a.wk) { if (!mgr) throw new Error('إدارة العمال للمدير والوكلاء.'); return lock_(function () { const W = get_('cleanw/main') || { list: [] }, x = a.wk;
          if (x.del) W.list = W.list.filter(function (w) { return w.id !== x.del; });
          else { const n = String(x.n || '').trim().slice(0, 60), ph = String(x.ph || '').replace(/\D/g, ''), fl = String(x.fl || '').trim().slice(0, 30); if (n.length < 3) throw new Error('اكتب اسم العامل.'); if (ph && !/^05\d{8}$/.test(ph)) throw new Error('رقم الجوال 10 أرقام يبدأ بـ 05.'); if (!fl) throw new Error('حدّد الدور الذي يشرف عليه.');
            const cur = x.id ? W.list.filter(function (w) { return w.id === x.id; })[0] : null;
            if (cur) { cur.n = n; cur.ph = ph; cur.fl = fl; if (x.newCode) cur.code = rnd_(8, 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789'); }
            else W.list.push({ id: 'w' + Date.now().toString(36), n: n, ph: ph, fl: fl, code: rnd_(8, 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789') }); }
          put_('cleanw/main', W); return { ok: true }; }); }
      if (a.pool) { if (!mgr) throw new Error('للمدير والوكلاء.'); return lock_(function () { const P = get_('cleanp/main') || { list: [] }, x = a.pool;
          if (x.del) P.list = P.list.filter(function (e) { return !(e.st === x.del && e.who === x.who); });
          else { const f = findStu_(String(x.st || '')); if (!f) throw new Error('الطالب غير موجود.'); const who = x.who === 'p' ? 'p' : 's'; if (!P.list.some(function (e) { return e.st === f.s.i && e.who === who; })) P.list.push({ st: f.s.i, who: who }); }
          put_('cleanp/main', P); return { ok: true }; }); }
      if (a.del) { if (!adm && !isDep_(t, adm)) throw new Error('الحذف للمدير والوكلاء.'); return lock_(function () { const C = get_(k) || { rounds: [] }; C.rounds = C.rounds.filter(function (x) { return x.id !== a.del; }); put_(k, C); return { ok: true }; }); }
      const days = [], base = new Date(d + 'T12:00:00'); for (let i = 29; i >= 0; i--) { const x = new Date(base.getTime() - i * 864e5), ds = Utilities.formatDate(x, TZ, 'yyyy-MM-dd'), C = get_('clean/' + ds); if (!C || !(C.rounds || []).length) continue;
        const ag = {}; C.rounds.forEach(function (r) { Object.keys(r.items).forEach(function (z) { ag[z] = ag[z] || [0, 0]; ag[z][0] += r.items[z].s; ag[z][1]++; }); });
        const av = {}; let tt = 0, nn = 0; Object.keys(ag).forEach(function (z) { av[z] = Math.round(ag[z][0] / ag[z][1] * 10) / 10; tt += ag[z][0]; nn += ag[z][1]; }); days.push({ d: ds, av: av, all: Math.round(tt / nn * 10) / 10, n: C.rounds.length }); }
      const W = (get_('cleanw/main') || {}).list || [], P = (get_('cleanp/main') || {}).list || [], ev0 = cleanEvalToday_(), nmOf = function (e) { const f = findStu_(e.st); return f ? { st: e.st, who: e.who, n: f.s.n, c: f.c.id } : null; };
      let next = []; if (P.length) { const i0 = schoolDayIdx_(today_()); next = [1, 2, 3, 4].map(function (k) { return nmOf(P[(i0 + k) % P.length]); }).filter(Boolean); }
      return { rounds: (get_(k) || { rounds: [] }).rounds, days: days, del: mgr, mgr: mgr, workers: W.map(function (w) { return mgr ? w : { id: w.id, n: w.n, fl: w.fl, ph: w.ph }; }), pool: mgr ? P.map(nmOf).filter(Boolean) : [], evalToday: ev0 ? nmOf(ev0) : null, evalNext: mgr ? next : [] };
    }
    case 'dSEval': { /* التقويم المدرسي الذاتي */
      mustStaff(); const S = get_('seval/main') || { r: {}, st: {}, dc: {}, pub: false, team: [] };
      const inTeam = t && t.sid && (S.team || []).indexOf(t.sid) >= 0;
      const PL = S.plan || null, plPub = !!(PL && PL.pub);
      if (!adm && !S.pub && !plPub) throw new Error('هذه الأداة غير متاحة حاليًا.');
      const myR = []; if (t && t.sid) { const R0 = (get_('staff/' + t.sid) || {}).roles || []; if (R0.indexOf('principal') >= 0) myR.push('principal'); if (R0.some(function (q) { return /^deputy/.test(q); })) myR.push('deputy'); ['counselor', 'activity', 'health'].forEach(function (k) { if (R0.indexOf(k) >= 0) myR.push(k); }); if (!myR.length) myR.push('teacher'); if (inTeam) myR.push('team'); }
      const mineP = function (it) { return adm || inTeam || (t && t.sid && ((it.sids || []).indexOf(t.sid) >= 0 || (!(it.sids || []).length && it.roles.some(function (r) { return myR.indexOf(r) >= 0; })))); };
      if (a.ext) { if (!adm) throw new Error('للمدير فقط.'); return lock_(function () { const X = get_('seval/main') || { r: {}, st: {}, dc: {}, pub: false, team: [] }, E = a.ext;
          if (!E || !Array.isArray(E.ind) || !E.meta) throw new Error('ملف غير صالح.');
          X.ext = { meta: E.meta, ind: E.ind.slice(0, 120), fid: /^f[0-9a-f]{14}$/.test(a.fid || '') ? a.fid : '', at: today_() };
          X.plan = { pub: false, items: (E.plan || []).slice(0, 120).map(function (it) { return { id: String(it.id).slice(0, 20), c: String(it.c), t: String(it.t).slice(0, 300), p: Number(it.p) || 0, pri: it.pri, roles: (it.roles || []).slice(0, 6), sids: [], target: Number(it.target) || 90, acts: (it.acts || []).map(String).slice(0, 10), evd: String(it.evd || '').slice(0, 300), tools: (it.tools || []).slice(0, 4), due: '', st: 'n', prog: 0, log: [] }; }) };
          put_('seval/main', X); return { ok: true, data: X }; }); }
      if (a.pitem || 'ppub' in a) { if (!adm) throw new Error('للمدير فقط.'); return lock_(function () { const X = get_('seval/main') || {}; if (!X.plan) throw new Error('لا توجد خطة.');
          if ('ppub' in a) X.plan.pub = !!a.ppub;
          if (a.pitem) { const it = X.plan.items.filter(function (y) { return y.id === a.pitem.id; })[0]; if (!it) throw new Error('البند غير موجود.'); const u = a.pitem;
            if (u.roles) it.roles = u.roles.slice(0, 6); if (u.sids) it.sids = u.sids.map(String).slice(0, 12); if ('due' in u) it.due = String(u.due || '').slice(0, 10); if ('target' in u) it.target = Math.max(0, Math.min(100, Number(u.target) || 0));
            if (u.acts) it.acts = u.acts.map(String).filter(Boolean).slice(0, 10); if (u.st) it.st = u.st; if ('prog' in u) it.prog = Math.max(0, Math.min(100, Number(u.prog) || 0)); if (u.ok) { it.st = 'ok'; it.prog = 100; it.log.push({ at: today_(), by: 'مدير المدرسة', txt: '✅ اعتمد المدير إنجاز البند.' }); } }
          put_('seval/main', X); return { ok: true, data: X }; }); }
      if (a.plog) { return lock_(function () { const X = get_('seval/main') || {}, P2 = X.plan; if (!P2 || (!adm && !P2.pub)) throw new Error('الخطة غير متاحة.'); const it = P2.items.filter(function (y) { return y.id === a.plog.id; })[0]; if (!it) throw new Error('البند غير موجود.'); if (!mineP(it)) throw new Error('هذا البند ليس من اختصاصك.');
          const L = a.plog, txt = String(L.txt || '').trim().slice(0, 800); if (!txt) throw new Error('اكتب الإجراء المنفّذ.');
          it.log.push({ at: today_(), by: adm ? 'مدير المدرسة' : sname_(t.sid), txt: txt, f: /^f[0-9a-f]{14}$/.test(L.f || '') ? L.f : '', fn: String(L.fn || '').slice(0, 80) });
          if ('prog' in L) it.prog = Math.max(0, Math.min(100, Number(L.prog) || 0)); if (L.st && ['n', 'w', 'd'].indexOf(L.st) >= 0 && it.st !== 'ok') it.st = L.st;
          put_('seval/main', X); if (!adm) { const e = ev_(today_()); log_(e, 'seval', '🧾 خطة التحسين: ' + sname_(t.sid) + ' سجّل إجراءً في المؤشر ' + it.c + ' (' + it.prog + '%)', ['admin'], {}); put_('ev/' + today_(), e); }
          return { ok: true, item: it }; }); }
      if (a.rate || a.doc || a.step || 'pub' in a || a.team) { if (!adm) throw new Error('للمدير فقط.'); return lock_(function () { const X = get_('seval/main') || { r: {}, st: {}, dc: {}, pub: false, team: [] };
          if (a.rate) { const c = String(a.rate.c || ''); if (!/^[1-4]-\d-\d-\d$/.test(c)) throw new Error('مؤشر غير صالح.'); const o = X.r[c] || {}; if ('s' in a.rate) o.s = Math.max(0, Math.min(4, Number(a.rate.s) || 0)); if ('n' in a.rate) o.n = String(a.rate.n || '').slice(0, 1000); o.at = today_(); X.r[c] = o; }
          if (a.doc) X.dc[String(a.doc.id).slice(0, 10)] = !!a.doc.v;
          if (a.step) X.st[String(a.step.id).slice(0, 5)] = a.step.v ? { at: today_() } : 0;
          if ('pub' in a) X.pub = !!a.pub; if (a.team) X.team = (a.team || []).map(String).slice(0, 12);
          put_('seval/main', X); return { ok: true, data: X }; }); }
      const roles = []; if (t && t.sid) { const me = get_('staff/' + t.sid) || {}, R0 = me.roles || []; if (R0.indexOf('principal') >= 0) roles.push('principal'); if (R0.some(function (q) { return /^deputy/.test(q); })) roles.push('deputy'); if (R0.indexOf('counselor') >= 0) roles.push('counselor'); if (R0.indexOf('activity') >= 0) roles.push('activity'); if (R0.indexOf('health') >= 0) roles.push('health'); roles.push('teacher'); if (inTeam) roles.push('team'); }
      const cs = classes_(); let stuN = 0; Object.keys(cs).forEach(function (k) { stuN += (cs[k].list || []).length; });
      if (!adm && !S.pub) return { planOnly: true, adm: false, plan: { items: (PL.items || []).filter(mineP), pub: true }, myRoles: myR };
      if (!adm && S.plan) { S.plan = { pub: plPub, items: plPub ? S.plan.items.filter(mineP) : [] }; delete S.ext; }
      return { data: S, adm: !!adm, myRoles: roles, stuN: stuN, clsN: Object.keys(cs).length, tN: Object.keys(coll_('staff')).length };
    }
    case 'dVoice': { /* صوتك يصل */
      mustStaff(); const c = vcfg_(), open = vOpen_(c);
      if (a.cfg) { if (!adm) throw new Error('للمدير فقط.'); return lock_(function () { const C = vcfg_(), x = a.cfg;
          if (x.newRound || !C.rid) { if (C.rid) C.hist.unshift({ rid: C.rid, name: C.name, from: C.from, to: C.to }); C.rid = 'r' + Date.now().toString(36); }
          C.name = String(x.name || 'صوتك يصل').slice(0, 60); C.from = String(x.from || '').slice(0, 16); C.to = String(x.to || '').slice(0, 16); if (C.from && C.to && C.from > C.to) throw new Error('وقت البداية بعد النهاية.');
          C.on = !!x.on; C.cm = !!x.cm; C.tracks = { st: !!(x.tracks || {}).st, sa: !!(x.tracks || {}).sa, ta: !!(x.tracks || {}).ta };
          if (x.q) ['st', 'sa', 'ta'].forEach(function (k) { const L = (x.q[k] || []).map(function (q) { return String(q || '').trim().slice(0, 140); }).filter(Boolean).slice(0, 12); if (L.length) C.q[k] = L; });
          put_('voice/cfg', C); return { ok: true }; }); }
      const me = t && t.sid ? t.sid : '', admins = vAdmins_(), allowed = {};
      if (me && c.tracks.ta) admins.forEach(function (x) { if (x.sid !== me) allowed[x.sid] = 'ta'; });
      if (a.save) { if (!open || !c.tracks.ta) throw new Error('التقييم غير متاح الآن.'); if (!me) throw new Error('التقييم من حساب المنسوب.'); return vSave_(c, 'sid:' + me, 't', a, allowed); }
      const mine = me ? [me] : (adm ? admins.filter(function (x) { return x.role === 'principal'; }).map(function (x) { return x.sid; }) : []);
      const rid = String(a.rid || c.rid || ''), rounds = (c.rid ? [{ rid: c.rid, name: c.name, from: c.from, to: c.to }] : []).concat(c.hist);
      const res = rid ? vResults_(rid, mine, c) : {}, S = coll_('staff');
      const o = { open: open, name: c.name || 'صوتك يصل', from: c.from, to: c.to, rid: rid, rounds: rounds, min: V_MIN, cm: !!c.cm, tracks: c.tracks,
        res: mine.map(function (sid) { return { sid: sid, n: (S[sid] || {}).name || '', r: res[sid] }; }),
        rate: open && c.tracks.ta && me ? { q: c.q.ta, list: admins.filter(function (x) { return allowed[x.sid]; }), done: vDone_(c, 'sid:' + me) } : null, adm: !!adm };
      if (adm) { o.cfg = { name: c.name || '', from: c.from || '', to: c.to || '', on: !!c.on, cm: !!c.cm, tracks: c.tracks, q: c.q, rid: c.rid || '' };
        if (c.rid) { const all = coll_('vv'); let ns = 0, nt = 0; Object.keys(all).forEach(function (k) { if (k.indexOf(c.rid + '_') === 0) { if ((all[k] || {}).g === 't') nt++; else ns++; } }); const cs = classes_(); let stu = 0; Object.keys(cs).forEach(function (k) { stu += (cs[k].list || []).length; }); o.part = { s: ns, t: nt, stu: stu, staff: Object.keys(S).length }; } }
      return o;
    }
    case 'dProf': { /* الصورة الشخصية والتوقيع للمنسوب */
      if (a.set) { if (!t || !t.sid) throw new Error('للمنسوبين فقط.'); return lock_(function () { const k = 'prof/' + t.sid, P = get_(k) || {}; ['photo', 'sig'].forEach(function (z) { if (a[z] !== undefined) { const v = String(a[z] || ''); if (v && !/^data:image\/(png|jpeg|webp);base64,/.test(v)) throw new Error('صورة غير صالحة.'); P[z] = v; } }); put_(k, P); return { ok: true, prof: P }; }); }
      if (!t && !adm) throw new Error('انتهت الجلسة، ادخل مرة أخرى.'); limit_('pf' + (t && (t.sid || t.st || t.wid) || 'a'), 120, 600);
      const sid = String(a.sid || (t && t.sid) || ''); return { prof: get_('prof/' + sid) || {} };
    }
    case 'dCert': {
      mustStaff(); const tS = a.tsid ? String(a.tsid) : '', tsf = tS ? get_('staff/' + tS) : null; if (tS && !tsf) throw new Error('المنسوب غير موجود.'); const f = tS ? { s: { n: tsf.name }, c: { name: '' } } : findStu_(a.stu); if (!f) throw new Error('الطالب غير موجود.');
      return lock_(function () { const k = tS ? 'certt/' + tS : 'cert/' + a.stu, L = get_(k) || { list: [] };
        if (a.del) { L.list = L.list.filter(function (x) { return !(x.id === a.del && (adm || x.bySid === (t && t.sid))); }); put_(k, L); return { ok: true }; }
        const r = { id: Utilities.getUuid().slice(0, 8), title: String(a.title || 'شهادة شكر وتقدير').slice(0, 80), reason: String(a.reason || '').slice(0, 400), byN: adm ? 'مدير المدرسة' : sname_(t.sid), bySid: t ? t.sid : '', at: Date.now(), d: today_(), st: adm ? 'ok' : 'pending' };
        if (adm) r.okAt = Date.now();
        L.list.unshift(r); put_(k, L); const e = ev_(today_());
        if (adm) log_(e, 'cert', tS ? 'شهادة شكر وتقدير لكم: ' + r.title : 'شهادة شكر وتقدير لابنكم ' + f.s.n + ': ' + r.title, tS ? ['sid:' + tS] : ['p:' + a.stu, 's:' + a.stu], tS ? {} : { stu: a.stu });
        else log_(e, 'certreq', 'طلب اعتماد شهادة شكر: ' + f.s.n + ' — من ' + r.byN, ['certok'], {});
        put_('ev/' + today_(), e); return { ok: true, cert: r }; });
    }
    case 'dCertOk': {
      if (!adm) throw new Error('الاعتماد لمدير المدرسة.'); const tS = a.tsid ? String(a.tsid) : '', f = tS ? { s: { n: sname_(tS) } } : findStu_(a.stu); if (!f) throw new Error('الطالب غير موجود.');
      return lock_(function () { const k = tS ? 'certt/' + tS : 'cert/' + a.stu, L = get_(k) || { list: [] }, r = L.list.filter(function (x) { return x.id === a.id; })[0]; if (!r) throw new Error('غير موجود.');
        r.st = a.v === 'no' ? 'no' : 'ok'; r.okAt = Date.now(); r.note = String(a.note || '').slice(0, 200); put_(k, L); const e = ev_(today_());
        if (r.st === 'ok') log_(e, 'cert', tS ? 'شهادة شكر وتقدير لكم: ' + r.title : 'شهادة شكر وتقدير لابنكم ' + f.s.n + ': ' + r.title, tS ? ['sid:' + tS] : ['p:' + a.stu, 's:' + a.stu], tS ? {} : { stu: a.stu });
        log_(e, 'certreq', (r.st === 'ok' ? 'اعتمد المدير شهادة ' : 'لم يعتمد المدير شهادة ') + f.s.n, ['sid:' + r.bySid], {}); put_('ev/' + today_(), e); return { ok: true }; });
    }
    case 'dCertList': { mustStaff(); const all = coll_('cert'), o = []; Object.keys(all).forEach(function (stu) { (all[stu].list || []).forEach(function (x) { if (adm || x.bySid === (t && t.sid) || caps.indexOf('view') >= 0) o.push(Object.assign({ stu: stu }, x)); }); }); const tc = coll_('certt'); Object.keys(tc).forEach(function (s0) { (tc[s0].list || []).forEach(function (x) { if (adm || x.bySid === (t && t.sid) || caps.indexOf('view') >= 0 || (s0 === (t && t.sid) && x.st === 'ok')) o.push(Object.assign({ tsid: s0 }, x)); }); }); o.sort(function (p, q) { return q.at - p.at; }); return { list: o.slice(0, 500) }; }
    case 'dExempt': { if (caps.indexOf('admin') < 0) need_(caps, 'tabs'); return lock_(function () { const c = dcfg_(); c.exempt = (a.list || []).map(String).slice(0, 80); put_('dcfg/main', c); return { ok: true, exempt: c.exempt }; }); }
    case 'dRegProc': {
      if (caps.indexOf('admin') < 0 && caps.indexOf('exc') < 0 && caps.indexOf('view') < 0) throw new Error('ليست لديك صلاحية.');
      if (a.list) { const all = coll_('regp'), o = {}; Object.keys(all).forEach(function (k) { o[k] = all[k].list || []; }); return { procs: o, steps: dcfg_().regSteps || null }; }
      if (a.steps) { if (caps.indexOf('admin') < 0 && caps.indexOf('exc') < 0) throw new Error('ليست لديك صلاحية.'); return lock_(function () { const c = dcfg_(); c.regSteps = a.steps; put_('dcfg/main', c); return { ok: true }; }); }
      const f = findStu_(a.stu); if (!f) throw new Error('الطالب غير موجود.');
      return lock_(function () { const k = 'regp/' + a.stu, L = get_(k) || { list: [] };
        if (a.del) L.list = L.list.filter(function (x) { return x.id !== a.del; });
        else { const r = { id: Utilities.getUuid().slice(0, 8), d: today_(), kind: String(a.kind || 'abs'), act: String(a.act || '').slice(0, 200), note: String(a.note || '').slice(0, 1500), n: String(a.n || ''), byN: adm ? 'مدير المدرسة' : sname_(t.sid), at: Date.now() }; L.list.unshift(r);
          if (a.ref) r.ref = 1; const e = ev_(today_()); if (a.notify) log_(e, 'reg', 'إجراء مواظبة لابنكم ' + f.s.n + ': ' + r.act, ['p:' + a.stu], { stu: a.stu }); if (a.ref) log_(e, 'reg', 'إحالة للموجه الطلابي لكثرة الغياب: ' + f.s.n + ' — ' + f.c.name + ' (' + r.act + ')', ['counselor'], { stu: a.stu }); put_('ev/' + today_(), e); }
        put_(k, L); return { ok: true, list: L.list }; });
    }
    case 'dBeh': {
      mustStaff(); const isC = isRole_(t, 'counselor'), canRec = caps.indexOf('admin') >= 0 || caps.indexOf('beh') >= 0, isPr = adm || isRole_(t, 'principal'), canView = canRec || isC || caps.indexOf('view') >= 0 || isPr;
      const me = adm ? 'مدير المدرسة' : sname_(t.sid), sid = adm ? '' : String(t.sid || ''), cf = dcfg_();
      const S = function (v, n) { return String(v == null ? '' : v).slice(0, n || 300); };
      if (a.list) { const all = coll_('beh'), o = [], comp = {}, pled = {}; Object.keys(all).forEach(function (stu) { const D0 = all[stu]; (D0.list || []).forEach(function (x) { if (canView || x.bySid === sid) o.push(Object.assign({ stu: stu }, x)); }); if (canView) { if ((D0.comp || []).length) comp[stu] = D0.comp; if (D0.pled) pled[stu] = D0.pled; } }); o.sort(function (p, q) { return q.at - p.at; });
        return { list: o, comp: comp, pled: pled, term: cf.termFrom || '', roles: { rec: canRec, couns: isC, prin: isPr, view: canView, me: sid } }; }
      if (a.term !== undefined) { if (!canRec && !isPr) throw new Error('ليست لديك صلاحية.'); return lock_(function () { const c = dcfg_(); c.termFrom = okDate_(a.term || today_()); put_('dcfg/main', c); return { ok: true }; }); }
      const f = findStu_(a.stu); if (!f) throw new Error('الطالب غير موجود.');
      return lock_(function () { const k = 'beh/' + a.stu, L = get_(k) || { list: [] }; L.list = L.list || []; L.comp = L.comp || [];
        const note = function (txt, aud) { const e = ev_(today_()); log_(e, 'beh', txt, aud, { stu: a.stu }); put_('ev/' + today_(), e); };
        const find = function (id) { const r = L.list.filter(function (x) { return x.id === id; })[0]; if (!r) throw new Error('الحالة غير موجودة.'); return r; };
        if (a.add) { const x = a.add || {}; const deg = Math.min(5, Math.max(1, Number(x.deg || 1)));
          if (!String(x.type || '').trim()) throw new Error('حدد المشكلة السلوكية.');
          const byT = !canRec; if (byT && !t.sid) throw new Error('ليست لديك صلاحية.');
          const r = { id: Utilities.getUuid().slice(0, 8), d: okDate_(x.d || today_()), cat: ['s', 'h', 'e'].indexOf(x.cat) >= 0 ? x.cat : 's', art: Number(x.art || 0), deg: deg, type: S(x.type, 300), desc: S(x.desc, 1200), place: S(x.place, 120), rep: Math.max(1, Math.min(4, Number(x.rep || 1))), proc: (Array.isArray(x.proc) ? x.proc : []).slice(0, 14).map(function (z) { return S(z, 600); }), ded: byT ? 0 : Math.max(0, Math.min(15, Number(x.ded || 0))), tproc: Math.max(0, Math.min(3, Number(x.tproc || 0))), byN: me, bySid: sid, byRole: byT ? 't' : 'd', at: Date.now(), st: byT ? 'reported' : (['open', 'counsel', 'committee', 'closed'].indexOf(x.st) >= 0 ? x.st : 'open'), notify: !byT && !!x.notify, log: [{ at: Date.now(), byN: me, txt: byT ? 'رصد المعلم للمشكلة السلوكية وإحالتها لإدارة المدرسة' : 'تسجيل المشكلة وتطبيق ' + ['الإجراء الأول', 'الإجراء الثاني', 'الإجراء الثالث', 'الإجراء الرابع'][Math.max(1, Math.min(4, Number(x.rep || 1))) - 1] }], treat: [] };
          L.list.unshift(r); put_(k, L);
          if (byT) note('رصد مشكلة سلوكية (الدرجة ' + deg + ') من ' + me + ': ' + f.s.n + ' — ' + f.c.name, ['beh']);
          else { if (r.st === 'counsel' || r.proc.join(' ').indexOf('الموجه الطلابي') >= 0) note('إحالة للموجه الطلابي: ' + f.s.n + ' — مشكلة سلوكية من الدرجة ' + deg, ['counselor']); if (r.notify) note('إشعار بمشكلة سلوكية لابنكم ' + f.s.n + ' (الدرجة ' + deg + ')' + (r.ded ? ' وحسم ' + r.ded + ' من درجات السلوك الإيجابي مع إتاحة فرص التعويض' : ''), ['p:' + a.stu]); }
          return { ok: true, id: r.id }; }
        if (a.upd) { const r = find(a.id), P = a.upd || {};
          const own = r.bySid === sid && r.st === 'reported';
          if (!canRec && !isC && !isPr && !own) throw new Error('ليست لديك صلاحية.');
          if (canRec || own) { ['type', 'desc', 'place'].forEach(function (z) { if (P[z] !== undefined) r[z] = S(P[z], z === 'desc' ? 1200 : 300); }); }
          if (canRec) { if (P.deg) r.deg = Math.min(5, Math.max(1, Number(P.deg))); if (P.art !== undefined) r.art = Number(P.art); if (P.cat) r.cat = P.cat; if (P.rep) r.rep = Math.max(1, Math.min(4, Number(P.rep))); if (P.proc) r.proc = P.proc.slice(0, 14).map(function (z) { return S(z, 600); }); if (P.ded !== undefined) r.ded = Math.max(0, Math.min(15, Number(P.ded))); if (P.d) r.d = okDate_(P.d);
            if (P.inv) r.inv = { d: okDate_(P.inv.d || today_()), tm: S(P.inv.tm, 10), why: S(P.inv.why, 400), at: Date.now(), reply: '' };
            if (P.notify && !r.notify) { r.notify = true; note('إشعار بمشكلة سلوكية لابنكم ' + f.s.n + ' (الدرجة ' + r.deg + ')' + (r.ded ? ' وحسم ' + r.ded + ' من درجات السلوك الإيجابي مع إتاحة فرص التعويض' : ''), ['p:' + a.stu]); }
            if (P.inv) note('دعوة ولي أمر الطالب ' + f.s.n + ' لمقابلة إدارة المدرسة يوم ' + r.inv.d + (r.inv.tm ? ' الساعة ' + r.inv.tm : ''), ['p:' + a.stu]); }
          if (canRec || isC) { if (P.st && ['open', 'counsel', 'committee', 'closed'].indexOf(P.st) >= 0 && (canRec || P.st !== 'open')) { if (P.st === 'counsel' && r.st !== 'counsel') note('إحالة للموجه الطلابي: ' + f.s.n + ' — مشكلة سلوكية من الدرجة ' + r.deg, ['counselor']); if (P.st === 'committee' && r.st !== 'committee') note('إحالة حالة إلى لجنة التوجيه الطلابي: ' + f.s.n, ['counselor', 'beh']); r.st = P.st; }
            if (P.plan) r.plan = { st: S(P.plan.st, 1200), ant: S(P.plan.ant, 800), con: S(P.plan.con, 800), gain: S(P.plan.gain, 800), prev: S(P.plan.prev, 800), goal: S(P.plan.goal, 800), steps: (P.plan.steps || []).slice(0, 6).map(function (z) { return S(z, 300); }), from: okDate_(P.plan.from || today_()), to: P.plan.to ? okDate_(P.plan.to) : '', ev1: S(P.plan.ev1, 400), ev2: S(P.plan.ev2, 400), ev3: S(P.plan.ev3, 400), byN: me, at: Date.now() };
            if (P.com) { const C = r.com || {}; r.com = { d: okDate_(P.com.d || today_()), items: S(P.com.items, 1200), cls: S(P.com.cls, 400), dec: S(P.com.dec, 2000), mem: (P.com.mem || []).slice(0, 8).map(function (m) { return { n: S(m.n, 80), j: S(m.j, 80), r: S(m.r, 40) }; }), ok: C.ok || 0, okN: C.okN || '', byN: me, at: Date.now() }; }
            if (P.treat && String(P.treat).trim()) { r.treat = r.treat || []; r.treat.push({ d: today_(), txt: S(P.treat, 1200), byN: me, at: Date.now() }); } }
          if (P.comOk) { if (!isPr) throw new Error('اعتماد توصيات اللجنة لمدير المدرسة.'); if (!r.com) throw new Error('لا يوجد محضر للجنة.'); r.com.ok = Date.now(); r.com.okN = me; }
          if (P.log) { r.log = r.log || []; r.log.push({ at: Date.now(), byN: me, txt: S(P.log, 300) }); r.log = r.log.slice(-40); }
          put_(k, L); return { ok: true }; }
        if (a.del) { const r = find(a.del); if (!canRec && !(r.bySid === sid && r.st === 'reported')) throw new Error('ليست لديك صلاحية.'); L.list = L.list.filter(function (x) { return x.id !== a.del; }); put_(k, L); return { ok: true }; }
        if (a.comp) { if (!canRec && !isC && !isPr) throw new Error('رصد السلوك المتميز وفرص التعويض لإدارة المدرسة ولجنة التوجيه الطلابي.'); const x = a.comp; const r = { id: Utilities.getUuid().slice(0, 8), d: okDate_(x.d || today_()), kind: x.kind === 'comp' ? 'comp' : 'ex', l: S(x.l, 300), pts: Math.max(1, Math.min(6, Number(x.pts || 2))), ev: S(x.ev, 400), prob: S(x.prob, 300), byN: me, at: Date.now() }; L.comp.unshift(r); put_(k, L); note((r.kind === 'comp' ? 'تعويض درجات السلوك لابنكم ' : 'سلوك متميز لابنكم ') + f.s.n + ': ' + r.l + ' (+' + r.pts + ')', ['p:' + a.stu]); return { ok: true }; }
        if (a.compDel) { if (!canRec && !isPr) throw new Error('ليست لديك صلاحية.'); L.comp = L.comp.filter(function (x) { return x.id !== a.compDel; }); put_(k, L); return { ok: true }; }
        if (a.pledPaper) { if (!canRec) throw new Error('ليست لديك صلاحية.'); L.pled = L.pled || {}; L.pled.paper = a.pledPaper === 'x' ? 0 : Date.now(); put_(k, L); return { ok: true }; }
        throw new Error('عملية غير معروفة.'); });
    }
    case 'dBehP': {
      if (!t || (t.role !== 'p' && t.role !== 's')) throw new Error('هذه العملية لولي الأمر أو الطالب.');
      return lock_(function () { const k = 'beh/' + t.st, L = get_(k) || { list: [] }; L.list = L.list || [];
        if (a.pledge) { L.pled = L.pled || {}; L.pled[t.role] = Date.now(); if (t.role === 's' && a.sig) { const sg = sigOk_(a.sig); if (sg) { const SP = get_('sprof/' + t.st) || {}; SP.sig = sg; put_('sprof/' + t.st, SP); L.pled.sigs = 1; } } if (t.role === 'p') { L.pled.ph = String(a.ph || '').slice(0, 20); L.pled.ph2 = String(a.ph2 || '').slice(0, 20); L.pled.work = String(a.work || '').slice(0, 80); } put_(k, L); if (t.role === 'p') [a.ph, a.ph2].forEach(function (v) { if (ph9_(v)) { try { famApi_('stuFamPh', { ph: v }, t); } catch (e) {} } }); return { ok: true }; }
        const r = L.list.filter(function (x) { return x.id === a.id && x.notify; })[0]; if (!r) throw new Error('غير موجود.');
        if (a.ack) r.ack = Date.now();
        if (a.reply && r.inv) { r.inv.reply = a.reply === 'chg' ? 'chg' : 'ok'; r.inv.rd = a.reply === 'chg' ? okDate_(a.rd || today_()) : ''; r.inv.rt = String(a.rt || '').slice(0, 10); r.inv.rat = Date.now(); const f = findStu_(t.st); const e = ev_(today_()); log_(e, 'beh', 'رد ولي أمر ' + (f ? f.s.n : '') + ' على الدعوة: ' + (r.inv.reply === 'ok' ? 'سيحضر في الموعد' : 'يطلب تغيير الموعد إلى ' + r.inv.rd + ' ' + r.inv.rt), ['beh'], { stu: t.st }); put_('ev/' + today_(), e); }
        put_(k, L); return { ok: true }; });
    }
    case 'dFam': {
      mustStaff(); if (caps.indexOf('admin') < 0 && !isRole_(t, 'counselor')) throw new Error('برامج الأسرة من مهام التوجيه الطلابي.');
      return lock_(function () { const F = get_('fam/main') || { list: [] };
        if (a.del) F.list = F.list.filter(function (x) { return x.id !== a.del; });
        else { const x = a.item || {}; if (!String(x.title || '').trim()) throw new Error('اكتب عنوان البرنامج.'); const r = { id: x.id || Utilities.getUuid().slice(0, 8), title: String(x.title).slice(0, 120), date: String(x.date || ''), time: String(x.time || ''), place: String(x.place || '').slice(0, 120), method: String(x.method || '').slice(0, 60), desc: String(x.desc || '').slice(0, 800), link: /^https?:\/\//.test(x.link || '') ? String(x.link).slice(0, 300) : '' }; const i = F.list.findIndex(function (y) { return y.id === r.id; }); if (i >= 0) F.list[i] = r; else { F.list.unshift(r); const e = ev_(today_()); log_(e, 'fam', 'برنامج أسري جديد: ' + r.title + (r.date ? ' — ' + r.date : ''), ['parents'], {}); put_('ev/' + today_(), e); } }
        put_('fam/main', F); return { ok: true, fam: F.list }; });
    }
    case 'dAnnSet': {
      if (!annOK_(t, adm)) throw new Error('إرسال الإعلانات من صلاحية مدير المدرسة والوكلاء والموجهين الطلابيين ورائد النشاط والموجه الصحي.');
      return lock_(function () { const A = get_('ann/main') || { list: [] };
        const own = function (id) { const o = A.list.find(function (y) { return y.id === id; }); if (o && !adm && o.sid !== t.sid) throw new Error('يمكنك تعديل إعلاناتك فقط.'); };
        if (a.del) { own(a.del); A.list = A.list.filter(function (x) { return x.id !== a.del; }); }
        else { const x = a.item || {}; if (!String(x.text || '').trim()) throw new Error('اكتب نص الإعلان.'); if (x.id) own(x.id); const r = { id: x.id || Utilities.getUuid().slice(0, 8), text: String(x.text).slice(0, 300), from: String(x.from || ''), to: String(x.to || ''), aud: ['all', 'staff', 'fam'].indexOf(x.aud) >= 0 ? x.aud : 'all', color: String(x.color || 'gold').slice(0, 10), file: x.file && /^f[0-9a-f]{14}$/.test(String(x.file.id || '')) ? { id: String(x.file.id), name: String(x.file.name || 'مرفق').slice(0, 120), type: String(x.file.type || '').slice(0, 120) } : null, by: adm ? 'مدير المدرسة' : sname_(t.sid), sid: adm ? '' : String(t.sid || '') }; const i = A.list.findIndex(function (y) { return y.id === r.id; }); if (i >= 0) A.list[i] = r; else A.list.unshift(r); A.list = A.list.slice(0, 50); }
        put_('ann/main', A); return { ok: true, list: A.list }; });
    }
    case 'dAnnList': { if (!annOK_(t, adm)) throw new Error('ليست لديك صلاحية.'); return { list: (get_('ann/main') || { list: [] }).list, mine: adm ? '*' : String(t.sid || '') }; }
    case 'dCircSave': {
      if (caps.indexOf('admin') < 0 && caps.indexOf('circ') < 0) throw new Error('ليست لديك صلاحية لإصدار التعاميم.');
      return lock_(function () { const x = a.item || {}; if (!String(x.title || '').trim()) throw new Error('اكتب عنوان التعميم.');
        if (a.del) { del_('circ/' + a.del); return { ok: true }; }
        const id = x.id || ('c' + Date.now().toString(36)), old = get_('circ/' + id) || {};
        const sids = (Array.isArray(x.sids) ? x.sids : []).map(String).slice(0, 200); if (!sids.length) throw new Error('اختر المعنيين بالتعميم.');
        const r = { id: id, title: String(x.title).slice(0, 160), no: String(x.no || '').slice(0, 40), date: String(x.date || today_()), body: String(x.body || '').slice(0, 3000), file: x.file || old.file || null, qr: /^https?:\/\//.test(x.qr || '') ? String(x.qr).slice(0, 500) : '', groups: (x.groups || []).slice(0, 30), sids: sids, by: old.by || (adm ? 'مدير المدرسة' : sname_(t.sid)), at: old.at || Date.now(), reads: old.reads || {} };
        put_('circ/' + id, r);
        if (!old.id) { const e = ev_(today_()); log_(e, 'circ', 'تعميم جديد: ' + r.title + (r.no ? ' (' + r.no + ')' : ''), sids.map(function (z) { return 'sid:' + z; }), {}); put_('ev/' + today_(), e); }
        return { ok: true, id: id }; });
    }
    case 'dCircs': {
      mustStaff(); const mgr = caps.indexOf('admin') >= 0 || caps.indexOf('circ') >= 0, me = t && t.sid, all = coll_('circ'), o = [];
      Object.keys(all).forEach(function (k) { const c = all[k]; if (mgr || (me && (c.sids || []).indexOf(me) >= 0)) { const x = Object.assign({}, c); if (!mgr) { x.read = !!(c.reads || {})[me]; delete x.reads; } o.push(x); } });
      o.sort(function (p, q) { return q.at - p.at; }); return { list: o, mgr: mgr };
    }
    case 'dCircRead': { if (!t || t.role !== 't') throw new Error('للمنسوبين.'); return lock_(function () { const c = get_('circ/' + a.id); if (!c || (c.sids || []).indexOf(t.sid) < 0) throw new Error('التعميم غير موجود.'); c.reads = c.reads || {}; if (!c.reads[t.sid]) { c.reads[t.sid] = Date.now(); put_('circ/' + a.id, c); } return { ok: true }; }); }
    case 'dBook': {
      mustStaff(); const d = okDate_(a.date), R = dcfg_().res, room = R[a.room]; if (!room) throw new Error('المرفق غير موجود.');
      const p = String(Number(a.p)); if (!(Number(p) >= 1 && Number(p) <= 7)) throw new Error('اختر الحصة.');
      return lock_(function () { const B = get_('bk/' + d) || {}; B[a.room] = B[a.room] || {};
        const cur = B[a.room][p], mgr = caps.indexOf('admin') >= 0 || (t && room.sup === t.sid);
        if (a.del) { if (!cur) return { ok: true, bk: B }; if (!mgr && !(t && cur.sid === t.sid)) throw new Error('لا يمكنك إلغاء حجز غيرك.'); delete B[a.room][p]; put_('bk/' + d, B); return { ok: true, bk: B }; }
        if (a.st && cur) { if (!mgr) throw new Error('للمشرف فقط.'); cur.st = a.st === 'ok' ? 'ok' : 'no'; cur.reply = String(a.reply || '').slice(0, 200); put_('bk/' + d, B); const e = ev_(today_()); log_(e, 'bk', (cur.st === 'ok' ? 'تم تأكيد حجز ' : 'تعذر حجز ') + room.n + ' يوم ' + d + ' الحصة ' + p, ['sid:' + cur.sid], {}); put_('ev/' + today_(), e); return { ok: true, bk: B }; }
        if (cur && !(t && cur.sid === t.sid)) throw new Error('المرفق محجوز في هذه الحصة لـ ' + shortN_(sname_(cur.sid)) + '.');
        if (!adm && room.subj !== '*') { const subj = teacherSubj_(t.sid); if (subj.indexOf(room.subj) < 0 && room.sup !== t.sid) throw new Error(room.n + ' مخصص لمعلمي ' + room.subj + '.'); }
        const who = adm ? (a.sid || '') : t.sid;
        B[a.room][p] = { sid: who, cls: String(a.cls || '').slice(0, 20), note: String(a.note || '').slice(0, 200), at: Date.now(), st: 'new' };
        put_('bk/' + d, B);
        if (room.sup) { const e = ev_(today_()); log_(e, 'bk', 'حجز ' + room.n + ': ' + shortN_(sname_(who)) + ' — ' + d + ' الحصة ' + p + (a.cls ? ' — فصل ' + a.cls : ''), ['sid:' + room.sup], {}); put_('ev/' + today_(), e); }
        return { ok: true, bk: B }; });
    }
    case 'dBookWeek': { mustStaff(); const o = {}; for (let i = 0; i < 5; i++) { const d = addDay_(okDate_(a.from), i); o[d] = get_('bk/' + d) || {}; } return { days: o, res: dcfg_().res }; }
    case 'dMnt': {
      mustStaff(); const mgr = caps.indexOf('admin') >= 0 || caps.indexOf('maint') >= 0;
      return lock_(function () { const M = get_('mnt/main') || { list: [] };
        if (a.list) return { list: mgr ? M.list : M.list.filter(function (x) { return t && x.sid === t.sid; }), mgr: mgr };
        if (a.set) { if (!mgr) throw new Error('للمشرف فقط.'); const r = M.list.filter(function (x) { return x.id === a.set; })[0]; if (!r) throw new Error('غير موجود.'); r.st = ['new', 'work', 'done'].indexOf(a.st) >= 0 ? a.st : r.st; r.reply = String(a.reply || r.reply || '').slice(0, 300); r.upd = Date.now(); put_('mnt/main', M); const e = ev_(today_()); log_(e, 'mnt', 'طلب الصيانة «' + r.what + '»: ' + ({ new: 'جديد', work: 'قيد التنفيذ', done: 'تم الإنجاز' })[r.st], ['sid:' + r.sid], {}); put_('ev/' + today_(), e); return { ok: true, list: M.list, mgr: mgr }; }
        if (a.del) { M.list = M.list.filter(function (x) { return !(x.id === a.del && (mgr || (t && x.sid === t.sid))); }); put_('mnt/main', M); return { ok: true, list: M.list, mgr: mgr }; }
        const x = a.item || {}; if (!String(x.what || '').trim()) throw new Error('صف المشكلة.');
        const r = { id: Utilities.getUuid().slice(0, 8), cat: String(x.cat || 'أخرى').slice(0, 30), what: String(x.what).slice(0, 300), place: String(x.place || '').slice(0, 100), urgent: !!x.urgent, file: x.file || null, sid: t ? t.sid : '', byN: adm ? 'مدير المدرسة' : sname_(t.sid), at: Date.now(), st: 'new' };
        M.list.unshift(r); M.list = M.list.slice(0, 500); put_('mnt/main', M);
        const sup = dcfg_().maint || []; const e = ev_(today_()); log_(e, 'mnt', (r.urgent ? '⚠ طارئ — ' : '') + 'طلب صيانة (' + r.cat + '): ' + r.what + (r.place ? ' — ' + r.place : ''), ['maint'], {}); put_('ev/' + today_(), e);
        return { ok: true, list: mgr ? M.list : M.list.filter(function (y) { return t && y.sid === t.sid; }), mgr: mgr }; });
    }
    case 'dCanteen': {
      mustStaff(); const mgr = caps.indexOf('admin') >= 0 || caps.indexOf('canteen') >= 0;
      if (a.save) { if (!mgr) throw new Error('للمشرف فقط.'); const d = okDate_(a.date); return lock_(function () { put_('cnt/' + d, { items: a.items || {}, note: String(a.note || '').slice(0, 500), file: a.file || null, by: adm ? 'مدير المدرسة' : sname_(t.sid), at: Date.now() }); return { ok: true }; }); }
      const m = load_(), o = {}; Object.keys(m.rows).forEach(function (k) { if (k.indexOf('cnt/') === 0) o[k.slice(4)] = m.rows[k].d; }); return { days: o, mgr: mgr };
    }
    case 'dImport': { /* استيراد الطلاب والجدول والمناوبة من ملفات Excel */
      if (!adm) throw new Error('للمدير فقط.');
      return lock_(function () {
        const r = { };
        if (a.students) {
          const old = classes_(), oldK = coll_('skey'), byName = {};
          Object.keys(old).forEach(function (c) { (old[c].list || []).forEach(function (s) { byName[nA_(s.n)] = { s: s, k: (oldK[c] || {})[s.i] }; }); });
          const used = allKeys_(), cls = {}, keys = {}; let seq = 0;
          Object.keys(old).forEach(function (c) { (old[c].list || []).forEach(function (s) { const n = Number(String(s.i).replace(/\D/g, '')); if (n > seq) seq = n; }); });
          a.students.forEach(function (x) {
            const g = Number(x.g), n = Number(x.n); if (!(g >= 1 && g <= 3 && n >= 1 && n <= 20) || !x.name) return;
            const id = String(g * 100 + n); cls[id] = cls[id] || { id: id, g: g, n: n, name: clsName_(g, n), list: [] }; keys[id] = keys[id] || {};
            const prev = byName[nA_(x.name)];
            const sid = prev ? prev.s.i : 'st' + ('0000' + (++seq)).slice(-4);
            cls[id].list.push({ i: sid, n: String(x.name).replace(/\s*-\s*$/, '').trim(), p: String(x.parent || '').replace(/\s*-\s*$/, '').trim(), ph: String(x.phone || '') });
            keys[id][sid] = prev && prev.k ? prev.k : { k: uKey_(used), pk: uKey_(used) };
          });
          const seen = {}; Object.keys(cls).forEach(function (c) { cls[c].list.forEach(function (s) { (seen[nA_(s.n)] = seen[nA_(s.n)] || []).push(c); }); });
          Object.keys(seen).forEach(function (nm) { const L = seen[nm]; if (L.length < 2) return; L.sort(function (p, q) { return cls[q].list.length - cls[p].list.length; }); const home = L[0], rec = cls[home].list.filter(function (s) { return nA_(s.n) === nm; })[0];
            L.slice(1).forEach(function (c) { const dup = cls[c].list.filter(function (s) { return nA_(s.n) === nm; }); cls[c].list = cls[c].list.filter(function (s) { return nA_(s.n) !== nm; }); dup.forEach(function (s) { if (s.i !== rec.i) delete keys[c][s.i]; else { keys[home][rec.i] = keys[home][rec.i] || keys[c][s.i]; delete keys[c][s.i]; } }); cls[c].ext = cls[c].ext || []; if (cls[c].ext.indexOf(rec.i) < 0) cls[c].ext.push(rec.i); }); });
          const allIds = {}; Object.keys(cls).forEach(function (c) { cls[c].list.forEach(function (s) { allIds[s.i] = 1; }); });
          Object.keys(old).forEach(function (c) { const ox = (old[c].ext || []).filter(function (i) { return allIds[i]; }); if (!ox.length) return; if (!cls[c]) { cls[c] = { id: c, g: old[c].g, n: old[c].n, name: old[c].name, list: [] }; keys[c] = {}; } cls[c].ext = cls[c].ext || []; ox.forEach(function (i) { if (cls[c].ext.indexOf(i) < 0 && !cls[c].list.some(function (s) { return s.i === i; })) cls[c].ext.push(i); }); });
          Object.keys(cls).forEach(function (c) { cls[c].list.sort(function (p, q) { return p.n.localeCompare(q.n, 'ar'); }); });
          Object.keys(old).forEach(function (c) { if (!cls[c]) { del_('cls/' + c); del_('skey/' + c); } });
          const e = []; Object.keys(cls).forEach(function (c) { e.push(['cls/' + c, cls[c]]); e.push(['skey/' + c, keys[c]]); }); putMany_(e);
          r.students = a.students.length; r.classes = Object.keys(cls).length;
        }
        if (a.ttab) {
          const sf = coll_('staff'), t = {}, miss = [];
          a.ttab.forEach(function (x, i) {
            const sid = matchStaff_(x.name, sf); if (!sid) miss.push(x.name);
            const s = sid ? sf[sid] : null;
            t[sid || ('x' + i)] = { name: x.name, sid: sid || '', subj: s ? subjOf_(s.job) : '', w: x.w };
          });
          put_('tt/main', { t: t, at: Date.now() }); r.tt = a.ttab.length; r.miss = miss;
        }
        if (a.duty) { put_('duty/main', a.duty); r.duty = true; }
        return r;
      });
    }
    case 'dTT': { if (!adm) throw new Error('للمدير فقط.'); return lock_(function () { const T = ttRaw_(); const x = T.t[a.key]; if (!x) throw new Error('غير موجود.'); if ('sid' in a) x.sid = a.sid; if ('subj' in a) x.subj = String(a.subj || ''); put_('tt/main', T); return { ok: true, tt: tt_() }; }); }
    case 'dTTMap': { if (!adm && !isDep_(t)) throw new Error('لمدير المدرسة والوكلاء.'); if (!a.set) return { map: get_('ttmap/cfg') || {}, codes: ttCodes_() };
      return lock_(function () { const C = ttCodes_(), cl = coll_('cls'), M = {}; Object.keys(a.set || {}).forEach(function (k) { const v = String(a.set[k] || ''); if (C[k] && v && v !== k && cl[v]) M[k] = v; }); put_('ttmap/cfg', M); return { ok: true, map: M, tt: tt_() }; }); }
    case 'dKeys': { if (!adm) throw new Error('للمدير فقط.'); return { skey: coll_('skey') }; }
    case 'dNewKey': { if (!adm) throw new Error('للمدير فقط.'); return lock_(function () { const f = findStu_(a.stu); if (!f) throw new Error('الطالب غير موجود.'); const K = get_('skey/' + f.c.id) || {}, u = allKeys_(); K[a.stu] = K[a.stu] || {}; K[a.stu][a.who === 'p' ? 'pk' : 'k'] = uKey_(u); put_('skey/' + f.c.id, K); return { ok: true, k: K[a.stu] }; }); }
    case 'dStu': { /* تعديل طالب / نقله / إضافة / حذف */
      if (!adm) throw new Error('للمدير فقط.');
      return lock_(function () {
        const cs = classes_(), u = allKeys_();
        let f = a.stu ? findStu_(a.stu) : null;
        if (a.del && f) { Object.keys(cs).forEach(function (k) { const E = cs[k].ext || []; if (E.indexOf(a.stu) >= 0) { cs[k].ext = E.filter(function (i) { return i !== a.stu; }); if (k !== f.c.id) put_('cls/' + k, cs[k]); } }); f.c.list = f.c.list.filter(function (s) { return s.i !== a.stu; }); put_('cls/' + f.c.id, f.c); const K = get_('skey/' + f.c.id) || {}; delete K[a.stu]; put_('skey/' + f.c.id, K); return { ok: true }; }
        const to = String(a.cls || (f ? f.c.id : '')); if (!cs[to]) { const g = Math.floor(Number(to) / 100), n = Number(to) % 100; if (!(g >= 1 && g <= 3 && n >= 1)) throw new Error('الفصل غير صحيح.'); cs[to] = { id: to, g: g, n: n, name: clsName_(g, n), list: [] }; }
        let rec, keys;
        if (f) { rec = f.s; f.c.list = f.c.list.filter(function (s) { return s.i !== a.stu; }); if (f.c.id !== to) { put_('cls/' + f.c.id, f.c); const K = get_('skey/' + f.c.id) || {}; keys = K[a.stu]; delete K[a.stu]; put_('skey/' + f.c.id, K); } else cs[to] = f.c; }
        else { let seq = 0; Object.keys(cs).forEach(function (c) { (cs[c].list || []).forEach(function (s) { const n = Number(String(s.i).replace(/\D/g, '')); if (n > seq) seq = n; }); }); rec = { i: 'st' + ('0000' + (seq + 1)).slice(-4) }; keys = { k: uKey_(u), pk: uKey_(u) }; }
        rec.n = String(a.name || rec.n || '').trim(); rec.p = String(a.parent || rec.p || '').trim(); if ('phone' in a) rec.ph = String(a.phone || '');
        if (!rec.n) throw new Error('اكتب اسم الطالب.');
        cs[to].list.push(rec); cs[to].list.sort(function (p, q) { return p.n.localeCompare(q.n, 'ar'); }); put_('cls/' + to, cs[to]);
        if (keys) { const K = get_('skey/' + to) || {}; K[rec.i] = keys; put_('skey/' + to, K); }
        if (Array.isArray(a.ext)) { const want = a.ext.map(String).filter(function (c) { return c !== to; }), nm = nA_(rec.n);
          want.forEach(function (c) { if (!cs[c]) { const g = Math.floor(Number(c) / 100), n = Number(c) % 100; if (!(g >= 1 && g <= 3 && n >= 1)) return; cs[c] = { id: c, g: g, n: n, name: clsName_(g, n), list: [] }; } });
          Object.keys(cs).forEach(function (k) { if (k === to) { if (cs[k].ext) { cs[k].ext = cs[k].ext.filter(function (i) { return i !== rec.i; }); put_('cls/' + k, cs[k]); } return; }
            const E = cs[k].ext || [], on = want.indexOf(k) >= 0, had = E.indexOf(rec.i) >= 0;
            const dup = on ? (cs[k].list || []).filter(function (s) { return s.i !== rec.i && nA_(s.n) === nm; }) : [];
            if (dup.length) { cs[k].list = cs[k].list.filter(function (s) { return dup.indexOf(s) < 0; }); const K2 = get_('skey/' + k) || {}; dup.forEach(function (s) { delete K2[s.i]; }); put_('skey/' + k, K2); }
            if (on === had && !dup.length) return;
            cs[k].ext = on ? (had ? E : E.concat([rec.i])) : E.filter(function (i) { return i !== rec.i; }); put_('cls/' + k, cs[k]); }); }
        return { ok: true, id: rec.i };
      });
    }
  }
  throw new Error('عملية غير معروفة.');
}
function ttLoad_() { const tt = tt_(), o = {}; Object.keys(tt.t || {}).forEach(function (k) { const x = tt.t[k]; if (!x.sid) return; let n = 0; (x.w || []).forEach(function (d) { d.forEach(function (c) { if (c) n++; }); }); o[x.sid] = (o[x.sid] || 0) + n; }); return o; }
function defExempt_() { const L = ttLoad_(), o = Object.keys(L).filter(function (s) { return L[s] >= 24; }); const tt = tt_(); Object.keys(tt.t || {}).forEach(function (k) { const x = tt.t[k]; if (x.sid && nA_(x.name) === nA_('محمد الغامدي') && o.indexOf(x.sid) < 0) o.push(x.sid); }); return o; }
function extras_() { const sf = coll_('staff'), o = []; Object.keys(sf).forEach(function (id) { const s = sf[id]; if (!active_(s)) return; const r = s.roles || [], j = nA_(s.job); if (r.indexOf('counselor') >= 0 || r.indexOf('activity') >= 0 || /محضر/.test(j)) o.push(id); }); return o; }
function wstat_() { const m = load_(), o = {}; Object.keys(m.rows).forEach(function (k) { if (k.indexOf('ev/') !== 0) return; const d = k.slice(3), T = m.rows[k].d.tabs || {}; Object.keys(T).forEach(function (s) { Object.keys(T[s].subs || {}).forEach(function (p) { const w = T[s].subs[p]; o[w] = o[w] || { n: 0, d: {} }; o[w].n++; o[w].d[d] = 1; }); }); }); Object.keys(o).forEach(function (w) { o[w].days = Object.keys(o[w].d).length; delete o[w].d; }); return o; }
function fsheet_() { const ss = SpreadsheetApp.openById(PROPS.getProperty('SHEET_ID')); return ss.getSheetByName('files') || ss.insertSheet('files'); }
function fput_(a, t, adm) {
  const data = String(a.data || ''); if (!data || data.length > 6000000) throw new Error('حجم الملف كبير؛ الحد الأقصى نحو 4 ميجابايت.');
  if (!/^(image\/(jpeg|png|webp)|application\/pdf|application\/msword|application\/vnd\.openxmlformats-officedocument\.wordprocessingml\.document)$/.test(String(a.type || ''))) throw new Error('يُقبل ملف PDF أو Word أو صورة فقط.');
  const id = 'f' + Utilities.getUuid().replace(/-/g, '').slice(0, 14), sh = fsheet_(), N = 45000, rows = [];
  const meta = { ann: !!a.ann && annOK_(t, adm), pub: !!a.pub, cl: !!a.cl, bg: !!a.bg, name: String(a.name || 'ملف').slice(0, 120), type: a.type, size: Math.round(data.length * 0.75), st: t && t.st ? t.st : '', sid: t && t.sid ? t.sid : '', adm: !!adm, at: Date.now() };
  for (let i = 0; i < data.length; i += N) rows.push([id, i / N, data.slice(i, i + N), i ? '' : JSON.stringify(meta)]);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, 4).setValues(rows);
  return { id: id, name: meta.name, type: meta.type, size: meta.size };
}
function frows_(id) { const sh = fsheet_(); let r = []; try { r = sh.createTextFinder(id).matchEntireCell(true).findAll().map(function (c) { return c.getRow(); }); } catch (e) { const v = sh.getDataRange().getValues(); v.forEach(function (x, i) { if (x[0] === id) r.push(i + 1); }); } return { sh: sh, r: r }; }
function fmeta_(id) { if (!/^f[0-9a-f]{14}$/.test(String(id || ''))) return null; const x = frows_(id); if (!x.r.length) return null; const v = x.sh.getRange(x.r[0], 1, 1, 4).getValues()[0]; try { return JSON.parse(v[3] || '{}'); } catch (e) { return {}; } }
function fget_(id) { const x = frows_(id), parts = []; let meta = {}; x.r.forEach(function (r) { const v = x.sh.getRange(r, 1, 1, 4).getValues()[0]; parts[Number(v[1])] = v[2]; if (v[3]) try { meta = JSON.parse(v[3]); } catch (e) {} }); return { name: meta.name, type: meta.type, data: parts.join('') }; }
function dutyFix_() { const du = get_('duty/main'); if (!du) return null; const j = JSON.stringify(du); if (j.indexOf('حسن المطر') < 0) return du; const fixed = JSON.parse(j.split('حسن المطر').join('حسن الصفار')); try { lock_(function () { put_('duty/main', fixed); }); } catch (e) {} return fixed; }
const ANN_ROLES = ['principal', 'deputy_school', 'deputy_students', 'counselor', 'activity', 'health'];
function annOK_(t, adm) { if (adm) return true; if (!t || !t.sid) return false; const s = get_('staff/' + t.sid); return !!s && (s.roles || []).some(function (r) { return ANN_ROLES.indexOf(r) >= 0; }); }
function isDep_(t, adm) { return !!adm || isRole_(t, 'deputy_students') || isRole_(t, 'deputy_school') || isRole_(t, 'principal'); }
function isRole_(t, r) { if (!t || !t.sid) return false; const s = get_('staff/' + t.sid); return !!s && (s.roles || []).indexOf(r) >= 0; }
function addDay_(d, n) { const p = d.split('-').map(Number); const x = new Date(Date.UTC(p[0], p[1] - 1, p[2] + n)); return x.toISOString().slice(0, 10); }
function defRes_() { const sf = coll_('staff'), find = function (re, role) { return Object.keys(sf).filter(function (id) { const s = sf[id]; return active_(s) && ((role && (s.roles || []).indexOf(role) >= 0) || (re && re.test(nA_(s.name)))); })[0] || ''; };
  return { lrc: { n: 'مركز مصادر التعلم', subj: '*', sup: find(null, 'lrc') }, chem: { n: 'مختبر الكيمياء', subj: 'كيمياء', sup: find(/ضامري/) }, phys: { n: 'مختبر الفيزياء', subj: 'فيزياء', sup: find(/جارالله.*الزهراني/) }, bio: { n: 'مختبر الأحياء', subj: 'أحياء', sup: find(/حمدي/) }, comp: { n: 'معمل الحاسب الآلي', subj: 'حاسب', sup: '' } }; }
function teacherSubj_(sid) { const tt = tt_(); let o = ''; Object.keys(tt.t || {}).forEach(function (k) { if (tt.t[k].sid === sid) o += ' ' + (tt.t[k].subj || ''); }); const s = get_('staff/' + sid); return o + ' ' + (s ? s.job || '' : ''); }
function annFor_(t, adm) { const A = (get_('ann/main') || { list: [] }).list, now = today_() + 'T' + nowHM_(); const fam = t && (t.role === 's' || t.role === 'p');
  return A.filter(function (x) { return (!x.from || x.from <= now) && (!x.to || x.to >= now) && (x.aud === 'all' || (x.aud === 'fam' ? fam : !fam)); }).map(function (x) { return { id: x.id, text: x.text, color: x.color, file: x.file || null, by: x.by || '' }; }); }
function circUnread_(t) { if (!t || t.role !== 't') return []; const all = coll_('circ'), o = []; Object.keys(all).forEach(function (k) { const c = all[k]; if ((c.sids || []).indexOf(t.sid) >= 0 && !(c.reads || {})[t.sid]) o.push({ id: c.id, title: c.title }); }); return o; }
function subjOf_(job) { const j = String(job || ''); const m = j.match(/معلم\s+([^()،,]+?)(\s+و|$)/); return m ? m[1].replace(/^ال(?=تربية)/, '').trim() : ''; }
function matchStaff_(name, sf) {
  const w = nA_(name).split(' ').filter(Boolean); if (!w.length) return '';
  const last = w[w.length - 1].replace(/^ال/, ''), first = w[0];
  let best = '', score = 0;
  Object.keys(sf).forEach(function (id) {
    const s = sf[id]; if (!active_(s)) return;
    const sw = nA_(s.name).split(' ').filter(function (x) { return x && x !== 'بن'; }), n = sw.join(' ');
    let sc = 0;
    if (w.every(function (x) { return sw.indexOf(x) >= 0; })) sc += 2;
    if (sw[0] === first) sc += 2;
    const sl = n.replace(/\s+/g, ''); if (sl.endsWith(last) || sl.endsWith('ال' + last)) sc += 3;
    w.slice(1, -1).forEach(function (x) { if (sw.indexOf(x) > 0) sc += 1; });
    if (sw.indexOf(w[w.length - 1]) > 0) sc += 1;
    if (sc > score) { score = sc; best = id; }
  });
  return score >= 5 ? best : '';
}

/* ---------- حساب الطالب وولي الأمر ---------- */
function stuLogin_(code, as) {
  const c = String(code || '').toUpperCase().replace(/\s/g, '');
  if (!/^[A-Z0-9]{8}$/.test(c)) throw new Error('الرمز 8 خانات من أرقام وحروف.');
  limit_('stu' + c.slice(0, 3), 12, 900); limit_('stuall', 400, 900);
  const W = ((get_('cleanw/main') || {}).list || []).filter(function (w) { return w.code === c; })[0]; if (W) return token_({ role: 'w', wid: W.id });
  const K = coll_('skey');
  for (const cls in K) for (const st in K[cls]) {
    const x = K[cls][st];
    if (x.k === c) { if (as === 'p') throw new Error('هذا رمز الطالب — اختر تبويب «الطالب» للدخول به.'); return token_({ role: 's', st: st, cls: cls }); }
    if (x.pk === c) { if (as === 's') throw new Error('هذا رمز ولي الأمر — اختر تبويب «ولي الأمر» للدخول به.'); return token_({ role: 'p', st: st, cls: cls }); }
  }
  throw new Error('الرمز غير صحيح. تأكد منه أو راجع إدارة المدرسة.');
}
function stuMe_(t) {
  if (!t || (t.role !== 's' && t.role !== 'p')) throw new Error('انتهت الجلسة، ادخل مرة أخرى.');
  const f = findStu_(t.st); if (!f) throw new Error('الحساب غير متاح.');
  const tt = tt_(), sched = [[], [], [], [], []], XC = extOf_(t.st);
  Object.keys(tt.t || {}).forEach(function (k) { const x = tt.t[k]; x.w.forEach(function (d, di) { d.forEach(function (c, pi) { if (String(c) === f.c.id && !sched[di][pi]) sched[di][pi] = { n: shortN_(x.sid ? sname_(x.sid) || x.name : x.name), s: x.subj || '' }; else if (XC.indexOf(String(c)) >= 0) sched[di][pi] = { n: shortN_(x.sid ? sname_(x.sid) || x.name : x.name), s: x.subj || '', x: String(c) }; }); }); });
  const m = load_(), hist = [], d0 = today_();
  Object.keys(m.rows).forEach(function (k) {
    const pr = k.split('/'); if (pr[0] !== 'ev' && pr[0] !== 'att') return;
    if (!hist.some(function (h) { return h.d === pr[1]; })) hist.push({ d: pr[1] });
  });
  hist.sort(function (p, q) { return p.d < q.d ? 1 : -1; });
  const days = hist.slice(0, 60).map(function (h) { const x = stuDay_(t.st, f.c.id, h.d); x.d = h.d; return x; }).filter(function (x) { return x.d === d0 || x.late || x.perm || x.calls.length || Object.keys(x.per).some(function (p) { return x.per[p] !== 'P'; }); });
  const c = dcfg_();
  const dism = sched.map(function (d) { let last = 0; d.forEach(function (x, i) { if (x) last = i + 1; }); return last ? c.times[last - 1][1] : ''; });
  const ex = (get_('pex/' + t.st) || { list: [] }).list, ce = (get_('cert/' + t.st) || { list: [] }).list.filter(function (x) { return !x.st || x.st === 'ok'; }), hl = get_('hlth/' + t.st) || {}, fam = (get_('fam/main') || { list: [] }).list;
  const BH = get_('beh/' + t.st) || {}, cf0 = dcfg_(); const beh = { term: cf0.termFrom || '', list: (BH.list || []).filter(function (x) { return x.notify; }).map(function (x) { return { id: x.id, d: x.d, deg: x.deg, cat: x.cat, art: x.art, type: x.type, rep: x.rep, proc: x.proc, ded: x.ded, st: x.st, inv: x.inv || null, ack: x.ack || 0 }; }), dedAll: (BH.list || []).filter(function (x) { return x.st !== 'reported'; }).map(function (x) { return { d: x.d, ded: x.ded || 0 }; }), comp: BH.comp || [], pled: BH.pled || {} };
  const RM = get_('rec/map') || { items: [] }, RCF = get_('rec/cfg') || {}, grd = RCF.hide ? null : RM.items.filter(function (x) { return x.cls === f.c.id || XC.indexOf(x.cls) >= 0; }).map(function (x) { const D0 = get_('rec/' + x.id) || {}; return { subj: x.subj, tpl: x.tpl, p1: (D0.p1 || {})[t.st] || null, p2: (D0.p2 || {})[t.st] || null, fin: (D0.fin || {})[t.st], at: D0.at || 0 }; });
  let lvn = 0; try { const keys = lvMe_(t, null), me = lvKey_(t, null), lim = new Date(Date.now() - 14 * 86400000).toISOString().slice(0, 10), LA = coll_('live'); Object.keys(LA).forEach(function (k) { const L = LA[k]; if (!L || !lvSees_(L, keys, t, null)) return; if (L.st === 'live' || (L.st === 'sched' && String(L.at) >= vNow_().slice(0, 10)) || (L.pub && !(L.ack || {})[me] && String(L.at).slice(0, 10) >= lim)) lvn++; }); } catch (e) {}
  let etn = 0; try { const myc = [f.c.id].concat(XC), ET = coll_('et'); Object.keys(ET).forEach(function (id) { const T = ET[id]; if (!T || T.st !== 'pub' || !T.cls.some(function (c) { return myc.indexOf(c) >= 0; })) return; const s2 = etState_(T), my = (get_('eta/' + id) || {})[t.st]; if ((s2 === 'open' || s2 === 'soon') && !(my && my.at)) etn++; }); } catch (e) {}
  const SPf = get_('sprof/' + t.st) || {};
  let qzs = null; try { qzs = qzSummary_(t.st); } catch (e) {}
  return { etn: etn, qzs: qzs, lvn: lvn, sprof: { photo: SPf.photo || '', sig: !!SPf.sig }, grd: grd, mode: modeOf_(today_(), 's', f.c.g || gOfCls_(f.c.id)), modes: modes_().filter(function (x) { return x.to >= today_() && x.who !== 't' && (!x.g || !x.g.length || x.g.indexOf(Number(f.c.g || gOfCls_(f.c.id))) >= 0); }), hours: hoursInfo_(hcfg_()), voiceOpen: t.role === 's' && vOpen_(vcfg_()), cleanEval: cleanEvalFor_(t), beh: beh, ann: annFor_(t, false), dism: dism, sched2: c.sched, exc: ex, certs: ce, health: hl, fam: fam, role: t.role, stu: { i: f.s.i, n: f.s.n, p: f.s.p }, cls: { id: f.c.id, name: f.c.name }, sched: sched, times: c.times, today: d0, now: nowHM_(), days: days, feed: feed_(d0, audOf_(t, false)) };
}

/* ======================= حساب الأسرة ======================= */
function ph9_(v) { v = String(v || '').replace(/\D/g, ''); return v.length >= 9 ? v.slice(-9) : ''; }
function famLinks_() { return get_('pfam/main') || { links: [] }; }
/* أفراد الأسرة: من يشتركون في جوال ولي الأمر المسجل (نور) أو رُبطوا بالرمز أو برقم ثانٍ معتمد */
function famOf_(stu) {
  const cs = classes_(); if (MEM.fam && MEM.fam[stu]) return MEM.fam[stu];
  const par = {}, info = {}, byPh = {};
  const find = function (x) { while (par[x] !== x) { par[x] = par[par[x]]; x = par[x]; } return x; };
  const uni = function (a, b) { if (par[a] === undefined || par[b] === undefined) return; a = find(a); b = find(b); if (a !== b) par[a] = b; };
  Object.keys(cs).forEach(function (c) { (cs[c].list || []).forEach(function (x) { par[x.i] = x.i; info[x.i] = { i: x.i, n: x.n, c: cs[c].id || c, cn: cs[c].name }; const k = ph9_(x.ph); if (k) (byPh[k] = byPh[k] || []).push(x.i); }); });
  Object.keys(byPh).forEach(function (k) { const L = byPh[k]; if (L.length > 1 && L.length <= 6) for (let i = 1; i < L.length; i++) uni(L[0], L[i]); });
  famLinks_().links.forEach(function (l) { if (l.ok) uni(l.a, l.b); });
  const groups = {}; Object.keys(par).forEach(function (x) { const r = find(x); (groups[r] = groups[r] || []).push(info[x]); });
  MEM.fam = {}; Object.keys(groups).forEach(function (r) { groups[r].forEach(function (m) { MEM.fam[m.i] = groups[r]; }); });
  return MEM.fam[stu] || [];
}
function famApi_(action, a, t) {
  if (!t || t.role !== 'p') throw new Error('هذه الخدمة لولي الأمر.');
  const me = t.st;
  if (action === 'stuFam') {
    const d = today_(), mem = famOf_(me).map(function (m) { const x = stuDay_(m.i, m.c, d); const per = x.per || {}, vals = Object.keys(per).map(function (k) { return per[k]; }); return { i: m.i, n: m.n, cn: m.cn, me: m.i === me, abs: vals.indexOf('A') >= 0, late: !!x.late || vals.indexOf('L') >= 0, perm: !!x.perm }; });
    const pend = famLinks_().links.filter(function (l) { return !l.ok && !l.no && (l.a === me || famOf_(me).some(function (m) { return m.i === l.a; })); }).length;
    return { members: mem, pend: pend };
  }
  if (action === 'stuSwitch') { const m = famOf_(me).filter(function (x) { return x.i === String(a.stu); })[0]; if (!m) throw new Error('الطالب ليس ضمن أسرتكم.'); return { token: token_({ role: 'p', st: m.i, cls: m.c }) }; }
  if (action === 'stuFamAdd') {
    const c = String(a.code || '').toUpperCase().replace(/\s/g, ''); if (!/^[A-Z0-9]{8}$/.test(c)) throw new Error('رمز ولي الأمر 8 خانات من أرقام وحروف.');
    limit_('fam' + me, 8, 900); const K = coll_('skey'); let hit = null;
    for (const cls in K) for (const st in K[cls]) { if (K[cls][st].pk === c) hit = st; else if (K[cls][st].k === c) throw new Error('هذا رمز الطالب. أدخل «رمز ولي الأمر» الخاص بابنكم.'); }
    if (!hit) throw new Error('الرمز غير صحيح.'); if (hit === me || famOf_(me).some(function (m) { return m.i === hit; })) throw new Error('الابن مضاف مسبقًا إلى حساب الأسرة.');
    return lock_(function () { const L = famLinks_(); L.links.push({ id: Utilities.getUuid().slice(0, 8), a: me, b: hit, src: 'code', ok: Date.now(), at: Date.now() }); put_('pfam/main', L); MEM.fam = null; return { ok: true, n: (findStu_(hit) || { s: { n: '' } }).s.n }; });
  }
  if (action === 'stuFamPh') {
    const k = ph9_(a.ph); if (!k) throw new Error('أدخل رقم جوال صحيحًا.'); limit_('famph' + me, 6, 900);
    const fam = famOf_(me).map(function (m) { return m.i; }), cs = classes_(), hits = [];
    Object.keys(cs).forEach(function (c) { (cs[c].list || []).forEach(function (x) { if (ph9_(x.ph) === k && fam.indexOf(x.i) < 0) hits.push(x.i); }); });
    return lock_(function () { const L = famLinks_(); let n = 0; hits.forEach(function (b) { if (!L.links.some(function (l) { return (l.a === me && l.b === b) || (l.a === b && l.b === me); })) { L.links.push({ id: Utilities.getUuid().slice(0, 8), a: me, b: b, src: 'ph', ph: k.slice(0, 2) + '•••' + k.slice(-4), ok: 0, at: Date.now() }); n++; } }); put_('pfam/main', L);
      if (n) { const e = ev_(today_()); log_(e, 'fam', 'طلب ربط أسرة برقم ثانٍ من ولي أمر ' + ((findStu_(me) || { s: { n: '' } }).s.n) + ' — بانتظار المراجعة', ['exc'], {}); put_('ev/' + today_(), e); }
      return { ok: true, n: n }; });
  }
  throw new Error('عملية غير معروفة.');
}
function esc_(t) { return String(t).replace(/[&<>"']/g, function (c) { return '&#' + c.charCodeAt(0) + ';'; }); }

G.__MADAR = { api: api, setup: function () { const sh = sheet_(); return sh.getParent().getUrl(); }, src: SRC };
