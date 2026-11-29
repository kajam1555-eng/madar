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
    if (v[i][0]) { try { MEM.rows[v[i][0]] = { r: i + 1, d: JSON.parse(v[i][1] || '{}') }; } catch (e) {} }
  }
  return MEM;
}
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
  else { m.sh.appendRow([p, j, new Date()]); m.rows[p] = { r: m.sh.getLastRow(), d: d }; }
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
  else if (o.sid) o.k = (get_('secrets/' + o.sid) || {}).key || '';
  return o;
}
function valid_(o) {
  if (!o) return false;
  if (o.role === 'admin') return o.v === admVer_();
  const s = get_('staff/' + o.sid); if (!s || !active_(s)) return false;
  const k = (get_('secrets/' + o.sid) || {}).key || '';
  return !o.k || !k || o.k === k;
}
function token_(o) {
  const t = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  stamp_(o); CACHE.put('T' + t, JSON.stringify(o), 21600);
  try { put_(devKey_(t), { o: o, at: Date.now() }); } catch (e) {}
  return t;
}
function who_(t) {
  if (!t) return null;
  let o = null; const v = CACHE.get('T' + t);
  if (v) o = JSON.parse(v);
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
    switch (action) {
      case 'logout':
        logout_(a.tt); logout_(a.ta); return { ok: true };
      case 'boot':
        return { staff: pubStaff_(false), cfg: cfg_(), adminSet: !!PROPS.getProperty('ADMIN_HASH'), url: ScriptApp.getService().getUrl(), srv: SRC, ver: 8 };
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
        checkCat_(a.sid, a.cat);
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
function esc_(t) { return String(t).replace(/[&<>"']/g, function (c) { return '&#' + c.charCodeAt(0) + ';'; }); }

G.__MADAR = { api: api, setup: function () { const sh = sheet_(); return sh.getParent().getUrl(); }, src: SRC };
