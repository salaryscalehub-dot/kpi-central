// KPI Central — صفحة الدخول (بتصميم شاشة الدخول في النظام الحالي). بلا مكتبات خارجية.
// الدخول مباشر عبر Supabase Auth (T3)، وتعيين كلمة المرور عبر Edge Functions (T9).
(function () {
  'use strict';
  var CFG = window.KPI_CONFIG || {};
  var URL_ = String(CFG.supabaseUrl || '').replace(/\/+$/, '');
  var KEY = CFG.supabaseKey || '';
  var STORE = 'kpi.session';

  var $ = function (id) { return document.getElementById(id); };
  var views = ['login', 'set', 'home'];

  function show(name) {
    views.forEach(function (v) { $('v-' + v).hidden = v !== name; });
    var f = $('v-' + name).querySelector('input');
    if (f) f.focus();
  }
  // الرسائل: لكل نموذج مكانه (loginMsg، resendMsg، setMsg)، وpageMsg للعامة.
  function msg(id, text, cls) {
    ['loginMsg', 'resendMsg', 'setMsg', 'pageMsg'].forEach(function (k) { if (k !== id || !text) $(k).textContent = ''; });
    if (!id) return;
    var m = $(id);
    m.textContent = text || '';
    m.className = 'msg' + (cls ? ' ' + cls : '');
  }

  // زر العين لإظهار كلمة المرور وإخفائها (كما في النظام الحالي).
  var EYE = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M2 12s3.6-7 10-7 10 7 10 7-3.6 7-10 7S2 12 2 12z"/><circle cx="12" cy="12" r="3"/></svg>';
  var EYE_OFF = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 3l18 18"/><path d="M10.6 5.1A9.8 9.8 0 0 1 12 5c6.4 0 10 7 10 7a17.6 17.6 0 0 1-3.2 4.1M6.6 6.6C3.8 8.4 2 12 2 12s3.6 7 10 7a9.6 9.6 0 0 0 5.4-1.6"/><path d="M9.9 9.9a3 3 0 0 0 4.2 4.2"/></svg>';
  Array.prototype.forEach.call(document.querySelectorAll('input[type=password]'), function (inp) {
    var w = document.createElement('div');
    w.className = 'pw-wrap';
    inp.parentNode.insertBefore(w, inp);
    w.appendChild(inp);
    var t = document.createElement('button');
    t.type = 'button';
    t.className = 'pw-toggle';
    t.innerHTML = EYE;
    t.setAttribute('aria-label', 'إظهار كلمة المرور');
    t.addEventListener('click', function () {
      var show = inp.type === 'password';
      inp.type = show ? 'text' : 'password';
      t.innerHTML = show ? EYE_OFF : EYE;
      t.setAttribute('aria-label', show ? 'إخفاء كلمة المرور' : 'إظهار كلمة المرور');
    });
    w.appendChild(t);
  });
  function hidePasswords() {
    Array.prototype.forEach.call(document.querySelectorAll('.pw-wrap input'), function (inp) {
      if (inp.type === 'text') inp.parentNode.querySelector('.pw-toggle').click();
    });
  }
  function busy(form, on) {
    Array.prototype.forEach.call(form.querySelectorAll('button, input'), function (el) { el.disabled = on; });
  }

  // ===== الاتصال =====
  async function call(path, opts) {
    opts = opts || {};
    var headers = { apikey: KEY, 'Content-Type': 'application/json' };
    if (opts.token) headers.Authorization = 'Bearer ' + opts.token;
    var r;
    try {
      r = await fetch(URL_ + path, { method: opts.method || 'POST', headers: headers, body: opts.body ? JSON.stringify(opts.body) : undefined });
    } catch (e) {
      return { status: 0, body: null };
    }
    var body = null;
    try { body = await r.json(); } catch (e) { /* رد فارغ */ }
    return { status: r.status, body: body };
  }

  function saveSession(s) {
    if (!s || !s.access_token) { localStorage.removeItem(STORE); return null; }
    var v = { access_token: s.access_token, refresh_token: s.refresh_token,
              expires_at: s.expires_at || Math.floor(Date.now() / 1000) + (s.expires_in || 3600), email: s.user && s.user.email };
    localStorage.setItem(STORE, JSON.stringify(v));
    return v;
  }
  function loadSession() {
    try { return JSON.parse(localStorage.getItem(STORE) || 'null'); } catch (e) { return null; }
  }
  async function validSession() {
    var s = loadSession();
    if (!s) return null;
    if (s.expires_at - 60 > Date.now() / 1000) return s;
    var r = await call('/auth/v1/token?grant_type=refresh_token', { body: { refresh_token: s.refresh_token } });
    if (r.status !== 200) { saveSession(null); return null; }
    var n = saveSession(r.body);
    if (n && !n.email) { n.email = s.email; localStorage.setItem(STORE, JSON.stringify(n)); }
    return n;
  }

  function authError(r) {
    if (r.status === 0) return 'تعذر الاتصال. تحقق من الإنترنت ثم حاول مجدداً.';
    if (r.status === 429) return 'محاولات كثيرة. انتظر بضع دقائق ثم حاول مجدداً.';
    var code = r.body && (r.body.error_code || r.body.error);
    if (code === 'invalid_credentials' || code === 'invalid_grant') return 'البريد أو كلمة المرور غير صحيحة.';
    if (code === 'email_not_confirmed') return 'الحساب غير مفعّل بعد. استخدم رابط تعيين كلمة المرور الذي وصلك.';
    return 'تعذر الدخول. حاول لاحقاً.';
  }

  async function signIn(email, password) {
    var r = await call('/auth/v1/token?grant_type=password', { body: { email: email, password: password } });
    if (r.status !== 200) return authError(r);
    saveSession(r.body);
    return null;
  }

  // ===== الشاشة بعد الدخول =====
  var ROLE = { admin: 'أدمن', manager: 'مدير مجال', senior: 'مسؤول أعلى', display: 'شاشة عرض' };

  async function renderHome(auto) {
    var s = await validSession();
    if (!s) { show('login'); return; }
    var r = await call('/rest/v1/rpc/session_context', { token: s.access_token, body: {} });
    if (r.status === 401) { saveSession(null); show('login'); msg('loginMsg', 'انتهت الجلسة. سجّل الدخول مجدداً.'); return; }
    var box = $('memberships');
    box.textContent = '';
    $('home-email').textContent = s.email || '';
    var rows = Array.isArray(r.body) ? r.body : [];
    // نسخة الجمعيات (TN3): مدير مجال N يفتح شاشة مجاله الأب (domains.family)؛ والمجال بلا أب لم تُبنَ شاشته بعد.
    // واسم المجال يُعرض قبل رمزه «الاسم (الرمز)» (TW6).
    var family = {}, domainName = {};
    var npRows = rows.filter(function (m) { return m.domain_code; });
    for (var ni = 0; ni < npRows.length; ni++) {
      var fr = await call('/rest/v1/domains?select=family,name&org_id=eq.' + encodeURIComponent(npRows[ni].org_id) +
        '&code=eq.' + encodeURIComponent(npRows[ni].domain_code), { token: s.access_token, method: 'GET' });
      var dr = Array.isArray(fr.body) && fr.body[0] ? fr.body[0] : {};
      if (/^N/.test(npRows[ni].domain_code)) family[npRows[ni].org_id + '|' + npRows[ni].domain_code] = dr.family || '';
      domainName[npRows[ni].org_id + '|' + npRows[ni].domain_code] = dr.name || '';
    }
    if (!rows.length) {
      var p = document.createElement('p');
      p.className = 'msg';
      p.textContent = 'لا توجد منشأة مرتبطة بهذا الحساب. تواصل مع أدمن منشأتك.';
      box.appendChild(p);
    }
    rows.forEach(function (m) {
      var d = document.createElement('div');
      d.className = 'member';
      var add = function (label, value, cls) {
        var line = document.createElement('div');
        line.appendChild(document.createTextNode(label + ': '));
        var b = document.createElement('strong');
        b.textContent = value;
        if (cls) b.className = cls;
        line.appendChild(b);
        d.appendChild(line);
      };
      add('المنشأة', (m.org_name || '') + ' (' + m.org_id + ')');
      add('الصلاحية', ROLE[m.role] || m.role);
      if (m.domain_code) {
        var dn = domainName[m.org_id + '|' + m.domain_code];
        add('المجال', dn ? dn + ' (' + m.domain_code + ')' : m.domain_code);
      }
      add('الحالة', m.locked ? (m.lock_message || 'مقفلة') : 'نشطة', m.locked ? 'locked' : '');
      // المرحلتان 2–3: الأداة للأدمن، ولمدير كل مجال صفحة مجاله كما في الأداة الحالية (المخصصة: custom-entry).
      // والمسؤول الأعلى: الأداة نفسها، وتفتح له معاينة الداشبورد الكلي كما في الأداة الحالية (المرحلة 4).
      var TOOL = { D01: 'hr-preview', D02: 'ad-entry', D03: 'proc-entry', D04: 'fin-entry', D05: 'it-entry', D06: 'pm-entry',
        D07: 'bd-entry', D08: 'legal-entry', D09: 'strategy-entry', D10: 'warehouse-entry', D11: 'ss-entry', D12: 'risk-entry', D13: 'ben-entry' };
      if (/^D\d{3}$/.test(m.domain_code || '')) TOOL[m.domain_code] = 'custom-entry';
      var fam = family[m.org_id + '|' + m.domain_code];
      if (fam && TOOL[fam]) TOOL[m.domain_code] = TOOL[fam];
      if (!m.locked && (m.role === 'admin' || m.role === 'senior' || (m.role === 'manager' && TOOL[m.domain_code]))) {
        var open = document.createElement('a');
        open.className = 'open-tool';
        open.href = m.role !== 'manager' ? 'tool.html'
          : 'tool.html?page=' + TOOL[m.domain_code] + '&domain=' + (fam || m.domain_code);
        open.textContent = m.role === 'admin' ? 'فتح الأداة' : m.role === 'senior' ? 'فتح لوحة الأداء' : 'فتح شاشة المجال';
        open.addEventListener('click', function () {
          sessionStorage.clear();
          sessionStorage.setItem('kpiOrgId', m.org_id);
          sessionStorage.setItem('kpiUserRole', m.role);
          // الصفحة تقارن رمز المجال برمز شاشتها، فترى رمز المجال الأب؛ ورمزه في القاعدة لطبقة البيانات (TN3).
          sessionStorage.setItem('kpiDomainCode', fam || m.domain_code || '');
          if (fam) sessionStorage.setItem('kpiDomainCodeDb', m.domain_code);
          // يُمرَّر آخر معامل في كل استدعاء كما في Apps Script؛ الجلسة الفعلية من Supabase.
          sessionStorage.setItem('kpiSessionToken', 'supabase');
        });
        if (m.role === 'manager') open.dataset.domain = m.domain_code;
        d.appendChild(open);
      } else if (!m.locked) {
        var soon = document.createElement('div');
        soon.className = 'hint';
        soon.textContent = m.role === 'manager' && /^N/.test(m.domain_code || '') ? 'شاشة هذا المجال قيد الإعداد، وتُتاح قريباً.'
          : 'شاشات هذه الصلاحية تُتاح في مرحلة لاحقة من النقل.';
        d.appendChild(soon);
      }
      box.appendChild(d);
    });
    show('home');
    // بعد الدخول تُفتح الشاشة مباشرة كما في الأداة الحالية: شاشة المجال من رابط رسالة التذكير (?domain=الرمز، T23)،
    // وإلا الشاشة الوحيدة المتاحة. ولمن له أكثر من عضوية تبقى القائمة ليختار.
    var links = Array.prototype.slice.call(box.querySelectorAll('a.open-tool'));
    var want = new URLSearchParams(location.search).get('domain');
    var go = (want && links.filter(function (a) { return a.dataset.domain === want; })[0]) || (auto && links.length === 1 && rows.length === 1 && links[0]);
    if (go) { history.replaceState(null, '', location.pathname); go.click(); }
  }

  // ===== الأحداث =====
  $('loginForm').addEventListener('submit', async function (e) {
    e.preventDefault();
    var f = e.target;
    msg('');
    busy(f, true);
    var err = await signIn(f.email.value.trim(), f.password.value);
    busy(f, false);
    if (err) { msg('loginMsg', err); return; }
    f.reset();
    hidePasswords();
    renderHome(true);
  });

  $('resendForm').addEventListener('submit', async function (e) {
    e.preventDefault();
    var f = e.target;
    msg('resendMsg', 'جار الإرسال...', 'info');
    busy(f, true);
    var r = await call('/functions/v1/auth-request-reset', { body: { email: f.email.value.trim() } });
    busy(f, false);
    if (r.status === 0) { msg('resendMsg', 'تعذر الاتصال. تحقق من الإنترنت ثم حاول مجدداً.'); return; }
    msg('resendMsg', (r.body && r.body.message) || 'إذا كان البريد مسجلاً لأدمن منشأة، فستصله رسالة فيها رابط إعادة التعيين.', 'ok');
  });

  var linkToken = null;
  $('setForm').addEventListener('submit', async function (e) {
    e.preventDefault();
    var f = e.target;
    msg('');
    if (f.password.value !== f.confirm.value) { msg('setMsg', 'كلمتا المرور غير متطابقتين.'); return; }
    busy(f, true);
    msg('setMsg', 'جار الحفظ...', 'info');
    var r = await call('/functions/v1/auth-set-password', { body: { token: linkToken, password: f.password.value } });
    if (r.status !== 200) {
      busy(f, false);
      msg('setMsg', (r.body && r.body.message) || 'تعذر إكمال العملية. حاول لاحقاً.');
      return;
    }
    var err = await signIn(r.body.email, f.password.value);
    busy(f, false);
    history.replaceState(null, '', location.pathname); // إزالة الرمز من العنوان
    f.reset();
    hidePasswords();
    if (err) { show('login'); msg('loginMsg', 'عُيّنت كلمة المرور. سجّل الدخول الآن.', 'ok'); return; }
    renderHome(true);
  });

  $('logout').addEventListener('click', async function () {
    var s = loadSession();
    saveSession(null); // تُمسح الجلسة محلياً أولاً، فلا تبقى لو أُغلقت الصفحة قبل رد الخادم
    msg('');
    show('login');
    if (s) await call('/auth/v1/logout', { token: s.access_token });
  });

  // ===== البداية =====
  if (!URL_ || !KEY) { msg('pageMsg', 'إعداد الصفحة غير مكتمل.'); return; }
  var q = new URLSearchParams(location.search);
  linkToken = q.get('setup') || q.get('reset');
  if (linkToken) {
    if (!/^[0-9a-f]{64}$/.test(linkToken)) {
      show('login');
      msg('loginMsg', 'الرابط غير صالح. اطلب رابطاً جديداً.');
      $('resendBox').open = true;
    } else {
      saveSession(null);
      show('set');
    }
    return;
  }
  renderHome();
})();
