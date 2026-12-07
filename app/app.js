// KPI Central — صفحة الدخول التجريبية (المرحلة 1). بلا مكتبات خارجية.
// الدخول مباشر عبر Supabase Auth (T3)، وتعيين كلمة المرور عبر Edge Functions (T9).
(function () {
  'use strict';
  var CFG = window.KPI_CONFIG || {};
  var URL_ = String(CFG.supabaseUrl || '').replace(/\/+$/, '');
  var KEY = CFG.supabaseKey || '';
  var STORE = 'kpi.session';

  var $ = function (id) { return document.getElementById(id); };
  var views = ['login', 'forgot', 'set', 'home'];

  function show(name) {
    views.forEach(function (v) { $('v-' + v).hidden = v !== name; });
    var f = $('v-' + name).querySelector('input');
    if (f) f.focus();
  }
  function msg(text, ok) {
    var m = $('msg');
    m.hidden = !text;
    m.textContent = text || '';
    m.className = 'msg' + (ok ? ' ok' : '');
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

  async function renderHome() {
    var s = await validSession();
    if (!s) { show('login'); return; }
    var r = await call('/rest/v1/rpc/session_context', { token: s.access_token, body: {} });
    if (r.status === 401) { saveSession(null); show('login'); msg('انتهت الجلسة. سجّل الدخول مجدداً.'); return; }
    var box = $('memberships');
    box.textContent = '';
    $('home-email').textContent = s.email || '';
    var rows = Array.isArray(r.body) ? r.body : [];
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
      if (m.domain_code) add('المجال', m.domain_code);
      add('الحالة', m.locked ? (m.lock_message || 'مقفلة') : 'نشطة', m.locked ? 'locked' : '');
      box.appendChild(d);
    });
    show('home');
  }

  // ===== الأحداث =====
  document.addEventListener('click', function (e) {
    var go = e.target.getAttribute && e.target.getAttribute('data-go');
    if (!go) return;
    e.preventDefault();
    msg('');
    show(go);
  });

  $('v-login').addEventListener('submit', async function (e) {
    e.preventDefault();
    var f = e.target;
    msg('');
    busy(f, true);
    var err = await signIn(f.email.value.trim(), f.password.value);
    busy(f, false);
    if (err) { msg(err); return; }
    f.reset();
    renderHome();
  });

  $('v-forgot').addEventListener('submit', async function (e) {
    e.preventDefault();
    var f = e.target;
    busy(f, true);
    var r = await call('/functions/v1/auth-request-reset', { body: { email: f.email.value.trim() } });
    busy(f, false);
    if (r.status === 0) { msg('تعذر الاتصال. تحقق من الإنترنت ثم حاول مجدداً.'); return; }
    msg((r.body && r.body.message) || 'إذا كان البريد مسجلاً لأدمن منشأة، فستصله رسالة فيها رابط إعادة التعيين.', true);
  });

  var linkToken = null;
  $('v-set').addEventListener('submit', async function (e) {
    e.preventDefault();
    var f = e.target;
    msg('');
    if (f.password.value !== f.confirm.value) { msg('كلمتا المرور غير متطابقتين.'); return; }
    busy(f, true);
    var r = await call('/functions/v1/auth-set-password', { body: { token: linkToken, password: f.password.value } });
    if (r.status !== 200) {
      busy(f, false);
      msg((r.body && r.body.message) || 'تعذر إكمال العملية. حاول لاحقاً.');
      return;
    }
    var err = await signIn(r.body.email, f.password.value);
    busy(f, false);
    history.replaceState(null, '', location.pathname); // إزالة الرمز من العنوان
    if (err) { show('login'); msg('عُيّنت كلمة المرور. سجّل الدخول الآن.', true); return; }
    renderHome();
  });

  $('logout').addEventListener('click', async function () {
    var s = loadSession();
    saveSession(null); // تُمسح الجلسة محلياً أولاً، فلا تبقى لو أُغلقت الصفحة قبل رد الخادم
    msg('');
    show('login');
    if (s) await call('/auth/v1/logout', { token: s.access_token });
  });

  // ===== البداية =====
  if (!URL_ || !KEY) { msg('إعداد الصفحة غير مكتمل.'); return; }
  var q = new URLSearchParams(location.search);
  linkToken = q.get('setup') || q.get('reset');
  if (linkToken) {
    if (!/^[0-9a-f]{64}$/.test(linkToken)) {
      show('login');
      msg('الرابط غير صالح. اطلب رابطاً جديداً.');
    } else {
      saveSession(null);
      show('set');
    }
    return;
  }
  renderHome();
})();
