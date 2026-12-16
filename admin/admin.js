// لوحة إدارة المنصة (المرحلة 5، الدفعة 5ب): الدخول، وتحويل دوال الخادم في اللوحة الحالية إلى دوال القاعدة platform_*.
// بلا مكتبات. الجلسة في هذا التبويب فقط (sessionStorage)، ومستقلة عن جلسة أداة العملاء.
(function () {
  'use strict';
  var CFG = window.KPI_CONFIG || {};
  var URL_ = String(CFG.supabaseUrl || '').replace(/\/+$/, '');
  var KEY = CFG.supabaseKey || '';
  var STORE = 'kpi.admin.session';
  var $ = function (id) { return document.getElementById(id); };

  // ===== الجلسة =====
  function load() { try { return JSON.parse(sessionStorage.getItem(STORE) || 'null'); } catch (e) { return null; } }
  function save(s) {
    if (!s || !s.access_token) { sessionStorage.removeItem(STORE); return null; }
    var v = { access_token: s.access_token, refresh_token: s.refresh_token,
      expires_at: s.expires_at || Math.floor(Date.now() / 1000) + (s.expires_in || 3600) };
    sessionStorage.setItem(STORE, JSON.stringify(v));
    return v;
  }
  async function auth(grant, body) {
    var r = await fetch(URL_ + '/auth/v1/token?grant_type=' + grant, {
      method: 'POST', headers: { apikey: KEY, 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
    var b = await r.json().catch(function () { return null; });
    return r.ok ? save(b) : null;
  }
  async function token() {
    var s = load();
    if (!s) return null;
    if (s.expires_at - 60 > Date.now() / 1000) return s.access_token;
    s = await auth('refresh_token', { refresh_token: s.refresh_token });
    return s && s.access_token;
  }
  function signedOut() {
    save(null);
    $('app').hidden = true;
    $('login').hidden = false;
    $('password').value = '';
    $('email').focus();
  }

  // ===== الاتصال =====
  async function request(path, body) {
    var t = await token();
    if (!t) { signedOut(); throw new Error('انتهت الجلسة. سجّل الدخول مجدداً.'); }
    var r;
    try {
      r = await fetch(URL_ + path, { method: 'POST', body: JSON.stringify(body || {}),
        headers: { apikey: KEY, Authorization: 'Bearer ' + t, 'Content-Type': 'application/json' } });
    } catch (e) { throw new Error('تعذر الاتصال. تحقق من الإنترنت.'); }
    var text = await r.text();
    var b = null;
    try { b = text ? JSON.parse(text) : null; } catch (e) { /* */ }
    if (r.status === 401) { signedOut(); throw new Error('انتهت الجلسة. سجّل الدخول مجدداً.'); }
    if (!r.ok) throw new Error((b && b.message) || 'تعذر التنفيذ.');
    return b;
  }
  function rpc(fn, args) { return request('/rest/v1/rpc/' + fn, args); }
  function fnCall(body) { return request('/functions/v1/platform-admin', body); }

  // السجل: details نص JSON كما في ورقة AuditLog.
  // وشعار المنشأة (T79) من المخزن العام، إن رفعه أدمنها.
  async function org(o) {
    (o.history || []).forEach(function (h) { if (typeof h.details !== 'string') h.details = JSON.stringify(h.details); });
    var path = null;
    try { path = await rpc('platform_org_logo', { p_org: o.id }); } catch (e) { path = null; }
    o.logoUrl = path ? URL_ + '/storage/v1/object/public/org-logos/' + String(path).split('/').map(encodeURIComponent).join('/') : '';
    return o;
  }
  function wantsNotify(p) { return !(p && (p.notify === false || p.notify === 'false')); }
  function notify(orgId, kind) {
    // لا يوقف الإجراء إن فشل البريد (يُسجَّل الفشل في سجل المنشأة).
    return fnCall({ action: 'notify', orgId: orgId, kind: kind }).catch(function () { /* */ });
  }

  // ===== دوال الخادم في اللوحة الحالية (legacy/platform-admin/Code.js) =====
  var API = {
    // الرئيسية: «طلبات دعم جديدة» (T77) تُضاف إلى «يحتاج انتباهك».
    getAdminOverview: async function () {
      // والقطاعان (TW4): الأرقام وتوزيع الباقات وطلبات التواصل لكل قطاع.
      var r = await Promise.all([rpc('platform_overview'), rpc('platform_support_summary'), rpc('platform_sector_overview')]);
      r[0].sectors = r[2] || {};
      r[0].attention = r[0].attention || {};
      r[0].attention.support = r[1].recent || [];
      r[0].supportNew = r[1].newCount || 0;
      return r[0];
    },
    getOrganizations: function () { return rpc('platform_orgs'); },
    getOrganization: function (id) { return rpc('platform_org', { p_org: id }).then(org); },
    getPayLink: function (id) { return rpc('platform_pay_link', { p_org: id }); },
    orgAction: async function (id, action, params) {
      params = params || {};
      if (action === 'activatePaid') {
        await rpc('platform_record_payment', { p: Object.assign({}, params, { orgId: id }) });
        if (wantsNotify(params)) await notify(id, 'activated');
      } else if (action === 'resendInvite') {
        await fnCall({ action: 'resendInvite', orgId: id });
      } else {
        return org(await rpc('platform_org_action', { p_org: id, p_action: action, p_params: params }));
      }
      return org(await rpc('platform_org', { p_org: id }));
    },
    // حذف المنشأة نهائياً (T71): القاعدة تتحقق من المالك والتأكيد والحالة؛ والدالة الحافة تحذف الإيصالات من المخزن.
    deleteOrg: function (id, confirm) { return fnCall({ action: 'deleteOrg', orgId: id, confirm: confirm }); },
    // «معاينة كما يراها العميل» (T91): رمز معاينة لساعة تفتحه صفحة app/preview.html.
    previewOrg: function (id) { return rpc('platform_preview_link', { p_org: id }); },
    getUsers: function () { return rpc('platform_users'); },
    getPayments: function () { return rpc('platform_payments'); },
    recordPayment: async function (params) {
      var d = await rpc('platform_record_payment', { p: params });
      if (wantsNotify(params)) await notify(params.orgId, 'activated');
      return d.payments;
    },
    reviewPayment: async function (params) {
      var d = await rpc('platform_review_payment', { p: params });
      if (params.decision === 'reject') await notify(params.orgId, 'rejected');
      else if (wantsNotify(params)) await notify(params.orgId, 'activated');
      return d.payments;
    },
    cancelPayment: function (id, reason) { return rpc('platform_cancel_payment', { p_payment: id, p_reason: reason }); },
    getContacts: function () { return rpc('platform_contacts'); },
    updateContact: async function (row, status, notes, reply) {
      await rpc('platform_update_contact', { p_id: Number(row), p_status: status, p_admin_notes: notes || '' });
      if (reply && String(reply).trim()) {
        try { await fnCall({ action: 'contactReply', contactId: Number(row), reply: String(reply).trim() }); }
        catch (e) { throw new Error('حُفظت الحالة والملاحظات، لكن تعذر إرسال الرد: ' + (e && e.message || e)); }
      }
      return rpc('platform_contacts');
    },
    // طلبات الدعم (T77)
    getSupport: function () { return rpc('platform_support'); },
    updateSupport: async function (row, status, notes, reply) {
      await rpc('platform_update_support', { p_id: Number(row), p_status: status, p_admin_notes: notes || '' });
      if (reply && String(reply).trim()) {
        try { await fnCall({ action: 'supportReply', ticketId: Number(row), reply: String(reply).trim() }); }
        catch (e) { throw new Error('حُفظت الحالة والملاحظات، لكن تعذر إرسال الرد: ' + (e && e.message || e)); }
      }
      return rpc('platform_support');
    },
    getPlatformSettings: function () { return rpc('platform_settings').then(function (s) { s.resendConfigured = true; return s; }); },
    savePlatformSettings: function (data) {
      return rpc('platform_save_settings', { p: data }).then(function (s) { s.resendConfigured = true; return s; });
    }
  };

  // الإيصالات في مخزن خاص (5د، T29): تُحفظ بمسارها (receipts/…)، وتُعرض برابط موقَّع صالح ساعة لمالك المنصة.
  // وصور الدعم الفني (T77) في المخزن الخاص `support` بالطريقة نفسها (imageUrl: support/…).
  async function signFiles(result, key, bucket) {
    var found = [], prefix = bucket + '/';
    (function walk(x) {
      if (Array.isArray(x)) x.forEach(walk);
      else if (x && typeof x === 'object') Object.keys(x).forEach(function (k) {
        if (k === key && typeof x[k] === 'string' && x[k].indexOf(prefix) === 0) found.push(x);
        else walk(x[k]);
      });
    })(result);
    if (!found.length) return result;
    var paths = found.map(function (o) { return o[key].slice(prefix.length); });
    var signed = [];
    try { signed = await request('/storage/v1/object/sign/' + bucket, { expiresIn: 3600, paths: paths }); } catch (e) { signed = []; }
    found.forEach(function (o, i) {
      var s = (signed || [])[i];
      o[key] = s && s.signedURL ? URL_ + '/storage/v1' + s.signedURL : '';
    });
    return result;
  }
  async function signReceipts(result) {
    return signFiles(await signFiles(result, 'receiptUrl', 'receipts'), 'imageUrl', 'support');
  }

  window.ADMIN = {
    call: function (fn, args) {
      if (!API[fn]) return Promise.reject(new Error('الدالة ' + fn + ' غير متاحة.'));
      return Promise.resolve().then(function () { return API[fn].apply(null, args || []); }).then(signReceipts);
    }
  };

  // ===== الدخول =====
  async function enter() {
    var ok = false;
    try { ok = await rpc('platform_whoami'); } catch (e) { ok = false; }
    if (!ok) {
      save(null);
      $('login').hidden = false;
      $('loginMsg').textContent = 'غير مصرح. هذه الصفحة لحساب إدارة المنصة فقط.';
      return;
    }
    $('login').hidden = true;
    $('app').hidden = false;
    window.ADMIN_START();
  }

  document.addEventListener('DOMContentLoaded', function () {
    $('loginForm').addEventListener('submit', async function (e) {
      e.preventDefault();
      $('loginMsg').textContent = '';
      $('loginBtn').disabled = true;
      var s = await auth('password', { email: $('email').value.trim(), password: $('password').value });
      $('loginBtn').disabled = false;
      if (!s) { $('loginMsg').textContent = 'البريد الإلكتروني أو كلمة المرور غير صحيحة.'; return; }
      $('password').value = '';
      enter();
    });
    $('logout').addEventListener('click', function () {
      var s = load();
      if (s) fetch(URL_ + '/auth/v1/logout', { method: 'POST', headers: { apikey: KEY, Authorization: 'Bearer ' + s.access_token } }).catch(function () {});
      signedOut();
    });
    if (load()) enter(); else signedOut();
  });
})();
