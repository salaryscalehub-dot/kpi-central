// زر «الدعم الفني» داخل الأداة (T77، T78، T86). زر عائم أسفل يمين الأداة لكل مستخدمي المنشأة، ولا يظهر في شاشة العرض.
// يرسل إلى الدالة الحافة support-request برمز الجلسة؛ والقاعدة تربط الطلب بالمستخدم والمنشأة.
// يُرفق تلقائياً: الشاشة والمجال والشهر المختار والمتصفح والجهاز. الرد يصل إلى بريد المستخدم.
(function () {
  'use strict';
  var API = window.KPI_API, CFG = window.KPI_CONFIG || {};
  // لا في شاشة العرض ولا في معاينة مالك المنصة (T91).
  if (!API || API.display || API.preview || !API.context || !API.token) return;
  var CTX = API.context;
  var MAX_DESC = 4000, MAX_IMG = 5 * 1024 * 1024;
  var MONTHS = 'يناير|فبراير|مارس|أبريل|ابريل|مايو|يونيو|يوليو|أغسطس|اغسطس|سبتمبر|أكتوبر|اكتوبر|نوفمبر|ديسمبر|January|February|March|April|May|June|July|August|September|October|November|December';
  var MONTH_RE = new RegExp('(' + MONTHS + ')\\s*\\d{4}|\\b\\d{4}-\\d{2}\\b', 'i');

  var CSS =
    // لسان «الدعم الفني» ملتصق بأسفل الحافة اليمنى، والكتابة عمودية (TW8، بقرار عبدالرحمن)؛ مرفوع فوق تذييل لوحات التعديل (TW9).
    // عند المرور أو التركيز: يصير زراً أفقياً أكبر، ويبتعد عن الحافتين اليمنى والسفلى.
    // ::after يمدّ منطقة المرور إلى مكان اللسان الأصلي، فلا يرتجف الزر بين الحالتين حين يبتعد عن المؤشر.
    '.sup-fab{position:fixed;right:0;bottom:90px;z-index:15000;display:flex;flex-direction:column;align-items:center;gap:8px;' +
    'width:34px;padding:14px 0;border:0;border-radius:10px 0 0 10px;background:linear-gradient(180deg,#13a8ab,#0c3354);color:#fff;' +
    'font:inherit;font-size:13px;font-weight:700;line-height:1.2;cursor:pointer;box-shadow:-4px 6px 18px rgba(16,36,58,.28);direction:rtl;' +
    'transition:right .22s ease,bottom .22s ease,padding .22s ease,border-radius .22s ease,font-size .22s ease,box-shadow .22s ease}' +
    '.sup-fab span{writing-mode:vertical-rl;letter-spacing:.5px;white-space:nowrap}' +
    '.sup-fab svg{flex:none;width:18px;height:18px;transition:width .22s,height .22s}' +
    '.sup-fab::after{content:"";position:absolute;top:0;bottom:0;left:0;right:0}' +
    '.sup-fab:hover,.sup-fab:focus-visible{right:22px;bottom:106px;width:auto;flex-direction:row;gap:10px;padding:14px 22px;border-radius:14px;' +
    'font-size:17px;background:linear-gradient(135deg,#13a8ab,#0c3354);box-shadow:0 14px 34px rgba(16,36,58,.5),0 0 0 3px rgba(19,168,171,.35)}' +
    '.sup-fab:hover::after{top:-90px;right:-22px;bottom:-16px}' +
    '.sup-fab:hover span,.sup-fab:focus-visible span{writing-mode:horizontal-tb}' +
    '.sup-fab:hover svg,.sup-fab:focus-visible svg{width:26px;height:26px}' +
    '.sup-fab:focus-visible{outline:3px solid #91d9da;outline-offset:2px}' +
    'body.exec-present .sup-fab{display:none}@media print{.sup-fab{display:none}}' +
    '.sup-overlay{position:fixed;inset:0;z-index:20000;display:grid;place-items:center;background:rgba(19,39,63,.45);backdrop-filter:blur(3px);padding:18px}' +
    '.sup-overlay[hidden]{display:none}' +
    '.sup-dialog{direction:rtl;width:min(520px,100%);max-height:calc(100vh - 36px);overflow:auto;background:#fff;border-radius:14px;' +
    'box-shadow:0 18px 55px #10243a40;padding:22px 24px;color:#24364b;font-size:13px;text-align:right}' +
    '.sup-dialog h2{margin:0 0 4px;font-size:18px;color:#18365b}.sup-dialog .sup-sub{margin:0 0 16px;color:#718096;font-size:12px}' +
    '.sup-field{margin:0 0 14px}.sup-field>label,.sup-field>.sup-label{display:block;font-weight:700;color:#405a78;font-size:12px;margin:0 0 6px}' +
    '.sup-req{color:#c2413b}.sup-kinds{display:flex;gap:8px;flex-wrap:wrap}' +
    '.sup-kinds label{flex:1 1 130px;display:flex;align-items:center;gap:7px;border:1px solid #d6dee8;border-radius:8px;padding:9px 10px;cursor:pointer;font-weight:500;color:#334155}' +
    '.sup-kinds label:has(input:checked){border-color:#244b75;background:#f1f6fb}.sup-kinds input{margin:0}' +
    '.sup-dialog textarea{width:100%;box-sizing:border-box;min-height:130px;resize:vertical;border:1px solid #d6dee8;border-radius:8px;padding:9px 10px;font:inherit;font-size:13px;color:#334155}' +
    '.sup-dialog textarea:focus{outline:2px solid #91abc8;border-color:#7895b6}' +
    '.sup-dialog input[type=tel]{width:100%;box-sizing:border-box;border:1px solid #d6dee8;border-radius:8px;padding:9px 10px;font:inherit;font-size:13px;color:#334155;text-align:right}.sup-dialog input[type=tel]:focus{outline:2px solid #91abc8;border-color:#7895b6}' +
    '.sup-count{font-size:11px;color:#8492a3;margin-top:4px;text-align:left}' +
    '.sup-file{display:flex;align-items:center;gap:10px;flex-wrap:wrap}.sup-file button{border:1px solid #d6dee8;background:#f8fbff;color:#34506e;border-radius:7px;padding:7px 11px;font:inherit;font-size:12px;cursor:pointer}' +
    '.sup-file span{font-size:12px;color:#52657b}.sup-hint{font-size:11px;color:#8492a3;margin-top:5px}' +
    '.sup-auto{background:#f6f9fc;border:1px solid #e5eaf0;border-radius:8px;padding:9px 11px;font-size:11px;color:#52657b;line-height:1.8}' +
    '.sup-err{background:#fff2f0;color:#a63d31;border-radius:7px;padding:8px 11px;margin:0 0 12px;font-size:12px}.sup-err[hidden]{display:none}' +
    '.sup-actions{display:flex;justify-content:flex-start;gap:9px;margin-top:16px}' +
    '.sup-send,.sup-cancel{border:0;border-radius:7px;padding:9px 20px;font:inherit;font-size:13px;cursor:pointer}.sup-send{background:#244b75;color:#fff}' +
    '.sup-send:disabled{opacity:.6;cursor:wait}.sup-cancel{background:#edf1f5;color:#40536a}' +
    '.sup-done{text-align:center;padding:10px 0}.sup-done .sup-ok{width:54px;height:54px;border-radius:50%;margin:0 auto 14px;display:grid;place-items:center;' +
    'background:#e5f5eb;color:#16834c;font-size:26px;font-weight:700}.sup-done p{font-size:14px;line-height:1.9;margin:0 0 6px}.sup-done b{direction:ltr;unicode-bidi:embed}' +
    '.sup-invalid{border-color:#c2413b!important;box-shadow:0 0 0 2px #c2413b24!important}';

  function el(tag, attrs, children) {
    var e = document.createElement(tag);
    Object.keys(attrs || {}).forEach(function (k) {
      if (k === 'text') e.textContent = attrs[k];
      else if (k === 'class') e.className = attrs[k];
      else e.setAttribute(k, attrs[k]);
    });
    (children || []).forEach(function (c) { if (c) e.appendChild(c); });
    return e;
  }

  // ===== السياق التلقائي =====
  function visiblePage() {
    var pages = Array.prototype.slice.call(document.querySelectorAll('.app-page'));
    return pages.filter(function (p) { return !p.hidden && p.offsetParent !== null; })[0] || null;
  }
  function text(node) { return node ? String(node.textContent || '').replace(/\s+/g, ' ').trim() : ''; }
  function selectedPeriod(scope) {
    if (!scope) return '';
    var months = scope.querySelectorAll('input[type=month]');
    for (var m = 0; m < months.length; m++) if (months[m].value && months[m].offsetParent !== null) return months[m].value;
    var sels = scope.querySelectorAll('select');
    for (var i = 0; i < sels.length; i++) {
      var o = sels[i].options[sels[i].selectedIndex];
      if (o && MONTH_RE.test(o.textContent) && sels[i].offsetParent !== null) return text(o);
    }
    var on = scope.querySelectorAll('[aria-pressed="true"],[aria-selected="true"],.active,.is-active,.on,.selected');
    for (var j = 0; j < on.length; j++) {
      var t = text(on[j]);
      if (t.length < 40 && MONTH_RE.test(t)) return t.match(MONTH_RE)[0];
    }
    return '';
  }
  function browserInfo() {
    var ua = navigator.userAgent, m;
    var name = (m = ua.match(/Edg\/([\d.]+)/)) ? 'Edge ' + m[1] : (m = ua.match(/OPR\/([\d.]+)/)) ? 'Opera ' + m[1]
      : (m = ua.match(/Firefox\/([\d.]+)/)) ? 'Firefox ' + m[1] : (m = ua.match(/Chrome\/([\d.]+)/)) ? 'Chrome ' + m[1]
      : (m = ua.match(/Version\/([\d.]+).*Safari/)) ? 'Safari ' + m[1] : ua.slice(0, 120);
    var os = /iPhone|iPad|iPod/.test(ua) ? 'iOS' : /Android/.test(ua) ? 'Android' : /Windows/.test(ua) ? 'Windows'
      : /Mac OS X/.test(ua) ? 'macOS' : /Linux/.test(ua) ? 'Linux' : '';
    var kind = /Mobi|iPhone|Android.*Mobile/.test(ua) ? 'جوال' : /iPad|Tablet|Android/.test(ua) ? 'جهاز لوحي' : 'حاسوب';
    return { browser: name.split('.').slice(0, 2).join('.'), device: [kind, os].filter(Boolean).join(' · '),
      screen: window.screen ? screen.width + '×' + screen.height : '' };
  }
  function context() {
    var page = visiblePage(), params = new URLSearchParams(location.search);
    var title = page ? text(page.querySelector('h1') || page.querySelector('h2')) : '';
    var b = browserInfo();
    return {
      page: page ? page.id.replace(/^page-/, '') : (params.get('page') || ''),
      pageTitle: title.slice(0, 200),
      domain: params.get('domain') || CTX.domainCode || '',
      period: selectedPeriod(page),
      browser: b.browser, device: b.device, screen: b.screen,
      url: location.pathname.split('/').pop() + location.search,
      clientTime: new Date().toISOString()
    };
  }

  // ===== النافذة =====
  var overlay, form, errBox, fileName, sendBtn, imageFile = null;

  function build() {
    var style = el('style', { text: CSS });
    document.head.appendChild(style);
    overlay = el('div', { class: 'sup-overlay', role: 'dialog', 'aria-modal': 'true', 'aria-labelledby': 'supTitle', hidden: '' });
    overlay.addEventListener('click', function (e) { if (e.target === overlay) close(); });
    document.addEventListener('keydown', function (e) { if (e.key === 'Escape' && !overlay.hidden) close(); });
    document.body.appendChild(overlay);
  }

  function renderForm() {
    imageFile = null;
    var kinds = el('div', { class: 'sup-kinds' }, [['bug', 'مشكلة تقنية'], ['howto', 'سؤال عن الاستخدام'], ['suggestion', 'اقتراح']].map(function (k) {
      return el('label', {}, [el('input', { type: 'radio', name: 'kind', value: k[0] }), el('span', { text: k[1] })]);
    }));
    var desc = el('textarea', { name: 'description', maxlength: String(MAX_DESC), placeholder: 'اشرح ما حدث، وما كنت تتوقعه.' });
    // رقم التواصل (TW7): الهاتف أو واتساب، إلزامي
    var phone = el('input', { name: 'phone', type: 'tel', dir: 'ltr', maxlength: '20', autocomplete: 'tel', placeholder: '05xxxxxxxx' });
    var count = el('div', { class: 'sup-count', text: '0 / ' + MAX_DESC });
    desc.addEventListener('input', function () { count.textContent = desc.value.length + ' / ' + MAX_DESC; desc.classList.remove('sup-invalid'); });
    var file = el('input', { type: 'file', accept: 'image/png,image/jpeg', hidden: '' });
    fileName = el('span', { text: 'لم تُرفق صورة' });
    var pick = el('button', { type: 'button', text: 'إرفاق صورة للشاشة' });
    var clear = el('button', { type: 'button', text: 'إزالة', hidden: '' });
    pick.onclick = function () { file.click(); };
    clear.onclick = function () { imageFile = null; file.value = ''; fileName.textContent = 'لم تُرفق صورة'; clear.hidden = true; };
    file.onchange = function () {
      var f = file.files && file.files[0];
      if (!f) return;
      if (!/^image\/(png|jpeg)$/.test(f.type)) { showError('صيغة الصورة غير مدعومة. أرفق صورة PNG أو JPG.'); file.value = ''; return; }
      if (f.size > MAX_IMG) { showError('حجم الصورة أكبر من 5 ميجابايت.'); file.value = ''; return; }
      imageFile = f; fileName.textContent = f.name + ' (' + Math.max(1, Math.round(f.size / 1024)) + ' ك.ب)'; clear.hidden = false; showError('');
    };
    var ctx = context();
    var auto = el('div', { class: 'sup-auto', text: 'يُرفق تلقائياً: المنشأة، واسمك وبريدك ودورك، والشاشة' +
      (ctx.pageTitle ? ' («' + ctx.pageTitle + '»)' : '') + (ctx.period ? '، والشهر (' + ctx.period + ')' : '') + '، والمتصفح والجهاز، ووقت الإرسال.' });
    errBox = el('div', { class: 'sup-err', role: 'alert', hidden: '' });
    sendBtn = el('button', { type: 'submit', class: 'sup-send', text: 'إرسال الطلب' });
    var cancel = el('button', { type: 'button', class: 'sup-cancel', text: 'إلغاء' });
    cancel.onclick = close;
    form = el('form', { class: 'sup-dialog', novalidate: '' }, [
      el('h2', { id: 'supTitle', text: 'الدعم الفني' }),
      el('p', { class: 'sup-sub', text: 'اكتب لنا ما تواجهه، وسنرد على بريدك.' }),
      errBox,
      el('div', { class: 'sup-field' }, [el('div', { class: 'sup-label' }, [document.createTextNode('نوع الطلب '), el('span', { class: 'sup-req', text: '*' })]), kinds]),
      el('div', { class: 'sup-field' }, [el('label', {}, [document.createTextNode('الوصف '), el('span', { class: 'sup-req', text: '*' })]), desc, count]),
      el('div', { class: 'sup-field' }, [el('label', {}, [document.createTextNode('الهاتف/واتس اب '), el('span', { class: 'sup-req', text: '*' })]), phone]),
      el('div', { class: 'sup-field' }, [el('div', { class: 'sup-label', text: 'صورة للشاشة (اختيارية)' }),
        el('div', { class: 'sup-file' }, [pick, fileName, clear, file]), el('div', { class: 'sup-hint', text: 'PNG أو JPG، حتى 5 ميجابايت.' })]),
      auto,
      el('div', { class: 'sup-actions' }, [sendBtn, cancel])
    ]);
    kinds.addEventListener('change', function () { kinds.classList.remove('sup-invalid'); });
    phone.addEventListener('input', function () { phone.classList.remove('sup-invalid'); });
    form.addEventListener('submit', function (e) { e.preventDefault(); submit(kinds, desc, phone); });
    overlay.replaceChildren(form);
  }

  function showError(msg) { errBox.textContent = msg || ''; errBox.hidden = !msg; }

  function readImage(f) {
    return new Promise(function (resolve, reject) {
      var r = new FileReader();
      r.onload = function () { resolve({ type: f.type, data: String(r.result) }); };
      r.onerror = function () { reject(new Error('تعذر قراءة الصورة. أرفقها مرة أخرى.')); };
      r.readAsDataURL(f);
    });
  }

  async function submit(kinds, desc, phone) {
    var kind = (form.querySelector('input[name=kind]:checked') || {}).value || '';
    var text = desc.value.trim();
    if (!kind) { kinds.classList.add('sup-invalid'); showError('اختر نوع الطلب.'); return; }
    if (!text) { desc.classList.add('sup-invalid'); showError('اكتب وصف المشكلة.'); desc.focus(); return; }
    var tel = phone.value.trim();
    if (!/^\+?[0-9][0-9 -]{6,18}$/.test(tel)) { phone.classList.add('sup-invalid'); showError('أدخل رقم الهاتف أو واتس اب.'); phone.focus(); return; }
    showError('');
    sendBtn.disabled = true; sendBtn.textContent = 'جار الإرسال...';
    try {
      var body = { org_id: CTX.orgId, kind: kind, description: text, phone: tel, context: context() };
      if (imageFile) body.image = await readImage(imageFile);
      var r = await fetch(String(CFG.supabaseUrl || '').replace(/\/+$/, '') + '/functions/v1/support-request', {
        method: 'POST',
        headers: { apikey: CFG.supabaseKey, Authorization: 'Bearer ' + await API.token(), 'Content-Type': 'application/json' },
        body: JSON.stringify(body)
      });
      var d = null;
      try { d = await r.json(); } catch (e) { d = null; }
      if (!r.ok || !d || !d.ok) throw new Error((d && d.error) || 'تعذر إرسال الطلب الآن. حاول مرة أخرى.');
      done(d.code);
    } catch (e) {
      showError(e && e.message && !/Failed to fetch|NetworkError/.test(e.message) ? e.message : 'تعذر الاتصال. تحقق من الإنترنت ثم حاول مجدداً.');
      sendBtn.disabled = false; sendBtn.textContent = 'إرسال الطلب';
    }
  }

  function done(code) {
    var p = el('p', {}, [document.createTextNode('استلمنا طلبك برقم '), el('b', { text: code }), document.createTextNode('، وسنرد على بريدك.')]);
    var ok = el('button', { type: 'button', class: 'sup-send', text: 'إغلاق' });
    ok.onclick = close;
    overlay.replaceChildren(el('div', { class: 'sup-dialog sup-done', role: 'status' }, [el('div', { class: 'sup-ok', text: '✓' }), p,
      el('div', { class: 'sup-actions', style: 'justify-content:center' }, [ok])]));
    ok.focus();
  }

  function open() {
    renderForm();
    overlay.hidden = false;
    var first = form.querySelector('input[name=kind]');
    if (first) first.focus();
  }
  function close() { overlay.hidden = true; overlay.replaceChildren(); }

  function mount() {
    // في شاشات الأداة فقط (لها الشريط العلوي)، ومرة واحدة.
    if (!document.querySelector('.app-header') || document.getElementById('supportButton')) return;
    build();
    var icon = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
    icon.setAttribute('viewBox', '0 0 24 24'); icon.setAttribute('aria-hidden', 'true');
    // سماعة رأس (TW8).
    icon.innerHTML = '<path d="M4 13a8 8 0 0 1 16 0v4a2 2 0 0 1-2 2h-1v-6h3M4 13v4a2 2 0 0 0 2 2h1v-6H4" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>';
    var btn = el('button', { type: 'button', class: 'sup-fab', id: 'supportButton', 'aria-label': 'الدعم الفني',
      title: 'الدعم الفني: أرسل مشكلة أو سؤالاً أو اقتراحاً إلى فريق KPI Central' }, [el('span', { text: 'الدعم الفني' })]);
    btn.insertBefore(icon, btn.firstChild);
    btn.onclick = open;
    document.body.appendChild(btn);
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', mount); else mount();
  window.KPI_SUPPORT = { open: function () { if (overlay) open(); } };
})();
