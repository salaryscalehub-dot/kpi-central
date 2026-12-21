// KPI Central — طبقة التوافق (القرار T16).
// تُشغّل دوال النظام الحالي (legacy/server.js) كما هي في المتصفح فوق «كتاب افتراضي» تُبنى أوراقه من Supabase،
// ثم تُرسل ما تغيّر في الأوراق إلى دوال القاعدة (التي تفرض الصلاحيات وقواعد البيانات من جديد).
// وتوفّر google.script.run وgoogle.script.url للصفحة كما في Apps Script.
(function () {
  'use strict';
  var CFG = window.KPI_CONFIG || {};
  var URL_ = String(CFG.supabaseUrl || '').replace(/\/+$/, '');
  var KEY = CFG.supabaseKey || '';
  var STORE = 'kpi.session';
  var TZ_OFFSET_H = 3; // الرياض، بلا توقيت صيفي.

  // ===== الدوال المنقولة (المرحلة 2: الموارد البشرية D01؛ المرحلة 3: بقية المجالات الأساسية) =====
  // للدوال ذات المجال: المجالات المسموحة الآن. غير المذكور يعيد «لم تُنقل بعد».
  // أوراق بيانات المجالات (كلها بشكل period، indicatorCode، dataJSON، updatedAt).
  var DATA_SHEETS = { D02: 'AdministrativeData', D03: 'ProcurementData', D04: 'FinanceData', D05: 'ITData', D06: 'ProjectsData',
    D07: 'BDData', D08: 'LegalData', D10: 'WarehouseData', D11: 'SharedServicesData', D12: 'RiskData', D13: 'BeneficiaryData' };
  var CORE = ['D01'].concat(Object.keys(DATA_SHEETS));
  // المجالات الأساسية المنقولة، والمخصصة (D001 فما فوق، الدفعة 3).
  var ANY = { indexOf: function (d) { return CORE.indexOf(d) >= 0 || /^D\d{3}$/.test(d) ? 0 : -1; } };
  var PORTED = {
    getCompanySettings: null,
    getIndicatorSettings: ANY,
    getHRData: null,
    saveHRData: null,
    getAdministrativeData: null,
    getProcurementData: null,
    getProcurementSettings: null,
    getFinanceData: null,
    getITData: null,
    getProjectsData: null,
    getBDData: null,
    getLegalData: null,
    getWarehouseData: null,
    getRiskData: null,
    getBeneficiaryData: null,
    getSharedServicesData: null,
    saveUnifiedDomainIndicatorData: CORE,
    getEntryCatalog: ANY,
    saveEntryCatalog: ANY,
    saveIndicatorSettings: ANY,
    saveIndicatorTargets: ANY,
    saveDashboardOrder: { indexOf: function (d) { return d === 'D09' ? 0 : ANY.indexOf(d); } },
    // المرحلة 3، الدفعة 2: الاستراتيجية D09 (الخطة للأدمن، وبيانات الشهر لمدير D09).
    getStrategySettings: null,
    getStrategyData: null,
    saveStrategyMonthlyData: null,
    saveStrategySettings: null,
    saveStrategyCardSettings: null,
    saveStrategyCustomCard: null,
    // المرحلة 3، الدفعة 3: المجالات المخصصة (الإدخال واللوحة). إنشاؤها وإدارة مديريها في المرحلة 4.
    getCustomDomainRuntime: null,
    saveCustomDomainIndicatorValue: null,
    getCustomDomainManagementState: null,
    // المرحلة 4، الدفعة 1: إعدادات الشركة والنظام ومدة تقليب شاشة العرض.
    saveCompanySettings: null,
    getAdminSystemSettings: null,
    saveAdminSystemSettings: null,
    getExecutiveRotation: null,
    saveExecutiveRotation: null,
    // المرحلة 4، الدفعة 2: المدراء والمسؤولون الأعلى والمجالات المخصصة (T20).
    getAdminUsersSettings: null,
    saveAdminUsersSettings: null,
    saveDomainManagerRowLocal: null,
    createCustomDomainLocal: null,
    getCustomDomainManagersLocal: null,
    saveCustomDomainManagerLocal: null,
    sendManagerSetupLink: null,
    sendSeniorSetupLink: null,
    sendCustomDomainManagerSetupLinkLocal: null,
    getPlanUsage: null,
    // المرحلة 4، الدفعة 3: رابط شاشة العرض (T22).
    getDisplayLink: null,
    createDisplayLink: null,
    revokeDisplayLink: null,
    // المرحلة 4، الدفعة 4: التذكير (T23).
    sendDomainReminder: null,
    // المرحلة 5، الدفعة 5ج: صفحة «الاشتراك والفوترة» (T27؛ بالتنسيق مع محادثة المرحلة 4).
    getBillingInfo: null,
    saveBillingDetails: null,
    // شعار المنشأة (T79): الرفع والحذف من «إعدادات النظام» للأدمن.
    uploadOrgLogo: null,
    removeOrgLogo: null
  };
  // دوال الجلسة في النظام الحالي لا تُستدعى هنا: الدخول عبر Supabase.
  var NOT_HERE = { getAuthStatus: 1, requestInitialAdminSetup: 1, completeAccountSetup: 1, loginApp: 1, renewDisplaySession: 1 };

  // ===== الجلسة =====
  // جلسة كل تبويب مستقلة: الدخول بحساب آخر في تبويب آخر (مدير مثلاً) يغيّر الجلسة المشتركة في localStorage،
  // فتُنسخ هنا عند فتح الأداة إلى sessionStorage، ولا يُؤخذ من المشتركة إلا ما كان للبريد نفسه.
  function parse(v) { try { return JSON.parse(v || 'null'); } catch (e) { return null; } }
  function sharedSession() { return parse(localStorage.getItem(STORE)); }
  // شاشة العرض (T22): جلستها في هذا التبويب فقط، ولا تمس جلسة المستخدم المشتركة.
  var DISPLAY = sessionStorage.getItem('kpiDisplay') || '';
  // «معاينة كما يراها العميل» (T91): شاشة الأدمن كاملة للعرض فقط، بجلسة هذا التبويب وحده (كشاشة العرض).
  var PREVIEW = sessionStorage.getItem('kpiPreview') || '';
  function loadSession() {
    var own = parse(sessionStorage.getItem(STORE));
    if (DISPLAY || PREVIEW) return own;
    if (!own) {
      own = sharedSession();
      if (own) sessionStorage.setItem(STORE, JSON.stringify(own));
      return own;
    }
    var shared = sharedSession();
    // التبويبات بالحساب نفسه تتشارك آخر تجديد (رمز التجديد يُستعمل مرة واحدة).
    if (shared && shared.email === own.email && (shared.expires_at || 0) > (own.expires_at || 0)) {
      sessionStorage.setItem(STORE, JSON.stringify(shared));
      return shared;
    }
    return own;
  }
  function saveSession(n) {
    sessionStorage.setItem(STORE, JSON.stringify(n));
    if (DISPLAY || PREVIEW) return;
    var shared = sharedSession();
    if (!shared || shared.email === n.email) localStorage.setItem(STORE, JSON.stringify(n));
  }
  function dropSession() {
    var own = parse(sessionStorage.getItem(STORE)), shared = sharedSession();
    sessionStorage.removeItem(STORE);
    if (DISPLAY || PREVIEW) return;
    if (shared && own && shared.email === own.email) localStorage.removeItem(STORE);
  }
  function toLogin(reason) {
    try { sessionStorage.clear(); } catch (e) { /* */ }
    // شاشة العرض تفتح جلسة جديدة بالرمز نفسه؛ وإن أُلغي الرابط تعرض صفحتها رسالة ذلك.
    if (DISPLAY) { location.replace('tv.html?' + encodeURIComponent(DISPLAY)); return; }
    // المعاينة المنتهية أو الملغاة: صفحتها تعرض ذلك (لا رمز في العنوان).
    if (PREVIEW) { location.replace('preview.html#ended'); return; }
    location.replace('./' + (reason ? '#' + reason : ''));
  }
  var CTX = (function () {
    var org = sessionStorage.getItem('kpiOrgId');
    if (!loadSession() || !org) { toLogin(); return null; }
    return { orgId: org, role: sessionStorage.getItem('kpiUserRole') || '',
             domainCode: sessionStorage.getItem('kpiDomainCodeDb') || sessionStorage.getItem('kpiDomainCode') || '',
             email: (loadSession() || {}).email || '' };
  })();

  async function token() {
    var s = loadSession();
    if (!s) { toLogin(); throw new Error('انتهت الجلسة. سجّل الدخول مجدداً.'); }
    if (s.expires_at - 60 > Date.now() / 1000) return s.access_token;
    var r = await fetch(URL_ + '/auth/v1/token?grant_type=refresh_token', {
      method: 'POST', headers: { apikey: KEY, 'Content-Type': 'application/json' },
      body: JSON.stringify({ refresh_token: s.refresh_token }) });
    if (!r.ok) { dropSession(); toLogin(); throw new Error('انتهت الجلسة. سجّل الدخول مجدداً.'); }
    var b = await r.json();
    var n = { access_token: b.access_token, refresh_token: b.refresh_token,
              expires_at: b.expires_at || Math.floor(Date.now() / 1000) + (b.expires_in || 3600), email: s.email };
    saveSession(n);
    return n.access_token;
  }

  async function req(method, path, body, extra) {
    var headers = Object.assign({ apikey: KEY, Authorization: 'Bearer ' + await token(), 'Content-Type': 'application/json' }, extra || {});
    var r;
    try { r = await fetch(URL_ + path, { method: method, headers: headers, body: body === undefined ? undefined : JSON.stringify(body) }); }
    catch (e) { throw new Error('تعذر الاتصال. تحقق من الإنترنت ثم حاول مجدداً.'); }
    var text = await r.text(), data = null;
    try { data = text ? JSON.parse(text) : null; } catch (e) { data = text; }
    if (r.status === 401) { dropSession(); toLogin(); throw new Error('انتهت الجلسة. سجّل الدخول مجدداً.'); }
    if (!r.ok) {
      var err = new Error((data && (data.message || data.error)) || 'تعذر تنفيذ الطلب.');
      err.hint = data && data.hint; err.status = r.status;
      throw err;
    }
    return data;
  }
  var get = function (path) { return req('GET', '/rest/v1/' + path); };
  var rpc = function (name, body) { return req('POST', '/rest/v1/rpc/' + name, body); };
  var eq = encodeURIComponent;

  // ===== نسخة الجمعيات (TN3) =====
  // منشأة الجمعية: مجالاتها N تُعرض بشاشات مجالها الأب (domains.family، TN1). فيرى كود الأداة رمز الأب (N04 ← D04)
  // عند التحميل، ويعود رمز N عند كل حفظ. ومجال N بلا أب (المستفيدون، التطوع) لا يُعرض حتى تُبنى شاشاته (المرحلة 4).
  // القطاع الخاص لا يمر بهذه الطبقة: السلوك هو نفسه حرفياً.
  var NP = { on: false, toL: {}, fromL: {}, hidden: {} };
  function npSetup(org, domains) {
    NP = { on: org.sector === 'nonprofit', toL: {}, fromL: {}, hidden: {} };
    window.KPI_SECTOR = NP.on ? 'nonprofit' : 'private';
    if (!NP.on) return;
    npWordsStart();
    domains.forEach(function (d) {
      if (!/^N/.test(d.code)) return;
      if (d.family) { NP.toL[d.code] = d.family; NP.fromL[d.family] = d.code; } else NP.hidden[d.code] = true;
    });
  }
  // المصطلحات (TN4): للجمعية «الجمعية» بدل «الشركة/المنشأة» في نصوص الواجهة الظاهرة والعناوين الإرشادية فقط (لا في
  // حقول الإدخال ولا القيم)، بالكلمات المعرّفة والمضافة وحدها كي لا يُمس اسم كتبه المستخدم. القطاع الخاص كما هو.
  var NP_WORDS = [[/للمنشأة/g, 'للجمعية'], [/المنشأة/g, 'الجمعية'], [/منشأتك/g, 'جمعيتك'], [/منشأتكم/g, 'جمعيتكم'], [/المنشآت/g, 'الجمعيات'],
    [/الشركة/g, 'الجمعية'], [/للشركة/g, 'للجمعية'], [/شركتك/g, 'جمعيتك'], [/شركتكم/g, 'جمعيتكم']];
  // مؤشرات الجمعيات (المرحلة 4، TN5؛ docs/NONPROFIT_INDICATORS.md): لكل مؤشر يُعدَّل للجمعية نصوصه وتسميات حقوله
  // وتسميات بطاقته في اللوحة، أو حذفه. الرمز والبطاقة وقواعد التحقق كما هي؛ والنصوص نفسها في قالب القاعدة.
  var NP_IND = {
    PM01: { texts: { name: 'حالة البرامج والمشاريع', definition: 'متابعة حجم محفظة البرامج والمشاريع وحالات التأخر والتعثر.',
      purpose: 'إظهار توزيع حالات البرامج والمشاريع القائمة.', formula: 'عدد البرامج والمشاريع في كل حالة ÷ إجماليها × 100.',
      requiredData: 'اسم كل برنامج أو مشروع وحالته: وفق الخطة / متأخر / متعثر.', measurementBasis: 'حالة البرامج والمشاريع القائمة بنهاية شهر القياس.' } },
    PM02: { texts: { name: 'تقدم تنفيذ البرامج والمشاريع', definition: 'مقارنة الإنجاز الفعلي بالمخطط لكل برنامج أو مشروع وإظهار فجوة التنفيذ.',
      purpose: 'متابعة تقدم التنفيذ ومعدل الإنجاز الفعلي للبرامج والمشاريع.',
      formula: 'الفجوة = الفعلي − المخطط بالنقاط المئوية. تقييم البطاقة = المتوسط الحسابي لنسب الإنجاز الفعلي لجميع البرامج والمشاريع.',
      requiredData: 'اسم البرنامج أو المشروع، الإنجاز المخطط %، الإنجاز الفعلي %.', measurementBasis: 'نسب تراكمية بنهاية الشهر؛ متوسط حسابي متساوي الأوزان للبرامج والمشاريع.' } },
    PM03: { texts: { name: 'موازنة البرنامج (المنحة) والمصروفات', definition: 'متابعة استهلاك المنحة المخصصة لكل برنامج.',
      purpose: 'إظهار المنحة والمصروف منها والتنبيه عند تجاوز المنحة.',
      formula: 'استهلاك المنحة = المصروف ÷ المنحة × 100. يُلوَّن كل برنامج وحده: أحمر عند تجاوز منحته وأخضر خلاف ذلك؛ وتصير البطاقة حمراء إن تجاوز أي برنامج.',
      requiredData: 'اسم البرنامج، المنحة المخصصة للبرنامج، المصروف منها المتراكم.', measurementBasis: 'المنحة المخصصة والمصروف الفعلي المتراكم بنهاية الشهر.' },
      labels: { budget: 'المنحة المخصصة للبرنامج / ريال', spent: 'المصروف منها المتراكم / ريال' },
      card: [[/^الموازنة$/, 'المنحة'], [/^المصروف الفعلي$/, 'المصروف'], [/^المشروع$/, 'البرنامج']] },
    PM04: { removed: true },
    // الاستدامة المالية، الدفعة الأولى (TN10).
    FI08: { texts: { name: 'تحصيل المنح والتبرعات', definition: 'تحصيل المنح والتبرعات الموعود بها (المخطط لها) خلال الشهر.',
      purpose: 'متابعة نسبة ما حُصّل فعلياً من المنح والتبرعات الموعود بها.',
      requiredData: 'المنح والتبرعات الموعود بها (المخطط لها)، والمحصّل منها فعلياً.',
      formula: 'المحصّل فعلياً ÷ الموعود به × 100.', measurementBasis: 'الموعود به المستحق خلال الشهر وما حُصّل منه.' },
      labels: { due: 'المنح والتبرعات الموعود بها (المخطط لها) / ريال', collected: 'المحصّل منها فعلياً / ريال' },
      card: [[/المستحق:/g, 'الموعود به:'], [/المحصل:/g, 'المحصّل:']] },
    FI09: { removed: true },
    FI11: { removed: true },
    // تنمية الموارد المالية (TN13): البنية والنصوص في bdNonprofitSpecs_؛ هنا كلمات البطاقات في اللوحة.
    BD02: { card: [[/قيمة الفرص/g, 'قيمة الطلبات'], [/فرصة/g, 'طلب']] },
    BD03: { card: [[/رابحة:/g, 'مقبولة:'], [/خاسرة:/g, 'مرفوضة:']] },
    BD04: { card: [[/عملاء جدد/g, 'متبرعون جدد'], [/عملاء حاليون/g, 'متبرعون متكررون'], [/نوع الأعمال/g, 'نوع المتبرع'], [/المبيعات/g, 'التبرعات']] },
    BD05: { card: [[/المبيعات/g, 'التبرعات']] },
    BD06: { card: [[/مبيعات الفريق/g, 'محقق الفريق'], [/المبيعات/g, 'المحقق']] },
    BD07: { card: [[/^الفرصة$/, 'الجهة أو الحملة'], [/^الاحتمال$/, 'احتمال التحقق'], [/^الإغلاق$/, 'الشهر المتوقع']] },
    BD08: { card: [[/عميل جديد/g, 'جهة جديدة'], [/قيمة التعاقد/g, 'قيمة الالتزامات'], [/عميل/g, 'جهة']] },
    BD09: { removed: true },
    // المستودعات والتبرعات العينية (TN15): يبقى WH01 وWH03 وWH04 وWH05.
    WH03: { texts: { unit: 'ريال', performanceDirection: 'lower',
      formula: 'إجمالي قيمة الأصناف الراكدة وبطيئة الحركة = مجموع (الكمية × تكلفة الوحدة)، ويُقارن بالمستهدف بالريال؛ والأقل أفضل.' } },
    WH01: { texts: { name: 'قيمة المخزون مع التبرعات العينية الواردة', definition: 'إجمالي القيمة المالية للمخزون، ومنه التبرعات العينية الواردة، مع قيمة مخزون كل مستودع ونسبته من الإجمالي.',
      // TN34: خانة اختيارية «منها تبرعات عينية» لكل مستودع.
      requiredData: 'اسم المستودع، وقيمة المخزون، ومنها التبرعات العينية (اختياري).',
      listConfig: { property: 'warehouses', maxRows: 300, fields: [
        { key: 'name', label: 'اسم المستودع', type: 'text' },
        { key: 'value', label: 'قيمة المخزون', type: 'number', integer: false },
        { key: 'donated', label: 'منها تبرعات عينية (اختياري)', type: 'number', integer: false, optional: true }
      ] } } },
    WH02: { removed: true },
    WH06: { removed: true },
    WH07: { removed: true },
    WH08: { removed: true },
    WH09: { removed: true },
    // الحوكمة والامتثال (TN14): الجديدة في riskNonprofitSpecs_؛ وحُذف سجل المخاطر وملاحظات المراجعة القديمة.
    RK01: { removed: true },
    RK03: { removed: true },
    RK05: { removed: true },
    RK06: { removed: true },
    PM05: { texts: { name: 'دفعات المنح المستلمة مقابل المستحقة', definition: 'متابعة دفعات المنح المستحقة من المانحين والمستلم منها.',
      purpose: 'قياس نسبة الدفعات المستلمة من المستحقة ومقارنتها بالمستهدف.',
      formula: 'نسبة الاستلام = المستلمة المتراكمة ÷ المستحقة المتراكمة × 100؛ الأعلى أفضل.',
      requiredData: 'الدفعات المستحقة المتراكمة، الدفعات المستلمة المتراكمة.', measurementBasis: 'قيم تراكمية بنهاية شهر القياس.' },
      labels: { invoiced: 'الدفعات المستحقة المتراكمة / ريال', collected: 'الدفعات المستلمة المتراكمة / ريال' },
      card: [[/نسبة التحصيل/g, 'نسبة الاستلام'], [/المفوترة/g, 'المستحقة'], [/المحصلة/g, 'المستلمة']] },
    PM06: { texts: { name: 'مخاطر البرامج والمشاريع', definition: 'المخاطر القائمة في كل برنامج أو مشروع ومستوى خطورتها.',
      purpose: 'رصد المخاطر التي قد تؤثر في تنفيذ البرامج والمشاريع ومتابعتها شهرياً.',
      requiredData: 'البرنامج أو المشروع (من بطاقة حالة البرامج والمشاريع)، اسم الخطر، مستوى الخطورة: منخفض / متوسط / عالٍ.' },
      labels: { projectId: 'البرنامج أو المشروع' },
      card: [[/^المشروع$/, 'البرنامج أو المشروع']] },
    PM07: { texts: { name: 'البرامج والمشاريع المتعثرة', definition: 'البرامج والمشاريع التي حالتها «متعثر» في بطاقة حالة البرامج والمشاريع.',
      purpose: 'إبراز البرامج والمشاريع المتعثرة لمتابعتها.', requiredData: 'تُقرأ من بطاقة حالة البرامج والمشاريع، دون إدخال.',
      formula: 'البرامج والمشاريع التي حالتها «متعثر» في الشهر نفسه.', measurementBasis: 'حالة البرامج والمشاريع بنهاية شهر القياس.' },
      card: [[/^المشروع$/, 'البرنامج أو المشروع'], [/^لا توجد مشاريع متعثرة$/, 'لا توجد برامج أو مشاريع متعثرة']] }
  };
  // تعريفات المؤشرات في الأداة (projectsSpecs_ وأمثالها): للجمعية تُحذف المحذوفة وتُعدَّل النصوص وتسميات الحقول.
  // extra: دالة تعريفات خاصة بالجمعيات تُضاف للجمعية وحدها (مثل financeNonprofitSpecs_، TN10).
  window.__kpiNpSpecs = function (list, extra) {
    if (!NP.on || !Array.isArray(list)) return list;
    if (typeof extra === 'function') {
      // override: true يُدمج فوق المؤشر القائم بالرمز نفسه؛ والباقي يُضاف.
      var more = extra();
      list = list.map(function (x) {
        var o = more.filter(function (m) { return m.override && m.indicatorCode === x.indicatorCode; })[0];
        if (!o) return x;
        var y = Object.assign({}, x, o);
        delete y.override;
        return y;
      }).concat(more.filter(function (m) { return !m.override; }));
    }
    return list.filter(function (x) { return !(NP_IND[x.indicatorCode] || {}).removed; }).map(function (x) {
      var p = NP_IND[x.indicatorCode];
      if (!p) return x;
      var y = Object.assign({}, x, p.texts || {});
      var relabel = function (f) {
        if (Array.isArray(f)) return p.labels && p.labels[f[0]] ? [f[0], p.labels[f[0]]].concat(f.slice(2)) : f;
        if (f && typeof f === 'object') { var k = f.key || f.property; return p.labels && p.labels[k] ? Object.assign({}, f, { label: p.labels[k] }) : f; }
        return f;
      };
      if (Array.isArray(y.fields)) y.fields = y.fields.map(relabel);
      if (y.listConfig && Array.isArray(y.listConfig.fields)) y.listConfig = Object.assign({}, y.listConfig, { fields: y.listConfig.fields.map(relabel) });
      return y;
    });
  };
  function npCardWord(node, t) {
    var card = node.parentElement && node.parentElement.closest && node.parentElement.closest('[data-code]');
    var p = card && NP_IND[card.dataset.code];
    if (!p || !p.card) return t;
    var trimmed = t.trim();
    p.card.forEach(function (w) {
      if (w[0].global) t = t.replace(w[0], w[1]);
      else if (w[0].test(trimmed)) t = t.replace(trimmed, w[1]);
    });
    return t;
  }
  var npWordsOn = false;
  function npWord(t, node) { NP_WORDS.forEach(function (w) { t = t.replace(w[0], w[1]); }); return node ? npCardWord(node, t) : t; }
  function npWordsIn(root) {
    if (!root) return;
    var walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT), n;
    while ((n = walker.nextNode())) {
      var tag = n.parentElement && n.parentElement.tagName;
      if (tag === 'SCRIPT' || tag === 'STYLE' || tag === 'TEXTAREA') continue;
      var v = npWord(n.nodeValue, n); if (v !== n.nodeValue) n.nodeValue = v;
    }
    if (root.querySelectorAll) root.querySelectorAll('[placeholder]').forEach(function (e) {
      if (/شرك|منشأ/.test(e.placeholder)) e.placeholder = npWord(e.placeholder);
    });
  }
  function npWordsStart() {
    if (npWordsOn) return;
    npWordsOn = true;
    var go = function () {
      npWordsIn(document.body);
      new MutationObserver(function (list) {
        list.forEach(function (m) {
          if (m.type === 'characterData') { var v = npWord(m.target.nodeValue, m.target); if (v !== m.target.nodeValue) m.target.nodeValue = v; }
          else m.addedNodes.forEach(function (a) { if (a.nodeType === 1) npWordsIn(a); else if (a.nodeType === 3) { var w = npWord(a.nodeValue, a); if (w !== a.nodeValue) a.nodeValue = w; } });
        });
      }).observe(document.body, { childList: true, subtree: true, characterData: true });
    };
    if (document.body) go(); else document.addEventListener('DOMContentLoaded', go, { once: true });
  }
  // رمز المجال كما تراه الأداة، ورمزه في القاعدة.
  function npLc(code) { return NP.on && NP.toL[code] || code; }
  function npRc(code) { return NP.on && NP.fromL[code] || code; }
  // المؤشر المخصص يحمل رمز مجاله (N04_C… ← D04_C…)؛ وبقية المؤشرات برموزها نفسها.
  function npLi(domain, ind) { var l = npLc(domain); return l !== domain && String(ind).indexOf(domain + '_') === 0 ? l + String(ind).slice(domain.length) : ind; }
  function npRi(legacyDomain, ind) { var r = npRc(legacyDomain); return r !== legacyDomain && String(ind).indexOf(legacyDomain + '_') === 0 ? r + String(ind).slice(legacyDomain.length) : ind; }
  function npHidden(code) { return NP.on && !!NP.hidden[code]; }
  // صف عضوية أو عضو بالرموز كما تراها الأداة (المجال، ومجالات المسؤول الأعلى).
  function lMember(m) {
    if (!NP.on || !m) return m;
    var x = Object.assign({}, m);
    if (x.domain_code) x.domain_code = npLc(x.domain_code);
    if (Array.isArray(x.domain_codes)) x.domain_codes = x.domain_codes.filter(function (c) { return !npHidden(c); }).map(npLc);
    return x;
  }

  // ===== الكتاب الافتراضي =====
  // كل ورقة: مصفوفة صفوف (الأول عناوين) بواجهة Sheet المستخدمة في Code.js.
  function Sheet(name, rows, book) {
    this._name = name; this._d = rows; this._book = book;
  }
  Sheet.prototype = {
    getName: function () { return this._name; },
    getParent: function () { return this._book; },
    getSheetId: function () { return this._name; },
    _w: function () { return this._d.reduce(function (m, r) { return Math.max(m, r.length); }, 0); },
    getLastRow: function () {
      for (var i = this._d.length; i > 0; i--) if (this._d[i - 1].some(function (c) { return c !== '' && c !== null && c !== undefined; })) return i;
      return 0;
    },
    getLastColumn: function () { return this._w(); },
    getMaxColumns: function () { return this._w(); },
    getMaxRows: function () { return Math.max(this._d.length, 1000); },
    getDataRange: function () { return this.getRange(1, 1, Math.max(this.getLastRow(), 1), Math.max(this._w(), 1)); },
    getRange: function (r, c, nr, nc) {
      if (typeof r === 'string') throw new Error('نطاق نصي غير مدعوم: ' + r);
      return new Range(this, r, c, nr || 1, nc || 1);
    },
    insertColumnsAfter: function () {}, insertRowsAfter: function () {}, setFrozenRows: function () {},
    appendRow: function (row) { this._d.splice(this.getLastRow(), 0, row.slice()); },
    deleteRow: function (i) { this._d.splice(i - 1, 1); },
    clear: function () { this._d.length = 0; }
  };
  function Range(sheet, r, c, nr, nc) { this.s = sheet; this.r = r; this.c = c; this.nr = nr; this.nc = nc; }
  Range.prototype = {
    getValues: function () {
      var out = [];
      for (var i = 0; i < this.nr; i++) {
        var row = this.s._d[this.r - 1 + i] || [], o = [];
        for (var j = 0; j < this.nc; j++) { var v = row[this.c - 1 + j]; o.push(v === undefined || v === null ? '' : v); }
        out.push(o);
      }
      return out;
    },
    getDisplayValues: function () { return this.getValues().map(function (r) { return r.map(String); }); },
    // لا معادلات في الكتاب الافتراضي.
    getFormulas: function () { return this.getValues().map(function (r) { return r.map(function () { return ''; }); }); },
    getValue: function () { return this.getValues()[0][0]; },
    setValues: function (v) {
      for (var i = 0; i < v.length; i++) {
        var row = this.s._d[this.r - 1 + i] || (this.s._d[this.r - 1 + i] = []);
        for (var j = 0; j < v[i].length; j++) {
          while (row.length < this.c - 1 + j) row.push('');
          var x = v[i][j];
          // Apps Script يحفظ «'نص» نصاً ويقرؤه دون الفاصلة.
          row[this.c - 1 + j] = typeof x === 'string' && x.charAt(0) === "'" ? x.slice(1) : x;
        }
      }
      return this;
    },
    setValue: function (x) { return this.setValues([[x]]); },
    clearContent: function () { return this.setValues(this.getValues().map(function (r) { return r.map(function () { return ''; }); })); },
    setNumberFormat: function () { return this; }, setNumberFormats: function () { return this; }
  };

  var book = { _s: {}, getSheetByName: function (n) { return this._s[n] || null; }, getId: function () { return CTX && CTX.orgId; }, getSpreadsheetTimeZone: function () { return 'Asia/Riyadh'; },
    getSheets: function () { var s = this._s; return Object.keys(s).map(function (k) { return s[k]; }); },
    insertSheet: function (n) { throw new Error('هذه الوظيفة لم تُنقل بعد إلى النسخة الجديدة (ورقة ' + n + ').'); } };

  // ===== تحويل الجداول إلى أوراق وبالعكس =====
  var IND_HEADER = ['domainCode', 'indicatorCode', 'name', 'type', 'definition', 'purpose', 'formula', 'requiredData', 'unit',
    'displayUnits', 'enabled', 'target', 'performanceDirection', 'displayShape', 'targetLocal', 'targetExternal', 'customFields',
    'calculationConfig', 'isCustom', 'measurementBasis', 'tolerancePercent', 'displayOrientation', 'order', 'displayWidth',
    'displayHeight', 'dependencies'];
  var HR_HEADER = ['period', 'indicatorCode', 'fieldCode', 'organizationalUnit', 'value', 'measurementDate', 'updatedAt', 'revision'];
  var DATA_HEADER = ['period', 'indicatorCode', 'dataJSON', 'updatedAt'];
  // المجالات المخصصة: مؤشراتها في ورقة Indicators، وقيمها في CustomIndicatorData؛ وCustomIndicators القديمة فارغة.
  var CUSTOM_DATA_HEADER = ['recordId', 'domainCode', 'indicatorId', 'period', 'inputValuesJson', 'calculatedValue', 'completionStatus',
    'notes', 'updatedBy', 'updatedAt'];
  var CUSTOM_INDICATOR_HEADER = ['indicatorId', 'domainCode', 'name', 'metricType', 'unit', 'inputSchemaJson', 'calculationJson',
    'targetValue', 'direction', 'visualization', 'displayOrder', 'enabled', 'createdAt', 'updatedAt'];
  var cell = function (v) { return v === null || v === undefined ? '' : v; };
  var state = { loaded: 0, values: {}, indicators: {}, rosters: {} };

  function indicatorRow(i) {
    var s = Object.assign({}, i.settings || {});
    s.domainCode = i.domain_code; s.indicatorCode = i.indicator_code;
    if (i.name !== null) s.name = i.name;
    s.enabled = i.enabled;
    s.target = cell(i.target);
    // الفارغ أو الصفر (القيمة التي كانت تُكتب افتراضياً) يعني «بلا هامش خاص»، فيأخذ الافتراضي.
    if (!Number(s.tolerancePercent)) s.tolerancePercent = state.defaultTolerance || 0;
    var header = IND_HEADER.concat(Object.keys(s).filter(function (k) { return IND_HEADER.indexOf(k) < 0; }));
    return { header: header, row: s };
  }

  async function loadBook() {
    // وضع المرجع (للاختبار فقط): أوراق النظام الحالي كما هي بدل Supabase، للقراءة فقط.
    if (window.KPI_REFERENCE_SHEETS) {
      // زمن استجابة أول تحميل كما في الخادم، وإلا وصلت الردود قبل أن تطلب الصفحة بقية بياناتها فاختلف ترتيب الرسم.
      if (!state.loaded) await new Promise(function (r) { setTimeout(r, 400); });
      book._s = {};
      Object.keys(window.KPI_REFERENCE_SHEETS).forEach(function (n) {
        book._s[n] = new Sheet(n, JSON.parse(JSON.stringify(window.KPI_REFERENCE_SHEETS[n])), book);
      });
      state.loaded = Date.now();
      return;
    }
    var o = eq(CTX.orgId);
    var res = await Promise.all([
      get('organizations?select=id,name,logo_path,sector&id=eq.' + o),
      get('domains?select=code,name,enabled,responsible_email,access_state,display_order,description,created_at,updated_at,family&org_id=eq.' + o + '&deleted_at=is.null&order=display_order,code'),
      get('memberships?select=role,domain_code,name&org_id=eq.' + o + '&deleted_at=is.null'),
      get('org_preferences?select=preferences,rotation_seconds&org_id=eq.' + o),
      get('indicators?select=domain_code,indicator_code,name,enabled,sort_order,target,unit,display_shape,settings,updated_at&org_id=eq.' + o + '&deleted_at=is.null&order=domain_code,sort_order,indicator_code'),
      get('indicator_values?select=domain_code,indicator_code,period,data,revision,updated_at&org_id=eq.' + o + '&deleted_at=is.null&order=period,indicator_code'),
      get('entry_rosters?select=domain_code,roster_key,items,revision,updated_at&org_id=eq.' + o + '&deleted_at=is.null'),
      get('strategy_plans?select=settings,revision,updated_at&org_id=eq.' + o + '&deleted_at=is.null'),
      get('strategy_values?select=period,data,revision,updated_at&org_id=eq.' + o + '&card_code=eq.MONTH&deleted_at=is.null&order=period'),
      // المعاينة المنتهية تُرفض قائمة أعضائها؛ فلا تمنع التحقق التالي من انتهائها (المنشأة لا تُقرأ).
      DISPLAY ? Promise.resolve([]) : PREVIEW ? rpc('org_members', { p_org_id: CTX.orgId }).catch(function () { return []; }) : rpc('org_members', { p_org_id: CTX.orgId })
    ]);
    if (DISPLAY && !res[0].length) { toLogin(); throw new Error('رابط شاشة العرض أُلغي. اطلب رابطاً جديداً من أدمن منشأتك.'); }
    if (PREVIEW && !res[0].length) { toLogin(); throw new Error('انتهت المعاينة.'); }
    if (PREVIEW) previewBanner(res[0][0] || {});
    var org = res[0][0] || {}, domains = res[1], members = res[2], prefs = (res[3][0] || {}).preferences || {};
    npSetup(org, domains);
    var rawEmails = res[9] || [];
    if (NP.on) {
      // TN3: رموز الأداة، وبلا المجالات التي لم تُبنَ شاشاتها بعد.
      domains = domains.filter(function (d) { return !npHidden(d.code); }).map(function (d) { return Object.assign({}, d, { code: npLc(d.code) }); });
      members = members.filter(function (m) { return !npHidden(m.domain_code); }).map(lMember);
      res[9] = (res[9] || []).filter(function (m) { return !npHidden(m.domain_code); }).map(lMember);
      res[4] = res[4].filter(function (i) { return !npHidden(i.domain_code); })
        .map(function (i) { return Object.assign({}, i, { domain_code: npLc(i.domain_code), indicator_code: npLi(i.domain_code, i.indicator_code) }); });
      res[5] = res[5].filter(function (v) { return !npHidden(v.domain_code); })
        .map(function (v) { return Object.assign({}, v, { domain_code: npLc(v.domain_code), indicator_code: npLi(v.domain_code, v.indicator_code) }); });
      res[6] = res[6].filter(function (r) { return !npHidden(r.domain_code); }).map(function (r) { return Object.assign({}, r, { domain_code: npLc(r.domain_code) }); });
    }
    setOrgLogo(org.logo_path ? logoUrl(org.logo_path) : '');
    state.prefs = res[3][0] || null;
    // هامش السماح الافتراضي (إعدادات النظام) يسري على كل مؤشر لم يُحدَّد له هامش خاص.
    var sysTol = Number(((prefs.ADMIN_SYSTEM_SETTINGS || {}).defaultTolerance));
    state.defaultTolerance = Number.isFinite(sysTol) && sysTol > 0 ? sysTol : 0;
    // org_members: الأدمن يرى كل الأعضاء ببريدهم وجوالهم، وغيره نفسه فقط؛ فأسماء البقية من memberships.
    var emails = res[9] || [];
    state.members = emails;
    state.rawMembers = rawEmails;
    // اسم المستخدم في عنوان «لوحة المسؤول الأعلى - الاسم» (T88).
    var meRow = emails.filter(function (m) { return String(m.email || '').toLowerCase() === String(CTX.email || '').toLowerCase(); })[0];
    window.KPI_USER_NAME = meRow && meRow.name ? String(meRow.name) : '';
    if (DISPLAY) {
      // رابط شاشة العرض: لمسؤول أعلى (T90) يعرض اسمه وبطاقات مجالاته كصفحته؛ والرابط العام كما هو.
      var dctx = null;
      try { dctx = await rpc('display_context'); } catch (e) { dctx = null; }
      window.KPI_USER_NAME = dctx && dctx.member ? String(dctx.name || '') : '';
      document.documentElement.classList.toggle('kpi-senior-link', !!(dctx && dctx.member));
    }
    if (CTX.role === 'senior') {
      var roleLabel = document.querySelector('.app-header__role');
      if (roleLabel && /^لوحة المسؤول الأعلى/.test(roleLabel.textContent.trim()))
        roleLabel.textContent = 'لوحة المسؤول الأعلى' + (window.KPI_USER_NAME ? ' - ' + window.KPI_USER_NAME : '');
    }
    if (CTX.role === 'admin') members = emails;
    var byRole = function (role, d) { return members.filter(function (m) { return m.role === role && (!d || m.domain_code === d); })[0] || {}; };

    // Settings: الشركة في الأعمدة A–E، والمجالات الأساسية في G–L (كما في الملف الحالي).
    var settings = [['اسم الشركة', 'اسم الآدمن', 'البريد الإلكتروني للآدمن', 'اسم المسؤول الأعلى', 'البريد الإلكتروني للمسؤول الأعلى', '',
      'كود المجال', 'المجال', 'التفعيل', 'اسم المسؤول', 'البريد الإلكتروني', 'رقم الجوال']];
    var core = domains.filter(function (d) { return d.code.length === 3; });
    var custom = domains.filter(function (d) { return d.code.length === 4; });
    // TN3: حفظ إعدادات الشركة يشترط المجالات الأساسية الـ11؛ وللجمعية عدد مجالاتها المعروضة (validatePayload_ أدناه).
    window.__kpiNpDomainCount = NP.on ? core.length : 0;
    // وصفحة إعدادات النظام تشترط العدد نفسه (CompanySettings.html: window.KPI_DOMAIN_COUNT || 11).
    if (NP.on) window.KPI_DOMAIN_COUNT = core.length;
    var emailOf = function (role, d) { return (emails.filter(function (m) { return m.role === role && (!d || m.domain_code === d); })[0] || {}).email || ''; };
    var admin = byRole('admin'), senior = byRole('senior');
    // الاسم الفارغ يُعرض بالبريد: نموذج الإعدادات المخفي في الأداة الحالية يشترط الاسم (T20).
    var adminEmail = CTX.role === 'admin' ? CTX.email : '', seniorEmail = emailOf('senior');
    for (var i = 0; i < Math.max(core.length, 1); i++) {
      var d = core[i], mgr = d ? byRole('manager', d.code) : {}, mgrEmail = d ? (emailOf('manager', d.code) || cell(d.responsible_email)) : '';
      settings.push([i === 0 ? cell(org.name) : '', i === 0 ? (cell(admin.name) || adminEmail) : '', i === 0 ? adminEmail : '',
        i === 0 ? (cell(senior.name) || seniorEmail) : '', i === 0 ? seniorEmail : '', '',
        d ? d.code : '', d ? d.name : '', d ? (d.enabled ? 'نعم' : 'لا') : '', d ? (cell(mgr.name) || mgrEmail) : '',
        mgrEmail, d ? cell(mgr.phone) : '']);
    }
    // إعدادات النظام في M2، والمسؤولون الأعلى في N2، كما في الملف الحالي (getAdminSystemSettings، seniorUsersRead_).
    var seniors = members.filter(function (m) { return m.role === 'senior'; }).map(function (m) {
      var u = { name: cell(m.name), email: cell(m.email), title: cell(m.title), permission: m.domain_codes ? 'domains' : 'full' };
      if (m.domain_codes) u.domains = m.domain_codes.slice();
      return u;
    });
    settings[0].push('ADMIN_SYSTEM_SETTINGS', 'ADMIN_SENIOR_USERS');
    settings[1].push(prefs.ADMIN_SYSTEM_SETTINGS ? JSON.stringify(prefs.ADMIN_SYSTEM_SETTINGS) : '', CTX.role === 'admin' ? JSON.stringify(seniors) : '');
    var customSheet = [['domainCode', 'name', 'description', 'enabled', 'accessState', 'displayOrder', 'managerName', 'managerEmail',
      'managerPhone', 'createdAt', 'updatedAt']].concat(custom.map(function (d) {
        // مدير المجال المخصص هو صاحب العضوية في القاعدة (لا البريد المسجل في الورقة)، فبريده هو بريد الجلسة.
        var m = byRole('manager', d.code);
        var email = CTX.role === 'manager' && CTX.domainCode === d.code ? CTX.email : (cell(m.email) || cell(d.responsible_email));
        return [d.code, d.name, cell(d.description), d.enabled, d.access_state, d.display_order, cell(m.name),
          email, cell(m.phone), cell(d.created_at), cell(d.updated_at)];
      }));
    var prefSheet = [['key', 'value']].concat(Object.keys(prefs).filter(function (k) { return k !== 'ADMIN_SYSTEM_SETTINGS'; }).map(function (k) { return [k, cell(prefs[k])]; }));

    // Indicators: الصف الكامل محفوظ في settings، والأعمدة (الاسم، التفعيل، المستهدف) هي المرجع.
    var header = IND_HEADER.slice(), rows = res[4].map(indicatorRow);
    rows.forEach(function (x) { x.header.forEach(function (k) { if (header.indexOf(k) < 0) header.push(k); }); });
    var indSheet = [header].concat(rows.map(function (x) { return header.map(function (k) { return cell(x.row[k]); }); }));
    state.indicators = {};
    res[4].forEach(function (i) { state.indicators[i.domain_code + '|' + i.indicator_code] = i; });

    // HRData: سجلات كل مؤشر وشهر؛ وبقية المجالات: صف لكل مؤشر وشهر، والقيمة نص JSON كما في الملف الحالي.
    var hr = [HR_HEADER.slice()], dataSheets = {}, customData = [CUSTOM_DATA_HEADER.slice()];
    Object.keys(DATA_SHEETS).forEach(function (d) { dataSheets[d] = [DATA_HEADER.slice()]; });
    state.values = {};
    res[5].forEach(function (v) {
      state.values[v.domain_code + '|' + v.period + '|' + v.indicator_code] = v;
      if (v.domain_code === 'D01') {
        ((v.data && v.data.records) || []).forEach(function (r) {
          hr.push([v.period, v.indicator_code, r.fieldCode, cell(r.organizationalUnit), cell(r.value), cell(r.measurementDate),
            v.updated_at, String(v.revision)]);
        });
      } else if (dataSheets[v.domain_code]) {
        dataSheets[v.domain_code].push([v.period, v.indicator_code, JSON.stringify(v.data), v.updated_at]);
      } else if (/^D\d{3}$/.test(v.domain_code)) {
        var x = v.data || {};
        customData.push([cell(x.recordId), v.domain_code, v.indicator_code, v.period, JSON.stringify(x.inputValues || {}),
          cell(x.calculatedValue), cell(x.completionStatus), cell(x.notes), '', v.updated_at]);
      }
    });

    var ros = [['domainCode', 'groupCode', 'itemsJSON', 'updatedAt']];
    state.rosters = {};
    res[6].forEach(function (r) {
      state.rosters[r.domain_code + '|' + r.roster_key] = r;
      ros.push([r.domain_code, r.roster_key, JSON.stringify(r.items), r.updated_at]);
    });

    // الاستراتيجية: StrategySetup (الصف الثاني: configJSON) وStrategyData (صف لكل شهر).
    var plan = res[7][0];
    state.plan = plan || null;
    var setup = [['configJSON', 'updatedAt']].concat(plan ? [[JSON.stringify(plan.settings), plan.updated_at]] : []);
    var strat = [['period', 'dataJSON', 'updatedAt']];
    state.strategy = {};
    res[8].forEach(function (v) { state.strategy[v.period] = v; strat.push([v.period, JSON.stringify(v.data), v.updated_at]); });

    book._s = {};
    [['StrategySetup', setup], ['StrategyData', strat], ['Settings', settings], ['CustomDomains', customSheet], ['AppPreferences', prefSheet], ['Indicators', indSheet],
     ['HRData', hr], ['EntryRosters', ros], ['CustomIndicatorData', customData],
     ['CustomIndicators', [CUSTOM_INDICATOR_HEADER.slice()]]].forEach(function (x) { book._s[x[0]] = new Sheet(x[0], x[1], book); });
    Object.keys(DATA_SHEETS).forEach(function (d) { book._s[DATA_SHEETS[d]] = new Sheet(DATA_SHEETS[d], dataSheets[d], book); });
    // مدة تقليب شاشة العرض: خاصية المنشأة EXEC_ROTATE_MINUTES في الأداة الحالية (authProps_).
    delete memory[ROTATE_KEY()];
    if (state.prefs && state.prefs.rotation_seconds) memory[ROTATE_KEY()] = String(state.prefs.rotation_seconds / 60);
    state.loaded = Date.now();
  }
  function ROTATE_KEY() { return 'T_' + CTX.orgId + '_EXEC_ROTATE_MINUTES'; }

  // ===== حفظ ما تغيّر =====
  var WRITABLE = ['Settings', 'CustomDomains', 'AppPreferences', 'Indicators', 'HRData', 'EntryRosters', 'StrategySetup', 'StrategyData', 'CustomIndicatorData'].concat(Object.keys(DATA_SHEETS).map(function (d) { return DATA_SHEETS[d]; }));
  function snapshot() {
    var s = {};
    Object.keys(book._s).forEach(function (k) { s[k] = JSON.stringify(book._s[k]._d); });
    s.__rotate = memory[ROTATE_KEY()];
    return s;
  }
  function objects(sheet) {
    var d = sheet._d, h = d[0] || [];
    return d.slice(1).filter(function (r) { return r.some(function (c) { return c !== '' && c !== null && c !== undefined; }); })
      .map(function (r) { var o = {}; h.forEach(function (k, i) { if (k) o[k] = r[i] === undefined ? '' : r[i]; }); return o; });
  }
  function period(v) { return String(v instanceof Date ? v.toISOString() : v || '').replace(/^'/, '').slice(0, 7); }
  function hrGroups(rows) {
    var g = {};
    rows.forEach(function (r) {
      var k = period(r.period) + '|' + r.indicatorCode;
      (g[k] = g[k] || []).push({ fieldCode: String(r.fieldCode), organizationalUnit: String(r.organizationalUnit || ''),
        value: r.value === '' || r.value === null ? null : Number(r.value), measurementDate: String(r.measurementDate || '') });
    });
    return g;
  }

  function dataGroups(rows) {
    var g = {};
    rows.forEach(function (r) {
      var k = period(r.period) + '|' + r.indicatorCode, v;
      try { v = JSON.parse(String(r.dataJSON)); } catch (e) { throw new Error('بيانات غير صالحة.'); }
      g[k] = v;
    });
    return g;
  }
  // يرسل ما تغيّر لكل شهر: مؤشر واحد بمراجعته، أو الشهر كله دفعة واحدة إن تغيّر أكثر من مؤشر.
  async function saveGroups(domain, old, now, wrap) {
    var periods = {};
    Object.keys(old).concat(Object.keys(now)).forEach(function (k) {
      if (JSON.stringify(old[k] === undefined ? null : old[k]) !== JSON.stringify(now[k] === undefined ? null : now[k])) {
        var p = k.split('|')[0];
        if ((periods[p] = periods[p] || []).indexOf(k) < 0) periods[p].push(k);
      }
    });
    for (var p in periods) {
      var keys = periods[p];
      if (keys.length === 1) {
        var code = keys[0].split('|')[1], cur = state.values[domain + '|' + keys[0]];
        if (now[keys[0]] !== undefined) await rpc('save_indicator_value', { p_indicator_code: npRi(domain, code), p_period: p, p_data: wrap(now[keys[0]]),
          p_expected_revision: cur ? cur.revision : null, p_org_id: CTX.orgId });
        else if (cur) await rpc('delete_indicator_value', { p_indicator_code: npRi(domain, code), p_period: p, p_expected_revision: cur.revision, p_org_id: CTX.orgId });
      } else {
        var all = {};
        Object.keys(now).forEach(function (k) { if (k.split('|')[0] === p) all[npRi(domain, k.split('|')[1])] = wrap(now[k]); });
        await rpc('save_domain_period', { p_period: p, p_values: all, p_org_id: CTX.orgId });
      }
    }
  }

  // ===== المدراء والمسؤولون الأعلى (T20) =====
  // التعيين وإلغاؤه عبر Edge Function `org-member`: البريد الجديد يحتاج حساباً في Auth.
  function orgMember(body) {
    return req('POST', '/functions/v1/org-member', Object.assign({ org_id: CTX.orgId }, body));
  }
  function memberOf(role, code, email) {
    return (state.members || []).filter(function (m) {
      return m.role === role && (!code || m.domain_code === code) && (!email || String(m.email || '').toLowerCase() === email);
    })[0] || null;
  }
  // changes: { code: { name, email, phone, oldEmail } }. الإلغاء أولاً، ليصح نقل بريد من مجال إلى آخر في حفظ واحد.
  async function saveManagers(changes) {
    var codes = Object.keys(changes);
    for (var i = 0; i < codes.length; i++) {
      var c = changes[codes[i]];
      if (!c.email && (c.oldEmail || memberOf('manager', codes[i]))) await orgMember({ action: 'remove', role: 'manager', domain_code: npRc(codes[i]) });
    }
    for (var j = 0; j < codes.length; j++) {
      var x = changes[codes[j]];
      if (!x.email) continue;
      var cur = memberOf('manager', codes[j]);
      // الاسم المعروض بالبريد (لأن الاسم فارغ) لا يُحفظ اسماً.
      var name = x.name === x.email && cur && String(cur.email || '').toLowerCase() === x.email ? (cur.name || x.name) : x.name;
      await orgMember({ action: 'assign', role: 'manager', domain_code: npRc(codes[j]), email: x.email, name: name, phone: x.phone || null });
    }
  }
  // مجالات المسؤول الأعلى التي لا تعرضها الأداة بعد (TN3) تبقى في صلاحيته كما هي.
  function seniorHidden(cur) {
    var raw = cur && (state.rawMembers || []).filter(function (m) { return m.id === cur.id; })[0];
    return raw && Array.isArray(raw.domain_codes) ? raw.domain_codes.filter(npHidden) : [];
  }
  async function saveSeniors(list) {
    var seen = {}, wanted = [];
    (Array.isArray(list) ? list : []).forEach(function (u) {
      var email = String(u && u.email || '').trim().toLowerCase();
      if (!email || seen[email]) return;
      seen[email] = true;
      // T75: null = كل المجالات، وإلا المجالات المختارة.
      var codes = u.permission === 'domains' && Array.isArray(u.domains) ? u.domains.map(String).filter(Boolean).sort() : null;
      wanted.push({ email: email, name: String(u.name || '').trim(), title: String(u.title || '').trim(), domains: codes });
    });
    var current = (state.members || []).filter(function (m) { return m.role === 'senior'; });
    for (var i = 0; i < current.length; i++) {
      var e = String(current[i].email || '').toLowerCase();
      if (!seen[e]) await orgMember({ action: 'remove', role: 'senior', email: e });
    }
    for (var j = 0; j < wanted.length; j++) {
      var w = wanted[j], cur = memberOf('senior', null, w.email);
      var curCodes = cur && cur.domain_codes ? cur.domain_codes.slice().sort().join(',') : null;
      if (cur && cell(cur.name) === w.name && cell(cur.title) === w.title && curCodes === (w.domains ? w.domains.join(',') : null)) continue;
      await orgMember({ action: 'assign', role: 'senior', email: w.email, name: w.name, title: w.title || null,
        domain_codes: w.domains && NP.on ? w.domains.map(npRc).concat(seniorHidden(cur)) : w.domains });
    }
  }
  // CustomDomains: مجال جديد (createCustomDomainLocal)، وحالته وترتيبه، ومديره.
  async function saveCustomDomains(oldRows, newRows) {
    var rows = function (d) {
      var h = d[0] || [], out = {};
      d.slice(1).forEach(function (r) {
        var o = {}; h.forEach(function (k, i) { o[k] = r[i] === undefined || r[i] === null ? '' : r[i]; });
        if (o.domainCode) out[String(o.domainCode)] = o;
      });
      return out;
    };
    var was = rows(oldRows), now = rows(newRows), mgr = {};
    var bool = function (v) { return v === true || String(v).toLowerCase() === 'true'; };
    var text = function (v) { return String(v === undefined || v === null ? '' : v).trim(); };
    for (var code in was) if (!now[code]) throw new Error('حذف مجال مخصص غير متاح.');
    for (code in now) {
      var n = now[code], o = was[code];
      var fields = { name: text(n.name), description: text(n.description) || null, enabled: bool(n.enabled),
        access_state: text(n.accessState) || 'active', display_order: Number(n.displayOrder) || 0 };
      if (!o) {
        await req('POST', '/rest/v1/domains', Object.assign({ org_id: CTX.orgId, code: code }, fields), { Prefer: 'return=minimal' });
      } else {
        var patch = {};
        if (text(o.name) !== fields.name) patch.name = fields.name;
        if (text(o.description) !== text(n.description)) patch.description = fields.description;
        if (bool(o.enabled) !== fields.enabled) patch.enabled = fields.enabled;
        if (text(o.accessState) !== text(n.accessState)) patch.access_state = fields.access_state;
        if ((Number(o.displayOrder) || 0) !== fields.display_order) patch.display_order = fields.display_order;
        if (Object.keys(patch).length) {
          await req('PATCH', '/rest/v1/domains?org_id=eq.' + eq(CTX.orgId) + '&code=eq.' + eq(code), patch, { Prefer: 'return=minimal' });
        }
      }
      var before = o ? [text(o.managerName), text(o.managerEmail).toLowerCase(), text(o.managerPhone)] : ['', '', ''];
      var after = [text(n.managerName), text(n.managerEmail).toLowerCase(), text(n.managerPhone)];
      if (before.join('|') !== after.join('|')) mgr[code] = { name: after[0], email: after[1], phone: after[2], oldEmail: before[1] };
    }
    await saveManagers(mgr);
  }

  async function persist(before) {
    if (window.KPI_REFERENCE_SHEETS) throw new Error('وضع المرجع للقراءة فقط.');
    var changed = Object.keys(book._s).filter(function (k) { return JSON.stringify(book._s[k]._d) !== before[k]; });
    var bad = changed.filter(function (k) { return WRITABLE.indexOf(k) < 0; });
    if (bad.length) throw new Error('هذه الوظيفة لم تُنقل بعد إلى النسخة الجديدة (' + bad.join('، ') + ').');

    // إعدادات الشركة (Settings) والتفضيلات (AppPreferences) ومدة التقليب.
    var prefPatch = {};
    if (changed.indexOf('Settings') >= 0) {
      var sOld0 = JSON.parse(before.Settings), sNew0 = book._s.Settings._d;
      var at = function (rows, r, c) { var v = (rows[r] || [])[c]; return v === undefined || v === null ? '' : String(v).replace(/^'/, '').trim(); };
      var rowsN = Math.max(sOld0.length, sNew0.length), colsN = 0;
      sOld0.concat(sNew0).forEach(function (r) { colsN = Math.max(colsN, r.length); });
      var orgName = null, adminName = null, domPatch = {}, mgrChanged = {}, seniorTop = false, seniorList = false, other = [];
      for (var ri = 1; ri < rowsN; ri++) for (var ci = 0; ci < colsN; ci++) {
        var a0 = at(sOld0, ri, ci), b0 = at(sNew0, ri, ci);
        if (a0 === b0) continue;
        var code0 = at(sNew0, ri, 6) || at(sOld0, ri, 6);
        if (ri === 1 && ci === 0) orgName = b0;
        else if (ri === 1 && ci === 1) adminName = b0;
        else if (ri === 1 && (ci === 3 || ci === 4)) seniorTop = true;
        else if (ri === 1 && ci === 12) prefPatch.ADMIN_SYSTEM_SETTINGS = JSON.parse(b0);
        else if (ri === 1 && ci === 13) seniorList = true;
        else if (ri === 1 && ci === 14) continue; // جوالات قديمة (O2) تُقرأ فقط
        else if (ci === 7 && code0) (domPatch[code0] = domPatch[code0] || {}).name = b0;
        else if (ci === 8 && code0) (domPatch[code0] = domPatch[code0] || {}).enabled = b0 === 'نعم';
        else if (ci >= 9 && ci <= 11 && code0) mgrChanged[code0] = { name: at(sNew0, ri, 9), email: at(sNew0, ri, 10).toLowerCase(), phone: at(sNew0, ri, 11),
          oldEmail: at(sOld0, ri, 10).toLowerCase() };
        else other.push((ri + 1) + ':' + (ci + 1));
      }
      if (other.length) throw new Error('هذه الوظيفة لم تُنقل بعد إلى النسخة الجديدة (' + other.join('، ') + ' في إعدادات الشركة).');
      if (orgName !== null) await req('PATCH', '/rest/v1/organizations?id=eq.' + eq(CTX.orgId), { name: orgName }, { Prefer: 'return=minimal' });
      if (adminName !== null) {
        var me = (state.members || []).filter(function (m) { return m.role === 'admin' && String(m.email || '').toLowerCase() === CTX.email.toLowerCase(); })[0];
        if (!me) throw new Error('تعذر تحديد عضويتك في المنشأة.');
        if (!adminName) throw new Error('يرجى تعبئة حقل: اسم الآدمن');
        await req('PATCH', '/rest/v1/memberships?id=eq.' + eq(me.id), { name: adminName === String(me.email) ? me.name : adminName }, { Prefer: 'return=minimal' });
      }
      for (var dcode in domPatch) {
        await req('PATCH', '/rest/v1/domains?org_id=eq.' + eq(CTX.orgId) + '&code=eq.' + eq(npRc(dcode)), domPatch[dcode], { Prefer: 'return=minimal' });
      }
      await saveManagers(mgrChanged);
      if (seniorList || seniorTop) {
        var wanted;
        if (seniorList) {
          try { wanted = JSON.parse(at(sNew0, 1, 13) || '[]'); } catch (e) { throw new Error('بيانات المسؤولين الأعلى غير صالحة.'); }
        } else {
          wanted = (state.members || []).filter(function (m) { return m.role === 'senior'; })
            .map(function (m) { return { name: m.name, email: m.email, title: m.title, permission: m.domain_codes ? 'domains' : 'full', domains: m.domain_codes }; });
          var top = { name: at(sNew0, 1, 3), email: at(sNew0, 1, 4).toLowerCase(), title: (wanted[0] || {}).title || '' };
          if (wanted[0] && wanted[0].email === top.email) { top.permission = wanted[0].permission; top.domains = wanted[0].domains; }
          if (top.name === top.email && wanted[0] && wanted[0].email === top.email) top.name = wanted[0].name || top.name;
          wanted = (top.email ? [top] : []).concat(wanted.slice(1));
        }
        await saveSeniors(wanted);
      }
    }
    if (changed.indexOf('CustomDomains') >= 0) await saveCustomDomains(JSON.parse(before.CustomDomains), book._s.CustomDomains._d);
    if (changed.indexOf('AppPreferences') >= 0) {
      objects(book._s.AppPreferences).forEach(function (r) { if (r.key) prefPatch[String(r.key)] = String(r.value); });
    }
    var rotate = memory[ROTATE_KEY()];
    var prefBody = {};
    if (Object.keys(prefPatch).length) prefBody.preferences = Object.assign({}, (state.prefs || {}).preferences || {}, prefPatch);
    if (rotate !== before.__rotate && rotate !== undefined) prefBody.rotation_seconds = Math.round(Number(rotate) * 60);
    if (Object.keys(prefBody).length) {
      await req('PATCH', '/rest/v1/org_preferences?org_id=eq.' + eq(CTX.orgId), prefBody, { Prefer: 'return=minimal' });
    }

    if (changed.indexOf('HRData') >= 0) {
      await saveGroups('D01', hrGroups(objects(new Sheet('HRData', JSON.parse(before.HRData)))), hrGroups(objects(book._s.HRData)),
        function (records) { return { records: records }; });
    }
    for (var dc in DATA_SHEETS) {
      if (changed.indexOf(DATA_SHEETS[dc]) < 0) continue;
      await saveGroups(dc, dataGroups(objects(new Sheet(DATA_SHEETS[dc], JSON.parse(before[DATA_SHEETS[dc]])))),
        dataGroups(objects(book._s[DATA_SHEETS[dc]])), function (x) { return x; });
    }

    if (changed.indexOf('CustomIndicatorData') >= 0) {
      var cOld = {}, cNow = {};
      var ckey = function (r) { return r.domainCode + '|' + period(r.period) + '|' + r.indicatorId; };
      objects(new Sheet('CustomIndicatorData', JSON.parse(before.CustomIndicatorData))).forEach(function (r) { cOld[ckey(r)] = r; });
      objects(book._s.CustomIndicatorData).forEach(function (r) { cNow[ckey(r)] = r; });
      for (var ck in cNow) {
        var c = cNow[ck], was = cOld[ck];
        var payload = { recordId: String(c.recordId || ''), inputValues: null, calculatedValue: c.calculatedValue === '' ? '' : c.calculatedValue,
          completionStatus: String(c.completionStatus || ''), notes: String(c.notes || '') };
        try { payload.inputValues = JSON.parse(String(c.inputValuesJson || '{}')); } catch (e) { throw new Error('بيانات غير صالحة.'); }
        if (was && JSON.stringify([was.recordId, was.inputValuesJson, was.calculatedValue, was.completionStatus, was.notes]) ===
          JSON.stringify([c.recordId, c.inputValuesJson, c.calculatedValue, c.completionStatus, c.notes])) continue;
        var cur2 = state.values[ck];
        await rpc('save_indicator_value', { p_indicator_code: String(c.indicatorId), p_period: period(c.period), p_data: payload,
          p_expected_revision: cur2 ? cur2.revision : null, p_org_id: CTX.orgId });
      }
      for (var ok2 in cOld) if (!(ok2 in cNow)) throw new Error('حذف قيمة مؤشر مخصص غير متاح.');
    }

    if (changed.indexOf('StrategySetup') >= 0) {
      var cfg = book._s.StrategySetup.getRange(2, 1).getValue(), settingsJson;
      try { settingsJson = JSON.parse(String(cfg || '{}')); } catch (e) { throw new Error('إعدادات الخطة غير صالحة.'); }
      await req('POST', '/rest/v1/strategy_plans?on_conflict=org_id', { org_id: CTX.orgId, settings: settingsJson, deleted_at: null },
        { Prefer: 'resolution=merge-duplicates,return=minimal' });
    }
    if (changed.indexOf('StrategyData') >= 0) {
      var sOld = {}, sNow = {};
      objects(new Sheet('StrategyData', JSON.parse(before.StrategyData))).forEach(function (r) { sOld[period(r.period)] = String(r.dataJSON); });
      objects(book._s.StrategyData).forEach(function (r) { sNow[period(r.period)] = String(r.dataJSON); });
      for (var sp in sNow) {
        if (sOld[sp] === sNow[sp]) continue;
        var sd;
        try { sd = JSON.parse(sNow[sp]); } catch (e) { throw new Error('بيانات الاستراتيجية غير صالحة.'); }
        await rpc('save_strategy_period', { p_period: sp, p_data: sd,
          p_expected_revision: state.strategy[sp] ? state.strategy[sp].revision : null, p_org_id: CTX.orgId });
      }
      for (var op in sOld) if (!(op in sNow)) throw new Error('حذف بيانات شهر كامل غير متاح.');
    }

    if (changed.indexOf('Indicators') >= 0) {
      var prev = {};
      objects(new Sheet('Indicators', JSON.parse(before.Indicators))).forEach(function (r) { prev[r.domainCode + '|' + r.indicatorCode] = JSON.stringify(r); });
      var list = objects(book._s.Indicators).filter(function (r) { return prev[r.domainCode + '|' + r.indicatorCode] !== JSON.stringify(r); });
      for (var i = 0; i < list.length; i++) {
        var r = list[i], key = r.domainCode + '|' + r.indicatorCode, settingsObj = Object.assign({}, r);
        delete settingsObj.domainCode; delete settingsObj.indicatorCode;
        // المساوي للهامش الافتراضي لا يُخزَّن، فيبقى المؤشر تابعاً له إن غيّره الأدمن من إعدادات النظام.
        if (Number(settingsObj.tolerancePercent) === (state.defaultTolerance || 0)) delete settingsObj.tolerancePercent;
        var t = r.target === '' || r.target === null ? null : Number(r.target);
        var row = { name: r.name === '' ? null : String(r.name), enabled: r.enabled === true || String(r.enabled).toLowerCase() === 'true',
          target: Number.isFinite(t) ? t : null, unit: r.unit === '' ? null : String(r.unit),
          display_shape: r.displayShape === '' ? null : String(r.displayShape),
          sort_order: Number(r.order) || (state.indicators[key] || {}).sort_order || 0, settings: settingsObj };
        if (CTX.role === 'manager') {
          // «مدير المجال يحدد المستهدفات» (targetOwner): المستهدف وهامش السماح فقط، عبر دالة القاعدة (T26).
          // TM1: للجمعية، الصف في الأداة فيه نصوص مؤشرات الجمعيات (*NonprofitSpecs_) وقد تختلف عن المحفوظ في القاعدة،
          // فتُرسل الإعدادات المحفوظة نفسها ولا يتغير منها إلا المستهدف وهامش السماح (ما تقبله الدالة).
          var tSettings = settingsObj;
          if (NP.on && state.indicators[key]) {
            tSettings = Object.assign({}, state.indicators[key].settings || {});
            ['target', 'targetLocal', 'targetExternal', 'tolerancePercent'].forEach(function (k) {
              if (Object.prototype.hasOwnProperty.call(settingsObj, k)) tSettings[k] = settingsObj[k]; else delete tSettings[k];
            });
          }
          await rpc('save_indicator_targets', { p_org_id: CTX.orgId, p_domain: npRc(r.domainCode), p_indicator: npRi(r.domainCode, r.indicatorCode),
            p_target: row.target, p_settings: tSettings });
        } else if (state.indicators[key]) {
          await req('PATCH', '/rest/v1/indicators?org_id=eq.' + eq(CTX.orgId) + '&domain_code=eq.' + eq(npRc(r.domainCode)) +
            '&indicator_code=eq.' + eq(npRi(r.domainCode, r.indicatorCode)), row, { Prefer: 'return=minimal' });
        } else {
          await req('POST', '/rest/v1/indicators', Object.assign({ org_id: CTX.orgId, domain_code: npRc(r.domainCode), indicator_code: npRi(r.domainCode, r.indicatorCode) }, row),
            { Prefer: 'return=minimal' });
        }
      }
    }

    if (changed.indexOf('EntryRosters') >= 0) {
      var was = {};
      objects(new Sheet('EntryRosters', JSON.parse(before.EntryRosters))).forEach(function (r) { was[r.domainCode + '|' + r.groupCode] = r.itemsJSON; });
      var rs = objects(book._s.EntryRosters).filter(function (r) { return was[r.domainCode + '|' + r.groupCode] !== r.itemsJSON; });
      for (var j = 0; j < rs.length; j++) {
        await req('POST', '/rest/v1/entry_rosters?on_conflict=org_id,domain_code,roster_key',
          { org_id: CTX.orgId, domain_code: npRc(rs[j].domainCode), roster_key: rs[j].groupCode, items: JSON.parse(rs[j].itemsJSON || '[]') },
          { Prefer: 'resolution=merge-duplicates,return=minimal' });
      }
    }
  }

  // ===== بدائل خدمات Google =====
  function pad(n) { return String(n).padStart(2, '0'); }
  function formatDate(date, tz, fmt) {
    var d = new Date(new Date(date).getTime() + TZ_OFFSET_H * 3600 * 1000);
    return String(fmt).replace(/yyyy/g, d.getUTCFullYear()).replace(/MM/g, pad(d.getUTCMonth() + 1)).replace(/dd/g, pad(d.getUTCDate()))
      .replace(/HH/g, pad(d.getUTCHours())).replace(/mm/g, pad(d.getUTCMinutes())).replace(/ss/g, pad(d.getUTCSeconds()));
  }
  // SHA-256 متزامن (Code.js يحسب بصمات المراجعة متزامناً).
  function sha256(bytes) {
    var K = [0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5, 0xd807aa98, 0x12835b01,
      0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174, 0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f,
      0x4a7484aa, 0x5cb0a9dc, 0x76f988da, 0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
      0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85, 0xa2bfe8a1, 0xa81a664b, 0xc24b8b70,
      0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070, 0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a,
      0x5b9cca4f, 0x682e6ff3, 0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2];
    var H = [0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a, 0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19];
    var l = bytes.length, n = ((l + 9 + 63) >> 6) << 6, m = new Uint8Array(n);
    m.set(bytes); m[l] = 0x80;
    var dv = new DataView(m.buffer); dv.setUint32(n - 4, l * 8); dv.setUint32(n - 8, Math.floor(l / 0x20000000));
    var w = new Uint32Array(64), rotr = function (x, k) { return (x >>> k) | (x << (32 - k)); };
    for (var o = 0; o < n; o += 64) {
      for (var t = 0; t < 16; t++) w[t] = dv.getUint32(o + t * 4);
      for (t = 16; t < 64; t++) {
        var s0 = rotr(w[t - 15], 7) ^ rotr(w[t - 15], 18) ^ (w[t - 15] >>> 3), s1 = rotr(w[t - 2], 17) ^ rotr(w[t - 2], 19) ^ (w[t - 2] >>> 10);
        w[t] = (w[t - 16] + s0 + w[t - 7] + s1) | 0;
      }
      var a = H[0], b = H[1], c = H[2], d = H[3], e = H[4], f = H[5], g = H[6], h = H[7];
      for (t = 0; t < 64; t++) {
        var t1 = (h + (rotr(e, 6) ^ rotr(e, 11) ^ rotr(e, 25)) + ((e & f) ^ (~e & g)) + K[t] + w[t]) | 0;
        var t2 = ((rotr(a, 2) ^ rotr(a, 13) ^ rotr(a, 22)) + ((a & b) ^ (a & c) ^ (b & c))) | 0;
        h = g; g = f; f = e; e = (d + t1) | 0; d = c; c = b; b = a; a = (t1 + t2) | 0;
      }
      H = [H[0] + a, H[1] + b, H[2] + c, H[3] + d, H[4] + e, H[5] + f, H[6] + g, H[7] + h].map(function (x) { return x | 0; });
    }
    var out = [];
    H.forEach(function (x) { out.push((x >>> 24) & 255, (x >>> 16) & 255, (x >>> 8) & 255, x & 255); });
    return out.map(function (x) { return x > 127 ? x - 256 : x; }); // بايتات موقّعة كما في Apps Script
  }
  function b64(bytes, safe) {
    var s = btoa(String.fromCharCode.apply(null, bytes.map(function (x) { return x & 255; })));
    return safe ? s.replace(/\+/g, '-').replace(/\//g, '_') : s;
  }
  var memory = {};
  var props = { getProperty: function (k) { return memory[k] === undefined ? null : memory[k]; }, setProperty: function (k, v) { memory[k] = String(v); return props; },
    deleteProperty: function (k) { delete memory[k]; return props; }, getProperties: function () { return Object.assign({}, memory); },
    getKeys: function () { return Object.keys(memory); } };
  var cache = {};
  var unsupported = function (name) { return new Proxy({}, { get: function () { throw new Error('هذه الوظيفة لم تُنقل بعد إلى النسخة الجديدة (' + name + ').'); } }); };
  var services = {
    SpreadsheetApp: { openById: function () { return book; }, getActiveSpreadsheet: function () { return book; }, flush: function () {} },
    Utilities: {
      formatDate: formatDate,
      getUuid: function () { return crypto.randomUUID(); },
      DigestAlgorithm: { SHA_256: 'SHA_256' }, Charset: { UTF_8: 'UTF_8' },
      computeDigest: function (alg, text) { return sha256(new TextEncoder().encode(String(text))); },
      base64Encode: function (b) { return b64(b, false); }, base64EncodeWebSafe: function (b) { return b64(b, true); },
      sleep: function () {}
    },
    PropertiesService: { getScriptProperties: function () { return props; }, getDocumentProperties: function () { return props; }, getUserProperties: function () { return props; } },
    CacheService: { getScriptCache: function () { return { get: function (k) { return cache[k] || null; }, put: function (k, v) { cache[k] = v; }, remove: function (k) { delete cache[k]; } }; } },
    LockService: { getScriptLock: function () { return { waitLock: function () {}, tryLock: function () { return true; }, releaseLock: function () {}, hasLock: function () { return true; } }; } },
    Session: { getActiveUser: function () { return { getEmail: function () { return CTX.email; } }; }, getScriptTimeZone: function () { return 'Asia/Riyadh'; } },
    Logger: { log: function () {} }
  };
  var L = window.KPI_LEGACY_FACTORY.apply(null, ['SpreadsheetApp', 'Utilities', 'PropertiesService', 'CacheService', 'LockService', 'Session',
    'HtmlService', 'MailApp', 'GmailApp', 'UrlFetchApp', 'DriveApp', 'ScriptApp', 'ContentService', 'Logger']
    .map(function (n) { return services[n] || unsupported(n); }));
  // الجلسة من Supabase بدل جلسة Apps Script؛ وتبقى طبقة الصلاحيات في Code.js (authAuthorize_) تعمل كما هي.
  window.__kpiSession = function () {
    return { role: CTX.role, domainCode: npLc(CTX.domainCode), tenantId: CTX.orgId, email: CTX.email };
  };
  L('authSession_ = function () { return window.__kpiSession(); };');
  L('getDashboardSpreadsheetId_ = function () { return "SUPABASE"; };');
  L('authAssertTenantActive_ = function () {};');
  // حدود الباقة من ورقة المنصة في الدفعة 5 (القرار 8)؛ حتى ذلك الحين لا حد هنا.
  L('planGuardChange_ = function () {};');
  // بقرار عبدالرحمن (7 ديسمبر، النسخة الجديدة فقط): حفظ الإعدادات لا يشترط مدير كل مجال مفعّل ولا المسؤول الأعلى.
  // المدراء يُعيَّنون من «إدارة مدراء المجالات» متى توفروا؛ والتحقق من صيغة البريد إن أُدخل باقٍ.
  L('(function () {' +
    'var domains = normalizeDomains_, company = normalizeCompany_;' +
    'normalizeDomains_ = function (incoming, current) {' +
    '  var on = {};' +
    '  var asOff = (incoming || []).map(function (i) { if (!i || typeof i !== "object" || Array.isArray(i)) return i; on[i.code] = i.enabled;' +
    '    return Object.assign({}, i, { enabled: typeof i.enabled === "boolean" ? false : i.enabled }); });' +
    '  return domains(asOff, current).map(function (d) { if (Object.prototype.hasOwnProperty.call(on, d.code)) d.enabled = on[d.code]; return d; });' +
    '};' +
    'normalizeCompany_ = function (c) {' +
    '  var none = c && !String(c.seniorName || "").trim() && !String(c.seniorEmail || "").trim();' +
    '  var r = company(none ? Object.assign({}, c, { seniorName: "-", seniorEmail: "none@example.com" }) : c);' +
    '  if (none) { r.seniorName = ""; r.seniorEmail = ""; }' +
    '  return r;' +
    '};' +
    '})();');

  // TN5: تعريفات مؤشرات الجمعيات (__kpiNpSpecs لا يغيّر شيئاً لغير الجمعية).
  L('(function () { var o = projectsSpecs_; projectsSpecs_ = function () { return window.__kpiNpSpecs(o.apply(this, arguments)); }; })();');
  L('(function () { var o = financeSpecs_; financeSpecs_ = function () { return window.__kpiNpSpecs(o.apply(this, arguments), financeNonprofitSpecs_); }; })();');
  L('(function () { var o = bdSpecs_; bdSpecs_ = function () { return window.__kpiNpSpecs(o.apply(this, arguments), bdNonprofitSpecs_); }; })();');
  L('(function () { var o = warehouseSpecs_; warehouseSpecs_ = function () { return window.__kpiNpSpecs(o.apply(this, arguments)); }; })();');
  L('(function () { var o = riskSpecs_; riskSpecs_ = function () { return window.__kpiNpSpecs(o.apply(this, arguments), riskNonprofitSpecs_); }; })();');
  // TN3: للجمعية فقط، يقبل التحقق عدد مجالاتها الأساسية بدل الـ11 (القطاع الخاص كما هو: __kpiNpDomainCount = 0).
  L('(function () { var v = validatePayload_; validatePayload_ = function (p) {' +
    '  var n = window.__kpiNpDomainCount;' +
    '  if (n && p && Array.isArray(p.domains) && p.domains.length === n && n < APP_CONFIG.DOMAIN_COUNT)' +
    '    return v(Object.assign({}, p, { domains: p.domains.concat(new Array(APP_CONFIG.DOMAIN_COUNT - n).fill({})) }));' +
    '  return v(p);' +
    '}; })();');

  // ===== تنفيذ دالة =====
  var queue = Promise.resolve();
  function domainArg(name, args) {
    var a = args[0];
    return String((a && typeof a === 'object' ? a.domainCode : a) || '');
  }
  // إصلاح في النسخة الجديدة فقط (QA، بقرار عبدالرحمن 7 ديسمبر): شاشات المجالات المخصصة في الكود الحالي
  // تستدعي getCustomDomainRuntime(domainCode, period) وsaveCustomDomainIndicatorValue(payload) بلا رمز الجلسة
  // الذي تنتظره الدالتان أولاً، فتفشلان. الجلسة هنا جلسة Supabase، فيُضاف رمز صوري في موضعه.
  function fixCustomArgs(name, args) {
    if (name === 'getCustomDomainRuntime' && /^D\d{3}$/.test(String(args[0] || ''))) return ['session'].concat(args);
    if (name === 'saveCustomDomainIndicatorValue' && args[0] && typeof args[0] === 'object') return ['session'].concat(args);
    if ((name === 'getCustomDomainRuntime' || name === 'saveCustomDomainIndicatorValue') && args[0] === '') return ['session'].concat(args.slice(1));
    return args;
  }
  // دوال تُنفَّذ هنا لا في Code.js: إرسال روابط التعيين عبر auth-send-setup-link، وحدود الباقة (الدفعة 5).
  async function sendSetupLink(member, missing, message) {
    if (!member) throw new Error(missing);
    await req('POST', '/functions/v1/auth-send-setup-link', { membership_id: member.id });
    return { success: true, message: message };
  }
  // رابط شاشة العرض بشكل الأداة الحالية (displayLinkState_)، والعنوان في النسخة الجديدة: app/tv.html?الرمز.
  function displayState(r) {
    if (!r) return { active: false, code: '', url: '', shortUrl: '', createdAt: '' };
    var base = location.origin + location.pathname.replace(/[^/]*$/, '') + 'tv.html?';
    return { active: true, code: r.code, url: base + r.code, shortUrl: base.replace(/^https?:\/\//, '') + r.code, createdAt: r.created_at || '' };
  }
  // T83: رابط المنشأة العام (بلا مسؤول) أو رابط مسؤول أعلى بعينه (ببريده) يعرض مجالاته فقط.
  function linkFilter(member) {
    return 'org_id=eq.' + eq(CTX.orgId) + '&revoked_at=is.null&member_id=' + (member ? 'eq.' + eq(member.id) : 'is.null');
  }
  // الوسيط { member: البريد } صريحاً: النص وحده يُتجاهل، لأن طبقة Apps Script تضيف رمز الجلسة آخر كل استدعاء.
  function linkMember(arg) {
    if (!arg || typeof arg !== 'object') return null;
    var e = String(arg.member || '').trim().toLowerCase();
    if (!e) throw new Error('احفظ بيانات المسؤول الأعلى أولاً، ثم أنشئ رابط العرض.');
    var m = memberOf('senior', null, e);
    if (!m) throw new Error('احفظ بيانات المسؤول الأعلى أولاً، ثم أنشئ رابط العرض.');
    return m;
  }
  function revokeLinks(member) {
    return req('PATCH', '/rest/v1/display_links?' + linkFilter(member), { revoked_at: new Date().toISOString() },
      { Prefer: 'return=minimal' });
  }
  // ===== شعار المنشأة (T79) =====
  // window.KPI_ORG_LOGO رابط الشعار أو ''؛ وكل <img data-org-logo> يأخذه ويُخفى إن لم يوجد، والحدث kpi:org-logo لمن يرسمه بنفسه.
  function logoUrl(path) { return URL_ + '/storage/v1/object/public/org-logos/' + String(path).split('/').map(encodeURIComponent).join('/'); }
  function applyOrgLogo() {
    var url = window.KPI_ORG_LOGO || '';
    document.querySelectorAll('img[data-org-logo]').forEach(function (img) {
      if (url) { if (img.getAttribute('src') !== url) img.src = url; img.hidden = false; } else { img.removeAttribute('src'); img.hidden = true; }
      var box = img.closest('[data-org-logo-box]');
      if (box) box.hidden = !url;
    });
  }
  function setOrgLogo(url) {
    var changed = (window.KPI_ORG_LOGO || '') !== url;
    window.KPI_ORG_LOGO = url;
    if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', applyOrgLogo, { once: true }); else applyOrgLogo();
    if (changed) { try { window.dispatchEvent(new Event('kpi:org-logo')); } catch (e) { /* */ } }
  }
  window.KPI_APPLY_ORG_LOGO = applyOrgLogo;
  async function orgLogo(body) {
    var r = await req('POST', '/functions/v1/org-logo', Object.assign({ org_id: CTX.orgId }, body));
    if (!r || !r.ok) throw new Error((r && r.error) || 'تعذر حفظ الشعار.');
    var url = r.path ? logoUrl(r.path) : '';
    setOrgLogo(url);
    return { url: url };
  }

  var OVERRIDES = {
    uploadOrgLogo: function (image) { return orgLogo({ action: 'upload', image: image }); },
    removeOrgLogo: function () { return orgLogo({ action: 'remove' }); },
    sendManagerSetupLink: async function (code) {
      code = String(code || '');
      if (!/^D(?:0[1-9]|1[0-3])$/.test(code)) throw new Error('رمز المجال غير صحيح.');
      var d = (L('getCompanySettings')().domains || []).filter(function (x) { return String(x.code) === code; })[0];
      if (!d || d.enabled === false || String(d.enabled).toLowerCase() === 'false') throw new Error('المجال غير مفعّل.');
      return sendSetupLink(memberOf('manager', code), 'أدخل بريداً إلكترونياً صحيحاً لمدير المجال واحفظه أولاً.',
        'تم إرسال رابط التعيين إلى البريد المسجل.');
    },
    sendSeniorSetupLink: async function (email) {
      var value = String(email || '').trim().toLowerCase();
      return sendSetupLink(value && memberOf('senior', null, value), 'احفظ بيانات المسؤول الأعلى أولاً، ثم أرسل الرابط.',
        'تم إرسال رابط تعيين كلمة المرور إلى ' + value + '.');
    },
    sendCustomDomainManagerSetupLinkLocal: async function (code) {
      code = String(code || '').trim();
      if (!/^D\d{3}$/.test(code)) throw new Error('رمز المجال المخصص غير صالح.');
      return sendSetupLink(memberOf('manager', code), 'لا يوجد مدير مسجل لهذا المجال. احفظ بيانات المدير أولاً.',
        'تم إرسال رابط تعيين كلمة المرور إلى بريد مدير المجال.');
    },
    getDisplayLink: async function (email) {
      var member = linkMember(email);
      var rows = await get('display_links?select=code,created_at&' + linkFilter(member));
      return displayState(rows[0]);
    },
    createDisplayLink: async function (email) {
      var member = linkMember(email);
      await revokeLinks(member);
      var body = { org_id: CTX.orgId };
      if (member) body.member_id = member.id;
      var rows = await req('POST', '/rest/v1/display_links?select=code,created_at', body, { Prefer: 'return=representation' });
      return displayState(rows[0]);
    },
    revokeDisplayLink: async function (email) {
      await revokeLinks(linkMember(email));
      return displayState(null);
    },
    sendDomainReminder: async function (code, period) {
      return req('POST', '/functions/v1/reminder-send', { org_id: CTX.orgId, domain_code: npRc(String(code || '')), period: String(period || '') });
    },
    // حدود الباقة من القاعدة (T27)؛ والمنع نفسه في القاعدة لكل طلب.
    getPlanUsage: async function () {
      return rpc('my_plan_usage', { p_org: CTX.orgId });
    },
    getBillingInfo: async function () {
      return rpc('my_billing', { p_org: CTX.orgId });
    },
    saveBillingDetails: async function (payload) {
      return rpc('save_billing_details', { p_org: CTX.orgId, p: payload || {} });
    }
  };
  async function invoke(name, args) {
    args = fixCustomArgs(name, args);
    if (NOT_HERE[name]) throw new Error('الدخول في النسخة الجديدة من صفحة الدخول.');
    if (!Object.prototype.hasOwnProperty.call(PORTED, name)) throw new Error('هذه الوظيفة لم تُنقل بعد إلى النسخة الجديدة (' + name + ').');
    var allowed = PORTED[name];
    if (allowed && allowed.indexOf(domainArg(name, args)) < 0) throw new Error('هذا المجال لم يُنقل بعد إلى النسخة الجديدة.');
    var writes = !/^get/.test(name);
    if (DISPLAY && writes) throw new Error('شاشة العرض للعرض فقط.');
    if (PREVIEW && writes) throw new Error('وضع المعاينة للعرض فقط؛ لا تُحفظ أي تعديلات.');
    if (writes || Date.now() - state.loaded > 5000) await loadBook();
    if (OVERRIDES[name]) {
      if (window.KPI_REFERENCE_SHEETS && writes) throw new Error('وضع المرجع للقراءة فقط.');
      // حدود الباقة تطلبها صفحات أخرى أيضاً، وفشلها صامت في الواجهة؛ فلغير الأدمن لا شيء.
      if (CTX.role !== 'admin') { if (name === 'getPlanUsage') return null; throw new Error('ليس لديك صلاحية لهذه العملية.'); }
      return JSON.parse(JSON.stringify(await OVERRIDES[name].apply(null, args)));
    }
    var before = snapshot(), result;
    try {
      // سياق الجلسة كما يضبطه غلاف الصلاحيات في Apps Script (authInstall_) لبعض الدوال (saveExecutiveRotation).
      L('AUTH_CONTEXT_ = window.__kpiSession()');
      try { result = L(name).apply(null, args); } finally { L('AUTH_CONTEXT_ = null'); }
      if (writes) await persist(before);
    } catch (e) {
      state.loaded = 0; // نعيد التحميل في الاستدعاء التالي: الأوراق قد تكون تغيّرت جزئياً.
      throw e;
    }
    if (writes) { state.loaded = 0; settingsChanged = true; }
    return result === undefined ? null : JSON.parse(JSON.stringify(result));
  }
  // ===== تحسينات النسخة الجديدة على الصفحات (بطلب عبدالرحمن، 7 ديسمبر؛ tool.html مولَّد فلا يُعدَّل) =====
  var settingsChanged = false;
  // شريط المعاينة (T91): ثابت أعلى الصفحة، باسم المنشأة ووقت انتهاء الجلسة، وزر إنهائها.
  function previewBanner(org) {
    var paint = function () {
      var bar = document.getElementById('kpiPreviewBar');
      if (!bar) {
        var css = document.createElement('style');
        css.textContent = '#kpiPreviewBar{position:fixed;top:0;left:0;right:0;z-index:30000;display:flex;align-items:center;justify-content:center;gap:16px;' +
          'height:38px;background:#b45309;color:#fff;font:600 13px Tahoma,Arial,sans-serif;direction:rtl;box-shadow:0 2px 8px rgba(0,0,0,.2)}' +
          '#kpiPreviewBar button{border:1px solid rgba(255,255,255,.6);background:transparent;color:#fff;border-radius:6px;padding:3px 12px;font:inherit;cursor:pointer}' +
          'html.kpi-preview-session body{padding-top:38px!important}';
        document.head.appendChild(css);
        document.documentElement.classList.add('kpi-preview-session');
        bar = document.createElement('div'); bar.id = 'kpiPreviewBar'; bar.setAttribute('role', 'status');
        var text = document.createElement('span'); text.id = 'kpiPreviewText';
        var end = document.createElement('button'); end.type = 'button'; end.textContent = 'إنهاء المعاينة';
        end.onclick = function () { try { sessionStorage.clear(); } catch (e) { /* */ } window.close(); location.replace('preview.html#ended'); };
        bar.append(text, end);
        document.body.prepend(bar);
      }
      document.getElementById('kpiPreviewText').textContent = 'وضع المعاينة — ' + (org.name || '') + ' (' + (org.id || CTX.orgId) +
        ') — شاشة الأدمن للعرض فقط، ولا تُحفظ أي تعديلات. تنتهي الجلسة بعد ساعة من فتحها.';
    };
    if (document.body) paint(); else document.addEventListener('DOMContentLoaded', paint, { once: true });
  }
  if (PREVIEW) {
    // انتهاء الساعة أو الإلغاء يوقف المعاينة خلال دقيقة، ولو لم تطلب بيانات.
    setInterval(function () {
      get('organizations?select=id&id=eq.' + eq(CTX.orgId)).then(function (rows) { if (!rows.length) toLogin(); }, function () {});
    }, 60000);
  }
  if (DISPLAY) {
    // كما في الأداة الحالية (Index.html): مدة التقليب تُعرض ولا تُعدَّل في شاشة العرض.
    document.documentElement.classList.add('kpi-display-session');
    var css = document.createElement('style');
    css.textContent = 'html.kpi-display-session .ep-rotate-edit{display:none!important}html.kpi-display-session #epRotateValue{display:inline!important}'
      // شاشة العرض: لوحة الأداء الكلية وحدها؛ بلا قائمة جانبية ولا صفحة الإدارة (عزل الواجهة، T42).
      + 'html.kpi-display-session .app-sidebar,html.kpi-display-session #page-admin-home{display:none!important}html.kpi-display-session .app-workspace{grid-column:1/-1!important}';
    document.head.appendChild(css);
    // الإلغاء أو رابط جديد يوقف الشاشة خلال دقيقة على الأكثر (TEST_PLAN 1.6.9)، ولو لم تطلب بيانات.
    setInterval(function () {
      get('organizations?select=id&id=eq.' + eq(CTX.orgId)).then(function (rows) { if (!rows.length) toLogin(); }, function () {});
    }, 60000);
  }
  domReady().then(function () {
    // (1) «متابعة الإدخال الشهري» تحتفظ بما حمّلته أول مرة؛ بعد أي حفظ تُحدَّث عند فتحها (موعد الإغلاق وغيره).
    document.addEventListener('click', function (e) {
      if (!settingsChanged || !e.target.closest || !e.target.closest('#sidebarMonthlyMonitoring')) return;
      settingsChanged = false;
      setTimeout(function () { var b = document.getElementById('mmRefresh'); if (b) b.click(); }, 0);
    });
    // (2) حفظ «إعدادات النظام»: شاشة في الوسط والصفحة مغبشة، كما في «إدارة مدراء المجالات».
    var overlay = document.createElement('div');
    overlay.className = 'mu-save-overlay'; overlay.hidden = true; overlay.setAttribute('role', 'status'); overlay.setAttribute('aria-live', 'polite');
    overlay.innerHTML = '<div class="mu-save-dialog"><div class="mu-save-icon"></div><strong></strong><p></p>' +
      '<button class="mu-save-close" type="button">إغلاق</button></div>';
    document.body.appendChild(overlay);
    var close = overlay.querySelector('button');
    close.onclick = function () { overlay.hidden = true; };
    function show(state, title, message) {
      overlay.dataset.state = state; overlay.hidden = false;
      overlay.querySelector('.mu-save-icon').textContent = state === 'loading' ? '' : state === 'success' ? '✓' : '!';
      overlay.querySelector('strong').textContent = title; overlay.querySelector('p').textContent = message || '';
      close.hidden = state === 'loading';
    }
    var watched = null;
    function watch() {
      var st = document.getElementById('asStatus');
      if (!st || st === watched) return;
      watched = st;
      new MutationObserver(function () {
        var text = st.textContent.trim();
        if (/^جار حفظ/.test(text)) show('loading', 'جار حفظ الإعدادات...', 'يتم حفظ إعدادات النظام الآن.');
        else if (overlay.hidden || overlay.dataset.state !== 'loading' || !text) return;
        else if (/\bsuccess\b/.test(st.className)) show('success', 'تم حفظ الإعدادات بنجاح', text);
        else show('error', 'لم يتم الحفظ', text);
      }).observe(st, { childList: true, characterData: true, subtree: true, attributes: true });
    }
    if (!document.getElementById('asStatus')) {
      var finder = new MutationObserver(function () { if (document.getElementById('asStatus')) { finder.disconnect(); watch(); } });
      finder.observe(document.body, { childList: true, subtree: true });
    }
    watch();
  });

  window.KPI_API = { invoke: function (name, args) {
    var p = queue.then(function () { return invoke(name, args); });
    queue = p.catch(function () {});
    return p;
  }, context: CTX, reload: loadBook,
  // للدعم الفني (support.js، T77): رمز الجلسة الحالي، وهل هذه شاشة عرض.
  token: token, display: !!DISPLAY, preview: !!PREVIEW };

  // ===== google.script =====
  function domReady() {
    if (document.readyState !== 'loading') return Promise.resolve();
    return new Promise(function (res) { document.addEventListener('DOMContentLoaded', function () { res(); }, { once: true }); });
  }
  function runner(ok, fail, user) {
    return new Proxy({}, { get: function (_, key) {
      if (key === 'withSuccessHandler') return function (f) { return runner(f, fail, user); };
      if (key === 'withFailureHandler') return function (f) { return runner(ok, f, user); };
      if (key === 'withUserObject') return function (u) { return runner(ok, fail, u); };
      if (typeof key !== 'string') return undefined;
      return function () {
        var args = Array.prototype.slice.call(arguments);
        // في Apps Script لا يصل الرد قبل اكتمال تحميل الصفحة (window.App يُعرَّف في سكربت لاحق)؛
        // فلا تُسلَّم الردود قبل ذلك هنا أيضاً، وإلا اختلف الرسم حين تكون البيانات جاهزة (وضع المرجع).
        domReady().then(function () { return window.KPI_API.invoke(key, args); }).then(function (r) { if (ok) ok(r, user); }, function (e) {
          var err = e instanceof Error ? e : new Error(String(e));
          if (!/لم [تي]ُنقل بعد/.test(err.message)) console.error(key, err);
          if (fail) fail(err, user); else console.warn(key, err.message);
        });
      };
    } });
  }
  window.google = window.google || {};
  window.google.script = {
    run: runner(null, null, undefined),
    url: { getLocation: function (cb) {
      var p = {}, ps = {};
      new URLSearchParams(location.search).forEach(function (v, k) { if (!(k in p)) p[k] = v; (ps[k] = ps[k] || []).push(v); });
      cb({ parameter: p, parameters: ps, hash: location.hash.replace(/^#/, '') });
    } },
    host: { close: function () {}, setHeight: function () {}, setWidth: function () {}, editor: {}, origin: location.origin }
  };
})();
