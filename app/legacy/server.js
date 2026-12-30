// مولَّد آلياً بواسطة tools/port/build.mjs من legacy/dashboard — لا تعدّله يدوياً.
window.KPI_LEGACY_FACTORY = function (SpreadsheetApp, Utilities, PropertiesService, CacheService, LockService, Session, HtmlService, MailApp, GmailApp, UrlFetchApp, DriveApp, ScriptApp, ContentService, Logger) {

// ---- Code.js ----
/**
 * مشروع لوحات الأداء
 * Code.gs
 *
 * التخزين في ورقة Settings:
 *
 * A1:E1  عناوين بيانات الشركة
 * A2:E2  قيم بيانات الشركة
 *
 * G1:K1  عناوين المجالات
 * G2:K12 بيانات المجالات الـ11
 *
 * أثناء التطوير يكون الوصول للتطبيق «أنا فقط».
 * صلاحيات المستخدمين ستُنفذ قبل إتاحته للآخرين.
 */

const APP_CONFIG = Object.freeze({
  get SPREADSHEET_ID() {
    return getDashboardSpreadsheetId_();
  },

  SHEET_NAME: 'Settings',
  APP_TITLE: 'لوحات الأداء',
  DOMAIN_COUNT: 11
});


/* ========================================
   فتح التطبيق
======================================== */

/** رابط التطبيق العام (دون /a/<النطاق>/): رابط /a/kpi-central.com/ يفشل لمن يفتحه بحساب Google خارج النطاق. */
/** رابط الرسائل: يمر عبر موقع kpi-central.com/login الذي يحوّل إلى التطبيق مع تفاصيل الرابط،
    حتى لا يضيف Gmail «/u/N/» إلى رابط Google فيرفض فتحه. */
function emailAppUrl_() {
  return 'https://kpi-central.com/login';
}
function publicAppUrl_() {
  return String(ScriptApp.getService().getUrl() || '').replace(/\/a\/[^\/]+\/macros\//, '/macros/');
}

/**
 * الصفحات تُعرض داخل إطار في موقع kpi-central.com/login (وليس مباشرة على script.google.com)،
 * لأن Google يرفض فتح التطبيق مباشرة لمن يسجّل الدخول بأكثر من حساب في المتصفح.
 */
function doGet(e) {
  var output = doGetPage_(e);
  try { output.setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL); } catch (error) {}
  return output;
}

function doGetPage_(e) {
  var params = e && e.parameter ? e.parameter : {};
  if (params.setup) {
    var authTemplate = HtmlService.createTemplateFromFile('Auth');
    authTemplate.setupToken = String(params.setup);
    authTemplate.appUrl = emailAppUrl_();
    authTemplate.isSetup = true;authTemplate.managerSetup = String(params.manager || '') === '1';
    authTemplate.tenantHint = tenantHintFromParams_(params);
    authTemplate.initialPage = '';
    authTemplate.initialDomain = '';
    authTemplate.customSetupToken = '';
    return authTemplate.evaluate().setTitle('تعيين كلمة المرور').addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  if (params.tv !== undefined) {
    // «رابط شاشة العرض» القصير (kpi-central.com/tv?رمز): يفتح لوحة الأداء الكلية مباشرة (عرض فقط) دون دخول.
    var display = displayLinkSession_(params.tv);
    if (!display) {
      var deadTemplate = HtmlService.createTemplateFromFile('Auth');
      deadTemplate.setupToken = ''; deadTemplate.appUrl = emailAppUrl_(); deadTemplate.isSetup = false;
      deadTemplate.tenantHint = ''; deadTemplate.initialPage = ''; deadTemplate.initialDomain = ''; deadTemplate.customSetupToken = '';
      deadTemplate.loginNotice = 'رمز شاشة العرض غير صحيح أو أُلغي. تأكد من الرمز، أو اطلب رابطاً جديداً من أدمن منشأتك.';
      return deadTemplate.evaluate().setTitle('تسجيل الدخول').addMetaTag('viewport', 'width=device-width, initial-scale=1');
    }
    var displayTemplate = HtmlService.createTemplateFromFile('Index');
    displayTemplate.initialSessionToken = display.sessionToken;
    displayTemplate.initialRole = 'senior';
    displayTemplate.initialDomainCode = '';
    displayTemplate.initialPage = 'executive-preview';
    displayTemplate.displayToken = display.code;
    displayTemplate.appUrl = emailAppUrl_();
    return displayTemplate.evaluate().setTitle(APP_CONFIG.APP_TITLE).addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  if (params.managerTicket) {
    var managerEntry = consumeManagerEntryTicket_(params.managerTicket);
    if (!managerEntry) {
      // تذكرة مستخدمة أو منتهية (مثلاً بعد تحديث الصفحة): نعرض صفحة الدخول.
      return doGetPage_({ parameter: { login: '1', t: params.t || '' } });
    }
    var managerTemplate = HtmlService.createTemplateFromFile('Index');
    var entryIsAdmin = managerEntry.role === 'admin';
    var entryIsSenior = managerEntry.role === 'senior';
    managerTemplate.initialSessionToken = managerEntry.sessionToken;
    managerTemplate.initialRole = entryIsAdmin ? 'admin' : entryIsSenior ? 'senior' : 'manager';
    managerTemplate.initialDomainCode = entryIsAdmin ? String(params.domain || '') : entryIsSenior ? '' : managerEntry.domainCode;
    managerTemplate.initialPage = entryIsAdmin ? String(params.page || '') : entryIsSenior ? 'executive-preview' : domainEntryPage_(managerEntry.domainCode);
    managerTemplate.appUrl = emailAppUrl_();
    return managerTemplate.evaluate().setTitle(APP_CONFIG.APP_TITLE).addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  if (params.login === '1' || params.auth !== '1') {
    var loginTemplate = HtmlService.createTemplateFromFile('Auth');
    loginTemplate.setupToken = '';
    loginTemplate.appUrl = emailAppUrl_();
    loginTemplate.isSetup = false;
    loginTemplate.tenantHint = tenantHintFromParams_(params);
    loginTemplate.initialPage = String(params.page || '');
    loginTemplate.initialDomain = String(params.domain || '');
    loginTemplate.customSetupToken = String(params.customSetup || '');
    return loginTemplate.evaluate()
    .setTitle('تسجيل الدخول').addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  return HtmlService
    .createTemplateFromFile('Index')
    .evaluate()
    .setTitle(APP_CONFIG.APP_TITLE)
    .addMetaTag(
      'viewport',
      'width=device-width, initial-scale=1'
    );
}


/* ========================================
   تضمين ملفات الواجهة
======================================== */

function include(fileName) {
    const allowedFiles = [
    'Styles',
    'ManagersUsers',
    'MonthlyMonitoring',
    'ExecutivePreview',
    'AdminHome',
    'Sidebar',
    'CompanySettings',
    'HR',
    'DashboardStyles',
    'DashboardComponents',
    'Administrative',
    'Procurement',
    'Finance',
    'UnifiedDomains',
    'Projects',
    'InformationTechnology',
    'BD',
    'Legal',
    'Strategy',
    'Risk',
    'NpDomain',
    'Beneficiaries',
    'SharedServices',
    'Warehouse',
    'Billing'
  ];

  if (allowedFiles.indexOf(fileName) === -1) {
    throw new Error('ملف واجهة غير مسموح.');
  }

  return HtmlService
    .createHtmlOutputFromFile(fileName)
    .getContent();
}


/* ========================================
   قراءة إعدادات الشركة والمجالات
======================================== */

function getCompanySettings() {
  const sheet = getSettingsSheet_();
  return readSettings_(sheet);
}


/* ========================================
   حفظ إعدادات الشركة والمجالات

   البيانات المتوقعة من الواجهة:

   {
     company: {
       companyName: "",
       adminName: "",
       adminEmail: "",
       seniorName: "",
       seniorEmail: ""
     },
     domains: [
       {
         code: "D01",
         enabled: true,
         responsibleName: "",
         responsibleEmail: ""
       }
     ],
     revision: ""
   }
======================================== */

function saveCompanySettings(payload) {
  const lock = tenantLock_('config');

  if (!lock.tryLock(20000)) {
    throw new Error(
      'توجد عملية حفظ أخرى. حاول مجدداً بعد لحظات.'
    );
  }

  try {
    validatePayload_(payload);

    const sheet = getSettingsSheet_();
    const current = readSettings_(sheet);
const currentBuiltInDomains = current.domains.slice(
  0,
  APP_CONFIG.DOMAIN_COUNT
);
    if (payload.revision !== current.revision) {
      throw new Error(
        'تغيرت الإعدادات منذ فتح الصفحة. ' +
        'أعد تحميل البيانات قبل الحفظ.'
      );
    }

    const company = normalizeCompany_(payload.company);

    const domains = normalizeDomains_(
  payload.domains,
  currentBuiltInDomains
);

    planGuardChange_(function (st) {
      domains.forEach(function (domain, index) {
        const code = String(domain.code || (currentBuiltInDomains[index] && currentBuiltInDomains[index].code) || '');
        if (code) planSetDomain_(st, code, domain.enabled === true, domain.responsibleEmail);
      });
    });

    /*
     * نقرأ A2:K14، ثم نحدث الحقول المطلوبة فقط.
     * نحافظ على العمود F وأكواد المجالات وأسمائها
     * وأي قيم أخرى داخل النطاق.
     *
     * نكتب النطاق دفعة واحدة لتقليل احتمال
     * حفظ بيانات الشركة دون بيانات المجالات.
     */

    const range = sheet.getRange(
      2,
      1,
      APP_CONFIG.DOMAIN_COUNT,
      11
    );

    const values = range.getValues();
    const formulas = range.getFormulas();

    /*
     * الاحتفاظ بالمعادلات الموجودة في الخلايا
     * غير المستهدفة بالتعديل.
     */
    const output = values.map(function (row, rowIndex) {
      return row.map(function (value, columnIndex) {
        return formulas[rowIndex][columnIndex] || value;
      });
    });

    output[0][0] = sheetText_(company.companyName);
    output[0][1] = sheetText_(company.adminName);
    output[0][2] = sheetText_(company.adminEmail);
    output[0][3] = sheetText_(company.seniorName);
    output[0][4] = sheetText_(company.seniorEmail);

    domains.forEach(function (domain, index) {
      output[index][7] = sheetText_(domain.name);
      output[index][8] = domain.enabled ? 'نعم' : 'لا';
      output[index][9] = sheetText_(
        domain.responsibleName
      );
      output[index][10] = sheetText_(
        domain.responsibleEmail
      );
    });

        range.setValues(output);

    targetOwnerWrite_(
      sheet.getParent(),
      company.targetOwner
    );

    SpreadsheetApp.flush();

    const saved = readSettings_(sheet);

    return {
      success: true,
      message: 'تم حفظ الإعدادات بنجاح.',
      company: saved.company,
      domains: saved.domains,
      revision: saved.revision
    };

  } finally {
    lock.releaseLock();
  }
}


/* ========================================
   الوصول إلى ورقة Settings
======================================== */

function getSettingsSheet_() {
  const spreadsheet = SpreadsheetApp.openById(
    APP_CONFIG.SPREADSHEET_ID
  );

  const sheet = spreadsheet.getSheetByName(
    APP_CONFIG.SHEET_NAME
  );

  if (!sheet) {
    throw new Error(
      'لم يتم العثور على ورقة Settings.'
    );
  }

  return sheet;
}


/* ========================================
   تحويل بيانات الشيت إلى بيانات للواجهة
======================================== */

function readSettings_(sheet) {
  const range = sheet.getRange(
    1,
    1,
    APP_CONFIG.DOMAIN_COUNT + 1,
    11
  );

  const values = range.getValues();

  validateHeaders_(values[0]);

  const companyRow = values[1];

  const company = {
    companyName: cellText_(companyRow[0]),
    adminName: cellText_(companyRow[1]),
    adminEmail: cellText_(companyRow[2]),
    seniorName: cellText_(companyRow[3]),
        seniorEmail: cellText_(companyRow[4]),

    targetOwner: targetOwnerRead_(
      sheet.getParent()
    )
  };

  const domains = [];
  const seenCodes = new Set();

  for (
    let index = 0;
    index < APP_CONFIG.DOMAIN_COUNT;
    index++
  ) {
    const row = values[index + 1];
    const rowNumber = index + 2;

    const code = cellText_(row[6]);
    const name = cellText_(row[7]);

    if (!code && !name) continue;
    if (!code || !name) {
      throw new Error(
        'كود المجال أو اسمه مفقود في الصف ' +
        rowNumber +
        '.'
      );
    }

    if (seenCodes.has(code)) {
      throw new Error(
        'كود المجال مكرر في الشيت: «' + name + '» (' + code + ')'
      );
    }

    seenCodes.add(code);

    domains.push({
      code: code,
      name: name,
      order: index + 1,
      enabled: parseEnabled_(row[8], rowNumber),
      responsibleName: cellText_(row[9]),
      responsibleEmail: cellText_(row[10])
    });
  }

  return {
    company: company,
    domains: domains.concat(customDomainRows_().map(function (domain, customIndex) {
      return {
        code: cellText_(domain.domainCode),
        name: cellText_(domain.name),
        order: APP_CONFIG.DOMAIN_COUNT + customIndex + 1,
        enabled: domain.enabled === true,
        responsibleName: cellText_(domain.managerName),
        responsibleEmail: cellText_(domain.managerEmail)
      };
    })),
    revision: makeRevision_(company, domains)
  };
}


/* ========================================
   التحقق من عناوين الأعمدة
======================================== */

function validateHeaders_(row) {
  const expected = [
    [0, 'اسم الشركة'],
    [1, 'اسم الآدمن'],
    [2, 'البريد الإلكتروني للآدمن'],
    [3, 'اسم المسؤول الأعلى'],
    [4, 'البريد الإلكتروني للمسؤول الأعلى'],
    [6, 'كود المجال'],
    [7, 'المجال'],
    [8, 'التفعيل'],
    [9, 'اسم المسؤول'],
    [10, 'البريد الإلكتروني']
  ];

  expected.forEach(function (item) {
    const actual = cellText_(row[item[0]])
      .replace(/\s+/g, ' ');

    if (actual !== item[1]) {
      throw new Error(
        'عنوان العمود ' +
        String.fromCharCode(65 + item[0]) +
        ' غير مطابق. المطلوب: ' +
        item[1]
      );
    }
  });
}


/* ========================================
   التحقق من شكل البيانات المستلمة
======================================== */

function validatePayload_(payload) {
  if (
    !payload ||
    typeof payload !== 'object' ||
    Array.isArray(payload)
  ) {
    throw new Error('بيانات الحفظ غير صالحة.');
  }

  if (
    !payload.company ||
    typeof payload.company !== 'object' ||
    Array.isArray(payload.company)
  ) {
    throw new Error('بيانات الشركة غير مكتملة.');
  }

  if (
    !Array.isArray(payload.domains) ||
    payload.domains.length !== APP_CONFIG.DOMAIN_COUNT
  ) {
    throw new Error(
      'يجب إرسال المجالات الـ11 كاملة.'
    );
  }

  if (
    typeof payload.revision !== 'string' ||
    !payload.revision
  ) {
    throw new Error(
      'أعد تحميل الإعدادات قبل الحفظ.'
    );
  }
}


/* ========================================
   التحقق من بيانات الشركة
======================================== */

function normalizeCompany_(company) {
  return {
    targetOwner: targetOwnerValue_(
      company.targetOwner
    ),
    companyName: requiredText_(
      company.companyName,
      'اسم الشركة',
      200
    ),

    adminName: requiredText_(
      company.adminName,
      'اسم الآدمن',
      150
    ),

    adminEmail: validEmail_(
      company.adminEmail,
      'البريد الإلكتروني للآدمن',
      true
    ),

    seniorName: requiredText_(
      company.seniorName,
      'اسم المسؤول الأعلى',
      150
    ),

    seniorEmail: validEmail_(
      company.seniorEmail,
      'البريد الإلكتروني للمسؤول الأعلى',
      true
    )
  };
}


/* ========================================
   التحقق من بيانات المجالات
======================================== */

function normalizeDomains_(incoming, current) {
  const incomingByCode = new Map();

  incoming.forEach(function (item) {
    if (
      !item ||
      typeof item !== 'object' ||
      Array.isArray(item)
    ) {
      throw new Error(
        'يوجد مجال ببيانات غير صالحة.'
      );
    }

    const code = requiredText_(
      item.code,
      'كود المجال',
      30
    );

    if (incomingByCode.has(code)) {
      throw new Error(
        'كود المجال مكرر: «' + String(item.name || code) + '» (' + code + ')'
      );
    }

    if (typeof item.enabled !== 'boolean') {
      throw new Error(
        'حالة تفعيل المجال غير صالحة: «' + String(item.name || code) + '» (' + code + ')'
      );
    }

    incomingByCode.set(code, item);
  });

  const knownCodes = new Set(
    current.map(function (domain) {
      return domain.code;
    })
  );

  incomingByCode.forEach(function (item, code) {
    if (!knownCodes.has(code)) {
      throw new Error(
        'كود مجال غير موجود في الشيت: «' + String(item.name || code) + '» (' + code + ')'
      );
    }
  });

  return current.map(function (domain) {
    const item = incomingByCode.get(domain.code);

    if (!item) {
      throw new Error(
        'إعدادات المجال مفقودة: ' + domain.name
      );
    }

    let name = optionalText_(
      item.responsibleName,
      'اسم مسؤول ' + domain.name,
      150
    );

    let email = optionalText_(
      item.responsibleEmail,
      'بريد مسؤول ' + domain.name,
      254
    );

    if (item.enabled) {
      name = requiredText_(
        name,
        'اسم مسؤول ' + domain.name,
        150
      );

      email = validEmail_(
        email,
        'بريد مسؤول ' + domain.name,
        true
      );

    } else {
      /*
       * التعطيل لا يمسح بيانات المسؤول السابقة.
       */
      name = name || domain.responsibleName;
      email = email || domain.responsibleEmail;

      if (email) {
        email = validEmail_(
          email,
          'بريد مسؤول ' + domain.name,
          false
        );
      }
    }

    /*
     * يجوز استخدام البريد نفسه لأكثر من مجال.
     */
    return {
      code: domain.code,
      name: item.name === undefined || item.name === null
        ? domain.name
        : requiredText_(
            item.name,
            'اسم المجال «' + domain.name + '» (' + domain.code + ')',
            150
          ),
      order: domain.order,
      enabled: item.enabled,
      responsibleName: name,
      responsibleEmail: email
    };
  });
}


/* ========================================
   دوال مساعدة للنصوص والبريد
======================================== */

function cellText_(value) {
  if (value === null || value === undefined) {
    return '';
  }

  return String(value).trim();
}


function optionalText_(value, label, maxLength) {
  if (value === null || value === undefined) {
    return '';
  }

  if (typeof value !== 'string') {
    throw new Error(
      'قيمة غير صالحة في حقل: ' + label
    );
  }

  const text = value.trim();

  if (text.length > maxLength) {
    throw new Error(
      label +
      ' يتجاوز الحد المسموح وهو ' +
      maxLength +
      ' حرفاً.'
    );
  }

  return text;
}


function requiredText_(value, label, maxLength) {
  const text = optionalText_(
    value,
    label,
    maxLength
  );

  if (!text) {
    throw new Error(
      'يرجى تعبئة حقل: ' + label
    );
  }

  return text;
}


function validEmail_(value, label, required) {
  const email = optionalText_(
    value,
    label,
    254
  );

  if (!email) {
    if (required) {
      throw new Error(
        'يرجى تعبئة حقل: ' + label
      );
    }

    return '';
  }

  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    throw new Error(
      'صيغة البريد الإلكتروني غير صحيحة: ' +
      label
    );
  }

  return email;
}


/**
 * منع تفسير النص المدخل كمعادلة في الشيت.
 */
function sheetText_(value) {
  const text = String(value || '');

  if (/^[=+\-@']/.test(text)) {
    return "'" + text;
  }

  return text;
}


/* ========================================
   قراءة حالة التفعيل
======================================== */

function parseEnabled_(value, rowNumber) {
  if (value === true || value === 1) {
    return true;
  }

  if (
    value === false ||
    value === 0 ||
    value === '' ||
    value === null ||
    value === undefined
  ) {
    return false;
  }

  const text = String(value).trim().toLowerCase();

  if (['نعم', 'true', '1'].indexOf(text) !== -1) {
    return true;
  }

  if (['لا', 'false', '0', ''].indexOf(text) !== -1) {
    return false;
  }

  throw new Error(
    'قيمة التفعيل غير صالحة في الصف ' +
    rowNumber +
    '. استخدم نعم أو لا.'
  );
}


/* ========================================
   بصمة الإعدادات لمنع تعارض الحفظ
======================================== */

function makeRevision_(company, domains) {
  const text = JSON.stringify({
    company: company,
    domains: domains
  });

  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    text,
    Utilities.Charset.UTF_8
  );

  return Utilities.base64EncodeWebSafe(digest);
}

/* الموارد البشرية — القراءة والحفظ والاحتساب */
function getHRData(period) {
  const ss = SpreadsheetApp.openById(APP_CONFIG.SPREADSHEET_ID);
  const indicatorRows = ss.getSheetByName('Indicators').getDataRange().getValues();
  const headers = indicatorRows.shift();
  const indicators = indicatorRows.filter(row => row[0] === 'D01').map(row => {
    const indicator = {};
    headers.forEach((header, index) => indicator[header] = row[index]);
    return indicator;
  });
  const sheet = ss.getSheetByName('HRData');
  const count = sheet.getLastRow() - 1;
  const rows = count > 0 ? sheet.getRange(2, 1, count, 8).getValues() : [];
  const parts = period.split('-');
  const previousPeriod = Utilities.formatDate(new Date(Number(parts[0]), Number(parts[1]) - 2, 15), 'Asia/Riyadh', 'yyyy-MM');
  const records = hrRecordsForPeriod_(rows, period);
  const previousRecords = hrRecordsForPeriod_(rows, previousPeriod);
  return {period: period, previousPeriod: previousPeriod, indicators: indicators,
    records: records, results: hrCalculateResults_(records),
    previousResults: hrCalculateResults_(previousRecords)};
}

// records تشمل كامل مدخلات الشهر، بما فيها المؤشرات غير المعروضة.
function saveHRData(payload) {
  // الإدخال والتعديل متاحان للشهر الحالي والسابق فقط بتوقيت الرياض (قاعدة موحدة لكل المجالات).
  if(!payload||financeEntryPeriods_().indexOf(payload.period)===-1){throw new Error('الإدخال متاح للشهر الحالي والسابق فقط.');}

  const ss = SpreadsheetApp.openById(APP_CONFIG.SPREADSHEET_ID);
  const sheet = ss.getSheetByName('HRData');
  const oldRowCount = Math.max(sheet.getLastRow() - 1, 0);
  const oldRows = oldRowCount ? sheet.getRange(2, 1, oldRowCount, 8).getValues() : [];
  const retainedRows = oldRows.filter(row => hrText_(row[0]).slice(0, 7) !== payload.period);
  const updatedAt = new Date().toISOString();
  const revision = Utilities.getUuid();
  const records = payload.records.map(record => ({
    indicatorCode: record.indicatorCode,
    fieldCode: record.fieldCode,
    organizationalUnit: record.organizationalUnit || '',
    value: record.value === '' || record.value === null || record.value === undefined ? '' : Number(record.value),
    measurementDate: record.measurementDate || '',
    updatedAt: updatedAt, revision: revision
  }));
  const newRows = records.map(record => ["'" + payload.period, record.indicatorCode,
    record.fieldCode, record.organizationalUnit, record.value,
    record.measurementDate, record.updatedAt, record.revision]);
  const rowsToWrite = retainedRows.concat(newRows);
  const writeCount = Math.max(oldRowCount, rowsToWrite.length);
  while (rowsToWrite.length < writeCount) rowsToWrite.push(['', '', '', '', '', '', '', '']);
  if (writeCount) sheet.getRange(2, 1, writeCount, 8).setValues(rowsToWrite);
  return {success: true, period: payload.period, records: records,
    results: hrCalculateResults_(records), updatedAt: updatedAt};
}

function hrRecordsForPeriod_(rows, period) {
  return rows.filter(row => hrText_(row[0]).slice(0, 7) === period).map(row => ({
    indicatorCode: hrText_(row[1]), fieldCode: hrText_(row[2]),
    organizationalUnit: hrText_(row[3]), value: row[4],
    measurementDate: hrText_(row[5]), updatedAt: hrText_(row[6]),
    revision: hrText_(row[7])
  }));
}

function hrText_(value) {
  if (value instanceof Date) return Utilities.formatDate(value, 'Asia/Riyadh', 'yyyy-MM-dd');
  return value === null || value === undefined ? '' : String(value);
}


function hrCalculateResults_(records) {
  
  
   
  const grouped = {};
  records.forEach(record => {
    const code = record.indicatorCode;
    if (!grouped[code]) grouped[code] = [];
    grouped[code].push(record);
  });
  function numberOrNull(v) {
    return v === '' || v === null || v === undefined ? null : Number(v);
  }
  function value(code, field) {
    const record = (grouped[code] || []).find(item => item.fieldCode === field);
    return record ? numberOrNull(record.value) : null;
  }
  function total(code, field) {
    const items = (grouped[code] || []).filter(item => item.fieldCode === field);
    if (!items.length) return null;
    const values = items.map(item => numberOrNull(item.value));
    if (values.some(item => item === null)) return null;
    return values.reduce((sum, item) => sum + item, 0);
  }
  function divide(n, d, multiplier) {
    return n === null || d === null || d === 0 ? null : n / d * multiplier;
  }
  const opening = value('HR04', 'openingHeadcount');
  const closing = total('HR01', 'headcount');
  const average = opening === null || closing === null ? null : (opening + closing) / 2;
  return {
    HR01: {headcount: total('HR01', 'headcount'), grossPayroll: total('HR01', 'grossPayroll')},
    HR02: {hires: total('HR02', 'hires'), leavers: total('HR02', 'leavers')},
    HR03: {beneficiaries: value('HR03', 'beneficiaries'), increaseAmount: value('HR03', 'increaseAmount')},
    HR04: {
  percent: divide(
    total('HR02', 'leavers'),
    average,
    100
  ),
  leavers: total('HR02', 'leavers')
},
    HR05: {percent: divide(value('HR05', 'saudiHeadcount'), total('HR01', 'headcount'), 100), saudiHeadcount: value('HR05', 'saudiHeadcount')},
    HR06: {percent: value('HR06', 'satisfactionPercent')},
    HR07: {amount: value('HR07', 'overtimeAmount'), beneficiaries: value('HR07', 'beneficiaries')},
    HR08: {percent: divide(value('HR08', 'compliantCases'), value('HR08', 'requiredCases'), 100)},
    HR09: {ratio: divide(value('HR09', 'executiveHeadcount'), value('HR09', 'supervisoryHeadcount'), 1)},
    HR10: {localDays: divide(value('HR10', 'localTotalDays'), value('HR10', 'localFilledJobs'), 1), externalDays: divide(value('HR10', 'externalTotalDays'), value('HR10', 'externalFilledJobs'), 1)},
    HR11: {received: value('HR11', 'receivedRequests'), onTime: value('HR11', 'onTimeRequests'), late: value('HR11', 'lateRequests'), pending: value('HR11', 'pendingRequests')},
    HR12: {percent: value('HR12', 'satisfactionPercent'), participants: value('HR12', 'participants')},
    HR13: {percent: divide(value('HR13', 'digitizedProcedures'), value('HR13', 'eligibleProcedures'), 100)},
    HR14: {ratio: divide(total('HR01', 'headcount'), value('HR14', 'hrServiceHeadcount'), 1)}
  };
}


/* إعداد مؤشرات المجالات للآدمن */

function legalEntryListConfig_(code) {
  const caseFields = function (partyLabel) {
    return [
      { key: 'name', label: 'اسم القضية', type: 'text' },
      { key: 'otherParty', label: partyLabel, type: 'text' },
      {
        key: 'status',
        label: 'حالة القضية',
        type: 'select',
        options: [
          ['', 'اختر'],
          ['open', 'قائمة'],
          ['closed', 'مغلقة']
        ]
      },
      { key: 'stage', label: 'المرحلة القانونية', type: 'text' },
      { key: 'claimAmount', label: 'مبلغ المطالبة / ريال', type: 'number' },
      {
        key: 'closedDate',
        label: 'تاريخ الإغلاق',
        type: 'date',
        dependsOn: { key: 'status', value: 'closed' },
        clearWhenDisabled: true
      },
      {
        key: 'outcome',
        label: 'نتيجة القضية',
        type: 'select',
        options: [
          ['', 'اختر'],
          ['لصالح الشركة', 'لصالح الشركة'],
          ['ضد الشركة', 'ضد الشركة'],
          ['تسوية', 'تسوية']
        ],
        dependsOn: { key: 'status', value: 'closed' },
        clearWhenDisabled: true
      }
    ];
  };

  const configs = {
    LG01: {
      property: 'companyCases',
      fields: caseFields('الجهة المرفوع عليها')
    },

    LG02: {
      property: 'againstCases',
      fields: caseFields('الجهة الرافعة علينا')
    },

    LG05: {
  property: 'contracts',
  fields: [
    { key: 'name', label: 'اسم العقد', type: 'text' },
    { key: 'endDate', label: 'تاريخ انتهاء العقد', type: 'date' },
    { key: 'owner', label: 'الجهة المالكة', type: 'text' }
  ]
},

      LG07: null,

        LG09: {
      property: 'violations',
      fields: [
        { key: 'name', label: 'اسم المخالفة', type: 'text' },
        {
          key: 'fineAmount',
          label: 'قيمة الغرامة',
          type: 'number'
        },
        {
          key: 'authority',
          label: 'الجهة المخالفة',
          type: 'text'
        }
      ]
    }
  };

  return configs[code] || null;
}


// T93: اسم البطاقة كما يراه المستخدم («نسبة التوطين»)، لرسائل التحقق بين البطاقات المرتبطة؛ وإلا رمزها.
let cardTitleBusy_ = false;

function cardTitle_(domainCode, indicatorCode) {
  // يمنع التكرار إذا كانت قراءة الإعدادات نفسها هي مصدر الخطأ.
  if (cardTitleBusy_) return '«' + indicatorCode + '»';
  cardTitleBusy_ = true;
  try {
    const item = (getIndicatorSettingsCore_(domainCode).indicators || []).find(function (i) {
      return i.indicatorCode === indicatorCode;
    });
    return '«' + String(item && item.name || indicatorCode) + '»';
  } catch (e) {
    return '«' + indicatorCode + '»';
  } finally {
    cardTitleBusy_ = false;
  }
}

// T95: اسم البطاقة مع رمزها للرسائل التقنية: «نسبة التوطين» (HR05).
function cardLabel_(domainCode, indicatorCode) {
  const title = cardTitle_(domainCode, indicatorCode);
  return title === '«' + indicatorCode + '»'
    ? indicatorCode
    : title + ' (' + indicatorCode + ')';
}

function getIndicatorSettingsCore_(domainCode) {
  if (domainCode === 'D10') return {domainCode:'D10',indicators:warehouseIndicatorSettings_()};

  if (domainCode === 'D07') {
    return getBDSettings();
  }

  if (domainCode === 'D05') {
    return getITSettings();
  }

  if (domainCode === 'D06') {
    return getProjectsSettings();
  }

  if (domainCode === 'D04') {
    return getFinanceSettings();
  }

  if (domainCode === 'D03') {
    return getProcurementSettings();
  }

  if (domainCode === 'D02') {
    return getAdministrativeSettings();
  }

    if (domainCode === 'D12') {
    riskEnsureSpecs_();
  }

  // المجالات المخصصة (D001 فأكثر) تُقرأ من ورقة Indicators بالمسار نفسه للمجالات الأساسية.

  // إعدادات المجال D08 تُطبّق على كل مؤشر داخل map أدناه.

  const sheet = SpreadsheetApp
    .openById(APP_CONFIG.SPREADSHEET_ID)
    .getSheetByName('Indicators');

  const rows = sheet.getDataRange().getValues();
  const headers = rows.shift();

  return {
    domainCode: domainCode,
    indicators: rows
      .filter(row => row[0] === domainCode)
      .map(row => {
        const item = {};

        headers.forEach((key, index) => {
          item[key] = row[index];
        });

        const result = indicatorDefaults_(item);

        if (domainCode === 'D08') {
          const code = result.indicatorCode;

          const oldNames = {
            LG01: 'القضايا القانونية',
            LG02: 'حالة ونتائج القضايا القانونية'
          };

          const newNames = {
            LG01: 'القضايا المرفوعة من الشركة',
            LG02: 'القضايا المرفوعة ضد الشركة'
          };

          if (
            newNames[code] &&
            (!result.name || result.name === oldNames[code])
          ) {
            result.name = newNames[code];
          }

          result.listConfig = legalEntryListConfig_(code);

                    result.derived = [
            'LG03',
            'LG04'
          ].includes(code);

          result.inputFields =
            code === 'LG06'
              ? [
                  {
                    key: 'totalReviewDays',
                    label: 'إجمالي مدة مراجعة العقود بأيام العمل',
                    type: 'number'
                  },
                  {
                    key: 'reviewCount',
                    label: 'عدد العقود التي اكتملت مراجعتها',
                    type: 'number'
                  }
                ]
              : code === 'LG07'
                ? [
                    {
                      key: 'received',
                      label: 'عدد الاستشارات الواردة خلال الشهر',
                      type: 'number'
                    },
                    {
                      key: 'completed',
                      label: 'عدد الاستشارات المنجزة خلال الشهر',
                      type: 'number'
                    },
                    {
                      key: 'open',
                      label: 'عدد الاستشارات المفتوحة بنهاية الشهر',
                      type: 'number'
                    }
                  ]
                : code === 'LG08'
                  ? [
                      {
                        key: 'totalResponseDays',
                        label: 'إجمالي أيام الرد على الاستشارات خلال الشهر',
                        type: 'number'
                      },
                      {
                        key: 'completedConsultations',
                        label: 'عدد الاستشارات المنجزة — من مؤشر الاستشارات القانونية',
                        type: 'number',
                        readOnly: true,
                        source: {
                          indicatorCode: 'LG07',
                          fields: ['completed']
                        }
                      }
                    ]
                  : [];

          if (code === 'LG01' || code === 'LG02') {
            result.shapes = ['table'];
            if (!shapeLinked_(code).includes(result.displayShape)) result.displayShape = 'table';
          }

                   if (code === 'LG07') {
            result.shapes = ['donut'];

            if (
              !['donut', 'pie3dMulti'].concat(shapeLinked_(code)).includes(result.displayShape)
            ) {
              result.displayShape = 'donut';
            }
          }
        }

        if (domainCode === 'D13') beneficiaryApplySpec_(result);
        if (domainCode === 'D11') sharedApplySpec_(result);

        if (domainCode === 'D12') {
          result.listConfig = riskEntryListConfig_(result.indicatorCode);
          result.derived = false;
          result.shapes = result.indicatorCode === 'RK01' ? ['table','pie3dMulti','pieFlat'] : result.indicatorCode === 'RK03' || result.indicatorCode === 'RK06' ? ['columns','table'] : result.indicatorCode === 'RK07' ? ['number'] : ['table'];
          if (result.indicatorCode === 'RK06') result.dependencies = ['RK05'];
          riskNonprofitApply_(result);
        }

        return result;
      })
  };
}

function indicatorDefaults_(item) {
  const code = item.indicatorCode;

  if (code === 'LG07') {
    item.type = 'مؤشر أداء';
    item.unit = '%';
    item.performanceDirection = 'higher';
    item.shapes = ['donut'];

    if (!['donut', 'pie3dMulti'].concat(shapeLinked_(code)).includes(item.displayShape)) {
      item.displayShape = 'donut';
    }
  }

  if (['AD01', 'AD05'].includes(code)) {
  item.type = 'مؤشر أداء';
  item.performanceDirection = 'higher';
  item.unit = '%';

  if (
    !['donut', 'pie3dMulti', 'pieFlat'].concat(shapeLinked_(item.indicatorCode)).includes(
      item.displayShape
    )
  ) {
    item.displayShape = 'donut';
  }
}
  if(String(item.type).startsWith('إحصائية'))item.performanceDirection='none';
  if (code === 'HR11') {
  item.type = 'مؤشر أداء';
  item.performanceDirection = 'higher';
  item.unit = '%';

  if (
    !['donut', 'pie3dMulti', 'pieFlat'].concat(shapeLinked_(item.indicatorCode)).includes(
      item.displayShape
    )
  ) {
    item.displayShape = 'donut';
  }

  item.formula =
  'الإجمالي = المنجزة في الموعد + المنجزة مع تأخير ' +
  '+ المعلقة. نسبة الإنجاز = ' +
  '(المنجزة في الموعد + المنجزة مع تأخير) ' +
  '÷ الإجمالي × 100.';

item.requiredData =
  'أعداد الطلبات المنجزة في الموعد، ' +
  'والمنجزة مع تأخير، والمعلقة. ' +
  'الإجمالي يُحتسب تلقائياً.';

item.measurementBasis =
  'مجموعة الطلبات المشمولة بقياس الشهر؛ ' +
  'كل طلب ضمن حالة واحدة فقط.';
}
  const shapes = {HR01:'table',HR02:'columns',HR03:'numbers',HR04:'number',HR05:'number',HR06:'face',HR07:'number',HR08:'battery',HR09:'ratio',HR10:'comparison',HR11:'donut',HR12:'face',HR13:'pie',HR14:'ratio'};
  if (!item.displayShape) item.displayShape = shapes[code] || 'number';
  if (Object.prototype.hasOwnProperty.call(shapes, code)) {
    item.performanceDirection = item.type === 'إحصائية' ? 'none' : ['HR04','HR07','HR10'].indexOf(code) !== -1 ? 'lower' : 'higher';
  } else if (!item.performanceDirection) item.performanceDirection = item.type === 'إحصائية' ? 'none' : 'higher';
  item.colorRules = indicatorColorRules_(item);
  return item;
}

function saveIndicatorSettingsCore_(payload) {
    if (payload && payload.domainCode === 'D07') {
    return saveBDSettings(payload);
  }
    if (payload && payload.domainCode === 'D06') {
    return saveProjectsSettings(payload);
  }
    if (payload && payload.domainCode === 'D04') {
    return saveFinanceSettings(payload);
  }
        if (payload && payload.domainCode === 'D03') {
    return saveProcurementSettings(payload);
  }

  if (payload && payload.domainCode === 'D08') {
    legalEnsureSpecs_();
  }
  if (payload && payload.domainCode === 'D12') {
    riskEnsureSpecs_();
  }

  const sheet = SpreadsheetApp.openById(APP_CONFIG.SPREADSHEET_ID).getSheetByName('Indicators');
  const values = sheet.getDataRange().getValues();
  const headers = values.shift();
    const extra = [
    'measurementBasis',
    'performanceDirection',
    'displayShape',
    'displayWidth','displayHeight','displayOrientation',
    'targetLocal',
    'targetExternal',
    'customFields',
    'calculationConfig',
    'isCustom',
    'tolerancePercent'
  ];
  extra.forEach(key => { if (headers.indexOf(key) === -1) headers.push(key); });
  const all = values.map(row => { const item={}; headers.forEach((key,i) => item[key]=row[i] === undefined ? '' : row[i]); return item; });
  const editable = ['enabled','target','displayUnits','name','definition','purpose','measurementBasis'].concat(extra);
  const saved = [];
  payload.indicators.forEach(change => {
    let item = all.find(row => row.domainCode === payload.domainCode && row.indicatorCode === change.indicatorCode);
    if(!item&&payload.domainCode==='D02'){const spec=administrativeSpecs_().find(s=>s.indicatorCode===change.indicatorCode);if(spec){item=Object.assign({},spec);all.push(item);}}
    if(!item&&payload.domainCode==='D10'){const spec=warehouseSpecs_().find(s=>s.indicatorCode===change.indicatorCode);if(spec){item=Object.assign({},spec);all.push(item);}}
        if (!item) {
      if (!change.name || !change.type || !change.definition || !change.requiredData || !change.formula || !change.unit || !change.displayShape || !change.displayUnits || !change.customFields || !change.calculationConfig) throw new Error('يرجى استكمال تفاصيل المؤشر الجديد.');
      item = {domainCode:payload.domainCode, indicatorCode:payload.domainCode + '_C' + Utilities.getUuid().replace(/-/g,'').slice(0,12), isCustom:true};
      ['name','type','definition','purpose','formula','requiredData','unit','measurementBasis'].forEach(key => item[key]=change[key] || '');
      all.push(item);
    }
    editable.forEach(key => { if (change[key] !== undefined) item[key]=change[key]; });
    if (item.indicatorCode === 'HR11') {
  item.type = 'مؤشر أداء';
  item.performanceDirection = 'higher';
  item.unit = '%';

  if (
    !['donut', 'pie3dMulti', 'pieFlat'].concat(shapeLinked_(item.indicatorCode)).includes(
      item.displayShape
    )
  ) {
    item.displayShape = 'donut';
  }
}
    if (
      payload.domainCode === 'D08' &&
      item.indicatorCode === 'LG07'
    ) {
      item.type = 'مؤشر أداء';
      item.unit = '%';
      item.performanceDirection = 'higher';
      item.shapes = ['donut'];
    }

    if (String(item.type).startsWith('إحصائية')) {
      item.performanceDirection='none';
      ['target','greenMin','greenMax','yellowMin','yellowMax'].forEach(key => item[key]='');
    }
    saved.push(indicatorDefaults_(item));
  });
  if (sheet.getMaxColumns() < headers.length) sheet.insertColumnsAfter(sheet.getMaxColumns(),headers.length-sheet.getMaxColumns());
  const output=[headers].concat(all.map(item => headers.map(key => {
    const value=item[key] === undefined || item[key] === null ? '' : item[key];
    return typeof value === 'string' ? sheetText_(value) : value;
  })));
  sheet.getRange(1,1,output.length,headers.length).setValues(output);
  return Object.assign({success:true},getIndicatorSettings(payload.domainCode));
}


// هامش السماح نسبة من المستهدف نفسه، وليس نقاطاً مئوية.
function indicatorColorRules_(item) {
    if (
    item.tolerancePercent === '' ||
    item.tolerancePercent === null ||
    item.tolerancePercent === undefined
  ) {
    item.tolerancePercent = 0;
  }
  if (item.type === 'إحصائية') return null;
  const build = function (target) {
    if (target === '' || target === null || target === undefined || item.tolerancePercent === '' || item.tolerancePercent === null || item.tolerancePercent === undefined) return null;
    const direction = item.performanceDirection;
    const limit = Number(target) * (direction === 'lower' ? 1 + Number(item.tolerancePercent) / 100 : 1 - Number(item.tolerancePercent) / 100);
    return {direction:direction,target:Number(target),yellowLimit:limit};
  };
  return item.indicatorCode === 'HR10' ? {local:build(item.targetLocal),external:build(item.targetExternal)} : build(item.target);
}

function indicatorStatus_(value, rule) {
  if (value === '' || value === null || value === undefined || !rule) return 'neutral';
  const number=Number(value);
  if (rule.direction === 'lower') return number <= rule.target ? 'green' : number <= rule.yellowLimit ? 'yellow' : 'red';
  return number >= rule.target ? 'green' : number >= rule.yellowLimit ? 'yellow' : 'red';
}

function administrativeSpecsBase_(){return [{"domainCode":"D02","indicatorCode":"AD01","name":"طلبات الصيانة","type":"مؤشر أداء","definition":"حجم طلبات الصيانة وحالة إنجازها.","purpose":"متابعة عبء العمل والمتراكم.","unit":"%","performanceDirection":"higher","shapes":["donut"],"fields":[["received","الطلبات الواردة"],["completed","الطلبات المنجزة"],["pending","المفتوحة بنهاية الشهر"]],"formula":"المنجزة ÷ الواردة × 100","measurementBasis":"الواردة والمنجزة خلال الشهر؛ المفتوحة بنهايته.","requiredData":"الطلبات الواردة، الطلبات المنجزة، المفتوحة بنهاية الشهر","enabled":true,"displayUnits":1,"displayOrientation":"horizontal","displayShape":"donut","target":"","tolerancePercent":""},{"domainCode":"D02","indicatorCode":"AD02","name":"تكلفة الصيانة","type":"مؤشر أداء","definition":"إجمالي تكلفة الصيانة وقطع الغيار وأجور المقاولين.","purpose":"متابعة الإنفاق على الصيانة.","unit":"ريال","performanceDirection":"lower","shapes":["number"],"fields":[["cost","إجمالي التكلفة"]],"formula":"قيمة مدخلة مباشرة","measurementBasis":"خلال الشهر","requiredData":"إجمالي التكلفة","enabled":true,"displayUnits":1,"displayOrientation":"horizontal","displayShape":"number","target":"","tolerancePercent":""},{"domainCode":"D02","indicatorCode":"AD03","name":"إنجاز الصيانة ضمن المدة المحددة","type":"مؤشر أداء","definition":"نسبة الطلبات التي أنجزت ضمن المدة المعتمدة.","purpose":"متابعة سرعة الاستجابة والإنجاز.","unit":"%","performanceDirection":"higher","shapes":["number","battery","pie"],"fields":[["completed","الطلبات المنجزة خلال الشهر"],["onTime","المنجز منها ضمن المدة"]],"formula":"المنجز ضمن المدة ÷ المنجز كامل × 100","measurementBasis":"خلال الشهر","requiredData":"الطلبات المنجزة خلال الشهر، المنجز منها ضمن المدة","enabled":true,"displayUnits":1,"displayOrientation":"horizontal","displayShape":"number","target":"","tolerancePercent":""},{"domainCode":"D02","indicatorCode":"AD04","name":"الالتزام بالصيانة الوقائية","type":"مؤشر أداء","definition":"نسبة أعمال الصيانة الوقائية المنفذة في موعدها.","purpose":"تقليل الأعطال وتحسين الالتزام بالخطة.","unit":"%","performanceDirection":"higher","shapes":["number","battery","pie"],"fields":[["scheduled","الأعمال المجدولة"],["onTime","المنفذ منها في الموعد"]],"formula":"المنفذ في الموعد ÷ المجدول × 100","measurementBasis":"خلال الشهر","requiredData":"الأعمال المجدولة، المنفذ منها في الموعد","enabled":true,"displayUnits":1,"displayOrientation":"horizontal","displayShape":"number","target":"","tolerancePercent":""},{"domainCode":"D02","indicatorCode":"AD05","name":"طلبات الخدمات الإدارية","type":"مؤشر أداء","definition":"حجم طلبات الخدمات الإدارية وحالة إنجازها، باستثناء الصيانة.","purpose":"متابعة الطلبات والمتراكم.","unit":"%","performanceDirection":"higher","shapes":["donut"],"fields":[["received","الطلبات الواردة"],["completed","الطلبات المنجزة"],["pending","المفتوحة بنهاية الشهر"]],"formula":"المنجزة ÷ الواردة × 100","measurementBasis":"الواردة والمنجزة خلال الشهر؛ المفتوحة بنهايته.","requiredData":"الطلبات الواردة، الطلبات المنجزة، المفتوحة بنهاية الشهر","enabled":true,"displayUnits":1,"displayOrientation":"horizontal","displayShape":"donut","target":"","tolerancePercent":""},{"domainCode":"D02","indicatorCode":"AD06","name":"العقود التي تنتهي خلال الشهرين القادمين","type":"إحصائية تنبيهية","definition":"العقود التي ستنتهي خلال الشهرين التاليين لشهر القياس.","purpose":"الاستعداد للتجديد أو الإنهاء.","unit":"عقد","performanceDirection":"none","shapes":["list","table"],"fields":[],"formula":"عرض القائمة وعدد العقود؛ وعند عدم وجودها تظهر «لا توجد».","measurementBasis":"بنهاية الشهر","requiredData":"هل توجد عقود؟ اسم كل عقد وتاريخ انتهائه.","enabled":true,"displayUnits":1,"displayOrientation":"horizontal","displayShape":"list","target":"","tolerancePercent":""},{"domainCode":"D02","indicatorCode":"AD07","name":"حالة التراخيص والوثائق الحكومية","type":"إحصائية","definition":"توزيع الوثائق حسب صلاحيتها؛ كل وثيقة ضمن حالة واحدة.","purpose":"متابعة الانتهاء والاستعداد للتجديد.","unit":"وثيقة","performanceDirection":"none","shapes":["numbers","columns","table"],"fields":[["valid","سارية لأكثر من 30 يوماً"],["expiring","تنتهي خلال 30 يوماً"],["expired","منتهية فعلياً"]],"formula":"عرض الأعداد والإجمالي","measurementBasis":"بنهاية الشهر","requiredData":"سارية لأكثر من 30 يوماً، تنتهي خلال 30 يوماً، منتهية فعلياً","enabled":true,"displayUnits":1,"displayOrientation":"horizontal","displayShape":"numbers","target":"","tolerancePercent":""},{"domainCode":"D02","indicatorCode":"AD08","name":"المخالفات والغرامات الجديدة","type":"إحصائية","definition":"المخالفات المسجلة خلال الشهر وقيمة غراماتها.","purpose":"متابعة حجم المخالفات وأثرها المالي.","unit":"مخالفة / ريال","performanceDirection":"none","shapes":["numbers","table"],"fields":[["count","عدد المخالفات"],["amount","إجمالي الغرامات"]],"formula":"عرض القيمتين مباشرة","measurementBasis":"خلال الشهر","requiredData":"عدد المخالفات، إجمالي الغرامات","enabled":true,"displayUnits":1,"displayOrientation":"horizontal","displayShape":"numbers","target":"","tolerancePercent":""}];}
function getAdministrativeSettings(){
 const sh=SpreadsheetApp.openById(APP_CONFIG.SPREADSHEET_ID).getSheetByName('Indicators'),v=sh.getDataRange().getValues(),h=v.shift();
 const rows=v.map(r=>{const o={};h.forEach((k,i)=>o[k]=r[i]);return o;}).filter(r=>r.domainCode==='D02');
 const standard=administrativeSpecs_().map(s=>{const r=rows.find(r=>r.indicatorCode===s.indicatorCode);if(r)['enabled','target','tolerancePercent','displayUnits','displayWidth','displayHeight','displayOrientation','order','displayShape','name','definition','purpose','measurementBasis'].forEach(k=>{if(r[k]!==undefined)s[k]=r[k];});if(!dashboardShapeOptions_(s).includes(s.displayShape))s.displayShape=s.shapes[0];return indicatorDefaults_(s);});
 rows.filter(r=>r.isCustom===true&&!standard.some(s=>s.indicatorCode===r.indicatorCode)).forEach(r=>{let fields=[];try{fields=JSON.parse(r.customFields||'[]').map(f=>[f.code,f.label]);}catch(e){}r.fields=fields;r.shapes=String(r.unit).trim()==='%'?['number','battery','pie','face']:['number','table'];standard.push(indicatorDefaults_(r));});
 return {domainCode:'D02',indicators:standard};
}
function saveAdministrativeSettings(payload){
 const sh=SpreadsheetApp.openById(APP_CONFIG.SPREADSHEET_ID).getSheetByName('Indicators'),v=sh.getDataRange().getValues(),h=v.shift();
 ['displayWidth','displayHeight','displayOrientation','tolerancePercent'].forEach(k=>{if(!h.includes(k))h.push(k);});
 const rows=v.map(r=>{const o={};h.forEach((k,i)=>o[k]=r[i]===undefined?'':r[i]);return o;});
 administrativeSpecs_().forEach(s=>{const p=(payload.indicators||[]).find(r=>r.indicatorCode===s.indicatorCode)||s;let r=rows.find(r=>r.domainCode==='D02'&&r.indicatorCode===s.indicatorCode);if(!r){r={};rows.push(r);}Object.assign(r,s);r.enabled=p.enabled===true;r.displayUnits=Math.max(1,Math.min(4,Number(p.displayUnits)||1));r.displayOrientation=p.displayOrientation==='vertical'?'vertical':'horizontal';dashboardLayoutSettings_(r,p);r.displayShape=dashboardShapeOptions_(s).includes(p.displayShape)?p.displayShape:s.shapes[0];['target','tolerancePercent'].forEach(k=>{if(p[k]!==''&&p[k]!==undefined&&(!Number.isFinite(Number(p[k]))||Number(p[k])<0))throw new Error('قيمة غير صالحة: '+s.name);r[k]=s.performanceDirection==='none'?'':p[k]===undefined?'':p[k];});});
 if(sh.getMaxColumns()<h.length)sh.insertColumnsAfter(sh.getMaxColumns(),h.length-sh.getMaxColumns());sh.getRange(1,1,rows.length+1,h.length).setValues([h].concat(rows.map(r=>h.map(k=>r[k]===undefined?'':typeof r[k]==='string'?sheetText_(r[k]):r[k]))));return getAdministrativeSettings();
}
function administrativePeriod_(value){return value instanceof Date?Utilities.formatDate(value,'Asia/Riyadh','yyyy-MM'):String(value||'').replace(/^'/,'').slice(0,7);}
function getAdministrativeData(){const sh=SpreadsheetApp.openById(APP_CONFIG.SPREADSHEET_ID).getSheetByName('AdministrativeData'),months={};if(sh&&sh.getLastRow()>1)sh.getRange(2,1,sh.getLastRow()-1,4).getValues().forEach(r=>{const p=administrativePeriod_(r[0]);if(!months[p])months[p]={};try{months[p][r[1]]=JSON.parse(r[2]);}catch(e){}});return {months:months};}
function saveAdministrativeData(payload){
 const period=String(payload.period||'');if(!financeEntryPeriods_().includes(period))throw new Error('الإدخال متاح للشهر الحالي والسابق فقط.');
 const data={};getAdministrativeSettings().indicators.forEach(s=>{const r=(payload.data||{})[s.indicatorCode]||{},o={};s.fields.forEach(f=>{const n=r[f[0]];if(n===''||n===null||n===undefined)o[f[0]]=null;else{if(!Number.isFinite(Number(n))||Number(n)<0)throw new Error('قيمة غير صالحة: '+f[1]);o[f[0]]=Number(n);}});if(s.indicatorCode==='AD06')o.contracts=(r.contracts||[]).map(c=>{if(!String(c.name||'').trim()||!/^\d{4}-\d{2}-\d{2}$/.test(c.endDate||''))throw new Error('أكمل اسم العقد وتاريخ انتهائه.');const m=c.endDate.slice(0,7);const end=new Date(period+'-01T12:00:00Z');end.setUTCMonth(end.getUTCMonth()+2);if(m<=period||m>end.toISOString().slice(0,7))throw new Error('تاريخ انتهاء العقد يجب أن يكون خلال الشهرين التاليين لشهر القياس.');return {name:String(c.name).trim(),endDate:c.endDate};});data[s.indicatorCode]=o;});
 const ss=SpreadsheetApp.openById(APP_CONFIG.SPREADSHEET_ID);let sh=ss.getSheetByName('AdministrativeData');if(!sh){sh=ss.insertSheet('AdministrativeData');sh.getRange(1,1,1,4).setValues([['period','indicatorCode','dataJSON','updatedAt']]);}const old=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,4).getValues():[],keep=old.filter(r=>administrativePeriod_(r[0])!==period);Object.keys(data).forEach(k=>keep.push(["'"+period,k,JSON.stringify(data[k]),new Date().toISOString()]));if(keep.length)sh.getRange(2,1,keep.length,4).setValues(keep);if(old.length>keep.length)sh.getRange(keep.length+2,1,old.length-keep.length,4).clearContent();return {period:period,data:data};
}

/* =========================================================
   المشتريات — التعريفات والإعدادات والبيانات
   المجال: D03
   أكواد المؤشرات: PU01 .. PU12

   الإعدادات: Indicators
   البيانات الشهرية: ProcurementData

   لا يتطلب إنشاء أوراق أو أعمدة يدوياً.
========================================================= */


/* =========================================================
   1. تعريف المؤشرات المعتمدة
========================================================= */

function procurementSpecs_() {
  const definitions = [
    {
      indicatorCode: 'PU01',
      name: 'طلبات وأوامر الشراء',
      type: 'إحصائية',

      definition:
        'حجم طلبات الشراء وحالة إنجازها، وعدد الأوامر الصادرة.',

      purpose:
        'متابعة عبء العمل والمتراكم.',

      requiredData:
        'الطلبات الواردة، المنجزة، المفتوحة بنهاية الشهر، ' +
        'وأوامر الشراء الصادرة.',

      formula:
        'عرض الأعداد مباشرة.',

      unit: 'طلب / أمر',

      measurementBasis:
        'الواردة والمنجزة والأوامر خلال الشهر؛ المفتوحة بنهايته. ' +
        'يُعد الطلب منجزاً عند إصدار جميع أوامره أو إغلاقه ' +
        'وفق الإجراء المعتمد.',

      performanceDirection: 'none',
      displayShape: 'numbers',
      shapes: ['numbers', 'columns', 'table'],

      fields: [
        ['received', 'طلبات الشراء الواردة'],
        ['completed', 'طلبات الشراء المنجزة'],
        ['open', 'الطلبات المفتوحة بنهاية الشهر'],
        ['purchaseOrders', 'أوامر الشراء الصادرة']
      ]
    },

    {
      indicatorCode: 'PU02',
      name: 'قيمة المشتريات',
      type: 'إحصائية',

      definition:
        'إجمالي قيمة أوامر الشراء المعتمدة خلال الشهر.',

      purpose:
        'متابعة الإنفاق مقارنة بالموازنة.',

      requiredData:
  'موازنة المشتريات للشهر. تُحتسب قيمة أوامر الشراء من بطاقة طلبات الشراء مقابل أوامر الشراء.',

      formula:
        'عرض قيمة المشتريات رقماً بارزاً بالريال، ' +
        'وتحتها الموازنة بخط صغير.',

      unit: 'ريال',

      measurementBasis:
        'أوامر الشراء المعتمدة خلال الشهر، بعد استبعاد الملغاة، ' +
        'وبأساس ضريبي موحد مع الموازنة.',

      performanceDirection: 'none',
      displayShape: 'number',
      shapes: ['number'],

      fields: [
        ['amount', 'قيمة أوامر الشراء / ريال'],
        ['budget', 'موازنة المشتريات / ريال']
      ]
    },

    {
      indicatorCode: 'PU03',
      name: 'الوفورات الشرائية',
      type: 'مؤشر أداء',

      definition:
        'نسبة التوفير المحقق مقارنة بعروض الأسعار المرجعية المعتمدة.',

      purpose:
        'قياس أثر التفاوض وتحسين شروط الشراء.',

      requiredData:
  'إجمالي قيمة عروض الأسعار المرجعية المختارة. تُقرأ قيمة الشراء من بطاقة قيمة المشتريات.',

      formula:
        '(قيمة عروض الأسعار المرجعية − قيمة أوامر الشراء) ' +
        '÷ قيمة عروض الأسعار المرجعية × 100.',

      unit: '%',

      measurementBasis:
        'للمشتريات المتعاقد عليها خلال الشهر، بالمواصفات ' +
        'والكميات والشروط نفسها. تُجمع القيم قبل احتساب النسبة. ' +
        'المرجعية ليست مجموع عروض الموردين المتنافسة.',

      performanceDirection: 'higher',
      displayShape: 'number',
      shapes: ['number'],

      fields: [
        ['referenceAmount', 'قيمة عروض الأسعار المرجعية / ريال'],
        ['purchaseAmount', 'قيمة أوامر الشراء — تلقائي من قيمة المشتريات']
      ]
    },

    {
      indicatorCode: 'PU04',
      name: 'طلبات الشراء مقابل أوامر الشراء',
      type: 'إحصائية',

      definition:
        'مقارنة قيم طلبات الشراء المعتمدة وأوامر الشراء الصادرة ' +
        'حسب الفئة.',

      purpose:
        'إظهار توزيع الطلب والشراء على الفئات.',

      requiredData:
        'اسم كل فئة، قيمة طلبات الشراء، وقيمة أوامر الشراء.',

      formula:
        'عرض القيمتين لكل فئة وإجماليهما.',

      unit: 'ريال',

      measurementBasis:
  'قيمة طلبات الشراء المعتمدة وأوامر الشراء المعتمدة خلال الشهر. ' +
  'تُستبعد الأوامر الملغاة، ويُستخدم أساس ضريبي موحد مع بطاقة قيمة المشتريات. ' +
  'قد تخص الأوامر طلبات من أشهر سابقة؛ لذلك لا يلزم تطابق قيمة الطلبات مع الأوامر.',

      performanceDirection: 'none',
      displayShape: 'columns',
      shapes: ['columns', 'table'],
      fields: [],

      listConfig: {
        property: 'categories',

        fields: [
          { key: 'name', type: 'text', label: 'الفئة' },
          { key: 'prValue', type: 'number', label: 'قيمة طلبات الشراء' },
          { key: 'poValue', type: 'number', label: 'قيمة أوامر الشراء المعتمدة / ريال' }
        ]
      }
    },

    {
      indicatorCode: 'PU05',
      name: 'الالتزام بمدة إصدار أمر الشراء',
      type: 'مؤشر أداء',


      definition:
        'نسبة طلبات الشراء التي صدرت جميع أوامرها ضمن المدة المعتمدة.',

      purpose:
        'متابعة سرعة تنفيذ الشراء.',

      requiredData:
        'عدد الطلبات التي اكتمل إصدار أوامرها، ' +
        'وعدد المنجز منها ضمن المدة.',

      formula:
        'المنجز ضمن المدة ÷ إجمالي المنجز × 100.',

      unit: '%',

      measurementBasis:
        'الطلبات المكتملة خلال الشهر. تبدأ المدة من استلام ' +
        'الطلب مكتمل البيانات والموافقات، وبأيام العمل المعتمدة.',

      performanceDirection: 'higher',
      displayShape: 'number',
      shapes: ['number', 'battery', 'pie'],

      fields: [
        ['completed', 'الطلبات التي اكتمل إصدار أوامرها'],
        ['withinSla', 'المنجز منها ضمن المدة المعتمدة']
      ]
    },

    {
      indicatorCode: 'PU06',
      name: 'الالتزام بالحصول على عروض أسعار',
      type: 'مؤشر أداء',

      definition:
        'نسبة أوامر الشراء المستوفية لعدد العروض المطلوب وفق السياسة.',

      purpose:
        'متابعة الالتزام بالمنافسة الشرائية.',

      requiredData:
        'الأوامر الخاضعة لشرط عروض الأسعار، ' +
        'والمستوفي منها للعدد المطلوب.',

      formula:
        'المستوفي ÷ الخاضع للشرط × 100.',

      unit: '%',

      measurementBasis:
        'الأوامر المعتمدة خلال الشهر. تُستبعد الاستثناءات ' +
        'المعتمدة رسمياً، ويُحدد عدد العروض وفق السياسة.',

      performanceDirection: 'higher',
      displayShape: 'number',
      shapes: ['number', 'battery', 'pie'],

      fields: [
        ['eligibleOrders', 'الأوامر الخاضعة لشرط عروض الأسعار'],
        ['compliantOrders', 'المستوفي منها لعدد العروض المطلوب']
      ]
    },

    {
      indicatorCode: 'PU07',
      name: 'أتمتة دورة الشراء',
      type: 'مؤشر أداء',

      definition:
        'نسبة الطلبات المنجزة إلكترونياً من تقديم الطلب حتى إصدار الأمر.',

      purpose:
        'متابعة التحول الرقمي لإجراءات الشراء.',

     requiredData:
  'عدد الطلبات المنجزة إلكترونياً بالكامل. يُقرأ إجمالي الطلبات المنجزة من بطاقة طلبات وأوامر الشراء.',

      formula:
        'المنجز إلكترونياً بالكامل ÷ إجمالي المنجز × 100.',

      unit: '%',

      measurementBasis:
        'الطلبات المنجزة خلال الشهر. يشمل المسار الإلكتروني ' +
        'الطلب والموافقات وإصدار الأمر، وفق تعريف موحد للأتمتة.',

      performanceDirection: 'higher',
      displayShape: 'number',
      shapes: ['number', 'battery', 'pie'],

      fields: [
        ['completed', 'إجمالي طلبات الشراء المنجزة'],
        ['automated', 'المنجز منها إلكترونياً بالكامل']
      ]
    },

    {
      indicatorCode: 'PU08',
      name: 'أكبر خمسة أصناف مشتراة',
      type: 'إحصائية',

      definition:
        'الأصناف الأعلى من حيث قيمة الشراء خلال الشهر.',

      purpose:
        'إظهار الأصناف الأكثر استحواذاً على الإنفاق.',

      requiredData:
        'أسماء الأصناف الخمسة وقيمة شراء كل منها.',

      formula:
        'ترتيب تنازلي حسب قيمة الشراء.',

      unit: 'ريال',

      measurementBasis:
        'حسب قيمة أوامر الشراء المعتمدة خلال الشهر. ' +
        'تُجمع مشتريات الصنف نفسه قبل ترتيبه.',

      performanceDirection: 'none',
      displayShape: 'horizontal',
      shapes: ['horizontal', 'table'],
      fields: [],

      listConfig: {
        property: 'items',
        maxRows: 5,

        fields: [
          { key: 'name', type: 'text', label: 'الصنف' },
          { key: 'value', type: 'number', label: 'قيمة شراء الصنف' }
        ]
      }
    },

    {
      indicatorCode: 'PU09',
      name: 'أكبر خمسة موردين وتقييم أدائهم',
      type: 'إحصائية',

      definition:
        'الموردون الخمسة الأعلى بقيمة أوامر الشراء خلال الشهر، ' +
        'مع قيمة مشتريات كل منهم ونتيجة تقييم أدائه.',

      purpose:
        'متابعة تركز الإنفاق وجودة أداء الموردين الرئيسيين.',

      requiredData:
        'اسم كل مورد، قيمة أوامر الشراء، ' +
        'نتيجة أحدث تقييم معتمد، وتاريخ التقييم.',

            formula:
        'ترتيب الموردين تنازلياً حسب قيمة الشراء، ' +
        'مع عرض تقييم كل مورد بصورة مستقلة. ' +
        'التقييم غير المتاح يظهر «—».',

      unit: 'ريال / %',
      evaluationUnit: '%',

      measurementBasis:
        'أوامر الشراء المعتمدة خلال الشهر، وأحدث تقييم معتمد ' +
        'حتى نهايته. طول العمود يعتمد على قيمة الشراء، ' +
        'ويظهر التقييم بجانب المورد.',

            performanceDirection: 'none',
      displayShape: 'horizontal',
      shapes: ['horizontal', 'table'],
      fields: [],

      listConfig: {
        property: 'suppliers',
        maxRows: 5,

        fields: [
          { key: 'name', type: 'text', label: 'المورد' },
          { key: 'value', type: 'number', label: 'قيمة مشتريات المورد' },

          {
            key: 'evaluation',
            type: 'number',
            label: 'تقييم المورد',
            optional: true,
            max: 100
          },

          {
            key: 'evaluationDate',
            type: 'date',
            label: 'تاريخ التقييم',
            optional: true
          }
        ]
      }
    },

    {
      indicatorCode: 'PU10',
      name: 'التزام الموردين بمواعيد التسليم',
      type: 'مؤشر أداء',

      definition:
        'نسبة أوامر الشراء المسلّمة خلال الشهر ' +
        'التي اكتمل تسليمها في موعدها.',

      purpose:
        'متابعة موثوقية التسليم.',

      requiredData:
  'عدد أوامر الشراء المستحقة خلال الشهر، وعدد الأوامر المسلّمة بالكامل في موعدها.',

      formula:
  'الأوامر المسلّمة بالكامل في موعدها ÷ جميع الأوامر المستحقة × 100.',

      unit: '%',

      measurementBasis:
  'جميع أوامر الشراء التي حل موعد تسليمها خلال الشهر، بما فيها غير المسلّمة، وفق موعد التسليم المعتمد.',

      performanceDirection: 'higher',
      displayShape: 'number',
      shapes: ['number', 'battery', 'pie'],

     fields: [
  ['dueOrders', 'أوامر الشراء المستحقة خلال الشهر'],
  ['onTime', 'الأوامر المسلّمة بالكامل في موعدها']
]
    },

    {
      indicatorCode: 'PU11',
      name: 'مطابقة التوريدات للمواصفات',
      type: 'مؤشر أداء',

      definition:
        'نسبة التوريدات المقبولة من أول فحص دون تصحيح أو استبدال.',

      purpose:
        'متابعة جودة التوريدات.',

      requiredData:
        'عدد دفعات التوريد المفحوصة، ' +
        'وعدد المقبول منها من أول فحص.',

      formula:
        'المقبول من أول فحص ÷ إجمالي المفحوص × 100.',

      unit: '%',

      measurementBasis:
        'دفعات التوريد التي جرى فحصها خلال الشهر. ' +
        'تُحسب كل دفعة مرة واحدة، ولا يعاد احتسابها بعد التصحيح.',

      performanceDirection: 'higher',
      displayShape: 'number',
      shapes: ['number', 'battery', 'pie'],

      fields: [
        ['inspected', 'دفعات التوريد المفحوصة'],
        ['acceptedFirstTime', 'المقبول منها من أول فحص']
      ]
    },

    {
  indicatorCode: 'PU12',
  name: 'مستحقات الموردين ومدفوعاتهم',
  type: 'مؤشر أداء',

  definition:
    'إجمالي مستحقات الموردين والمبالغ المسددة منها، مع بيان نسبة السداد.',

  purpose:
    'متابعة الوفاء بالالتزامات المالية تجاه الموردين.',

  requiredData:
    'إجمالي مستحقات الموردين، والمبالغ المسددة من هذه المستحقات.',

  formula:
    'المبالغ المسددة ÷ إجمالي المستحقات × 100.',

  unit: 'ريال',
  evaluationUnit: '%',

  measurementBasis:
    'المبالغ التي حل موعد استحقاقها حتى نهاية شهر القياس، ' +
    'والمسدد منها حتى التاريخ نفسه. يشمل إجمالي المستحقات ' +
    'الجزء المسدد وغير المسدد.',

  performanceDirection: 'higher',
  displayShape: 'columns',
  shapes: ['columns', 'table'],

  fields: [
    ['dueTotal', 'إجمالي مستحقات الموردين / ريال'],
    ['paidAgainstDue', 'المبالغ المسددة من المستحقات / ريال']
  ]
}
  ];

  return definitions.map(function (item, index) {
    return Object.assign({
      domainCode: 'D03',
      enabled: true,
      displayUnits: 1,
      displayOrientation: 'horizontal',
      target: '',
      tolerancePercent: '',
      isCustom: false,
      order: index + 1
    }, item);
  });
}


/* =========================================================
   2. أدوات عامة خاصة بالمشتريات
========================================================= */

function procurementBook_() {
  return SpreadsheetApp.openById(
    APP_CONFIG.SPREADSHEET_ID
  );
}


function procurementWithLock_(callback) {
  const lock = tenantLock_('data-D03');

  if (!lock.tryLock(20000)) {
    throw new Error(
      'توجد عملية حفظ أخرى. حاول مجدداً بعد لحظات.'
    );
  }

  try {
    return callback();
  } finally {
    lock.releaseLock();
  }
}


function procurementCopy_(value) {
  return JSON.parse(JSON.stringify(value));
}


function procurementMissing_(value) {
  return value === '' ||
    value === null ||
    value === undefined;
}


function procurementNumber_(value, label, integer) {
  if (procurementMissing_(value)) return null;

  if (
    typeof value !== 'number' &&
    typeof value !== 'string'
  ) {
    throw new Error('قيمة غير صالحة في: ' + label);
  }

  if (
    typeof value === 'string' &&
    !value.trim()
  ) {
    return null;
  }

  const number = Number(value);

  if (
    !Number.isFinite(number) ||
    number < 0 ||
    (integer && !Number.isInteger(number))
  ) {
    throw new Error(
      integer
        ? 'أدخل عدداً صحيحاً غير سالب في: ' + label
        : 'أدخل قيمة صحيحة غير سالبة في: ' + label
    );
  }

  return number;
}


function procurementText_(value, label, required) {
  if (procurementMissing_(value)) {
    if (required) {
      throw new Error('أكمل حقل: ' + label);
    }

    return '';
  }

  if (typeof value !== 'string') {
    throw new Error('قيمة نصية غير صالحة في: ' + label);
  }

  const text = value.trim();

  if (required && !text) {
    throw new Error('أكمل حقل: ' + label);
  }

  return text;
}


function procurementPeriod_(value, timeZone) {
  if (value instanceof Date) {
    return Utilities.formatDate(
      value,
      timeZone || 'Asia/Riyadh',
      'yyyy-MM'
    );
  }

  return String(value || '')
    .replace(/^'/, '')
    .slice(0, 7);
}


function procurementOffsetPeriod_(period, offset) {
  const date = new Date(period + '-01T12:00:00Z');

  date.setUTCMonth(date.getUTCMonth() + offset);

  return date.toISOString().slice(0, 7);
}


function procurementValidatePeriod_(period) {
  if (
    typeof period !== 'string' ||
    !/^\d{4}-(0[1-9]|1[0-2])$/.test(period)
  ) {
    throw new Error('شهر القياس غير صالح.');
  }

  const current = Utilities.formatDate(
    new Date(),
    'Asia/Riyadh',
    'yyyy-MM'
  );

  const allowed = financeEntryPeriods_();

  if (!allowed.includes(period)) {
    throw new Error(
      'الإدخال متاح للشهر الحالي والسابق فقط.'
    );
  }
}


function procurementEnsureGrid_(sheet, rows, columns) {
  if (sheet.getMaxRows() < rows) {
    sheet.insertRowsAfter(
      sheet.getMaxRows(),
      rows - sheet.getMaxRows()
    );
  }

  if (sheet.getMaxColumns() < columns) {
    sheet.insertColumnsAfter(
      sheet.getMaxColumns(),
      columns - sheet.getMaxColumns()
    );
  }
}


/* =========================================================
   3. الوصول إلى سجل المؤشرات
========================================================= */

function procurementRegistry_(book) {
  let sheet = book.getSheetByName('Indicators');

  if (!sheet) {
    sheet = book.insertSheet('Indicators');
  }

  const requiredHeaders = [
    'domainCode',
    'indicatorCode',
    'name',
    'type',
    'definition',
    'purpose',
    'requiredData',
    'formula',
    'unit',
    'measurementBasis',
    'performanceDirection',
    'displayShape',
    'displayUnits',
    'displayWidth','displayHeight','displayOrientation',
    'enabled',
    'target',
    'tolerancePercent',
    'customFields',
    'calculationConfig',
    'isCustom',
    'order'
  ];

  const headers = sheet.getLastRow()
    ? sheet.getRange(
        1,
        1,
        1,
        Math.max(1, sheet.getLastColumn())
      ).getValues()[0]
    : [];

  let changed = false;

  requiredHeaders.forEach(function (key) {
    if (!headers.includes(key)) {
      headers.push(key);
      changed = true;
    }
  });

  procurementEnsureGrid_(
    sheet,
    Math.max(2, sheet.getLastRow()),
    headers.length
  );

  if (changed || !sheet.getLastRow()) {
    sheet.getRange(
      1, 1, 1, headers.length
    ).setValues([headers]);
  }

  const values = sheet.getLastRow() > 1
    ? sheet.getRange(
        2,
        1,
        sheet.getLastRow() - 1,
        headers.length
      ).getValues()
    : [];

  const rows = values.map(function (row, index) {
    const item = {};

    headers.forEach(function (key, column) {
      item[key] = row[column] === undefined
        ? ''
        : row[column];
    });

    return {
      rowNumber: index + 2,
      item: item
    };
  });

  return {
    sheet: sheet,
    headers: headers,
    rows: rows
  };
}


function procurementWriteIndicators_(registry, items) {
  const additions = [];

  items.forEach(function (item) {
    const values = registry.headers.map(function (key) {
      let value = item[key];

      if (value === undefined || value === null) {
        return '';
      }

      if (typeof value === 'object') {
        value = JSON.stringify(value);
      }

      return typeof value === 'string'
        ? sheetText_(value)
        : value;
    });

    const existing = registry.rows.find(function (row) {
      return row.item.domainCode === 'D03' &&
        row.item.indicatorCode === item.indicatorCode;
    });

    if (existing) {
      registry.sheet.getRange(
        existing.rowNumber,
        1,
        1,
        registry.headers.length
      ).setValues([values]);
    } else {
      additions.push(values);
    }
  });

  if (additions.length) {
    const start = registry.sheet.getLastRow() + 1;

    procurementEnsureGrid_(
      registry.sheet,
      start + additions.length - 1,
      registry.headers.length
    );

    registry.sheet.getRange(
      start,
      1,
      additions.length,
      registry.headers.length
    ).setValues(additions);
  }
}


/* =========================================================
   4. تجهيز المؤشرات للواجهة
========================================================= */

function procurementFinishIndicator_(item) {
  const output = procurementCopy_(item);

  output.domainCode = 'D03';

  output.enabled =
    output.enabled === true ||
    String(output.enabled).toLowerCase() === 'true';

  output.displayUnits = Math.max(
    1,
    Math.min(4, Number(output.displayUnits) || 1)
  );

  output.displayOrientation =
    output.displayOrientation === 'vertical'
      ? 'vertical'
      : 'horizontal';

    const evaluated =
    !String(output.type).startsWith('إحصائية');

  if (!evaluated) {
    output.performanceDirection = 'none';
    output.target = '';
    output.tolerancePercent = '';
    output.colorRules = null;
  } else {
    output.performanceDirection =
      output.performanceDirection === 'lower'
        ? 'lower'
        : 'higher';

    /*
     * PU09 إحصائية لها تقييم لوني استثنائي
     * يعتمد على متوسط تقييم الموردين.
     */
    const evaluationItem = Object.assign({}, output, {
      type: 'مؤشر أداء'
    });

    output.colorRules = indicatorColorRules_(
      evaluationItem
    );
  }

  if (
    Array.isArray(output.shapes) &&
    !dashboardShapeOptions_(output).includes(output.displayShape)
  ) {
    output.displayShape = output.shapes[0];
  }

  return output;
}


function procurementLoadSettings_(book) {
  const registry = procurementRegistry_(book);
  const standards = procurementSpecs_();

  const missing = standards.filter(function (spec) {
    return !registry.rows.some(function (row) {
      return row.item.domainCode === 'D03' &&
        row.item.indicatorCode === spec.indicatorCode;
    });
  });

  if (missing.length) {
    procurementWriteIndicators_(registry, missing);

    missing.forEach(function (spec) {
      registry.rows.push({
        rowNumber: null,
        item: procurementCopy_(spec)
      });
    });
  }

  const output = standards.map(function (spec) {
    const saved = registry.rows.find(function (row) {
      return row.item.domainCode === 'D03' &&
        row.item.indicatorCode === spec.indicatorCode;
    });

    const item = procurementCopy_(spec);

    if (saved) {
      [
        'enabled',
        'target',
        'tolerancePercent',
        'displayUnits',
        'displayWidth','displayHeight','displayOrientation',
        'displayShape', 'name', 'definition', 'purpose', 'measurementBasis'
      ].forEach(function (key) {
        if (saved.item[key] !== undefined) {
          item[key] = saved.item[key];
        }
      });
    }

    return procurementFinishIndicator_(item);
  });

  registry.rows.forEach(function (row) {
    const item = row.item;

    if (
      item.domainCode !== 'D03' ||
      !(
        item.isCustom === true ||
        String(item.isCustom).toLowerCase() === 'true'
      ) ||
      output.some(function (existing) {
        return existing.indicatorCode === item.indicatorCode;
      })
    ) {
      return;
    }

    const custom = procurementCopy_(item);

    const fields = procurementParseJSON_(
      custom.customFields,
      [],
      'حقول المؤشر ' + custom.name
    );

    custom.fields = fields.map(function (field) {
      return [field.code, field.label];
    });

    custom.shapes = String(custom.unit).trim() === '%'
      ? ['number', 'battery', 'pie', 'face']
      : ['number', 'table'];

    custom.order = Number(custom.order) ||
      output.length + 1;

    output.push(
      procurementFinishIndicator_(custom)
    );
  });

  return {
    domainCode: 'D03',
    indicators: output
  };
}


function getProcurementSettings() {
  return procurementWithLock_(function () {
    return procurementLoadSettings_(
      procurementBook_()
    );
  });
}


function procurementParseJSON_(value, fallback, label) {
  if (procurementMissing_(value)) {
    return procurementCopy_(fallback);
  }

  if (typeof value === 'object') {
    return procurementCopy_(value);
  }

  try {
    return JSON.parse(value);
  } catch (error) {
    throw new Error('تعذر قراءة: ' + (typeof label === 'function' ? label() : label));
  }
}


/* =========================================================
   5. إضافة مؤشر مخصص وحفظ الإعدادات
========================================================= */

function procurementCustomIndicator_(change, code, order) {
  const fields = procurementParseJSON_(
    change.customFields,
    [],
    'حقول المؤشر الجديد'
  );

  if (!Array.isArray(fields) || !fields.length) {
    throw new Error(
      'أدخل حقل بيانات واحداً على الأقل للمؤشر الجديد.'
    );
  }

  const codes = new Set();

  const normalizedFields = fields.map(function (field) {
    const fieldCode = String(field.code || '');

    if (
      !/^[A-Za-z][A-Za-z0-9_]*$/.test(fieldCode) ||
      codes.has(fieldCode)
    ) {
      throw new Error('كود حقل غير صالح أو مكرر.');
    }

    codes.add(fieldCode);

    return {
      code: fieldCode,
      label: procurementText_(
        field.label,
        'اسم حقل البيانات',
        true
      )
    };
  });

  const config = procurementParseJSON_(
    change.calculationConfig,
    {},
    'طريقة الاحتساب'
  );

  if (!['direct', 'ratio'].includes(config.type)) {
    throw new Error(
      'طريقة الاحتساب تكون قيمة مباشرة أو قسمة حقل على حقل.'
    );
  }

  const numerator =
    config.numerator || normalizedFields[0].code;

  if (!codes.has(numerator)) {
    throw new Error('حقل القيمة أو البسط غير صالح.');
  }

  if (
    config.type === 'ratio' &&
    !codes.has(config.denominator)
  ) {
    throw new Error('حقل المقام غير صالح.');
  }

  const multiplier = procurementMissing_(config.multiplier)
    ? 1
    : Number(config.multiplier);

  if (
    !Number.isFinite(multiplier) ||
    multiplier < 0
  ) {
    throw new Error('معامل الاحتساب غير صالح.');
  }

  if (!['إحصائية', 'مؤشر أداء'].includes(change.type)) {
    throw new Error('نوع المؤشر غير صالح.');
  }

  const unit = procurementText_(
    change.unit,
    'وحدة القياس',
    true
  );

  return {
    domainCode: 'D03',
    indicatorCode: code,
    order: order,

    name: procurementText_(change.name, 'اسم المؤشر', true),
    type: change.type,

    definition: procurementText_(
      change.definition, 'تعريف المؤشر', true
    ),

    purpose: procurementText_(
      change.purpose, 'الهدف', false
    ),

    requiredData: normalizedFields.map(function (field) {
      return field.label;
    }).join('، '),

    formula: procurementText_(
      change.formula, 'شرح المعادلة', true
    ),

    measurementBasis: procurementText_(
      change.measurementBasis, 'أساس القياس', true
    ),

    unit: unit,

    performanceDirection:
      change.performanceDirection === 'lower'
        ? 'lower'
        : 'higher',

    customFields: JSON.stringify(normalizedFields),

    calculationConfig: JSON.stringify({
      type: config.type,
      numerator: numerator,
      denominator:
        config.type === 'ratio'
          ? config.denominator
          : '',
      multiplier: multiplier
    }),

    fields: normalizedFields.map(function (field) {
      return [field.code, field.label];
    }),

    shapes: unit.trim() === '%'
      ? ['number', 'battery', 'pie', 'face']
      : ['number', 'table'],

    isCustom: true,
    enabled: true,
    displayUnits: 1,
    displayOrientation: 'horizontal',
    target: '',
    tolerancePercent: ''
  };
}


function saveProcurementSettings(payload) {
  if (
    !payload ||
    payload.domainCode !== 'D03' ||
    !Array.isArray(payload.indicators)
  ) {
    throw new Error('بيانات إعدادات المشتريات غير صالحة.');
  }

  return procurementWithLock_(function () {
    const book = procurementBook_();

    const current = procurementLoadSettings_(book);
    const registry = procurementRegistry_(book);

    const seen = new Set();
    const changes = [];

    payload.indicators.forEach(function (change, index) {
      if (!change || typeof change !== 'object') {
        throw new Error('بيانات أحد المؤشرات غير صالحة.');
      }

      let item = current.indicators.find(function (existing) {
        return existing.indicatorCode === change.indicatorCode;
      });

      if (item) {
        item = procurementCopy_(item);
      } else {
        if (change.indicatorCode) {
          throw new Error('كود مؤشر غير معروف.');
        }

        item = procurementCustomIndicator_(
          change,
          'D03_C' + Utilities.getUuid()
            .replace(/-/g, '')
            .slice(0, 12),
          current.indicators.length + index + 1
        );
      }

      if (seen.has(item.indicatorCode)) {
        throw new Error('المؤشر مكرر في بيانات الحفظ.');
      }

      seen.add(item.indicatorCode);

      if (typeof change.enabled !== 'boolean') {
        throw new Error('حالة تفعيل المؤشر غير صالحة.');
      }

      ['name','definition','purpose','measurementBasis'].forEach(function(key){if(typeof change[key]==='string'&&change[key].trim())item[key]=change[key].trim();});
      item.enabled = change.enabled;

      const units = Number(change.displayUnits);

      if (
        !Number.isInteger(units) ||
        units < 1 ||
        units > 4
      ) {
        throw new Error('المساحة تكون من وحدة إلى أربع وحدات.');
      }

      item.displayUnits = units;
dashboardLayoutSettings_(item, change);

      item.displayOrientation =
        change.displayOrientation === 'vertical'
          ? 'vertical'
          : 'horizontal';

      if (!dashboardShapeOptions_(item).includes(change.displayShape)) {
        throw new Error(
          'شكل العرض غير مناسب للمؤشر: ' + item.name
        );
      }

      item.displayShape = change.displayShape;

            const evaluated =
        !String(item.type).startsWith('إحصائية');

      if (item.isCustom) {
        item.performanceDirection =
          change.performanceDirection === 'lower'
            ? 'lower'
            : 'higher';
      }

      if (evaluated) {
        const target = procurementNumber_(
          change.target,
          'مستهدف ' + item.name,
          false
        );

        const tolerance = procurementNumber_(
          change.tolerancePercent,
          'هامش سماح ' + item.name,
          false
        );

        item.target = target === null ? '' : target;
        item.tolerancePercent =
          tolerance === null ? '' : tolerance;
      } else {
        item.target = '';
        item.tolerancePercent = '';
      }

      changes.push(
        procurementFinishIndicator_(item)
      );
    });

    procurementWriteIndicators_(registry, changes);

    SpreadsheetApp.flush();

    return Object.assign(
      { success: true },
      procurementLoadSettings_(book)
    );
  });
}


/* =========================================================
   6. الوصول إلى ورقة البيانات الشهرية
========================================================= */

function procurementDataSheet_(book, create) {
  let sheet = book.getSheetByName('ProcurementData');

  if (!sheet && !create) return null;

  if (!sheet) {
    sheet = book.insertSheet('ProcurementData');
  }

  if (!sheet.getLastRow()) {
    sheet.getRange(1, 1, 1, 4).setValues([[
      'period',
      'indicatorCode',
      'dataJSON',
      'updatedAt'
    ]]);
  }

  return sheet;
}


function procurementReadData_(book) {
  const sheet = procurementDataSheet_(book, false);
  const months = {};

  let updatedAt = '';

  const rows = sheet && sheet.getLastRow() > 1
    ? sheet.getRange(
        2, 1, sheet.getLastRow() - 1, 4
      ).getValues()
    : [];

  const timeZone = book.getSpreadsheetTimeZone();

  rows.forEach(function (row) {
    if (!row[0] && !row[1] && !row[2]) return;

    const period = procurementPeriod_(row[0], timeZone);
    const code = String(row[1] || '');

    if (
      !/^\d{4}-(0[1-9]|1[0-2])$/.test(period) ||
      !code
    ) {
      throw new Error(
        'يوجد سجل مشتريات بفترة أو كود غير صالح.'
      );
    }

    const data = procurementParseJSON_(
      row[2],
      {},
      function () {
        return 'بيانات بطاقة ' + cardLabel_('D03', code) + ' لشهر ' + period;
      }
    );

    if (
      !data ||
      typeof data !== 'object' ||
      Array.isArray(data)
    ) {
      throw new Error('بيانات شهرية غير صالحة: ' + code);
    }

    if (!months[period]) months[period] = {};

    months[period][code] = data;

    const timestamp = row[3] instanceof Date
      ? row[3].toISOString()
      : String(row[3] || '');

    if (timestamp > updatedAt) updatedAt = timestamp;
  });

  return {
    months: months,
    updatedAt: updatedAt,
    rows: rows
  };
}


function getProcurementData() {
  const state = procurementReadData_(
    procurementBook_()
  );

  return {
    months: state.months,
    updatedAt: state.updatedAt
  };
}


/* =========================================================
   7. التحقق من القوائم والتواريخ
========================================================= */

function procurementDate_(value, label) {
  if (procurementMissing_(value)) return '';

  if (
    typeof value !== 'string' ||
    !/^\d{4}-\d{2}-\d{2}$/.test(value)
  ) {
    throw new Error('تاريخ غير صالح في: ' + label);
  }

  const date = new Date(value + 'T12:00:00Z');

  if (
    !Number.isFinite(date.getTime()) ||
    date.toISOString().slice(0, 10) !== value
  ) {
    throw new Error('تاريخ غير صالح في: ' + label);
  }

  return value;
}


function procurementNormalizeList_(item, source, period) {
  const config = item.listConfig;
  const incoming = source[config.property];

  if (
    incoming !== undefined &&
    !Array.isArray(incoming)
  ) {
    throw new Error('قائمة غير صالحة في: ' + item.name);
  }

  const rows = incoming || [];

  if (config.maxRows && rows.length > config.maxRows) {
    throw new Error(
      'الحد الأقصى خمسة بنود في: ' + item.name
    );
  }

  const names = new Set();

  return rows.map(function (row) {
    if (
      !row ||
      typeof row !== 'object' ||
      Array.isArray(row)
    ) {
      throw new Error('بند غير صالح في: ' + item.name);
    }

    const output = {};

    config.fields.forEach(function (field) {
      const value = row[field.key];

      if (field.type === 'number') {
        const number = procurementNumber_(
          value,
          field.label,
          false
        );

        if (number === null && !field.optional) {
          throw new Error('أكمل حقل: ' + field.label);
        }

        if (
          number !== null &&
          field.max !== undefined &&
          number > field.max
        ) {
          throw new Error(
            field.label + ' لا يتجاوز ' + field.max + '.'
          );
        }

        output[field.key] = number;
      } else if (field.type === 'date') {
        output[field.key] = procurementDate_(
          value,
          field.label
        );
      } else {
        output[field.key] = procurementText_(
          value,
          field.label,

          !field.optional
        );
      }
    });

    const nameKey = output.name
      .normalize('NFC')
      .replace(/\s+/g, ' ')
      .toLowerCase();

    if (names.has(nameKey)) {
      throw new Error(
        'اسم مكرر في ' + item.name + ': ' + output.name
      );
    }

    names.add(nameKey);

    if (item.indicatorCode === 'PU09') {
      const hasEvaluation = output.evaluation !== null;
      const hasDate = Boolean(output.evaluationDate);

      if (hasEvaluation !== hasDate) {
        throw new Error(
          'أكمل نتيجة التقييم وتاريخه معاً للمورد: ' +
          output.name
        );
      }

      if (
        hasDate &&
        output.evaluationDate.slice(0, 7) > period
      ) {
        throw new Error(
          'تاريخ التقييم لا يكون بعد شهر القياس: ' +
          output.name
        );
      }
    }

    return output;
  });
}


/* =========================================================
   8. التحقق من القيم الشهرية
========================================================= */

function procurementStoredCard_(rows, period, code) {
  const matches = (rows || []).filter(function (row) {
    return administrativePeriod_(row[0]) === period &&
      String(row[1]) === code;
  });

  if (matches.length > 1) {
    throw new Error('يوجد سجل مكرر لبطاقة ' + cardLabel_('D03', code) + ' في الشهر.');
  }

  return matches.length
    ? procurementParseJSON_(matches[0][2], {}, 'بيانات ' + code)
    : {};
}

function procurementStoredPOValue_(rows, period) {
  const card = procurementStoredCard_(rows, period, 'PU04');
  const categories = Array.isArray(card.categories)
    ? card.categories
    : [];

  if (!categories.length) return null;

  const values = categories.map(function (row) {
    return row.poValue;
  });

  if (values.some(function (value) {
    return value === null ||
      value === '' ||
      value === undefined ||
      !Number.isFinite(Number(value));
  })) {
    return null;
  }

  return values.reduce(function (total, value) {
    return total + Number(value);
  }, 0);
}

function procurementNormalizeData_(source, settings, period) {
  const result = {};

  settings.forEach(function (item) {
    const code = item.indicatorCode;
    const input = source[code] || {};

    if (
      typeof input !== 'object' ||
      Array.isArray(input)
    ) {
      throw new Error('بيانات غير صالحة في: ' + item.name);
    }

    if (item.listConfig) {
      result[code] = {};

      result[code][item.listConfig.property] =
        procurementNormalizeList_(item, input, period);

      return;
    }

    const output = {};

    const integerFields = [
      'PU01', 'PU05', 'PU06',
      'PU07', 'PU10', 'PU11'
    ].includes(code);

    (item.fields || []).forEach(function (field) {
      output[field[0]] = procurementNumber_(
        input[field[0]],
        item.name + ' — ' + field[1],
        integerFields
      );
    });

    result[code] = output;
  });

  [
    ['PU05', 'withinSla', 'completed'],
    ['PU06', 'compliantOrders', 'eligibleOrders'],
    ['PU07', 'automated', 'completed'],
    ['PU10', 'onTime', 'dueOrders'],
    ['PU11', 'acceptedFirstTime', 'inspected'],
    ['PU12', 'paidAgainstDue', 'dueTotal']
  ].forEach(function (rule) {
    const item = result[rule[0]] || {};

    const numerator = item[rule[1]];
    const denominator = item[rule[2]];

    if (
      numerator !== null &&
      numerator !== undefined &&
      denominator !== null &&
      denominator !== undefined &&
      numerator > denominator
    ) {
      const definition = settings.find(function (row) {
        return row.indicatorCode === rule[0];
      });

      throw new Error(
        'القيمة الجزئية لا تتجاوز الإجمالي في: ' +
        (definition ? definition.name : rule[0])
      );
    }
  });

  return result;
}


/* =========================================================
   9. حفظ بيانات الشهر
========================================================= */

function saveProcurementData(payload) {
  if (
    !payload ||
    !payload.data ||
    typeof payload.data !== 'object' ||
    Array.isArray(payload.data)
  ) {
    throw new Error('بيانات المشتريات غير صالحة.');
  }

  procurementValidatePeriod_(payload.period);

  return procurementWithLock_(function () {
    const book = procurementBook_();

    const settings = procurementLoadSettings_(
      book
    ).indicators;

    const knownCodes = new Set(
      settings.map(function (item) {
        return item.indicatorCode;
      })
    );

    Object.keys(payload.data).forEach(function (code) {
      if (!knownCodes.has(code)) {
        throw new Error('كود مؤشر غير معروف: ' + code);
      }
    });

    const state = procurementReadData_(book);

    /*
     * نحافظ على بيانات المؤشرات غير المعروضة
     * إذا لم ترسلها الواجهة ضمن الطلب.
     */
    const source = Object.assign(
      {},
      state.months[payload.period] || {},
      payload.data
    );

    const normalized = procurementNormalizeData_(
      source,
      settings,
      payload.period
    );

    /*
     * الاحتفاظ بأي سجل قديم لم يعد ضمن قائمة العرض،
     * دون السماح بإرسال أكواد جديدة غير معروفة.
     */
    const data = Object.assign(
      {},
      state.months[payload.period] || {},
      normalized
    );

    const updatedAt = new Date().toISOString();
    const timeZone = book.getSpreadsheetTimeZone();

    const retained = state.rows.filter(function (row) {
      return procurementPeriod_(
        row[0],
        timeZone
      ) !== payload.period;
    });

    const newRows = Object.keys(data).map(function (code) {
      const json = JSON.stringify(data[code]);

      if (json.length > 45000) {
        throw new Error(
          'حجم بيانات المؤشر يتجاوز سعة التخزين: ' + code
        );
      }

      return [
        "'" + payload.period,
        code,
        json,
        updatedAt
      ];
    });

    const output = retained.concat(newRows);

    const sheet = procurementDataSheet_(book, true);

    procurementEnsureGrid_(
      sheet,
      Math.max(2, output.length + 1),
      4
    );

    if (output.length) {
      sheet.getRange(
        2, 1, output.length, 4
      ).setValues(output);
    }

    if (state.rows.length > output.length) {
      sheet.getRange(
        output.length + 2,
        1,
        state.rows.length - output.length,
        4
      ).clearContent();
    }

    SpreadsheetApp.flush();

    return {
      success: true,
      period: payload.period,
      data: data,
      updatedAt: updatedAt
    };
  });
}

/* =========================================================
   الشؤون المالية — D04
   إعدادات الآدمن وقراءة البيانات الشهرية

   Indicators:
   إعدادات المؤشرات مع بقية المجالات.

   FinanceData:
   period | indicatorCode | dataJSON | updatedAt

   لا توجد هنا دالة لحفظ بيانات الشهر.
========================================================= */

function financeSpecs_() {
  const definitions = [
    {
      indicatorCode: 'FI01',
      name: 'الإيرادات',
      type: 'إحصائية',
      definition: 'الإيرادات المحققة خلال الشهر.',
      purpose: 'متابعة حجم النشاط.',
      requiredData: 'إجمالي الإيرادات.',
      formula: 'قيمة مدخلة مباشرة.',
      unit: 'ريال',
      measurementBasis:
        'خلال الشهر، وفق الإيرادات المعترف بها محاسبياً.',
      performanceDirection: 'none',
      displayShape: 'number',
      shapes: ['number'],
      fields: [
        ['revenue', 'إجمالي الإيرادات']
      ]
    },

    {
      indicatorCode: 'FI02',
      name:
        'المصروفات الإدارية والعمومية والمصروفات التشغيلية',
      type: 'إحصائية',
      definition: 'المصروفات حسب تصنيفها الرئيسي.',
      purpose: 'متابعة حجم المصروفات الإدارية والتشغيلية.',
      requiredData:
        'المصروفات الإدارية والعمومية، المصروفات التشغيلية.',
      formula: 'عرض القيمتين مباشرة دون تداخل بينهما.',
      unit: 'ريال',
      measurementBasis: 'خلال الشهر.',
      performanceDirection: 'none',
      displayShape: 'numbers',
      shapes: ['numbers'],
      fields: [
        ['administrative', 'الإدارية والعمومية'],
        ['operating', 'التشغيلية']
      ]
    },

          {
        indicatorCode: 'FI03',
        name: 'المصروفات الفعلية مقابل الموازنة',
        type: 'مؤشر أداء',

        definition:
          'انحراف إجمالي المصروفات الفعلية عن الموازنة.',

        purpose:
          'متابعة الالتزام بموازنة المصروفات.',

        requiredData:
          'الموازنة الإجمالية فقط. الفعلي يُقرأ تلقائياً ' +
          'من مجموع المصروفات الإدارية والعمومية ' +
          'والمصروفات التشغيلية في FI02.',

        formula:
          '(إجمالي المصروفات الفعلية − الموازنة) ' +
          '÷ الموازنة × 100.',

        unit: '%',
        evaluationUnit: '%',

        measurementBasis:
          'خلال الشهر نفسه. الموازنة رقم إجمالي واحد، ' +
          'والفعلي من FI02 دون تكرار الإدخال.',

        performanceDirection: 'lower',
        toleranceMode: 'points',

        displayShape: 'number',
        shapes: ['number'],

        fields: [
          ['budget', 'الموازنة الإجمالية / ريال']
        ]
      },

    {
      indicatorCode: 'FI04',
      name:
        'نسبة المصروفات الإدارية والعمومية إلى الإيرادات',
      type: 'مؤشر أداء',
      definition:
        'حجم المصروفات الإدارية والعمومية مقارنة بالإيرادات.',
      purpose: 'متابعة عبء المصروفات الإدارية.',
      requiredData:
        'تُقرأ الإيرادات من FI01، ' +
        'والمصروفات الإدارية من FI02.',
      formula:
        'المصروفات الإدارية والعمومية ÷ الإيرادات × 100.',
      unit: '%',
      measurementBasis:
        'خلال الشهر نفسه، دون تكرار الإدخال.',
      performanceDirection: 'lower',
      displayShape: 'number',
      shapes: ['number'],
      fields: [],
      derived: true
    },

    {
      indicatorCode: 'FI05',
      name: 'تاريخ الإقفال المالي الشهري',
      type: 'مؤشر أداء',
      definition: 'تاريخ اكتمال الإقفال المالي للشهر.',
      purpose: 'متابعة سرعة اكتمال الإقفال.',
      requiredData:
        'تاريخ اكتمال الإقفال، أو تحديد أنه لم يكتمل.',
      formula:
        'عرض تاريخ الإقفال. للمقارنة والتقييم ' +
        'تُستخدم الأيام من نهاية شهر القياس ' +
        'إلى تاريخ الإقفال.',
      unit: 'يوم',
      measurementBasis:
        'إقفال شهر القياس، ولو اكتمل في الشهر التالي.',
      performanceDirection: 'lower',
      displayShape: 'date',
      shapes: ['date'],
      fields: [
        ['closed', 'هل اكتمل الإقفال؟'],
        ['closingDate', 'تاريخ الإقفال']
      ]
    },

    {
      indicatorCode: 'FI06',
      name: 'إنجاز تسويات الحسابات البنكية',
      type: 'مؤشر أداء',
      definition: 'نسبة الحسابات المكتملة تسويتها.',
      purpose: 'متابعة استكمال التسويات البنكية.',
      requiredData:
        'عدد الحسابات المطلوب تسويتها، وعدد المكتملة.',
      formula: 'المكتملة ÷ المطلوب تسويتها × 100.',
      unit: '%',
      measurementBasis:
        'عن شهر القياس، كل حساب يُحسب مرة واحدة.',
      performanceDirection: 'higher',
      displayShape: 'number',
      shapes: ['number', 'battery', 'pie'],
      fields: [
        ['required', 'الحسابات المطلوب تسويتها'],
        ['completed', 'الحسابات المكتملة']
      ]
    },

    {
      indicatorCode: 'FI07',
      name: 'أرصدة الحسابات البنكية',
      type: 'إحصائية',
      definition: 'رصيد كل حساب بنكي بنهاية الشهر.',
      purpose: 'إظهار توزيع الأرصدة والسيولة البنكية.',
      requiredData: 'اسم البنك أو الحساب، ورصيد كل حساب.',
      formula: 'عرض الأرصدة ومجموعها.',
      unit: 'ريال',
      measurementBasis:
        'بنهاية الشهر، تُحوّل أرصدة العملات الأخرى إلى الريال.',
      performanceDirection: 'none',
      displayShape: 'table',
      shapes: ['table', 'horizontal'],
      fields: [],

      listConfig: {
        property: 'accounts',
        fields: [
          {
            key: 'name',
            label: 'البنك أو الحساب',
            type: 'text'
          },
          {
            key: 'balance',
            label: 'الرصيد',
            type: 'number'
          }
        ]
      }
    },

    {
      indicatorCode: 'FI08',
      name: 'تحصيل مستحقات العملاء',
      type: 'مؤشر أداء',
      definition:
        'تحصيل مجموعة محددة من مستحقات العملاء.',
      purpose: 'متابعة نسبة التحصيل.',
      requiredData:
        'المستحقات المحددة للتحصيل، ' +
        'والمحصل منها خلال الشهر.',
      formula:
        'المحصل من المستحقات المحددة ÷ إجماليها × 100.',
      unit: 'ريال / %',
      evaluationUnit: '%',
      measurementBasis:
        'المتأخر أول الشهر والمستحق خلاله. ' +
        'تُستبعد الدفعات المقدمة عن مستحقات لاحقة.',
      performanceDirection: 'higher',
      displayShape: 'donut',
      shapes: ['donut'],
      fields: [
        ['due', 'المستحقات المحددة للتحصيل'],
        ['collected', 'المحصل من المستحقات نفسها']
      ]
    },

    {
      indicatorCode: 'FI09',
      name: 'أعمار الذمم المدينة',
      type: 'إحصائية',
      definition:
        'توزيع أرصدة العملاء حسب الاستحقاق ومدة التأخير.',
      purpose: 'متابعة حجم الذمم وتأخر السداد.',
      requiredData:
        'غير المستحق، 1–30، 31–60، 61–90، ' +
        'أكثر من 90 يوماً.',
      formula:
        'عرض قيمة كل فئة والإجمالي دون تكرار بين الفئات.',
      unit: 'ريال',
      measurementBasis:
        'بنهاية الشهر، التأخير من تاريخ الاستحقاق.',
      performanceDirection: 'none',
      displayShape: 'columns',
      shapes: ['columns', 'table'],
      fields: [
        ['notDue', 'غير مستحق'],
        ['days1to30', '1–30 يوماً'],
        ['days31to60', '31–60 يوماً'],
        ['days61to90', '61–90 يوماً'],
        ['over90', 'أكثر من 90 يوماً']
      ]
    },

    {
      indicatorCode: 'FI10',
      name: 'مدة تنفيذ طلبات الدفع',
      type: 'مؤشر أداء',
      definition:
        'متوسط مدة معالجة طلبات الدفع المكتملة.',
      purpose: 'متابعة سرعة تنفيذ الدفع.',
      requiredData:
        'مجموع أيام العمل المستغرقة، ' +
        'وعدد الطلبات المنفذة.',
      formula:
        'مجموع أيام العمل ÷ عدد الطلبات المنفذة.',
      unit: 'يوم عمل',
      measurementBasis:
        'الطلبات المنفذة خلال الشهر، ' +
        'من اكتمال المتطلبات حتى التنفيذ.',
      performanceDirection: 'lower',
      displayShape: 'number',
      shapes: ['number'],
      fields: [
        ['totalDays', 'مجموع أيام العمل'],
        ['requests', 'عدد الطلبات المنفذة']
      ]
    },

    {
      indicatorCode: 'FI11',
      name: 'القروض والتمويلات القائمة',
      type: 'إحصائية',
      definition: 'أرصدة التمويل',
      purpose:   'متابعة سداد القروض والالتزامات المتبقية.',
      requiredData:
  'اسم القرض، قيمة القرض، إجمالي المسدد منه حتى نهاية الشهر.',
      formula:
  'إجمالي الرصيد المتبقي = مجموع قيم القروض ناقص مجموع المسدد منها.',
      unit: 'ريال',
      measurementBasis:
  'قيمة القرض وإجمالي المسدد منه حتى نهاية شهر القياس.',


      performanceDirection: 'none',
      displayShape: 'table',
      shapes: ['table', 'columns'],
      fields: [],

      listConfig: {
        property: 'loans',
        fields: [
          {
            key: 'name',
            label: 'التمويل',
            type: 'text'
          },
          {
  key: 'loanAmount',
  label: 'قيمة القرض / ريال',
  type: 'number'
},
{
  key: 'paid',
  label: 'إجمالي المسدد من القرض / ريال',
  type: 'number'
}
        ]
      }
    },

    {
      indicatorCode: 'FI12',
      name:
        'نسبة رواتب الموظفين الإداريين — Overhead Ratio',
      type: 'مؤشر أداء',
      definition:
        'حصة رواتب الموظفين الإداريين من إجمالي الرواتب.',
      purpose: 'متابعة توزيع تكلفة الرواتب.',
      requiredData:
        'إجمالي رواتب الإداريين، ' +
        'وإجمالي رواتب جميع الموظفين.',
      formula:
        'رواتب الإداريين ÷ ' +
        'إجمالي رواتب جميع الموظفين × 100.',
      unit: '%',
      measurementBasis:
        'خلال الشهر نفسه وبمكونات راتب موحدة. ' +
        'الإداريون جزء من الإجمالي.',
      performanceDirection: 'lower',
      displayShape: 'number',
      shapes: ['number'],
      fields: [
        [
          'administrativePayroll',
          'رواتب الموظفين الإداريين'
        ],
        [
          'totalPayroll',
          'رواتب جميع الموظفين'
        ]
      ]
    }
  ];

  return definitions.map(function (item, index) {
    return Object.assign({
      domainCode: 'D04',
      enabled: true,
      displayUnits: 1,
      displayOrientation: 'horizontal',
      target: '',
      tolerancePercent: '',
      isCustom: false,
      order: index + 1
    }, item);
  });
}


/*
 * مؤشرات «الاستدامة المالية» الخاصة بالجمعيات (TN10). لا تدخل في financeSpecs_،
 * فلا تصل إلى القطاع الخاص؛ تضيفها طبقة الجمعيات (web/app/api.js) إلى financeSpecs_ عند منشأة جمعية.
 */
function financeNonprofitSpecs_() {
  /*
   * override: true يعني تعديلاً على مؤشر قائم بالرمز نفسه (تُدمج خصائصه فوق تعريف القطاع الخاص للجمعية وحدها)،
   * والباقي مؤشرات خاصة بالجمعيات (TN10، الدفعة الثانية).
   */
  const overrides = [
    {
      indicatorCode: 'FI01',
      override: true,
      name: 'الإيرادات حسب المصدر',
      definition: 'الإيرادات المحققة خلال الشهر موزعة على مصادرها.',
      purpose: 'متابعة مصادر الإيرادات؛ المصدر أهم من الرقم الإجمالي في الجمعيات.',
      requiredData: 'الإيرادات من كل مصدر. المصادر المقترحة: أفراد، شركات، دعم حكومي، أوقاف واستثمار، رسوم خدمات؛ ويحذف المدير ما لا يلزم ويضيف غيرها.',
      formula: 'الإجمالي = مجموع المصادر.',
      displayShape: 'numbers',
      shapes: ['numbers', 'columns', 'donut'],
      // قائمة مصادر يعدّلها المدير (TN25): المقترحة تظهر إن لم تكن بيانات، ويحذف ويضيف.
      fields: [],
      monthlyList: true,
      listConfig: {
        property: 'items',
        maxRows: 20,
        addLabel: 'مصدر',
        suggestions: [
          { name: 'تبرعات الأفراد' }, { name: 'تبرعات الشركات' }, { name: 'الدعم الحكومي' },
          { name: 'عوائد الأوقاف والاستثمار' }, { name: 'رسوم الخدمات' }
        ],
        fields: [
          { key: 'name', label: 'المصدر', type: 'text' },
          { key: 'amount', label: 'الإيرادات / ريال', type: 'number' }
        ]
      }
    },

    {
      indicatorCode: 'FI02',
      override: true,
      name: 'المصروفات حسب تصنيف القطاع',
      definition: 'المصروفات موزعة على تصنيف القطاع غير الربحي.',
      purpose: 'متابعة المصروفات بالتصنيف الذي يطلبه المانحون ومعيار السلامة المالية.',
      requiredData: 'المصروفات لكل فئة. الفئات المقترحة: البرامج والأنشطة، الإدارية والعمومية، جمع الأموال؛ ويحذف المدير ما لا يلزم ويضيف غيرها.',
      formula: 'الإجمالي = مجموع الفئات.',
      displayShape: 'numbers',
      shapes: ['numbers'],
      fields: [],
      monthlyList: true,
      listConfig: {
        property: 'items',
        maxRows: 30,
        addLabel: 'فئة',
        // TN26: الفئات الثلاث مقترحة وتُحذف، وأسماؤها لا تُعدَّل لأن FI04 وFI24 وBD22 تُحسب منها.
        coreRows: ['البرامج والأنشطة', 'الإدارية والعمومية', 'جمع الأموال'],
        suggestions: [{ name: 'البرامج والأنشطة' }, { name: 'الإدارية والعمومية' }, { name: 'جمع الأموال' }],
        fields: [
          { key: 'name', label: 'الفئة', type: 'text' },
          { key: 'amount', label: 'المبلغ / ريال', type: 'number' }
        ]
      }
    },

    {
      indicatorCode: 'FI03',
      override: true,
      requiredData: 'الموازنة الإجمالية فقط. الفعلي يُقرأ تلقائياً من مجموع فئات المصروفات في FI02.',
      actualFromList: true
    },

    {
      indicatorCode: 'FI04',
      override: true,
      name: 'نسبة المصروفات الإدارية والعمومية إلى إجمالي المصروفات',
      definition: 'حصة المصروفات الإدارية والعمومية من إجمالي المصروفات.',
      purpose: 'متابعة عبء المصروفات الإدارية؛ في الجمعيات تُقاس إلى المصروفات لا إلى الإيرادات.',
      requiredData: 'تُقرأ من فئات المصروفات في FI02.',
      formula: 'الإدارية والعمومية ÷ إجمالي المصروفات × 100.',
      expenseBase: true
    }
  ];

  const definitions = [
    {
      indicatorCode: 'FI21',
      name: 'أشهر التشغيل المغطاة بالسيولة',
      type: 'مؤشر أداء',
      definition: 'عدد أشهر التشغيل التي تغطيها السيولة المتاحة للجمعية.',
      purpose: 'متابعة قدرة الجمعية على الاستمرار في التشغيل بالسيولة المتاحة.',
      requiredData: 'عدد أشهر التشغيل المغطاة، يدخله مدير المجال.',
      formula: 'قيمة مدخلة مباشرة.',
      unit: 'شهر',
      measurementBasis: 'بنهاية شهر القياس.',
      performanceDirection: 'higher',
      displayShape: 'number',
      shapes: ['number'],
      calculationConfig: { type: 'direct', numerator: 'months' },
      fields: [
        ['months', 'عدد أشهر التشغيل المغطاة بالسيولة']
      ],
      order: 13
    },

    {
      indicatorCode: 'FI22',
      name: 'الاحتياطي النظامي',
      type: 'مؤشر أداء',
      definition: 'نسبة الاحتياطي المحقق فعلياً من الاحتياطي المطلوب نظاماً.',
      purpose: 'متابعة تكوين الاحتياطي النظامي للجمعية.',
      requiredData: 'الاحتياطي المطلوب نظاماً، والاحتياطي المحقق.',
      formula: 'الاحتياطي المحقق ÷ الاحتياطي المطلوب نظاماً × 100، ويُعرض المبلغ المحقق.',
      unit: '%',
      measurementBasis: 'الرصيد بنهاية شهر القياس.',
      performanceDirection: 'higher',
      displayShape: 'number',
      shapes: ['number', 'battery', 'pie'],
      // TN27: مؤشر أداء بنسبة ومستهدف، والحقلان إلزاميان.
      calculationConfig: { type: 'ratio', numerator: 'achieved', denominator: 'required', multiplier: 100 },
      requiredFields: ['required', 'achieved'],
      fields: [
        ['required', 'الاحتياطي المطلوب نظاماً / ريال'],
        ['achieved', 'الاحتياطي المحقق / ريال']
      ],
      order: 14
    },

    {
      indicatorCode: 'FI23',
      name: 'التبرعات العينية',
      type: 'إحصائية',
      definition: 'التبرعات العينية المستلمة خلال الشهر بأصنافها وأعدادها وقيمها.',
      purpose: 'إظهار حجم التبرعات العينية وقيمتها.',
      requiredData: 'الصنف، والعدد، والقيمة لكل صنف.',
      formula: 'قائمة مدخلة؛ الإجمالي مجموع القيم.',
      unit: 'ريال',
      measurementBasis: 'ما استُلم خلال شهر القياس.',
      performanceDirection: 'none',
      displayShape: 'table',
      shapes: ['table'],
      fields: [],
      monthlyList: true,
      listConfig: {
        property: 'items',
        maxRows: 100,
        addLabel: 'صنف',
        fields: [
          { key: 'name', label: 'الصنف', type: 'text' },
          { key: 'quantity', label: 'العدد', type: 'number' },
          { key: 'value', label: 'القيمة / ريال', type: 'number' }
        ]
      },
      order: 15
    },

    {
      indicatorCode: 'FI24',
      name: 'نسبة الصرف على البرامج',
      type: 'مؤشر أداء',
      definition: 'حصة مصروفات البرامج والأنشطة من إجمالي المصروفات.',
      purpose: 'أول ما ينظر إليه المانحون.',
      requiredData: 'تُقرأ من فئات المصروفات في FI02.',
      formula: 'البرامج والأنشطة ÷ إجمالي المصروفات × 100.',
      unit: '%',
      measurementBasis: 'خلال الشهر نفسه، دون تكرار الإدخال.',
      performanceDirection: 'higher',
      displayShape: 'number',
      shapes: ['number'],
      fields: [],
      derived: true,
      order: 3.5
    }
  ];

  return overrides.concat(definitions.map(function (item) {
    return Object.assign({
      domainCode: 'D04',
      enabled: true,
      displayUnits: 1,
      displayOrientation: 'horizontal',
      target: '',
      tolerancePercent: '',
      isCustom: false
    }, item);
  }));
}

/* =========================================================
   أدوات مساعدة خاصة بالمالية
========================================================= */

function financeCopy_(value) {
  return JSON.parse(JSON.stringify(value));
}


function financeWithLock_(callback) {
  const lock = tenantLock_('data-D04');

  if (!lock.tryLock(20000)) {
    throw new Error(
      'توجد عملية حفظ أخرى. حاول مجدداً بعد لحظات.'
    );
  }

  try {
    return callback();
  } finally {
    lock.releaseLock();
  }
}


function financeBook_() {
  return SpreadsheetApp.openById(
    APP_CONFIG.SPREADSHEET_ID
  );
}


function financeMissing_(value) {
  return (
    value === '' ||
    value === null ||
    value === undefined
  );
}


function financeText_(value, label, required, maximum) {
  if (typeof value !== 'string') {
    if (required) {
      throw new Error('أكمل حقل: ' + label);
    }

    return '';
  }

  const text = value.trim();

  if (required && !text) {
    throw new Error('أكمل حقل: ' + label);
  }

  if (text.length > maximum) {
    throw new Error(
      'النص طويل في حقل: ' + label
    );
  }

  return text;
}


function financeNumber_(value, label, allowNegative) {
  if (
    financeMissing_(value) ||
    (
      typeof value === 'string' &&
      !value.trim()
    )
  ) {
    return '';
  }

  if (
    typeof value !== 'number' &&
    typeof value !== 'string'
  ) {
    throw new Error('قيمة غير صالحة: ' + label);
  }

  const result = Number(value);

  if (
    !Number.isFinite(result) ||
    (!allowNegative && result < 0)
  ) {
    throw new Error('قيمة غير صالحة: ' + label);
  }

  return result;
}


function financeParse_(value, fallback, label) {
  if (financeMissing_(value)) {
    return financeCopy_(fallback);
  }

  if (typeof value === 'object') {
    return financeCopy_(value);
  }

  try {
    return JSON.parse(value);
  } catch (error) {
    throw new Error(
      'تعذر قراءة: ' + (typeof label === 'function' ? label() : label)
    );
  }
}


function financeEnsureGrid_(sheet, rows, columns) {
  if (sheet.getMaxRows() < rows) {
    sheet.insertRowsAfter(
      sheet.getMaxRows(),
      rows - sheet.getMaxRows()
    );
  }

  if (sheet.getMaxColumns() < columns) {
    sheet.insertColumnsAfter(
      sheet.getMaxColumns(),
      columns - sheet.getMaxColumns()
    );
  }
}


/* =========================================================
   سجل المؤشرات

   يضيف الأعمدة الناقصة فقط.
   لا يغيّر صفوف الموارد أو الإدارية أو المشتريات.
========================================================= */

function financeRegistry_(book) {
  let sheet = book.getSheetByName('Indicators');

  if (!sheet) {
    sheet = book.insertSheet('Indicators');
  }

  const required = [
    'domainCode',
    'indicatorCode',
    'name',
    'type',
    'definition',
    'purpose',
    'requiredData',
    'formula',
    'unit',
    'measurementBasis',
    'performanceDirection',
    'displayShape',
    'displayUnits',
    'displayWidth','displayHeight','displayOrientation',
    'enabled',
    'target',
    'tolerancePercent',
    'customFields',
    'calculationConfig',
    'isCustom',
    'order'
  ];

  const headers = sheet.getLastRow()
    ? sheet.getRange(
        1,
        1,
        1,
        Math.max(1, sheet.getLastColumn())
      ).getValues()[0]
    : [];

  let changed = false;

  required.forEach(function (key) {
    if (!headers.includes(key)) {
      headers.push(key);
      changed = true;
    }
  });

  financeEnsureGrid_(
    sheet,
    Math.max(2, sheet.getLastRow()),
    headers.length
  );

  if (changed || !sheet.getLastRow()) {
    sheet.getRange(
      1, 1, 1, headers.length
    ).setValues([headers]);
  }

  const values = sheet.getLastRow() > 1
    ? sheet.getRange(
        2,
        1,
        sheet.getLastRow() - 1,
        headers.length
      ).getValues()
    : [];

  return {
    sheet: sheet,
    headers: headers,

    rows: values.map(function (row, index) {
      const item = {};

      headers.forEach(function (key, column) {
        item[key] = row[column] === undefined
          ? ''
          : row[column];
      });

      return {
        rowNumber: index + 2,
        item: item
      };
    })
  };
}


function financeWriteIndicators_(registry, items) {
  const additions = [];

  items.forEach(function (item) {
    const existing = registry.rows.find(function (row) {
      return (
        row.item.domainCode === 'D04' &&
        row.item.indicatorCode === item.indicatorCode
      );
    });

    /*
     * نحتفظ بأي أعمدة إضافية في الصف نفسه.
     */
    const merged = Object.assign(
      {},
      existing ? existing.item : {},
      item
    );

    const values = registry.headers.map(function (key) {
      let value = merged[key];

      if (value === undefined || value === null) {
        return '';
      }

      if (typeof value === 'object') {
        value = JSON.stringify(value);
      }

      return typeof value === 'string'
        ? sheetText_(value)
        : value;
    });

    if (existing) {
      registry.sheet.getRange(
        existing.rowNumber,
        1,
        1,
        registry.headers.length
      ).setValues([values]);

    } else {
      additions.push(values);
    }
  });

  if (additions.length) {
    const start = registry.sheet.getLastRow() + 1;

    financeEnsureGrid_(
      registry.sheet,
      start + additions.length - 1,
      registry.headers.length
    );

    registry.sheet.getRange(
      start,
      1,
      additions.length,
      registry.headers.length
    ).setValues(additions);
  }
}


/* =========================================================
   تجهيز المؤشر للواجهة
========================================================= */

function financeFinishIndicator_(source) {
  const item = financeCopy_(source);

  item.domainCode = 'D04';

  item.enabled =
    item.enabled === true ||
    String(item.enabled).toLowerCase() === 'true';

  item.isCustom =
    item.isCustom === true ||
    String(item.isCustom).toLowerCase() === 'true';

  item.displayUnits = Math.max(
    1,
    Math.min(
      4,
      Math.trunc(Number(item.displayUnits) || 1)
    )
  );

  item.displayOrientation =
    item.displayOrientation === 'vertical'
      ? 'vertical'
      : 'horizontal';

  if (item.isCustom) {
    const fields = financeParse_(
      item.customFields,
      [],
      'حقول المؤشر ' + item.name
    );

    if (!Array.isArray(fields)) {
      throw new Error(
        'حقول المؤشر غير صالحة: ' + item.name
      );
    }

    item.fields = fields.map(function (field) {
      return [field.code, field.label];
    });

    item.shapes = String(item.unit).trim() === '%'
      ? ['number', 'battery', 'pie']
      : ['number', 'table'];
  }

  if (!Array.isArray(item.shapes) || !item.shapes.length) {
    item.shapes = ['number'];
  }

  if (!dashboardShapeOptions_(item).includes(item.displayShape)) {
    item.displayShape = item.shapes[0];
  }

  const statistic =
    String(item.type).startsWith('إحصائية');

  if (statistic) {
    item.performanceDirection = 'none';
    item.target = '';
    item.tolerancePercent = '';
    item.colorRules = null;

  } else {
    item.performanceDirection =
      item.performanceDirection === 'lower'
        ? 'lower'
        : 'higher';

    const target = financeNumber_(
      item.target,
      'المستهدف',
      item.indicatorCode === 'FI03'
    );

    const tolerance = financeNumber_(
      item.tolerancePercent,
      'هامش السماح',
      false
    );

    item.target = target;
    item.tolerancePercent = tolerance;

    if (target === '' || tolerance === '') {
      item.colorRules = null;

    } else {
      const allowance =
        item.toleranceMode === 'points'
          ? tolerance
          : Math.abs(target) * tolerance / 100;

      item.colorRules = {
        direction: item.performanceDirection,
        target: target,

        yellowLimit:
          target +
          (
            item.performanceDirection === 'lower'
              ? allowance
              : -allowance
          )
      };
    }
  }

    return financeInputSchema_(item);
}


/* =========================================================
   قراءة إعدادات المالية وإضافة المؤشرات الناقصة
========================================================= */

function financeLoadSettings_(book) {
  const registry = financeRegistry_(book);
  const standards = financeSpecs_();

  const missing = standards.filter(function (spec) {
    return !registry.rows.some(function (row) {
      return (
        row.item.domainCode === 'D04' &&
        row.item.indicatorCode === spec.indicatorCode
      );
    });
  });

  if (missing.length) {
    financeWriteIndicators_(registry, missing);
  }

  const result = standards.map(function (spec) {
    const saved = registry.rows.find(function (row) {
      return (
        row.item.domainCode === 'D04' &&
        row.item.indicatorCode === spec.indicatorCode
      );
    });

    const item = financeCopy_(spec);

    if (saved) {
      /*
       * الحقول التي يضبطها الآدمن.
       * بنية البيانات والمعادلات المعتمدة تأتي من التعريف.
       */
      [
        'name',
        'definition',
        'purpose',
        'measurementBasis',
        'enabled',
        'target',
        'tolerancePercent',
        'displayUnits',
        'displayWidth','displayHeight','displayOrientation',
        'displayShape',
        'order'
      ].forEach(function (key) {
        if (saved.item[key] !== undefined) {
          item[key] = saved.item[key];
        }
      });
    }

        if (item.indicatorCode === 'FI03') {
      item.measurementBasis = spec.measurementBasis;
    }

    return financeFinishIndicator_(item);
  });

  registry.rows.forEach(function (row) {
    const item = row.item;

    const custom =
      item.isCustom === true ||
      String(item.isCustom).toLowerCase() === 'true';

    if (
      item.domainCode !== 'D04' ||
      !custom ||
      result.some(function (existing) {
        return existing.indicatorCode === item.indicatorCode;
      })
    ) {
      return;
    }

    result.push(
      financeFinishIndicator_(item)
    );
  });

  result.sort(function (first, second) {
    return (
      (Number(first.order) || 999) -
      (Number(second.order) || 999)
    );
  });

  return {
    domainCode: 'D04',
    indicators: result
  };
}


function getFinanceSettings() {
  return financeWithLock_(function () {
    return financeLoadSettings_(
      financeBook_()
    );
  });
}


/* =========================================================
   إنشاء مؤشر مخصص

   طريقتان فقط:
   direct: قيمة مدخلة مباشرة.
   ratio: قسمة حقل على حقل.
========================================================= */

function financeCustomIndicator_(change, order) {
  const fields = financeParse_(
    change.customFields,
    [],
    'حقول المؤشر الجديد'
  );

  if (
    !Array.isArray(fields) ||
    !fields.length ||
    fields.length > 30
  ) {
    throw new Error(
      'أدخل من حقل واحد إلى 30 حقلاً للمؤشر.'
    );
  }

  const seen = new Set();

  const normalizedFields = fields.map(function (field) {
    if (
      !field ||
      typeof field !== 'object' ||
      Array.isArray(field)
    ) {
      throw new Error('تعريف أحد الحقول غير صالح.');
    }

    const code = financeText_(
      field.code,
      'كود الحقل',
      true,
      60
    );

    if (
      !/^[A-Za-z][A-Za-z0-9_]*$/.test(code) ||
      seen.has(code)
    ) {
      throw new Error(
        'أكواد الحقول يجب أن تكون صالحة وغير مكررة.'
      );
    }

    seen.add(code);

    return {
      code: code,

      label: financeText_(
        field.label,
        'اسم الحقل',
        true,
        180
      )
    };
  });

  const config = financeParse_(
    change.calculationConfig,
    {},
    'طريقة الاحتساب'
  );

  if (
    !config ||
    typeof config !== 'object' ||
    Array.isArray(config) ||
    !['direct', 'ratio'].includes(config.type)
  ) {
    throw new Error('طريقة الاحتساب غير صالحة.');
  }

  let calculation;

  if (config.type === 'direct') {
    if (normalizedFields.length !== 1) {
      throw new Error(
        'القيمة المباشرة تحتاج حقل إدخال واحداً.'
      );
    }

    calculation = {
      type: 'direct',
      numerator: normalizedFields[0].code,
      denominator: '',
      multiplier: 1
    };

  } else {
    if (
      !seen.has(config.numerator) ||
      !seen.has(config.denominator) ||
      config.numerator === config.denominator
    ) {
      throw new Error(
        'اختر حقلين مختلفين للبسط والمقام.'
      );
    }

    if (![1, 100].includes(Number(config.multiplier))) {
      throw new Error('معامل الاحتساب غير صالح.');
    }

    calculation = {
      type: 'ratio',
      numerator: config.numerator,
      denominator: config.denominator,
      multiplier: Number(config.multiplier)
    };
  }

  if (!['مؤشر أداء', 'إحصائية'].includes(change.type)) {
    throw new Error('نوع المؤشر غير صالح.');
  }

  const unit = financeText_(
    change.unit,
    'وحدة القياس',
    true,
    40
  );

  return {
    domainCode: 'D04',

    indicatorCode:
      'D04_C' +
      Utilities.getUuid()
        .replace(/-/g, '')
        .slice(0, 12),

    name: financeText_(
      change.name,
      'اسم المؤشر',
      true,
      180
    ),

    type: change.type,

    definition: financeText_(
      change.definition,
      'التعريف',
      true,
      4000
    ),

    purpose: financeText_(
      change.purpose,
      'الهدف',
      true,
      4000
    ),

    measurementBasis: financeText_(
      change.measurementBasis,
      'أساس القياس',
      true,
      4000
    ),

    formula: financeText_(
      change.formula,
      'شرح الاحتساب',
      true,
      4000
    ),

    requiredData: normalizedFields.map(function (field) {
      return field.label;
    }).join('، '),

    unit: unit,

    customFields: JSON.stringify(normalizedFields),
    calculationConfig: JSON.stringify(calculation),

    fields: normalizedFields.map(function (field) {
      return [field.code, field.label];
    }),

    shapes: unit === '%'
      ? ['number', 'battery', 'pie']
      : ['number', 'table'],

    performanceDirection:
      change.type === 'إحصائية'
        ? 'none'
        : change.performanceDirection === 'lower'
          ? 'lower'
          : 'higher',

    enabled: true,
    isCustom: true,
    order: order,
    displayUnits: 1,
    displayOrientation: 'horizontal',
    displayShape: 'number',
    target: '',
    tolerancePercent: ''
  };
}


/* =========================================================
   حفظ إعدادات المالية فقط

   لا يستقبل ولا يحفظ بيانات الشهر.
   تعطيل المؤشر لا يحذف سجلاته الشهرية.
========================================================= */

function saveFinanceSettings(payload) {
  if (
    !payload ||
    payload.domainCode !== 'D04' ||
    !Array.isArray(payload.indicators)
  ) {
    throw new Error('بيانات إعدادات المالية غير صالحة.');
  }

  if (payload.indicators.length > 200) {
    throw new Error('عدد المؤشرات يتجاوز الحد المسموح.');
  }

  return financeWithLock_(function () {
    const book = financeBook_();

    const current = financeLoadSettings_(
      book
    ).indicators;

    const registry = financeRegistry_(book);

    const codes = new Set();
    const changes = [];

    let nextOrder = current.reduce(function (maximum, item) {
      return Math.max(
        maximum,
        Number(item.order) || 0
      );
    }, 0);

    payload.indicators.forEach(function (change) {
      if (
        !change ||
        typeof change !== 'object' ||
        Array.isArray(change)
      ) {
        throw new Error('بيانات أحد المؤشرات غير صالحة.');
      }

      let item = current.find(function (existing) {
        return (
          existing.indicatorCode === change.indicatorCode
        );
      });

      if (item) {
        item = financeCopy_(item);

        /*
         * تعديل إعدادات المؤشر، مع الاحتفاظ
         * ببنيته الحسابية ومصدر بياناته.
         */
        [
          ['name', 'اسم المؤشر', 180],
          ['definition', 'التعريف', 4000],
          ['purpose', 'الهدف', 4000],
          ['measurementBasis', 'أساس القياس', 4000]
        ].forEach(function (field) {
          item[field[0]] = financeText_(
            change[field[0]],
            field[1],
            true,
            field[2]
          );
        });

      } else {
        if (change.indicatorCode) {
          throw new Error(
            'كود مؤشر مالي غير معروف: ' +
            change.indicatorCode
          );
        }

        nextOrder++;

        item = financeCustomIndicator_(
          change,
          nextOrder
        );
      }

      if (codes.has(item.indicatorCode)) {
        throw new Error(
          'المؤشر مكرر في طلب الحفظ.'
        );
      }

      codes.add(item.indicatorCode);

      if (typeof change.enabled !== 'boolean') {
        throw new Error(
          'حالة تفعيل المؤشر غير صالحة: ' + item.name
        );
      }

      item.enabled = change.enabled;

      const units = Number(change.displayUnits);

      if (
        !Number.isInteger(units) ||
        units < 1 ||
        units > 4
      ) {
        throw new Error(
          'المساحة تكون من وحدة إلى أربع وحدات.'
        );
      }

      item.displayUnits = units;
dashboardLayoutSettings_(item, change);

      if (
        ![
          'horizontal',
          'vertical'
        ].includes(change.displayOrientation)
      ) {
        throw new Error(
          'اتجاه المساحة غير صالح: ' + item.name
        );
      }

      item.displayOrientation = units === 1
        ? 'horizontal'
        : change.displayOrientation;

      if (!dashboardShapeOptions_(item).includes(change.displayShape)) {
        throw new Error(
          'شكل العرض غير مناسب للمؤشر: ' + item.name
        );
      }

      item.displayShape = change.displayShape;

      if (!String(item.type).startsWith('إحصائية')) {
        item.target = financeNumber_(
          change.target,
          'مستهدف ' + item.name,
          item.indicatorCode === 'FI03'
        );

        item.tolerancePercent = financeNumber_(
          change.tolerancePercent,
          'هامش سماح ' + item.name,
          false
        );

        if (
          item.indicatorCode === 'FI05' &&
          item.target !== '' &&
          !Number.isInteger(item.target)
        ) {
          throw new Error(
            'مستهدف الإقفال عدد صحيح من الأيام.'
          );
        }

      } else {
        item.target = '';
        item.tolerancePercent = '';
      }

      changes.push(
        financeFinishIndicator_(item)
      );
    });

    /*
     * الصفوف غير الموجودة في الطلب تبقى محفوظة.
     * الإزالة من العرض تكون enabled=false.
     */
    financeWriteIndicators_(registry, changes);

    SpreadsheetApp.flush();

    return Object.assign(
      { success: true },
      financeLoadSettings_(book)
    );
  });
}


/* =========================================================
   ورقة البيانات الشهرية

   تنشأ فارغة تلقائياً عند أول تحميل للبيانات.
   هذه المرحلة لا تتضمن إدخال البيانات.
========================================================= */

function financeDataSheet_(book) {
  let sheet = book.getSheetByName('FinanceData');

  if (!sheet) {
    sheet = book.insertSheet('FinanceData');
  }

  const expected = [
    'period',
    'indicatorCode',
    'dataJSON',
    'updatedAt'
  ];

  financeEnsureGrid_(sheet, 2, 4);

  if (!sheet.getLastRow()) {
    sheet.getRange(1, 1, 1, 4).setValues([expected]);

  } else {
    const headers = sheet.getRange(
      1, 1, 1, 4
    ).getValues()[0];

    expected.forEach(function (header, index) {
      if (headers[index] !== header) {
        throw new Error(
          'عنوان عمود غير مطابق في FinanceData: ' +
          header
        );
      }
    });
  }

  return sheet;
}


function financePeriod_(value, timeZone) {
  if (value instanceof Date) {
    return Utilities.formatDate(
      value,
      timeZone || 'Asia/Riyadh',
      'yyyy-MM'
    );
  }

  const text = String(value || '')
    .replace(/^'/, '')
    .trim();

  return /^\d{4}-(0[1-9]|1[0-2])$/.test(text)
    ? text
    : '';
}


function getFinanceData() {
  return financeWithLock_(function () {
    const book = financeBook_();
    const sheet = financeDataSheet_(book);

    const months = {};
    let updatedAt = '';

    if (sheet.getLastRow() < 2) {
      return {
        months: months,
        updatedAt: updatedAt
      };
    }

    const values = sheet.getRange(
      2,
      1,
      sheet.getLastRow() - 1,
      4
    ).getValues();

    const timeZone = book.getSpreadsheetTimeZone();

    values.forEach(function (row, index) {
      if (
        row.every(function (value) {
          return financeMissing_(value);
        })
      ) {
        return;
      }

      const period = financePeriod_(
        row[0],
        timeZone
      );

      const code = String(row[1] || '').trim();

      if (
        !period ||
        !/^(FI\d{2}|D04_C[A-Za-z0-9]+)$/.test(code)
      ) {
        throw new Error(
          'شهر أو كود مؤشر غير صالح في FinanceData، الصف ' +
          (index + 2) +
          '.'
        );
      }

      const data = financeParse_(
        row[2],
        {},
        function () {
          return 'بيانات بطاقة ' + cardLabel_('D04', code) + ' لشهر ' + period;
        }
      );

      if (
        !data ||
        typeof data !== 'object' ||
        Array.isArray(data)
      ) {
        throw new Error(
          'بيانات غير صالحة للمؤشر: ' + code
        );
      }

      if (!months[period]) {
        months[period] = {};
      }

      if (
        Object.prototype.hasOwnProperty.call(
          months[period],
          code
        )
      ) {
        throw new Error(
          'سجل مكرر للمؤشر ' +
          code +
          ' في شهر ' +
          period +
          '.'
        );
      }

      months[period][code] = data;

      if (!financeMissing_(row[3])) {
        const date = row[3] instanceof Date
          ? row[3]
          : new Date(String(row[3]));

        if (!Number.isFinite(date.getTime())) {
          throw new Error(
            'تاريخ تحديث غير صالح في FinanceData، الصف ' +
            (index + 2) +
            '.'
          );
        }

        const stamp = date.toISOString();

        if (!updatedAt || stamp > updatedAt) {
          updatedAt = stamp;
        }
      }
    });

    return {
      months: months,
      updatedAt: updatedAt
    };
  });
}


/* =========================================================
   حفظ بيانات بطاقة مالية واحدة

   - الشهر الحالي أو السابق فقط.
   - يحفظ البطاقة المختارة وحدها.
   - لا يغيّر إعدادات المؤشرات.
   - يمنع الكتابة فوق تعديل أحدث للبطاقة نفسها.
========================================================= */

/** الأشهر المسموح فيها الإدخال والتعديل في كل المجالات: الحالي والسابق بتوقيت الرياض. */
function financeEntryPeriods_() {
  const current = Utilities.formatDate(
    new Date(),
    'Asia/Riyadh',
    'yyyy-MM'
  );

  return [0, -1].map(function (amount) {
    const date = new Date(current + '-01T12:00:00Z');
    date.setUTCMonth(date.getUTCMonth() + amount);

    return date.toISOString().slice(0, 7);
  });
}


function financeEntryNumber_(
  value,
  label,
  integer,
  allowNegative
) {
  if (
    financeMissing_(value) ||
    (
      typeof value === 'string' &&
      !value.trim()
    )
  ) {
    return null;
  }

  if (
    typeof value !== 'number' &&
    typeof value !== 'string'
  ) {
    throw new Error(
      'قيمة غير صالحة في: ' + label
    );
  }

  const result = Number(value);

  if (
    !Number.isFinite(result) ||
    (!allowNegative && result < 0) ||
    (integer && !Number.isInteger(result))
  ) {
    throw new Error(
      'أدخل ' +
      (integer ? 'عدداً صحيحاً' : 'رقماً صحيحاً') +
      ' في: ' + label
    );
  }

  return result;
}


function financeEntryDate_(value, label) {
  if (financeMissing_(value)) return '';

  if (
    typeof value !== 'string' ||
    !/^\d{4}-\d{2}-\d{2}$/.test(value)
  ) {
    throw new Error(
      'تاريخ غير صالح في: ' + label
    );
  }

  const date = new Date(
    value + 'T12:00:00Z'
  );

  if (
    !Number.isFinite(date.getTime()) ||
    date.toISOString().slice(0, 10) !== value
  ) {
    throw new Error(
      'تاريخ غير صالح في: ' + label
    );
  }

  return value;
}


/*
 * مقارنة البيانات دون التأثر بترتيب مفاتيح الكائن.
 */
function financeEntryCanonical_(value) {
  if (Array.isArray(value)) {
    return '[' + value.map(function (item) {
      return financeEntryCanonical_(item);
    }).join(',') + ']';
  }

  if (value && typeof value === 'object') {
    return '{' + Object.keys(value)
      .sort()
      .map(function (key) {
        return JSON.stringify(key) + ':' +
          financeEntryCanonical_(value[key]);
      })
      .join(',') + '}';
  }

  return JSON.stringify(value);
}


function financeNormalizeEntry_(item, source, period) {
  if (
    !source ||
    typeof source !== 'object' ||
    Array.isArray(source)
  ) {
    throw new Error('بيانات المؤشر غير صالحة.');
  }

    const output = {};

  if (item.indicatorCode === 'FI03') {
    output.budget = financeEntryNumber_(
      source.budget,
      'الموازنة الإجمالية',
      false,
      false
    );

    return output;
  }

  if (item.indicatorCode === 'FI05') {
    if (
      source.closed !== true &&
      source.closed !== false &&
      source.closed !== null &&
      source.closed !== undefined
    ) {
      throw new Error('حدد حالة اكتمال الإقفال.');
    }

    output.closed =
      source.closed === undefined
        ? null
        : source.closed;

    output.closingDate = output.closed === true
      ? financeEntryDate_(
          source.closingDate,
          'تاريخ الإقفال'
        )
      : '';

    if (output.closed === true) {
      if (!output.closingDate) {
        throw new Error('أدخل تاريخ الإقفال.');
      }

      const end = new Date(
        period + '-01T12:00:00Z'
      );

      end.setUTCMonth(end.getUTCMonth() + 1);
      end.setUTCDate(0);

      const monthEnd = end.toISOString().slice(0, 10);

      const today = Utilities.formatDate(
        new Date(),
        'Asia/Riyadh',
        'yyyy-MM-dd'
      );

      if (
        output.closingDate < monthEnd ||
        output.closingDate > today
      ) {
        throw new Error(
          'تاريخ الإقفال يكون من نهاية شهر القياس ' +
          'وحتى تاريخ اليوم.'
        );
      }
    }

    return output;
  }

  if (item.listConfig) {
    const config = item.listConfig;
    const incoming = source[config.property];

    if (
      incoming !== undefined &&
      !Array.isArray(incoming)
    ) {
      throw new Error(
        'قائمة البيانات غير صالحة.'
      );
    }

    const rows = incoming || [];

    if (rows.length > 100) {
      throw new Error(
        'الحد الأقصى 100 بند للبطاقة.'
      );
    }

    const names = new Set();

    output[config.property] = rows.map(
      function (row, index) {
        if (
          !row ||
          typeof row !== 'object' ||
          Array.isArray(row)
        ) {
          throw new Error(
            'بيانات البند ' + (index + 1) + ' غير صالحة.'
          );
        }

        const result = {};

        config.fields.forEach(function (field) {
          if (field.type === 'number') {
            const value = financeEntryNumber_(
              row[field.key],
              field.label,
              false,
              item.indicatorCode === 'FI07' &&
              field.key === 'balance'
            );

            if (value === null) {
              throw new Error(
                'أكمل ' + field.label +
                ' في البند ' + (index + 1) + '.'
              );
            }

            result[field.key] = value;

          } else {
            result[field.key] = financeText_(
              row[field.key],
              field.label,
              true,
              200
            );
          }
        });

        const name = result.name
          .normalize('NFC')
          .replace(/\s+/g, ' ')
          .toLowerCase();

        if (names.has(name)) {
          throw new Error(
            'اسم مكرر في البطاقة: ' + result.name
          );
        }

        names.add(name);

        if (item.indicatorCode === 'FI11') {
  if (
    result.loanAmount === null ||
    result.loanAmount === undefined ||
    result.paid === null ||
    result.paid === undefined
  ) {
    throw new Error(
      'أدخل قيمة القرض وإجمالي المسدد منه للتمويل: ' +
      result.name
    );
  }

  if (result.paid > result.loanAmount) {
    throw new Error(
      'إجمالي المسدد لا يتجاوز قيمة القرض للتمويل: ' +
      result.name
    );
  }
}

        return result;
      }
    );

    // فئات ثابتة لا تُحذف ولا تُعدَّل أسماؤها (FI02 للجمعيات، TN10).
    (config.fixedRows || []).forEach(function (fixed) {
      if (!output[config.property].some(function (row) {
        return row.name === fixed;
      })) {
        throw new Error('الفئة «' + fixed + '» ثابتة ولا تُحذف.');
      }
    });

    return output;
  }

  (item.fields || []).forEach(function (field) {
    const integer =
      item.indicatorCode === 'FI06' ||
      (
        item.indicatorCode === 'FI10' &&
        field[0] === 'requests'
      );

    output[field[0]] = financeEntryNumber_(
      source[field[0]],
      field[1],
      integer,
      ['FI01', 'FI02'].includes(item.indicatorCode)
    );
  });

  // حقول إلزامية يعلنها المؤشر (FI22 للجمعيات، TN27).
  (item.requiredFields || []).forEach(function (key) {
    const field = (item.fields || []).find(function (f) { return f[0] === key; });
    if (output[key] === null || output[key] === undefined) {
      throw new Error('أكمل: ' + (field ? String(field[1]).replace(/ \/ ريال$/, '') : key));
    }
  });
  if (item.indicatorCode === 'FI22' && item.requiredFields && output.required === 0) {
    throw new Error('الاحتياطي المطلوب نظاماً أكبر من صفر.');
  }

  const pairs = {
    FI06: ['completed', 'required'],
    FI08: ['collected', 'due'],
    FI12: ['administrativePayroll', 'totalPayroll']
  };

  const pair = pairs[item.indicatorCode];

  if (
    pair &&
    output[pair[0]] !== null &&
    output[pair[1]] !== null &&
    output[pair[0]] > output[pair[1]]
  ) {
    throw new Error(
      'القيمة الجزئية لا تتجاوز الإجمالي ' +
      'في المؤشر: ' + item.name
    );
  }

  if (
    item.indicatorCode === 'FI10' &&
    output.requests === 0 &&
    output.totalDays !== null &&
    output.totalDays > 0
  ) {
    throw new Error(
      'لا يمكن تسجيل أيام تنفيذ دون طلبات منفذة.'
    );
  }

  return output;
}


function saveFinanceIndicatorData(payload) {
  if (
    !payload ||
    typeof payload !== 'object' ||
    Array.isArray(payload) ||
    !payload.data ||
    typeof payload.data !== 'object' ||
    Array.isArray(payload.data) ||
    !payload.expectedData ||
    typeof payload.expectedData !== 'object' ||
    Array.isArray(payload.expectedData)
  ) {
    throw new Error('بيانات الحفظ غير صالحة.');
  }

  if (
    typeof payload.period !== 'string' ||
    !financeEntryPeriods_().includes(payload.period)
  ) {
    throw new Error(
      'الإدخال متاح للشهر الحالي والشهر السابق فقط.'
    );
  }

  if (typeof payload.indicatorCode !== 'string') {
    throw new Error('كود المؤشر غير صالح.');
  }

  return financeWithLock_(function () {
    /*
     * نعيد التحقق بعد الحصول على القفل.
     */
    if (!financeEntryPeriods_().includes(payload.period)) {
      throw new Error(
        'انتهت فترة السماح بإدخال هذا الشهر.'
      );
    }

    const book = financeBook_();

    const settings = financeLoadSettings_(
      book
    ).indicators;

    const item = settings.find(function (row) {
      return (
        row.indicatorCode === payload.indicatorCode
      );
    });

    if (!item || item.enabled !== true) {
      throw new Error(
        'المؤشر غير موجود أو غير مفعّل.'
      );
    }

    if (
      item.derived ||
      item.indicatorCode === 'FI04'
    ) {
      throw new Error(
        'هذا المؤشر يُحتسب تلقائياً ' +
        'ولا يقبل إدخال بيانات مستقلة.'
      );
    }

    const normalized = financeNormalizeEntry_(
      item,
      payload.data,
      payload.period
    );

    const sheet = financeDataSheet_(book);

    const rows = sheet.getLastRow() > 1
      ? sheet.getRange(
          2,
          1,
          sheet.getLastRow() - 1,
          4
        ).getValues()
      : [];

    const timeZone = book.getSpreadsheetTimeZone();

    const matching = [];

    rows.forEach(function (row, index) {
      if (
        financePeriod_(row[0], timeZone) === payload.period &&
        String(row[1] || '').trim() === payload.indicatorCode
      ) {
        matching.push({
          rowNumber: index + 2,
          values: row
        });
      }
    });

    if (matching.length > 1) {
      throw new Error(
        'يوجد سجل مكرر للمؤشر في هذا الشهر.'
      );
    }

    const existing = matching.length
      ? matching[0]
      : null;

    const currentData = existing
      ? financeParse_(
          existing.values[2],
          {},
          'بيانات الشهر المحفوظة'
        )
      : {};

    if (
      financeEntryCanonical_(currentData) !==
      financeEntryCanonical_(payload.expectedData)
    ) {
      throw new Error(
        'تغيرت بيانات هذه البطاقة منذ فتحها. ' +
        'احتفظ بتعديلاتك، ثم حدّث البيانات وأعد المحاولة.'
      );
    }

    const json = JSON.stringify(normalized);

    if (json.length > 45000) {
      throw new Error(
        'حجم بيانات البطاقة يتجاوز سعة التخزين.'
      );
    }

    const updatedAt = new Date().toISOString();

    const targetRow = existing
      ? existing.rowNumber
      : sheet.getLastRow() + 1;

    financeEnsureGrid_(sheet, targetRow, 4);

    sheet.getRange(
      targetRow,
      1,
      1,
      4
    ).setValues([[
      "'" + payload.period,
      payload.indicatorCode,
      json,
      updatedAt
    ]]);

    SpreadsheetApp.flush();

    return {
      success: true,
      period: payload.period,
      indicatorCode: payload.indicatorCode,
      data: normalized,
      updatedAt: updatedAt
    };
  });
}


const UNIFIED_HR_FIELDS = {
    HR01: [
      ['headcount', 'عدد الموظفين', 'موظف'],
      ['grossPayroll', 'إجمالي الرواتب', 'ريال']
    ],

    HR02: [
      ['hires', 'عدد التعيينات', 'موظف'],
      ['leavers', 'عدد المغادرين', 'موظف']
    ],

    HR03: [
      ['beneficiaries', 'عدد المستفيدين', 'موظف'],
      ['increaseAmount', 'مجموع الزيادة الشهرية', 'ريال']
    ],

    HR04: [
      ['openingHeadcount', 'عدد الموظفين أول الشهر', 'موظف'],
      ['closingHeadcount', 'عدد الموظفين آخر الشهر', 'موظف'],
      ['leavers', 'عدد المغادرين', 'موظف']
    ],

    HR05: [
      ['saudiHeadcount', 'عدد الموظفين السعوديين', 'موظف'],
      ['totalHeadcount', 'إجمالي الموظفين', 'موظف']
    ],

    HR06: [
      ['satisfactionPercent', 'نسبة رضا الموظفين', '%']
    ],

    HR07: [
      ['beneficiaries', 'عدد المستفيدين', 'موظف'],
      ['overtimeAmount', 'تكلفة العمل الإضافي', 'ريال']
    ],

    HR08: [
      ['compliantCases', 'حالات الحضور الملتزمة', 'حالة'],
      ['requiredCases', 'حالات الحضور المطلوبة', 'حالة']
    ],

    HR09: [
      ['executiveHeadcount', 'عدد الموظفين التنفيذيين', 'موظف'],
      ['supervisoryHeadcount', 'عدد الموظفين الإشرافيين', 'موظف']
    ],

    HR10: [
      ['localFilledJobs', 'الوظائف المشغولة محلياً', 'وظيفة'],
      ['localTotalDays', 'مجموع أيام التوظيف المحلي', 'يوم'],
      ['externalFilledJobs', 'الوظائف المشغولة خارجياً', 'وظيفة'],
      ['externalTotalDays', 'مجموع أيام التوظيف الخارجي', 'يوم']
    ],

    HR11: [
      ['receivedRequests', 'إجمالي الطلبات المستلمة', 'طلب'],
      ['onTimeRequests', 'المنجزة خلال المدة المحددة', 'طلب'],
      ['lateRequests', 'المنجزة مع تأخير', 'طلب'],
      ['pendingRequests', 'الطلبات المعلقة', 'طلب']
    ],

    HR12: [
      ['satisfactionPercent', 'نسبة الرضا عن التهيئة', '%'],
      ['participants', 'عدد المشاركين', 'موظف']
    ],

    HR13: [
      ['digitizedProcedures', 'الإجراءات المكتمل تحويلها', 'إجراء'],
      ['eligibleProcedures', 'الإجراءات القابلة للأتمتة', 'إجراء']
    ],

    HR14: [
      ['totalHeadcount', 'إجمالي موظفي المنشأة', 'موظف'],
      ['hrServiceHeadcount', 'موظفو خدمات الموارد البشرية', 'موظف']
    ]
  };

/* محرر البطاقات الموحد: حفظ مؤشر واحد دون استبدال بقية الشهر. */
function unifiedCanonical_(value){if(Array.isArray(value))return '['+value.map(unifiedCanonical_).join(',')+']';if(value&&typeof value==='object')return '{'+Object.keys(value).sort().map(k=>JSON.stringify(k)+':'+unifiedCanonical_(value[k])).join(',')+'}';return JSON.stringify(value===undefined?null:value);}
function unifiedHRCard_(records,code){const rows=records.filter(r=>r.indicatorCode===code),out={};if(!rows.length)return out;if(['HR01','HR02'].includes(code)){out.units=[];rows.forEach(r=>{let unit=out.units.find(u=>u.name===(r.organizationalUnit||''));if(!unit){unit={name:r.organizationalUnit||''};out.units.push(unit);}unit[r.fieldCode]=r.value===''?null:r.value;});}else rows.forEach(r=>out[r.fieldCode]=r.value===''?null:r.value);return out;}
function saveUnifiedDomainIndicatorData(payload){
  if (payload && payload.domainCode === 'D10') return saveWarehouseIndicatorData(payload);

    if (payload && payload.domainCode === 'D07') {
    return saveBDIndicatorData(payload);
  }
    if (payload && payload.domainCode === 'D05') {
    return saveITIndicatorData(payload);
  }
    if (
    payload &&
    payload.domainCode === 'D04'
  ) {
    return saveFinanceIndicatorData(payload);
  }
      if (payload && payload.domainCode === 'D06') {
    return saveProjectsIndicatorData(payload);
  }

  if (payload && payload.domainCode === 'D08') {
    return saveLegalIndicatorData(payload);
  }

  if (payload && payload.domainCode === 'D13') {
    return saveBeneficiaryIndicatorData(payload);
  }
  if (payload && payload.domainCode === 'D11') {
    return saveSharedServicesIndicatorData(payload);
  }
  if (payload && payload.domainCode === 'D12') {
    return saveRiskIndicatorData(payload);
  }

 if(!payload||!['D01','D02','D03'].includes(payload.domainCode))throw new Error('المجال غير صالح.');
 const period=String(payload.period||''),now=Utilities.formatDate(new Date(),'Asia/Riyadh','yyyy-MM'),last=new Date(now+'-01T12:00:00Z');last.setUTCMonth(last.getUTCMonth()-1);
 if (!financeEntryPeriods_().includes(period)) {
  throw new Error(
    'الإدخال متاح للشهر الحالي والسابق فقط.'
  );
}
 const lock=tenantLock_('domain-data');lock.waitLock(30000);
 try{
 const code=String(payload.indicatorCode||''),settings=(payload.domainCode==='D03'?procurementLoadSettings_(SpreadsheetApp.openById(APP_CONFIG.SPREADSHEET_ID)):getIndicatorSettings(payload.domainCode)).indicators,item=settings.find(s=>s.indicatorCode===code);
 if(!item||!(item.enabled===true||String(item.enabled).toLowerCase()==='true'))throw new Error('المؤشر غير معروف أو معطل.');
 const source=payload.data;if(!source||typeof source!=='object'||Array.isArray(source))throw new Error('بيانات غير صالحة.');
 const book=SpreadsheetApp.openById(APP_CONFIG.SPREADSHEET_ID),isHR=payload.domainCode==='D01',sheetName=isHR?'HRData':payload.domainCode==='D02'?'AdministrativeData':'ProcurementData';
 let sheet=book.getSheetByName(sheetName);if(!sheet){sheet=book.insertSheet(sheetName);sheet.getRange(1,1,1,isHR?8:4).setValues([isHR?['period','indicatorCode','fieldCode','organizationalUnit','value','measurementDate','updatedAt','revision']:['period','indicatorCode','dataJSON','updatedAt']]);}
 const width=isHR?8:4,rows=sheet.getLastRow()>1?sheet.getRange(2,1,sheet.getLastRow()-1,width).getValues():[],matches=[];rows.forEach((r,i)=>{if(administrativePeriod_(r[0])===period&&String(r[1])===code)matches.push(i);});
 let old={};if(isHR)old=unifiedHRCard_(hrRecordsForPeriod_(rows,period),code);else if(matches.length){if(matches.length>1)throw new Error('يوجد سجل مكرر للمؤشر.');old=JSON.parse(rows[matches[0]][2]||'{}');}
 if(unifiedCanonical_(old)!==unifiedCanonical_(payload.expectedData||{}))throw new Error('تغيرت بيانات البطاقة منذ فتحها. أغلق المحرر واضغط تحديث ثم أعد المحاولة.');
 let output={},records=[];
 const number=(v,label,integer)=>{if(v===''||v===null||v===undefined)return null;const n=Number(v);if(!Number.isFinite(n)||n<0||(integer&&!Number.isInteger(n)))throw new Error('قيمة غير صالحة: '+label);return n;};
 if(isHR){let fields=UNIFIED_HR_FIELDS[code];if(!fields){let fs=typeof item.customFields==='string'?JSON.parse(item.customFields||'[]'):item.customFields||[];fields=fs.map(f=>[f.code,f.label]);}const names=new Set();
 const parse=(r,name)=>{const o={};fields.forEach(f=>{const n=number(r[f[0]],f[1],!item.isCustom&&!['grossPayroll','increaseAmount','overtimeAmount','satisfactionPercent','localTotalDays','externalTotalDays'].includes(f[0]));if(f[0]==='satisfactionPercent'&&n>100)throw new Error('النسبة لا تتجاوز 100%.');o[f[0]]=n;records.push({indicatorCode:code,fieldCode:f[0],organizationalUnit:name||'',value:n===null?'':n,measurementDate:''});});return o;};
 if(['HR01','HR02'].includes(code)){if(!Array.isArray(source.units)||source.units.length>100)throw new Error('قائمة الوحدات غير صالحة.');output.units=source.units.map(r=>{const name=String(r.name||'').trim();if((!name&&!(old.units||[]).some(u=>u.name===''))||names.has(name.normalize('NFC').toLowerCase()))throw new Error('أدخل اسم وحدة تنظيمية غير مكرر.');names.add(name.normalize('NFC').toLowerCase());return Object.assign({name:name},parse(r,name));});}else {
  output = parse(
   unifiedHRCheckedSource_(
  code,
  source,
  hrRecordsForPeriod_(rows, period),
  hrRecordsForPeriod_(
    rows,
    (function () {
      const date = new Date(
        period + '-01T12:00:00Z'
      );

      date.setUTCMonth(date.getUTCMonth() - 1);

      return date.toISOString().slice(0, 7);
    })()
  )
),
    ''
  );
}
 [['saudiHeadcount','totalHeadcount'],['compliantCases','requiredCases'],['digitizedProcedures','eligibleProcedures']].forEach(pair=>{if(output[pair[0]]!==undefined&&output[pair[0]]!==null&&output[pair[1]]!==null&&output[pair[1]]!==undefined&&output[pair[0]]>output[pair[1]])throw new Error('القيمة الجزئية لا تتجاوز الإجمالي.');});
 } else if (payload.domainCode === 'D03') {
  const linkedSource = Object.assign({}, source);

  if (code === 'PU02') {
    linkedSource.amount =
      procurementStoredPOValue_(rows, period);
  }

  if (code === 'PU03') {
    linkedSource.purchaseAmount =
      procurementStoredPOValue_(rows, period);
  }

  if (code === 'PU07') {
    const requests =
      procurementStoredCard_(rows, period, 'PU01');

    linkedSource.completed =
      requests.completed === undefined
        ? null
        : requests.completed;
  }

  output = procurementNormalizeData_(
    Object.assign({}, { [code]: linkedSource }),
    [item],
    period
  )[code];

  // PU07 تقرأ المنجز من PU01: خفضه تحت المؤتمت المسجل يجعل نسبة الأتمتة أكبر من 100%.
  // بطاقة الأتمتة المعطلة لا يستطيع المستخدم تعديلها، فلا تمنع الحفظ.
  if (code === 'PU01' && output.completed !== null) {
    const automation = settings.find(s => s.indicatorCode === 'PU07');
    const automated = number(
      procurementStoredCard_(rows, period, 'PU07').automated,
      'المنجز إلكترونياً'
    );

    if (
      automation &&
      (automation.enabled === true || String(automation.enabled).toLowerCase() === 'true') &&
      automated !== null &&
      automated > output.completed
    ) {
      const linkedCard = cardTitle_('D03', 'PU07');
      throw new Error(
        'المنجز إلكترونياً المسجل في بطاقة ' + linkedCard +
        ' (' + automated + ') يتجاوز إجمالي المنجز الجديد (' + output.completed + '). ' +
        'عدّل بطاقة ' + linkedCard + ' أولاً.'
      );
    }
  }
}
 else if (
  payload.domainCode === 'D02' &&
  ['AD01', 'AD05', 'AD03', 'AD09'].includes(code)
) {
  output = administrativeCheckedEntry_(
    code, source, rows, period
  );
}
 else if(code==='AD06'){if(!Array.isArray(source.contracts)||source.contracts.length>100)throw new Error('قائمة العقود غير صالحة.');const end=new Date(period+'-01T12:00:00Z');end.setUTCMonth(end.getUTCMonth()+2);const names=new Set();output.contracts=source.contracts.map(r=>{const name=String(r.name||'').trim(),date=String(r.endDate||'');if(!name||names.has(name)||!/^\d{4}-\d{2}-\d{2}$/.test(date)||date.slice(0,7)<=period||date.slice(0,7)>end.toISOString().slice(0,7))throw new Error('أكمل عقداً غير مكرر ينتهي خلال الشهرين التاليين لشهر القياس.');names.add(name);return {name:name,endDate:date};});}
 else{(item.fields||[]).forEach(f=>output[f[0]]=number(source[f[0]],f[1],!item.isCustom&&!['AD02','AD08'].includes(code)));if(['AD03','AD04'].includes(code)&&output.onTime!==null&&output[code==='AD03'?'completed':'scheduled']!==null&&output.onTime>output[code==='AD03'?'completed':'scheduled'])throw new Error('المنجز ضمن الموعد لا يتجاوز الإجمالي.');}
 if (isHR && code === 'HR01') {
  const values = output.units.map(unit => unit.headcount);

  const complete =
    values.length > 0 &&
    values.every(value => value !== null);

  const total = complete
    ? values.reduce((sum, value) => sum + value, 0)
    : null;

  const currentRecords = hrRecordsForPeriod_(
    rows, period
  );

  [
    ['HR05', 'saudiHeadcount', 'عدد الموظفين السعوديين'],
    ['HR14', 'hrServiceHeadcount', 'عدد موظفي خدمات الموارد البشرية']
  ].forEach(definition => {
    const existing = currentRecords.find(row =>
      row.indicatorCode === definition[0] &&
      row.fieldCode === definition[1]
    );

    if (
      !existing ||
      existing.value === '' ||
      existing.value === null ||
      existing.value === undefined
    ) return;

    if (
      total === null ||
      Number(existing.value) > total
    ) {
      const card = cardTitle_('D01', definition[0]);
      throw new Error(
        'تعذر حفظ عدد الموظفين: ' +
        definition[2] + ' في بطاقة ' + card + ' هو ' + existing.value +
        (total === null
          ? '، ومجموع عدد الموظفين غير مكتمل لكل الإدارات. أكمل أعداد الإدارات، أو عدّل بطاقة ' + card + ' أولاً.'
          : '، وهو أكبر من مجموع عدد الموظفين بعد التعديل (' + total + '). عدّل بطاقة ' + card + ' أولاً، ثم احفظ.')
      );
    }
  });
}
 const updatedAt=new Date().toISOString();if(isHR){const retained=rows.filter((_,i)=>!matches.includes(i)),revision=Utilities.getUuid();records.forEach(r=>retained.push(["'"+period,code,r.fieldCode,r.organizationalUnit,r.value,r.measurementDate,updatedAt,revision]));const count=Math.max(rows.length,retained.length);while(retained.length<count)retained.push(Array(8).fill(''));if(count){if(sheet.getMaxRows()<count+1)sheet.insertRowsAfter(sheet.getMaxRows(),count+1-sheet.getMaxRows());sheet.getRange(2,1,count,8).setValues(retained);}}else{const json=JSON.stringify(output);if(json.length>45000)throw new Error('حجم بيانات البطاقة يتجاوز السعة.');const row=matches.length?matches[0]+2:sheet.getLastRow()+1;if(sheet.getMaxRows()<row)sheet.insertRowsAfter(sheet.getMaxRows(),row-sheet.getMaxRows());sheet.getRange(row,1,1,4).setValues([["'"+period,code,json,updatedAt]]);}
 SpreadsheetApp.flush();const result={success:true,period:period,indicatorCode:code,data:output,updatedAt:updatedAt};if(isHR)result.hrState=getHRData(period);return result;
 }finally{lock.releaseLock();}
}

/* =========================================================
   إدارة المشاريع — D06
   الإعدادات: Indicators
   البيانات: ProjectsData
========================================================= */

function projectsSpecs_() {
  const projectName = {
    key: 'name',
    label: 'اسم المشروع',
    type: 'text'
  };

  function numericField(key, label, maximum) {
    const field = {
      key: key,
      label: label,
      type: 'number'
    };

    if (maximum !== undefined) {
      field.max = maximum;
    }

    return field;
  }

  const specs = [
    {
      indicatorCode: 'PM01',
      name: 'حالة المشاريع',
      type: 'إحصائية',

      definition:
        'متابعة حجم محفظة المشاريع وحالات التأخر والتعثر.',

      purpose:
        'إظهار توزيع حالات المشاريع القائمة.',

      requiredData:
        'اسم كل مشروع وحالته: وفق الخطة / متأخر / متعثر.',

      formula:
        'عدد مشاريع كل حالة ÷ إجمالي المشاريع × 100.',

      unit: '%',

      measurementBasis:
        'حالة المشاريع القائمة بنهاية شهر القياس.',

      performanceDirection: 'none',

      displayShape: 'donut',
      shapes: ['donut'],
      fields: [],

      listConfig: {
        property: 'projects',
        maxRows: 100,

        fields: [
          projectName,

          {
            key: 'status',
            label: 'حالة المشروع',
            type: 'select',

            options: [
              ['', 'اختر الحالة'],
              ['onTrack', 'وفق الخطة'],
              ['overdue', 'متأخر'],
              ['stuck', 'متعثر']
            ]
          }
        ]
      }
    },

    {
      indicatorCode: 'PM02',
      name: 'تقدم تنفيذ المشاريع',
      type: 'إحصائية',

      definition:
        'مقارنة الإنجاز الفعلي بالمخطط لكل مشروع وإظهار فجوة التنفيذ.',

      purpose:
        'متابعة تقدم التنفيذ ومعدل الإنجاز الفعلي للمشاريع.',

      requiredData:
        'اسم المشروع، الإنجاز المخطط %، الإنجاز الفعلي %.',

      formula:
        'الفجوة = الفعلي − المخطط بالنقاط المئوية. ' +
        'يُلوَّن كل مشروع وحده: أحمر إن تأخر الفعلي عن المخطط وأخضر خلاف ذلك؛ ' +
        'وتصير البطاقة حمراء إن كان أي مشروع أحمر.',

      unit: '%',

      measurementBasis:
        'نسب تراكمية بنهاية الشهر؛ متوسط حسابي متساوي الأوزان للمشاريع.',

      performanceDirection: 'none',

            displayShape: 'horizontal',
      shapes: ['horizontal', 'columns', 'table'],
      fields: [],

      listConfig: {
        property: 'projects',
        maxRows: 100,

        fields: [
          projectName,
          numericField('planned', 'الإنجاز المخطط %', 100),
          numericField('actual', 'الإنجاز الفعلي %', 100)
        ]
      }
    },

    {
      indicatorCode: 'PM03',
      name: 'موازنة المشاريع والمصروفات',
      type: 'إحصائية',

      definition:
        'متابعة استهلاك الموازنة المعتمدة لكل مشروع.',

      purpose:
        'إظهار الموازنة والمصروفات والتنبيه عند تجاوز الموازنة.',

      requiredData:
        'اسم المشروع، الموازنة المعتمدة، المصروفات المتراكمة.',

      formula:
        'استهلاك الموازنة = المصروفات ÷ الموازنة × 100. ' +
        'يُلوَّن كل مشروع وحده: أحمر عند تجاوز موازنته وأخضر خلاف ذلك؛ ' +
        'وتصير البطاقة حمراء إن تجاوز أي مشروع.',

      unit: 'ريال / %',

      measurementBasis:
        'الموازنة المعتمدة والمصروفات الفعلية المتراكمة بنهاية الشهر.',

      performanceDirection: 'none',

      displayShape: 'columns',
      shapes: ['columns', 'table'],
      fields: [],

      listConfig: {
        property: 'projects',
        maxRows: 100,

        fields: [
          projectName,
          numericField('budget', 'الموازنة المعتمدة / ريال'),
          numericField('spent', 'المصروفات المتراكمة / ريال')
        ]
      }
    },

    {
      indicatorCode: 'PM04',
      name: 'طلبات التغيير المعتمدة',
      type: 'إحصائية',

      definition:
        'متابعة حجم التغييرات المعتمدة وأثرها المالي.',

      purpose:
        'عرض عدد طلبات التغيير المعتمدة وقيمة الزيادات المعتمدة.',

      requiredData:
        'عدد الطلبات المعتمدة، قيمة الزيادات المعتمدة.',

      formula: 'قيم مدخلة مباشرة.',
      unit: 'طلب / ريال',

      measurementBasis:
        'قيم مباشرة عن شهر القياس.',

      performanceDirection: 'none',

      displayShape: 'numbers',
      shapes: ['numbers', 'table'],

      fields: [
        ['count', 'عدد الطلبات المعتمدة'],
        ['increase', 'قيمة الزيادات المعتمدة / ريال']
      ]
    },

    {
      indicatorCode: 'PM05',
      name: 'الفوترة والتحصيل',
      type: 'مؤشر أداء',

      definition:
        'متابعة المبالغ المفوترة والمحصلة للمشاريع.',

      purpose:
        'قياس نسبة التحصيل من المبالغ المفوترة ومقارنتها بالمستهدف.',

      requiredData:
        'المبالغ المفوترة المتراكمة، المبالغ المحصلة المتراكمة.',

      formula: 'نسبة التحصيل = المحصلة المتراكمة ÷ المفوترة المتراكمة × 100؛ الأعلى أفضل.',
      unit: '%',

      measurementBasis:
        'قيم تراكمية بنهاية شهر القياس.',

      performanceDirection: 'higher',

      displayShape: 'numbers',
      shapes: ['numbers', 'table'],

      fields: [
        ['invoiced', 'المبالغ المفوترة المتراكمة / ريال'],
        ['collected', 'المبالغ المحصلة المتراكمة / ريال']
      ]
    },

    // مخاطر المشاريع (بطلب عبدالرحمن، 17 ديسمبر): لكل خطر مشروعه من بطاقة حالة المشاريع، واسمه، ومستوى خطورته.
    // قائمة مستقلة لكل شهر، وتُنقل مخاطر الشهر السابق إلى الشهر الجديد عند فتح الإدخال.
    {
      indicatorCode: 'PM06',
      name: 'مخاطر المشاريع',
      type: 'إحصائية',

      definition:
        'المخاطر القائمة في كل مشروع ومستوى خطورتها.',

      purpose:
        'رصد المخاطر التي قد تؤثر في تنفيذ المشاريع ومتابعتها شهرياً.',

      requiredData:
        'المشروع (من بطاقة حالة المشاريع)، اسم الخطر، مستوى الخطورة: منخفض / متوسط / عالٍ.',

      formula:
        'قائمة مدخلة مباشرة؛ تُنقل مخاطر الشهر السابق إلى الشهر الجديد لتُعدَّل.',

      unit: 'خطر',

      measurementBasis:
        'المخاطر القائمة بنهاية شهر القياس.',

      performanceDirection: 'none',

      displayShape: 'table',
      shapes: ['table'],
      fields: [],

      listConfig: {
        property: 'risks',
        maxRows: 100,

        fields: [
          {
            key: 'projectId',
            label: 'المشروع',
            type: 'select',
            projectSelect: true,
            options: [['', 'اختر المشروع']]
          },
          {
            key: 'name',
            label: 'اسم الخطر',
            type: 'text'
          },
          {
            key: 'severity',
            label: 'مستوى الخطورة',
            type: 'select',
            options: [
              ['', 'اختر المستوى'],
              ['low', 'منخفض'],
              ['medium', 'متوسط'],
              ['high', 'عالٍ']
            ]
          }
        ]
      }
    },

    // المشاريع المتعثرة (بطلب عبدالرحمن، 17 ديسمبر): تُقرأ من بطاقة حالة المشاريع (الحالة «متعثر»)، بلا إدخال.
    {
      indicatorCode: 'PM07',
      name: 'المشاريع المتعثرة',
      type: 'إحصائية',

      definition:
        'المشاريع التي حالتها «متعثر» في بطاقة حالة المشاريع.',

      purpose:
        'إبراز المشاريع المتعثرة لمتابعتها.',

      requiredData:
        'تُقرأ من بطاقة حالة المشاريع، دون إدخال.',

      formula:
        'المشاريع التي حالتها «متعثر» في الشهر نفسه.',

      unit: 'مشروع',

      measurementBasis:
        'حالة المشاريع بنهاية شهر القياس.',

      performanceDirection: 'none',

      displayShape: 'table',
      shapes: ['table'],
      fields: [],
      derived: true
    }
  ];

  return specs.map(function (item, index) {
    return Object.assign(
      {
        domainCode: 'D06',
        enabled: true,
        isCustom: false,
        displayUnits: 1,
        displayOrientation: 'horizontal',
        target: '',
        tolerancePercent: '',
        order: index + 1
      },
      item
    );
  });
}


/* كتابة صفوف إدارة المشاريع فقط. */

function projectsWrite_(registry, items) {
  items.forEach(function (item) {
    const existing = registry.rows.find(function (row) {
      return (
        row.item.domainCode === 'D06' &&
        row.item.indicatorCode === item.indicatorCode
      );
    });

    const merged = Object.assign(
      {},
      existing ? existing.item : {},
      item
    );

    const values = registry.headers.map(function (key) {
      let value = merged[key];

      if (value === undefined || value === null) {
        return '';
      }

      if (typeof value === 'object') {
        value = JSON.stringify(value);
      }

      return typeof value === 'string'
        ? sheetText_(value)
        : value;
    });

    const rowNumber = existing
      ? existing.rowNumber
      : registry.sheet.getLastRow() + 1;

    financeEnsureGrid_(
      registry.sheet,
      rowNumber,
      registry.headers.length
    );

    registry.sheet.getRange(
      rowNumber,
      1,
      1,
      registry.headers.length
    ).setValues([values]);
  });
}


function projectsLoadSettings_(book) {
  let registry = financeRegistry_(book);
  const specs = projectsSpecs_();

  const missing = specs.filter(function (spec) {
    return !registry.rows.some(function (row) {
      return (
        row.item.domainCode === 'D06' &&
        row.item.indicatorCode === spec.indicatorCode
      );
    });
  });

  if (missing.length) {
    projectsWrite_(registry, missing);
    registry = financeRegistry_(book);
  }

  const editable = [
    'name',
    'definition',
    'purpose',
    'measurementBasis',
    'enabled',
    'target',
    'tolerancePercent',
    'displayUnits',
    'displayWidth','displayHeight','displayOrientation',
    'displayShape',
    'order'
  ];

  const indicators = specs.map(function (spec) {
    const saved = registry.rows.find(function (row) {
      return (
        row.item.domainCode === 'D06' &&
        row.item.indicatorCode === spec.indicatorCode
      );
    });

    const item = Object.assign({}, spec);

    if (saved) {
      editable.forEach(function (key) {
        if (saved.item[key] !== undefined) {
          item[key] = saved.item[key];
        }
      });
    }

    return item;
  });

  registry.rows.forEach(function (row) {
    const source = row.item;

    if (
      source.domainCode !== 'D06' ||
      !String(source.isCustom).match(/^true$/i) ||
      indicators.some(function (item) {
        return item.indicatorCode === source.indicatorCode;
      })
    ) {
      return;
    }

    const item = Object.assign({}, source);

    const fields = financeParse_(
      item.customFields,
      [],
      'حقول المؤشر'
    );

    item.fields = fields.map(function (field) {
      return [field.code, field.label];
    });

    item.shapes = item.unit === '%'
      ? ['number', 'battery', 'pie', 'face']
      : ['number', 'table'];

    indicators.push(item);
  });

  indicators.forEach(function (item) {
    item.enabled =
      item.enabled === true ||
      String(item.enabled).toLowerCase() === 'true';

    item.isCustom =
      item.isCustom === true ||
      String(item.isCustom).toLowerCase() === 'true';

    item.displayUnits = Math.max(
      1,
      Math.min(4, Number(item.displayUnits) || 1)
    );

    item.displayOrientation =
      item.displayOrientation === 'vertical'
        ? 'vertical'
        : 'horizontal';

    if (!dashboardShapeOptions_(item).includes(item.displayShape)) {
      item.displayShape = item.shapes[0];
    }

    if (item.type === 'إحصائية') {
      item.performanceDirection = 'none';
      item.target = '';
      item.tolerancePercent = '';
    }
  });

  return {
    domainCode: 'D06',
    indicators: indicators
  };
}


function getProjectsSettings() {
  return financeWithLock_(function () {
    return projectsLoadSettings_(
      SpreadsheetApp.openById(APP_CONFIG.SPREADSHEET_ID)
    );
  });
}


function saveProjectsSettings(payload) {
  if (
    !payload ||
    payload.domainCode !== 'D06' ||
    !Array.isArray(payload.indicators)
  ) {
    throw new Error('إعدادات إدارة المشاريع غير صالحة.');
  }

  return financeWithLock_(function () {
    const book = SpreadsheetApp.openById(
      APP_CONFIG.SPREADSHEET_ID
    );

    const current = projectsLoadSettings_(book).indicators;
    const changes = [];
    const seen = new Set();

    payload.indicators.forEach(function (change) {
      let item = current.find(function (existing) {
        return (
          existing.indicatorCode === change.indicatorCode
        );
      });

      if (!item) {
        if (change.indicatorCode) {
          throw new Error('كود مؤشر غير معروف.');
        }

        const fields = financeParse_(
          change.customFields,
          [],
          'حقول المؤشر'
        );

        const config = financeParse_(
          change.calculationConfig,
          {},
          'الاحتساب'
        );

        const validFields =
          Array.isArray(fields) &&
          fields.length === (
            config.type === 'ratio' ? 2 : 1
          ) &&
          new Set(
            fields.map(function (field) {
              return field.code;
            })
          ).size === fields.length &&
          fields.every(function (field) {
            return (
              /^input\d+$/.test(field.code) &&
              String(field.label || '').trim()
            );
          });

        const validCalculation =
          ['direct', 'ratio'].includes(config.type) &&
          fields.some(function (field) {
            return field.code === config.numerator;
          }) &&
          (
            config.type !== 'ratio' ||
            (
              fields.some(function (field) {
                return field.code === config.denominator;
              }) &&
              config.numerator !== config.denominator
            )
          ) &&
          [1, 100].includes(Number(config.multiplier));

        if (!validFields || !validCalculation) {
          throw new Error(
            'تحقق من حقول ومعادلة المؤشر.'
          );
        }

        item = Object.assign({}, change, {
          domainCode: 'D06',

          indicatorCode:
            'D06_C' +
            Utilities.getUuid()
              .replace(/-/g, '')
              .slice(0, 12),

          isCustom: true,
          customFields: JSON.stringify(fields),
          calculationConfig: JSON.stringify(config),

          shapes: change.unit === '%'
            ? ['number', 'battery', 'pie', 'face']
            : ['number', 'table'],

          fields: fields.map(function (field) {
            return [field.code, field.label];
          }),

          order: current.length + changes.length + 1
        });

      } else {
        item = JSON.parse(JSON.stringify(item));
      }

      if (seen.has(item.indicatorCode)) {
        throw new Error('مؤشر مكرر.');
      }

      seen.add(item.indicatorCode);

      [
        'name',
        'definition',
        'purpose',
        'measurementBasis'
      ].forEach(function (key) {
        if (typeof change[key] === 'string') {
          item[key] = change[key].trim();
        }
      });

      if (
        !item.name ||
        !item.definition ||
        !item.purpose
      ) {
        throw new Error(
          'أكمل اسم المؤشر وتعريفه وهدفه.'
        );
      }

      if (typeof change.enabled !== 'boolean') {
        throw new Error('حالة التفعيل غير صالحة.');
      }

      item.enabled = change.enabled;

      const units = Number(change.displayUnits);

      if (
        !Number.isInteger(units) ||
        units < 1 ||
        units > 4
      ) {
        throw new Error(
          'المساحة من وحدة إلى أربع وحدات.'
        );
      }

      item.displayUnits = units;
dashboardLayoutSettings_(item, change);

      item.displayOrientation =
        change.displayOrientation === 'vertical'
          ? 'vertical'
          : 'horizontal';

      if (!dashboardShapeOptions_(item).includes(change.displayShape)) {
        throw new Error('شكل عرض غير مناسب.');
      }

      item.displayShape = change.displayShape;

      if (item.isCustom) {
        item.performanceDirection =
          change.performanceDirection === 'lower'
            ? 'lower'
            : 'higher';
      }

      ['target', 'tolerancePercent'].forEach(
        function (key) {
          item[key] = item.type === 'إحصائية'
            ? ''
            : financeNumber_(change[key], key, false);
        }
      );

      if (
        item.indicatorCode === 'PM02' &&
        item.target !== '' &&
        item.target > 100
      ) {
        throw new Error(
          'المستهدف لا يتجاوز 100%.'
        );
      }

      changes.push(item);
    });

    projectsWrite_(
      financeRegistry_(book),
      changes
    );

    return Object.assign(
      { success: true },
      projectsLoadSettings_(book)
    );
  });
}


/* البيانات الشهرية. */

function projectsDataSheet_(book) {
  let sheet = book.getSheetByName('ProjectsData');

  if (!sheet) {
    sheet = book.insertSheet('ProjectsData');
  }

  const headers = [
    'period',
    'indicatorCode',
    'dataJSON',
    'updatedAt'
  ];

  financeEnsureGrid_(sheet, 2, 4);

  if (!sheet.getLastRow()) {
    sheet.getRange(1, 1, 1, 4).setValues([headers]);

  } else {
    const actual = sheet.getRange(
      1, 1, 1, 4
    ).getValues()[0];

    if (actual.some(function (header, index) {
      return header !== headers[index];
    })) {
      throw new Error(
        'عناوين ProjectsData غير مطابقة.'
      );
    }
  }

  return sheet;
}


function projectsReadData_(book) {
  const sheet = projectsDataSheet_(book);

  const rows = sheet.getLastRow() > 1
    ? sheet.getRange(
        2,
        1,
        sheet.getLastRow() - 1,
        4
      ).getValues()
    : [];

  const months = {};

  rows.forEach(function (row) {
    if (row.every(function (value) {
      return value === '';
    })) {
      return;
    }

    const period = financePeriod_(
      row[0],
      book.getSpreadsheetTimeZone()
    );

    const code = String(row[1]);

    if (
      !period ||
      !/^(PM0[1-7]|D06_C[A-Za-z0-9]+)$/.test(code)
    ) {
      throw new Error('سجل مشاريع غير صالح.');
    }

    if (!months[period]) {
      months[period] = {};
    }

    if (
      Object.prototype.hasOwnProperty.call(
        months[period],
        code
      )
    ) {
      throw new Error(
        'سجل مؤشر مكرر في ProjectsData.'
      );
    }

    const data = financeParse_(
      row[2],
      {},
      'بيانات المشاريع'
    );

    if (
      !data ||
      typeof data !== 'object' ||
      Array.isArray(data)
    ) {
      throw new Error(
        'بيانات مشاريع غير صالحة.'
      );
    }

    months[period][code] = data;
  });

  return {
    sheet: sheet,
    rows: rows,
    months: months
  };
}


function getProjectsData() {
  return financeWithLock_(function () {
    const book = SpreadsheetApp.openById(
      APP_CONFIG.SPREADSHEET_ID
    );

    return {
      months: projectsReadData_(book).months
    };
  });
}


function projectsNormalizeData_(item, source) {
  function number(value, label, required, integer) {
    if (
      value === '' ||
      value === null ||
      value === undefined
    ) {
      if (required) {
        throw new Error('أكمل ' + label);
      }

      return null;
    }

    if (
      typeof value !== 'number' &&
      typeof value !== 'string'
    ) {
      throw new Error(
        'قيمة غير صالحة: ' + label
      );
    }

    const result = Number(value);

    if (
      !Number.isFinite(result) ||
      result < 0 ||
      (integer && !Number.isInteger(result))
    ) {
      throw new Error(
        'قيمة غير صالحة: ' + label
      );
    }

    return result;
  }

  const output = {};

  // PM06: كل خطر بمشروعه واسمه ومستواه؛ ويتكرر الاسم في مشاريع مختلفة (التحقق من المشروع في projectsPrepareRosterData_).
  if (item.indicatorCode === 'PM06') {
    const risks = source.risks === undefined ? [] : source.risks;
    const seen = new Set();

    if (!Array.isArray(risks) || risks.length > 100) {
      throw new Error('القائمة لا تتجاوز 100 خطر.');
    }

    output.risks = risks.map(function (row) {
      if (!row || typeof row !== 'object' || Array.isArray(row)) {
        throw new Error('بيانات خطر غير صالحة.');
      }

      const projectId = String(row.projectId || '');
      const name = String(row.name || '').trim();
      const severity = String(row.severity || '');

      if (!projectId || projectId.length > 2000) {
        throw new Error('اختر مشروع الخطر.');
      }

      if (!name || name.length > 180) {
        throw new Error('أكمل اسم الخطر بما لا يتجاوز 180 حرفاً.');
      }

      if (!['low', 'medium', 'high'].includes(severity)) {
        throw new Error('اختر مستوى خطورة: ' + name);
      }

      const key = projectId + '|' + name.normalize('NFC').replace(/\s+/g, ' ').toLowerCase();

      if (seen.has(key)) {
        throw new Error('خطر مكرر في المشروع نفسه: ' + name);
      }

      seen.add(key);

      return {
        projectId: projectId,
        name: name,
        severity: severity
      };
    });

    return output;
  }

  if (item.listConfig) {
    const config = item.listConfig;

    const rows = source[config.property] === undefined
      ? []
      : source[config.property];

    const names = new Set();

    if (!Array.isArray(rows) || rows.length > 100) {
      throw new Error(
        'القائمة لا تتجاوز 100 مشروع.'
      );
    }

    output[config.property] = rows.map(
      function (row) {
        if (
          !row ||
          typeof row !== 'object' ||
          Array.isArray(row)
        ) {
          throw new Error(
            'بيانات مشروع غير صالحة.'
          );
        }

        const result = {};

        config.fields.forEach(function (field) {
          if (field.type === 'number') {
            result[field.key] = number(
              row[field.key],
              field.label,
              true,
              false
            );

            if (
              field.max !== undefined &&
              result[field.key] > field.max
            ) {
              throw new Error(
                field.label +
                ' لا يتجاوز ' +
                field.max
              );
            }

          } else if (field.type === 'select') {
            const valid = field.options.some(
              function (option) {
                return (
                  option[0] &&
                  option[0] === row[field.key]
                );
              }
            );

            if (!valid) {
              throw new Error(
                'اختر حالة المشروع.'
              );
            }

            result[field.key] = row[field.key];

          } else {
            result[field.key] =
              String(row[field.key] || '').trim();

            if (
              !result[field.key] ||
              result[field.key].length > 180
            ) {
              throw new Error(
                'أكمل اسم المشروع بما لا يتجاوز 180 حرفاً.'
              );
            }
          }
        });

        const nameKey = result.name
          .normalize('NFC')
          .replace(/\s+/g, ' ')
          .toLowerCase();

        if (names.has(nameKey)) {
          throw new Error(
            'اسم مشروع مكرر: ' + result.name
          );
        }

        names.add(nameKey);

        return result;
      }
    );

  } else {
    (item.fields || []).forEach(function (field) {
      output[field[0]] = number(
        source[field[0]],
        field[1],
        false,
        item.indicatorCode === 'PM04' &&
          field[0] === 'count'
      );
    });
  }

  return output;
}


function saveProjectsIndicatorData(payload) {
  if (
    !payload ||
    payload.domainCode !== 'D06' ||
    !payload.data ||
    typeof payload.data !== 'object' ||
    Array.isArray(payload.data) ||
    !payload.expectedData ||
    typeof payload.expectedData !== 'object' ||
    Array.isArray(payload.expectedData)
  ) {
    throw new Error('طلب حفظ غير صالح.');
  }

  return financeWithLock_(function () {
    if (
      !financeEntryPeriods_().includes(payload.period)
    ) {
      throw new Error(
        'الإدخال متاح للشهر الحالي والسابق فقط.'
      );
    }

    const book = SpreadsheetApp.openById(
      APP_CONFIG.SPREADSHEET_ID
    );

    const item = projectsLoadSettings_(book)
      .indicators.find(function (indicator) {
        return (
          indicator.indicatorCode ===
          payload.indicatorCode
        );
      });

    if (!item || !item.enabled) {
      throw new Error(
        'المؤشر غير معروف أو معطل.'
      );
    }

    if (item.derived) {
      throw new Error(
        'هذا المؤشر يُحتسب تلقائياً ولا يقبل إدخال بيانات مستقلة.'
      );
    }

    const state = projectsReadData_(book);

    const previous =
      (state.months[payload.period] || {})[
        item.indicatorCode
      ] || {};

    if (
      unifiedCanonical_(previous) !==
      unifiedCanonical_(payload.expectedData)
    ) {
      throw new Error(
        'تغيرت بيانات البطاقة. حدّث البيانات ثم أعد المحاولة.'
      );
    }

          const data = projectsPrepareRosterData_(
      item,
      payload,
      state.months[payload.period] || {}
    );

    if (
      item.indicatorCode === 'PM05' &&
      data.invoiced !== null &&
      data.collected !== null &&
      data.collected > data.invoiced
    ) {
      throw new Error(
        'المبالغ المحصلة لا يمكن أن تتجاوز المبالغ المفوترة.'
      );
    }

    const json = JSON.stringify(data);
    const updatedAt = new Date().toISOString();

    if (json.length > 45000) {
      throw new Error(
        'حجم بيانات البطاقة يتجاوز سعة التخزين.'
      );
    }

    const index = state.rows.findIndex(
      function (row) {
        return (
          financePeriod_(
            row[0],
            book.getSpreadsheetTimeZone()
          ) === payload.period &&
          row[1] === item.indicatorCode
        );
      }
    );

    const rowNumber = index < 0
      ? state.sheet.getLastRow() + 1
      : index + 2;

    financeEnsureGrid_(
      state.sheet,
      rowNumber,
      4
    );

    state.sheet.getRange(
      rowNumber,
      1,
      1,
      4
    ).setValues([[
      "'" + payload.period,
      item.indicatorCode,
      json,
      updatedAt
    ]]);

    SpreadsheetApp.flush();

    return {
      success: true,
      period: payload.period,
      indicatorCode: item.indicatorCode,
      data: data,
      updatedAt: updatedAt
    };
  });
}

function projectsPrepareRosterData_(
  item,
  payload,
  month
) {
  function nameKey(name) {
    return String(name || '')
      .trim()
      .normalize('NFC')
      .replace(/\s+/g, ' ')
      .toLowerCase();
  }

  function projectId(row) {
    return String(row.projectId || '') ||
      'legacy:' + encodeURIComponent(nameKey(row.name));
  }

  const code = item.indicatorCode;
  let source = payload.data;

  if (['PM02', 'PM03'].includes(code)) {
    const masterData = month.PM01 || {};

    if (
      !payload.expectedRoster ||
      unifiedCanonical_(masterData) !==
        unifiedCanonical_(payload.expectedRoster)
    ) {
      throw new Error(
        'تغيرت قائمة المشاريع. حدّث البيانات ثم افتح البطاقة مجدداً.'
      );
    }

    const master = Array.isArray(masterData.projects)
      ? masterData.projects
      : [];

    const submitted = Array.isArray(source.projects)
      ? source.projects
      : [];

    if (submitted.length !== master.length) {
      throw new Error(
        'إضافة المشاريع وحذفها متاحان من بطاقة حالة المشاريع فقط.'
      );
    }

    const byId = new Map();

    submitted.forEach(function (row) {
      if (
        !row ||
        typeof row !== 'object' ||
        Array.isArray(row)
      ) {
        throw new Error('بيانات مشروع غير صالحة.');
      }

      const id = String(row.projectId || '');

      if (!id || byId.has(id)) {
        throw new Error(
          'معرّف مشروع غير صالح أو مكرر.'
        );
      }

      byId.set(id, row);
    });

    source = {
      projects: master.map(function (project) {
        const id = projectId(project);
        const submittedRow = byId.get(id);

        if (!submittedRow) {
          throw new Error(
            'قائمة المشاريع لا تطابق بطاقة حالة المشاريع.'
          );
        }

        return Object.assign({}, submittedRow, {
          projectId: id,
          name: project.name
        });
      })
    };
  }

  const normalized = projectsNormalizeData_(
    item,
    source
  );

  if (code === 'PM06') {
    const masterRows = Array.isArray((month.PM01 || {}).projects)
      ? month.PM01.projects
      : [];
    const known = new Set(masterRows.map(projectId));

    normalized.risks.forEach(function (risk) {
      if (!known.has(risk.projectId)) {
        throw new Error(
          'مشروع الخطر «' + risk.name + '» غير موجود في بطاقة حالة المشاريع لهذا الشهر.'
        );
      }
    });

    return normalized;
  }

  if (['PM01', 'PM02', 'PM03'].includes(code)) {
    const sourceRows = Array.isArray(source.projects)
      ? source.projects
      : [];

    const usedIds = new Set();

    normalized.projects.forEach(function (row, index) {
      const id = projectId(sourceRows[index]);

      if (
        !id ||
        id.length > 2000 ||
        usedIds.has(id)
      ) {
        throw new Error(
          'معرّف مشروع غير صالح أو مكرر.'
        );
      }

      usedIds.add(id);
      row.projectId = id;
    });
  }

  return normalized;
}

function dashboardLayoutSettings_(item, source) {
  const hasWidth =
    source.displayWidth !== undefined &&
    source.displayWidth !== null &&
    source.displayWidth !== '';

  const hasHeight =
    source.displayHeight !== undefined &&
    source.displayHeight !== null &&
    source.displayHeight !== '';

  if (hasWidth !== hasHeight) {
    throw new Error('يجب تحديد العرض والارتفاع معاً.');
  }

  let width;
  let height;

  if (hasWidth && hasHeight) {
    width = Number(source.displayWidth);
    height = Number(source.displayHeight);
  } else {
    const units = Math.max(
      1,
      Math.min(
        4,
        Math.trunc(Number(source.displayUnits) || 1)
      )
    );

    const vertical =
      source.displayOrientation === 'vertical';

    width = vertical ? 1 : units;
    height = vertical ? units : 1;
  }

  if (
    !Number.isInteger(width) ||
    !Number.isInteger(height) ||
    width < 1 ||
    width > 4 ||
    height < 1 ||
    height > 4
  ) {
    throw new Error(
      'العرض والارتفاع يجب أن يكون كل منهما من 1 إلى 4 وحدات.'
    );
  }

  item.displayWidth = width;
  item.displayHeight = height;

  return item;
}

function saveDashboardOrder(payload) {
const supported = [
  'D01', 'D02', 'D03', 'D04', 'D05', 'D06', 'D07', 'D08', 'D09', 'D10', 'D11', 'D12', 'D13'
];

  if (
    !payload ||
    !supported.includes(payload.domainCode) ||
    !Array.isArray(payload.order) ||
    !Array.isArray(payload.expectedOrder)
  ) {
    throw new Error('طلب ترتيب غير صالح.');
  }

    if (payload.domainCode === 'D09') {
    return saveStrategyDashboardOrder_(payload);
  }

  // القراءة أولاً لإضافة المؤشرات القياسية الناقصة إن وجدت.
  const settings = getIndicatorSettings(payload.domainCode);
  const indicators = settings.indicators || [];

  const codes = indicators.map(function (item) {
    return item.indicatorCode;
  });

  const supplied = payload.order;

  if (
    supplied.length !== codes.length ||
    new Set(supplied).size !== supplied.length ||
    supplied.some(function (code) {
      return typeof code !== 'string' || !codes.includes(code);
    })
  ) {
    throw new Error(
      'تغيرت قائمة المؤشرات. حدّث الصفحة ثم أعد ترتيبها.'
    );
  }

  return financeWithLock_(function () {
    const book = SpreadsheetApp.openById(
      APP_CONFIG.SPREADSHEET_ID
    );

    const sheet = book.getSheetByName('Indicators');

    if (!sheet || sheet.getLastRow() < 2) {
      throw new Error('سجل المؤشرات غير موجود.');
    }

    const values = sheet.getDataRange().getValues();
    const headers = values[0];

    const domainColumn = headers.indexOf('domainCode');
    const codeColumn = headers.indexOf('indicatorCode');
    let orderColumn = headers.indexOf('order');

    if (domainColumn < 0 || codeColumn < 0) {
      throw new Error('عناوين سجل المؤشرات غير مكتملة.');
    }

    const stored = new Map();

    values.slice(1).forEach(function (row) {
      if (row[domainColumn] !== payload.domainCode) return;

      const code = row[codeColumn];

      if (stored.has(code)) {
        throw new Error('كود مؤشر مكرر في سجل المؤشرات.');
      }

      stored.set(code, row);
    });

    const current = indicators.map(function (item, index) {
      const row = stored.get(item.indicatorCode);

      if (!row) {
        throw new Error(
          'أحد المؤشرات غير موجود في سجل الحفظ.'
        );
      }

      const storedOrder = orderColumn >= 0
        ? row[orderColumn]
        : '';

      const value =
        storedOrder === '' ||
        storedOrder === null ||
        storedOrder === undefined
          ? item.order
          : storedOrder;

      return {
        code: item.indicatorCode,
        order: Number(value) || 999,
        index: index
      };
    });

    current.sort(function (first, second) {
      return first.order - second.order ||
        first.index - second.index;
    });

    const currentOrder = current.map(function (item) {
      return item.code;
    });

    if (
      JSON.stringify(currentOrder) !==
      JSON.stringify(payload.expectedOrder)
    ) {
      throw new Error(
        'تغير ترتيب البطاقات منذ فتح النافذة. ' +
        'ألغِ المعاينة وحدّث البيانات ثم أعد المحاولة.'
      );
    }

    if (orderColumn < 0) {
      orderColumn = headers.length;

      if (sheet.getMaxColumns() < orderColumn + 1) {
        sheet.insertColumnsAfter(
          sheet.getMaxColumns(),
          orderColumn + 1 - sheet.getMaxColumns()
        );
      }

      sheet.getRange(1, orderColumn + 1)
        .setValue('order');
    }

    const positions = new Map(
      supplied.map(function (code, index) {
        return [code, index + 1];
      })
    );

    const output = values.slice(1).map(function (row) {
      if (
        row[domainColumn] === payload.domainCode &&
        positions.has(row[codeColumn])
      ) {
        return [positions.get(row[codeColumn])];
      }

      return [
        row[orderColumn] === undefined
          ? ''
          : row[orderColumn]
      ];
    });

    // كتابة عمود الترتيب فقط.
    sheet.getRange(
      2,
      orderColumn + 1,
      output.length,
      1
    ).setValues(output);

    SpreadsheetApp.flush();

    return {
      success: true,
      domainCode: payload.domainCode,
      order: supplied
    };
  });
}

function strategyCardOrder_(config) {
  const standardCodes = [
    'ST01', 'ST02', 'ST03', 'ST04', 'ST05', 'ST06', 'ST07'
  ];

  const customCodes = (config.cards || [])
    .filter(function (card) {
      return card.isCustom === true;
    })
    .map(function (card) {
      return card.indicatorCode;
    });

  const availableCodes = standardCodes.concat(customCodes);
  const savedOrder = Array.isArray(config.cardOrder)
    ? config.cardOrder
    : [];

  const order = savedOrder.filter(function (code) {
    return availableCodes.includes(code);
  });

  availableCodes.forEach(function (code) {
    if (!order.includes(code)) order.push(code);
  });

  return order;
}

function saveStrategyDashboardOrder_(payload) {
  const lock = tenantLock_('strategy');
  lock.waitLock(30000);

  try {
    const sheets = strategyEnsureSheets_();
    const config = strategyReadConfig_();
    const currentOrder = strategyCardOrder_(config);
    const supplied = payload.order;

    if (
      JSON.stringify(payload.expectedOrder) !==
      JSON.stringify(currentOrder)
    ) {
      throw new Error(
        'تغير ترتيب البطاقات منذ فتح النافذة. حدّث الصفحة ثم أعد المحاولة.'
      );
    }

    if (
      supplied.length !== currentOrder.length ||
      new Set(supplied).size !== supplied.length ||
      supplied.some(function (code) {
        return !currentOrder.includes(code);
      })
    ) {
      throw new Error('قائمة ترتيب بطاقات الاستراتيجية غير صالحة.');
    }

    sheets.setup.getRange(2, 1, 1, 2).setValues([
      [
        JSON.stringify({
          goals: config.goals,
          cards: config.cards,
          cardOrder: supplied
        }),
        new Date()
      ]
    ]);

    SpreadsheetApp.flush();

    return {
      success: true,
      order: supplied
    };
  } finally {
    lock.releaseLock();
  }
}

function financeInputSchema_(item) {
  item.targetAllowNegative =
    item.indicatorCode === 'FI03';

  item.inputFields = (item.fields || []).map(
    function (field) {
      return {
        key: field[0],
        label: field[1],
        type: 'number',

        allowNegative: [
          'FI01',
          'FI02'
        ].includes(item.indicatorCode),

        integer:
          item.indicatorCode === 'FI06' ||
          (
            item.indicatorCode === 'FI10' &&
            field[0] === 'requests'
          )
      };
    }
  );

  if (item.indicatorCode === 'FI03') {
    item.inputFields = [
      {
        key: 'actual',
        label: 'الفعلي من بطاقة المصروفات / ريال',
        type: 'number',
        readOnly: true,
        allowNegative: true,

        source: item.actualFromList
          ? {
              indicatorCode: 'FI02',
              listProperty: 'items',
              field: 'amount'
            }
          : {
              indicatorCode: 'FI02',
              fields: [
                'administrative',
                'operating'
              ]
            }
      },
      {
        key: 'budget',
        label: 'الموازنة الإجمالية / ريال',
        type: 'number',

        legacySum: {
          property: 'items',
          key: 'budget'
        }
      }
    ];
  }

  if (item.indicatorCode === 'FI05') {
    item.inputFields = [
      {
        key: 'closed',
        label: 'هل اكتمل الإقفال؟',
        type: 'boolean'
      },
      {
        key: 'closingDate',
        label: 'تاريخ الإقفال',
        type: 'date',

        dependsOn: {
          key: 'closed',
          value: true
        },

        required: true,
        clearWhenDisabled: true
      }
    ];
  }

  if (item.listConfig) {
    item.listConfig.fields =
      item.listConfig.fields.map(function (field) {
        return Object.assign({},field,{
          required: true,

          allowNegative:
            item.indicatorCode === 'FI07' &&
            field.key === 'balance'
        });
      });
  }

  return item;
}

function itSpecs_() {
  const count = (key,label) => ({
    key:key,label:label,type:'number',integer:true
  });

  const list = (property,fields) => ({
    property:property,maxRows:100,fields:fields
  });

  const name = {
    key:'name',label:'الاسم',type:'text'
  };

  const rows = [
    {
      indicatorCode:'IT01',
      name:'التذاكر والطلبات',
      type:'مؤشر أداء',
      definition:'متابعة إجمالي تذاكر الشهر والمنفذ والمفتوح والمتأخر.',
      purpose:'متابعة الإنجاز والتراكم.',
      unit:'%',
      performanceDirection:'higher',
      shapes:['donut'],

      fields:[
        ['pending','المفتوحة بنهاية الشهر'],
        ['overdue','المتأخرة من المفتوحة']
      ],

      dependencies:['IT02'],

      inputFields:[
        {
          key:'total',
          label:'إجمالي تذاكر الشهر من الفئات',
          type:'number',
          readOnly:true,

          source:{
            indicatorCode:'IT02',
            listProperty:'categories',
            field:'count'
          }
        },

        count('pending','المفتوحة بنهاية الشهر'),
        count('overdue','المتأخرة من المفتوحة')
      ],

      formula:'المنفذ = الإجمالي − المفتوح. نسبة الإنجاز = المنفذ ÷ الإجمالي × 100.',
      measurementBasis:'فئات الشهر تشمل جميع تذاكره، بما فيها المرحّلة إليه. المغلقة والمفتوحة مجموعتان من الإجمالي نفسه.'
    },

    {
      indicatorCode:'IT02',
      name:'فئات التذاكر',
      type:'إحصائية',
      definition:'توزيع جميع تذاكر الشهر حسب المشكلة أو الخدمة.',
      purpose:'إظهار توزيع عبء العمل وتوفير إجمالي البطاقة الأولى.',
      unit:'تذكرة / %',
      performanceDirection:'none',
      shapes:['donut','columns','table'],
      fields:[],

      listConfig:list('categories',[
        name,
        count('count','عدد التذاكر')
      ]),

      formula:'الإجمالي = مجموع الفئات. نسبة الفئة = عددها ÷ الإجمالي × 100.',
      measurementBasis:'جميع تذاكر الشهر؛ كل تذكرة في فئة واحدة فقط.'
    },

    {
      indicatorCode:'IT03',
      name:'الالتزام بمستوى الخدمة SLA',
      type:'مؤشر أداء',
      definition:'قياس الالتزام بمدة إغلاق التذاكر المعتمدة.',
      purpose:'متابعة الالتزام بمستوى الخدمة.',
      unit:'%',
      performanceDirection:'higher',
      shapes:['number','battery','pie'],

      fields:[
        ['closed','المغلقة الخاضعة للاتفاقية'],
        ['onTime','المغلق منها ضمن المدة']
      ],

      formula:'المغلقة ضمن المدة ÷ المغلقة الخاضعة للاتفاقية × 100.',
      measurementBasis:'التذاكر المغلقة خلال الشهر والخاضعة لاتفاقية مستوى الخدمة.'
    },

    {
      indicatorCode:'IT04',
      name:'متوسط زمن حل التذاكر',
      type:'مؤشر أداء',
      definition:'متوسط ساعات معالجة التذاكر المغلقة.',
      purpose:'متابعة سرعة المعالجة.',
      unit:'ساعة',
      performanceDirection:'lower',
      shapes:['number'],

      fields:[
        ['totalHours','مجموع ساعات المعالجة'],
        ['closed','عدد التذاكر المغلقة']
      ],

      formula:'مجموع ساعات المعالجة ÷ عدد المغلقة.',
      measurementBasis:'المغلقة خلال الشهر؛ من التسجيل إلى الإغلاق وفق أساس ساعات موحد.'
    },

    {
      indicatorCode:'IT05',
      name:'وقت توقف الأنظمة',
      type:'مؤشر أداء',
      definition:'ساعات التوقف غير المخطط للأنظمة.',
      purpose:'متابعة الانقطاعات التقنية.',
      unit:'ساعة',
      performanceDirection:'lower',
      shapes:['columns','table'],
      fields:[],

      listConfig:list('systems',[
        name,
        {
          key:'hours',
          label:'ساعات التوقف غير المخطط',
          type:'number'
        }
      ]),

      formula:'مجموع ساعات التوقف لكل الأنظمة.',
      measurementBasis:'خلال الشهر؛ ساعة توقف لنظامين تساوي ساعتَي نظام، دون تكرار الفترة للنظام نفسه.'
    },

    {
      indicatorCode:'IT06',
      name:'نجاح النسخ الاحتياطي',
      type:'مؤشر أداء',
      definition:'نسبة عمليات النسخ المكتملة بنجاح.',
      purpose:'متابعة موثوقية النسخ الاحتياطي.',
      unit:'%',
      performanceDirection:'higher',
      shapes:['number','battery','pie'],

      fields:[
        ['scheduled','العمليات المجدولة'],
        ['successful','الناجحة منها']
      ],

      formula:'الناجحة ÷ المجدولة × 100.',
      measurementBasis:'العمليات المجدولة خلال الشهر؛ غير المنفذة غير ناجحة، وإعادة المحاولة ليست عملية مجدولة إضافية.'
    },

    {
      indicatorCode:'IT07',
      name:'الحوادث الأمنية',
      type:'إحصائية',
      definition:'الحوادث المسجلة خلال الشهر والمفتوحة بنهايته.',
      purpose:'متابعة الحوادث غير المغلقة.',
      unit:'حادثة',
      performanceDirection:'none',
      shapes:['numbers','table'],

      fields:[
        ['incidents','الحوادث خلال الشهر'],
        ['open','المفتوحة بنهاية الشهر']
      ],

      formula:'عرض العددين مباشرة.',
      measurementBasis:'المسجلة خلال الشهر؛ المفتوحة قد تشمل حوادث من أشهر سابقة.'
    },

    {
      indicatorCode:'IT08',
      name:'المشاريع التقنية',
      type:'مؤشر أداء',
      definition:'محفظة المشاريع التقنية وحالات التنفيذ.',
      purpose:'متابعة المشاريع وفق المخطط وحالات التأخر والتعثر.',
      unit:'%',
      performanceDirection:'higher',
      shapes:['donut','table'],
      fields:[],

      listConfig:list('projects',[
        name,
        {
          key:'status',
          label:'الحالة',
          type:'select',

          options:[
            ['','اختر الحالة'],
            ['onTrack','وفق المخطط'],
            ['overdue','متأخر'],
            ['stuck','متعثر']
          ]
        }
      ]),

      formula:'المشاريع وفق المخطط ÷ إجمالي المشاريع × 100؛ مع عدد ونسبة كل حالة.',
      measurementBasis:'المشاريع القائمة بنهاية الشهر؛ حالة واحدة لكل مشروع. التعثر له الأولوية عند اجتماع التأخر والتعثر.'
    },

    {
      indicatorCode:'IT09',
      name:'رضا المستخدمين',
      type:'مؤشر أداء',
      definition:'نتيجة الرضا عن خدمات تقنية المعلومات.',
      purpose:'متابعة تجربة المستخدمين.',
      unit:'%',
      performanceDirection:'higher',
      shapes:['number','face','battery','pie'],

      fields:[
        ['satisfaction','نسبة الرضا من 100'],
        ['participants','عدد المشاركين']
      ],

      inputFields:[
        {
          key:'satisfaction',
          label:'نسبة الرضا من 100',
          type:'number',
          max:100
        },
        count('participants','عدد المشاركين')
      ],

      formula:'نسبة الرضا مدخلة مباشرة.',
      measurementBasis:'نتيجة القياس خلال الشهر، مع إظهار عدد المشاركين.'
    },

    {
      indicatorCode:'IT10',
      name:'نطاق الخدمة — Span of Services',
      type:'مؤشر أداء',
      definition:'عدد المستخدمين المشمولين بالدعم لكل موظف دعم فني.',
      purpose:'متابعة نطاق خدمة فريق الدعم.',
      unit:'مستخدم / موظف دعم',
      performanceDirection:'higher',
      shapes:['ratio'],

      fields:[
        ['users','الموظفون الذين لديهم حاسب ويشملهم الدعم'],
        ['support','موظفو الدعم الفني']
      ],

      formula:'عدد المستخدمين ÷ عدد موظفي الدعم، بصيغة 20:1.',
      measurementBasis:'بنهاية الشهر وبنطاق موحد للمستخدمين وفريق الدعم.'
    }
  ];

  return rows.map(function(spec,index) {
    const item = Object.assign({
      domainCode:'D05',
      enabled:true,
      isCustom:false,
      displayUnits:1,
      displayOrientation:'horizontal',
      displayShape:spec.shapes[0],
      target:'',
      tolerancePercent:'',
      order:index+1
    },spec);

    item.requiredData = item.listConfig
      ? item.listConfig.fields.map(f=>f.label).join('، ')
      : item.fields.map(f=>f[1]).join('، ');

    if (!item.inputFields) {
      item.inputFields = item.fields.map(function(field) {
        return {
          key:field[0],
          label:field[1],
          type:'number',
          integer:field[0] !== 'totalHours'
        };
      });
    }

    return item;
  });
}

function itWriteSettings_(registry,items) {
  items.forEach(function(item) {
    const found = registry.rows.filter(function(row) {
      return row.item.domainCode === 'D05' &&
        row.item.indicatorCode === item.indicatorCode;
    });

    if (found.length > 1) {
      throw new Error('كود مؤشر تقنية معلومات مكرر.');
    }

    const existing = found[0];

    const merged = Object.assign(
      {},
      existing ? existing.item : {},
      item
    );

    const values = registry.headers.map(function(key) {
      let value = merged[key];

      if (value === undefined || value === null) {
        return '';
      }

      if (typeof value === 'object') {
        value = JSON.stringify(value);
      }

      return typeof value === 'string'
        ? sheetText_(value)
        : value;
    });

    const rowNumber = existing
      ? existing.rowNumber
      : registry.sheet.getLastRow()+1;

    financeEnsureGrid_(
      registry.sheet,
      rowNumber,
      registry.headers.length
    );

    registry.sheet.getRange(
      rowNumber,1,1,values.length
    ).setValues([values]);
  });
}

function itLoadSettings_(book) {
  let registry = financeRegistry_(book);
  const specs = itSpecs_();

  const missing = specs.filter(function(spec) {
    return !registry.rows.some(function(row) {
      return row.item.domainCode === 'D05' &&
        row.item.indicatorCode === spec.indicatorCode;
    });
  });

  if (missing.length) {
    itWriteSettings_(registry,missing);
    registry = financeRegistry_(book);
  }

  const editable = [
    'name','definition','purpose','measurementBasis',
    'enabled','target','tolerancePercent',
    'displayUnits','displayOrientation',
    'displayWidth','displayHeight','displayShape','order'
  ];

  const indicators = specs.map(function(spec) {
    const found = registry.rows.filter(function(row) {
      return row.item.domainCode === 'D05' &&
        row.item.indicatorCode === spec.indicatorCode;
    });

    if (found.length !== 1) {
      throw new Error('سجل مؤشر تقنية معلومات مكرر أو مفقود.');
    }

    const item = financeCopy_(spec);

    editable.forEach(function(key) {
      const value = found[0].item[key];

      if (value !== undefined && value !== '') {
        item[key] = value;
      }
    });

    ['target','tolerancePercent'].forEach(function(key) {
      if (found[0].item[key] !== undefined) {
        item[key] = found[0].item[key];
      }
    });

    return item;
  });

  registry.rows.forEach(function(row) {
    if (
      row.item.domainCode !== 'D05' ||
      !/^D05_C[A-Za-z0-9]+$/.test(row.item.indicatorCode)
    ) return;

    const item = financeCopy_(row.item);

    const fields = financeParse_(
      item.customFields,[],'حقول المؤشر'
    );

    item.fields = fields.map(f=>[f.code,f.label]);

    item.inputFields = fields.map(function(field) {
      return {
        key:field.code,
        label:field.label,
        type:'number'
      };
    });

    item.shapes = item.unit === '%'
      ? ['number','battery','pie','face']
      : ['number','table'];

    item.isCustom = true;
    indicators.push(item);
  });

  const seen = new Set();

  indicators.forEach(function(item) {
    if (seen.has(item.indicatorCode)) {
      throw new Error('كود مؤشر مكرر.');
    }

    seen.add(item.indicatorCode);

    item.enabled = item.enabled === true ||
      String(item.enabled).toLowerCase() === 'true';

    item.isCustom = item.isCustom === true ||
      String(item.isCustom).toLowerCase() === 'true';

    dashboardLayoutSettings_(item,item);

    if (!dashboardShapeOptions_(item).includes(item.displayShape)) {
      item.displayShape = item.shapes[0];
    }

    if (String(item.type).startsWith('إحصائية')) {
      item.performanceDirection = 'none';
      item.target = '';
      item.tolerancePercent = '';
    }
  });

  return {
    domainCode:'D05',
    indicators:indicators
  };
}

function getITSettings() {
  return financeWithLock_(function() {
    return itLoadSettings_(
      SpreadsheetApp.openById(APP_CONFIG.SPREADSHEET_ID)
    );
  });
}

function saveITSettings(payload) {
  if (
    !payload ||
    payload.domainCode !== 'D05' ||
    !Array.isArray(payload.indicators)
  ) {
    throw new Error('إعدادات غير صالحة.');
  }

  return financeWithLock_(function() {
    const book = SpreadsheetApp.openById(
      APP_CONFIG.SPREADSHEET_ID
    );

    const current = itLoadSettings_(book).indicators;
    const seen = new Set();

    let order = Math.max(
      0,...current.map(item=>Number(item.order)||0)
    );

    const changes = payload.indicators.map(function(change) {
      let item = current.find(function(existing) {
        return existing.indicatorCode === change.indicatorCode;
      });

      if (item) {
        item = financeCopy_(item);
      } else {
        if (change.indicatorCode) {
          throw new Error('كود مؤشر غير معروف.');
        }

        item = financeCustomIndicator_(change,++order);

        item.domainCode = 'D05';

        item.indicatorCode = item.indicatorCode.replace(
          /^D04_/,'D05_'
        );

        if (item.unit === '%') {
          item.shapes = ['number','battery','pie','face'];
        }
      }

      if (seen.has(item.indicatorCode)) {
        throw new Error('مؤشر مكرر.');
      }

      seen.add(item.indicatorCode);

      [
        'name','definition','purpose','measurementBasis'
      ].forEach(function(key) {
        item[key] = financeText_(
          change[key],key,true,key === 'name' ? 180 : 4000
        );
      });

      if (typeof change.enabled !== 'boolean') {
        throw new Error('حالة تفعيل غير صالحة.');
      }

      item.enabled = change.enabled;

      const units = Number(change.displayUnits);

      if (
        !Number.isInteger(units) ||
        units < 1 ||
        units > 4
      ) {
        throw new Error('مساحة غير صالحة.');
      }

      item.displayUnits = units;

      item.displayOrientation =
        change.displayOrientation === 'vertical'
          ? 'vertical'
          : 'horizontal';

      dashboardLayoutSettings_(item,change);

      if (!dashboardShapeOptions_(item).includes(change.displayShape)) {
        throw new Error('شكل العرض غير مناسب: '+item.name);
      }

      item.displayShape = change.displayShape;

      const statistic =
        String(item.type).startsWith('إحصائية');

      item.target = statistic
        ? ''
        : financeNumber_(change.target,'المستهدف',false);

      item.tolerancePercent = statistic
        ? ''
        : financeNumber_(
            change.tolerancePercent,'هامش السماح',false
          );

      if (
        item.unit === '%' &&
        item.target !== '' &&
        item.target > 100
      ) {
        throw new Error('المستهدف النسبي لا يتجاوز 100.');
      }

      return item;
    });

    itWriteSettings_(financeRegistry_(book),changes);

    return Object.assign(
      {success:true},
      itLoadSettings_(book)
    );
  });
}

function itReadData_(book) {
  let sheet = book.getSheetByName('ITData');

  if (!sheet) {
    sheet = book.insertSheet('ITData');
  }

  const headers = [
    'period','indicatorCode','dataJSON','updatedAt'
  ];

  financeEnsureGrid_(sheet,2,4);

  if (!sheet.getLastRow()) {
    sheet.getRange(1,1,1,4).setValues([headers]);

  } else if (
    sheet.getRange(1,1,1,4).getValues()[0]
      .some((value,index)=>value !== headers[index])
  ) {
    throw new Error('عناوين ITData غير مطابقة.');
  }

  const rows = sheet.getLastRow() > 1
    ? sheet.getRange(
        2,1,sheet.getLastRow()-1,4
      ).getValues()
    : [];

  const months = {};

  rows.forEach(function(row) {
    if (row.every(value=>value === '')) return;

    const period = financePeriod_(
      row[0],book.getSpreadsheetTimeZone()
    );

    const code = String(row[1]);

    if (
      !period ||
      !/^(IT(0[1-9]|10)|D05_C[A-Za-z0-9]+)$/.test(code)
    ) {
      throw new Error('سجل ITData غير صالح.');
    }

    if (!months[period]) months[period] = {};

    if (
      Object.prototype.hasOwnProperty.call(
        months[period],code
      )
    ) {
      throw new Error('سجل بيانات مكرر.');
    }

    const value = financeParse_(
      row[2],{},'بيانات تقنية المعلومات'
    );

    if (
      !value ||
      typeof value !== 'object' ||
      Array.isArray(value)
    ) {
      throw new Error('بيانات غير صالحة.');
    }

    months[period][code] = value;
  });

  return {
    sheet:sheet,
    rows:rows,
    months:months
  };
}

function getITData() {
  return financeWithLock_(function() {
    const book = SpreadsheetApp.openById(
      APP_CONFIG.SPREADSHEET_ID
    );

    return {
      months:itReadData_(book).months
    };
  });
}

function itTicketTotal_(card) {
  if (!card || !Array.isArray(card.categories)) {
    return null;
  }

  return card.categories.reduce(
    (sum,row)=>sum+Number(row.count),0
  );
}

function itNormalizeEntry_(item,source,month) {
  function number(value,field,required) {
    if (
      value === '' ||
      value === null ||
      value === undefined
    ) {
      if (required) {
        throw new Error('أكمل '+field.label);
      }

      return null;
    }

    if (!['number','string'].includes(typeof value)) {
      throw new Error('قيمة غير صالحة.');
    }

    const result = Number(value);

    if (
      !Number.isFinite(result) ||
      result < 0 ||
      (field.integer && !Number.isInteger(result)) ||
      (field.max !== undefined && result > field.max)
    ) {
      throw new Error('قيمة غير صالحة: '+field.label);
    }

    return result;
  }

  const output = {};

  if (item.listConfig) {
    const config = item.listConfig;

    const rows = source[config.property] === undefined
      ? []
      : source[config.property];

    const names = new Set();

    if (!Array.isArray(rows) || rows.length > 100) {
      throw new Error('القائمة لا تتجاوز 100 بند.');
    }

    output[config.property] = rows.map(function(row) {
      if (
        !row ||
        typeof row !== 'object' ||
        Array.isArray(row)
      ) {
        throw new Error('بند غير صالح.');
      }

      const result = {};

      config.fields.forEach(function(field) {
        if (field.type === 'number') {
          result[field.key] = number(
            row[field.key],field,true
          );

        } else if (field.type === 'select') {
          const valid = field.options.some(function(option) {
            return option[0] && option[0] === row[field.key];
          });

          if (!valid) {
            throw new Error('اختر حالة المشروع.');
          }

          result[field.key] = row[field.key];

        } else {
          result[field.key] = financeText_(
            row[field.key],field.label,true,180
          );
        }
      });

      const name = result.name
        .normalize('NFC')
        .replace(/\s+/g,' ')
        .toLowerCase();

      if (names.has(name)) {
        throw new Error('اسم مكرر: '+result.name);
      }

      names.add(name);
      return result;
    });

  } else {
    (item.inputFields || [])
      .filter(field=>!field.readOnly)
      .forEach(function(field) {
        output[field.key] = number(
          source[field.key],field,false
        );
      });
  }

  const pairs = {
    IT01:['overdue','pending'],
    IT03:['onTime','closed'],
    IT06:['successful','scheduled']
  };

  const pair = pairs[item.indicatorCode];

  if (
    pair &&
    output[pair[0]] !== null &&
    (
      output[pair[1]] === null ||
      output[pair[0]] > output[pair[1]]
    )
  ) {
    throw new Error('القيمة الجزئية لا تتجاوز الإجمالي.');
  }

  if (
    item.indicatorCode === 'IT01' &&
    output.pending !== null
  ) {
    const total = itTicketTotal_(month.IT02);

    if (total === null) {
      throw new Error('أدخل فئات التذاكر واحفظها أولاً.');
    }

    if (output.pending > total) {
      throw new Error('المفتوحة لا تتجاوز إجمالي تذاكر الشهر.');
    }
  }

  if (
    item.indicatorCode === 'IT04' &&
    output.closed === 0 &&
    output.totalHours > 0
  ) {
    throw new Error('لا تسجل ساعات معالجة دون تذاكر مغلقة.');
  }

  if (
    item.indicatorCode === 'IT09' &&
    output.satisfaction !== null &&
    !(output.participants > 0)
  ) {
    throw new Error(
      'أدخل عدداً موجباً للمشاركين عند إدخال الرضا.'
    );
  }

  return output;
}

function saveITIndicatorData(payload) {
  if (
    !payload ||
    payload.domainCode !== 'D05' ||
    !payload.data ||
    typeof payload.data !== 'object' ||
    Array.isArray(payload.data) ||
    !payload.expectedData ||
    typeof payload.expectedData !== 'object' ||
    Array.isArray(payload.expectedData)
  ) {
    throw new Error('طلب حفظ غير صالح.');
  }

  return financeWithLock_(function() {
    if (!financeEntryPeriods_().includes(payload.period)) {
      throw new Error('الإدخال متاح للشهر الحالي والسابق فقط.');
    }

    const book = SpreadsheetApp.openById(
      APP_CONFIG.SPREADSHEET_ID
    );

    const item = itLoadSettings_(book).indicators.find(
      indicator=>indicator.indicatorCode === payload.indicatorCode
    );

    if (!item || !item.enabled) {
      throw new Error('المؤشر غير معروف أو معطل.');
    }

    const state = itReadData_(book);
    const month = state.months[payload.period] || {};
    const old = month[item.indicatorCode] || {};

    if (
      unifiedCanonical_(old) !==
      unifiedCanonical_(payload.expectedData)
    ) {
      throw new Error(
        'تغيرت بيانات البطاقة. حدّث البيانات وأعد المحاولة.'
      );
    }

    (item.dependencies || []).forEach(function(code) {
      if (
        !payload.expectedDependencies ||
        unifiedCanonical_(month[code] || {}) !==
        unifiedCanonical_(
          payload.expectedDependencies[code] || {}
        )
      ) {
        throw new Error(
          'تغيرت بيانات بطاقة ' + cardTitle_('D05', code) + ' المصدر. حدّث البيانات وأعد المحاولة.'
        );
      }
    });

       const data = itNormalizeEntry_(
      item,payload.data,month
    );

    // منع خفض إجمالي فئات التذاكر إلى أقل من عدد التذاكر المفتوحة.
    if (item.indicatorCode === 'IT02') {
      const ticketData = month.IT01 || {};
      const pendingRaw = ticketData.pending;

      if (
        pendingRaw !== null &&
        pendingRaw !== undefined &&
        pendingRaw !== ''
      ) {
        const pending = Number(pendingRaw);
        const newTotal = itTicketTotal_(data);

        if (
          !Number.isFinite(pending) ||
          newTotal === null ||
          pending > newTotal
        ) {
          throw new Error(
            'لا يمكن حفظ فئات التذاكر؛ إجماليها أقل من عدد التذاكر المفتوحة في مؤشر «التذاكر والطلبات». عدّل عدد التذاكر المفتوحة أولاً.'
          );
        }
      }
    }

    const json = JSON.stringify(data);
    const updatedAt = new Date().toISOString();

    if (json.length > 45000) {
      throw new Error('بيانات البطاقة تتجاوز سعة التخزين.');
    }

    const index = state.rows.findIndex(function(row) {
      return financePeriod_(
        row[0],book.getSpreadsheetTimeZone()
      ) === payload.period &&
        row[1] === item.indicatorCode;
    });

    const rowNumber = index < 0
      ? state.sheet.getLastRow()+1
      : index+2;

    financeEnsureGrid_(state.sheet,rowNumber,4);

    state.sheet.getRange(
      rowNumber,1,1,4
    ).setValues([[
      "'"+payload.period,
      item.indicatorCode,
      json,
      updatedAt
    ]]);

    SpreadsheetApp.flush();

    return {
      success:true,
      period:payload.period,
      indicatorCode:item.indicatorCode,
      data:data,
      updatedAt:updatedAt
    };
  });
}

/* ========================================
   المبيعات وتطوير الأعمال
======================================== */

function bdSpecs_() {
  const num = (key, label, integer) => ({
    key,
    label,
    type: 'number',
    integer: !!integer
  });

  const name = {
    key: 'name',
    label: 'الاسم',
    type: 'text'
  };

  const list = (property, fields) => ({
    property,
    fields,
    maxRows: 100
  });

  const rows = [
    {
      indicatorCode: 'BD01',
      name: 'المبيعات',
      type: 'مؤشر أداء',
      unit: 'ريال / %',

      definition:
        'متابعة المبيعات المحققة ومدى تحقيق المستهدف.',

      purpose:
        'متابعة حجم المبيعات وتحقيق الخطة.',

      fields: [
        ['sales', 'قيمة المبيعات']
      ],

      shapes: ['donut'],

      formula:
        'المبيعات ÷ المستهدف × 100.',

      measurementBasis:
        'العقود أو أوامر البيع المعتمدة خلال الشهر، بعد استبعاد الملغاة؛ وليست إيرادات محاسبية بالضرورة.',

      evaluationUnit: 'ريال'
    },

    {
      indicatorCode: 'BD02',
      name: 'الفرص التجارية',
      type: 'إحصائية',
      unit: 'فرصة / ريال',

      definition:
        'توزيع عدد وقيمة الفرص على مراحل البيع المعتمدة.',

      purpose:
        'متابعة الفرص حسب مراحلها.',

      fields: [],

      shapes: ['funnel', 'columns', 'table'],

      formula:
        'عرض العدد والقيمة لكل مرحلة وإجماليهما.',

      measurementBasis:
        'حالة الفرص بنهاية الشهر؛ كل فرصة في مرحلة واحدة، دون تصنيف إضافي.',

      fixedRoster: true,

      calculationConfig: JSON.stringify({
        roster: [
          'فرصة جديدة',
          'التأهيل',
          'تقديم العروض',
          'التفاوض',
          'تمت الترسية'
        ].map((name, i) => ({
          id: 'stage' + (i + 1),
          name
        }))
      }),

      listConfig: list('stages', [
        Object.assign({}, name, {
          readOnly: true
        }),

        num('count', 'عدد الفرص', true),
        num('amount', 'قيمة الفرص / ريال')
      ])
    },

    {
      indicatorCode: 'BD03',
      name: 'معدل تحويل الفرص',
      type: 'مؤشر أداء',
      unit: '%',

      definition:
        'قياس نجاح تحويل الفرص المحسومة إلى صفقات.',

      purpose:
        'متابعة فعالية تحويل الفرص.',

      fields: [
        ['won', 'الفرص الرابحة'],
        ['lost', 'الفرص الخاسرة']
      ],

      shapes: ['number', 'battery', 'pie'],

      formula:
        'الرابحة ÷ (الرابحة + الخاسرة) × 100.',

      measurementBasis:
        'الفرص المحسومة خلال الشهر؛ تُستبعد المفتوحة.'
    },

    {
      indicatorCode: 'BD04',
      name: 'المبيعات حسب نوع الأعمال',
      type: 'إحصائية',
      unit: 'ريال / %',

      definition:
        'إظهار مساهمة العملاء الجدد والحاليين في المبيعات.',

      purpose:
        'إظهار مصادر المبيعات.',

      fields: [
        ['newSales', 'مبيعات العملاء الجدد'],
        ['existingSales', 'مبيعات العملاء الحاليين']
      ],

      shapes: ['donut', 'columns', 'table'],

      dependencies: ['BD01'],

      formula:
        'عرض القيمتين ونسبة كل منهما؛ المجموع يطابق بطاقة المبيعات.',

      measurementBasis:
        'مبيعات الشهر؛ كل عملية تُصنف مرة واحدة.'
    },

    {
      indicatorCode: 'BD05',
      name: 'المبيعات حسب المجال أو المنطقة',
      type: 'إحصائية',
      unit: 'ريال / %',

      definition:
        'توزيع المبيعات حسب النشاط والموقع بصورة مستقلة.',

      purpose:
        'متابعة توزيع المبيعات.',

      fields: [],

      shapes: ['horizontal', 'table'],

      dependencies: ['BD01'],

      listConfig: list('items', [
        {
          key: 'group',
          label: 'التصنيف',
          type: 'select',

          options: [
            ['', 'اختر التصنيف'],
            ['field', 'مجال'],
            ['region', 'منطقة']
          ]
        },

        name,

        num('amount', 'المبيعات / ريال')
      ]),

      formula:
        'عرض مجموع ونسبة كل تصنيف مستقلاً؛ مجموع المجالات ومجموع المناطق يطابقان المبيعات كل منهما على حدة.',

      measurementBasis:
        'خلال الشهر؛ لا يُجمع التصنيفان معاً.'
    },

        {
      indicatorCode: 'BD06',
      name: 'أداء فريق المبيعات',
      type: 'مؤشر أداء',
      unit: 'ريال / %',

      definition:
        'مقارنة مبيعات الموظفين بمستهدفاتهم الشهرية.',

      purpose:
        'متابعة تحقيق الفريق وإبراز أعلى وأقل قيمة مبيعات.',

      fields: [],

      shapes: ['horizontal', 'table'],

      formula:
        'مبيعات كل موظف ÷ مستهدفه × 100. إجمالاً: مجموع المبيعات ÷ مجموع المستهدفات × 100.',

      measurementBasis:
        'خلال الشهر؛ يدخل المدير أسماء الموظفين ومستهدفاتهم ومبيعاتهم. توزع الصفقات المشتركة دون تكرار. أعلى قيمة مبيعات بالأخضر والأقل بالأحمر.',

      fixedRoster: false,

      evaluationUnit: '% تحقيق الفريق',

      listConfig: list('employees', [
        {
          key: 'name',
          label: 'اسم الموظف',
          type: 'text'
        },

        num(
          'target',
          'المستهدف / ريال'
        ),

        num(
          'sales',
          'المبيعات المحققة / ريال'
        )
      ])
    },

    {
      indicatorCode: 'BD07',
      name: 'المبيعات المتوقعة',
      type: 'إحصائية',
      unit: 'ريال',

      definition:
        'تقدير المبيعات المحتمل إغلاقها خلال الأشهر القادمة.',

      purpose:
        'متابعة التوقعات المرجحة للفرص المفتوحة.',

      fields: [],

      shapes: ['table'],

      listConfig: list('opportunities', [
        name,

        num('amount', 'قيمة الفرصة / ريال'),

        Object.assign(
          num('probability', 'احتمال الفوز %'),
          {max: 100}
        ),

        {
          key: 'closeMonth',
label: 'شهر الإغلاق المتوقع',
type: 'month'
        }
      ]),

      formula:
        'القيمة المرجحة = قيمة الفرصة × احتمال الفوز ÷ 100؛ ثم جمع القيم.',

      measurementBasis:
        'الفرص المفتوحة بنهاية شهر القياس؛ تستبعد الرابحة والخاسرة.'
    },

    {
      indicatorCode: 'BD08',
      name: 'العملاء الجدد',
      type: 'مؤشر أداء',
      unit: 'عميل / ريال',

      definition:
        'متابعة اكتساب العملاء الجدد وقيمة تعاقداتهم.',

      purpose:
        'متابعة نمو قاعدة العملاء.',

      fields: [
        ['customers', 'عدد العملاء الجدد'],
        ['amount', 'قيمة التعاقد / ريال']
      ],

      shapes: ['number'],

      formula:
        'عرض العدد وقيمة التعاقد مباشرة؛ التقييم حسب العدد.',

      evaluationUnit: 'عميل',

      measurementBasis:
        'أول عقد معتمد خلال الشهر؛ العميل يُحسب مرة واحدة.'
    },

    {
      indicatorCode: 'BD09',
      name: 'متوسط المبيعات لكل موظف مبيعات',
      type: 'مؤشر أداء',
      unit: 'ريال / موظف',

      definition:
        'متابعة إنتاجية موظفي المبيعات مقارنة بالمستهدف.',

      purpose:
        'متابعة متوسط المبيعات للفرد.',

      fields: [
        ['headcount', 'عدد موظفي المبيعات']
      ],

      shapes: ['number'],

      dependencies: ['BD01'],

      inputFields: [
        {
          key: 'sales',
          label: 'إجمالي المبيعات من البطاقة الأولى',
          type: 'number',
          readOnly: true,

          source: {
            indicatorCode: 'BD01',
            fields: ['sales']
          }
        },

        num(
          'headcount',
          'عدد موظفي المبيعات',
          true
        )
      ],

      formula:
        'إجمالي المبيعات من البطاقة الأولى ÷ عدد موظفي المبيعات.',

      measurementBasis:
        'مبيعات الشهر وعدد موظفي المبيعات للشهر نفسه.',

      evaluationUnit: 'ريال / موظف'
    }
  ];

  return rows.map((r, i) => Object.assign({
    domainCode: 'D07',
    enabled: true,
    isCustom: false,

    performanceDirection:
      r.type === 'إحصائية' ? 'none' : 'higher',

    target: '',
    tolerancePercent: '',

    order: i + 1,

    displayUnits: 1,
    displayOrientation: 'horizontal',
    displayWidth: 1,
    displayHeight: 1,
    displayShape: r.shapes[0],

    requiredData:
      (r.fields || []).map(f => f[1]).join('، '),

    inputFields:
      (r.fields || []).map(f => num(
        f[0],
        f[1],
        ['won', 'lost', 'customers', 'headcount']
          .includes(f[0])
      ))
  }, r));
}


/*
 * «تنمية الموارد المالية» للجمعيات (TN13): لا تدخل في bdSpecs_، فلا تصل إلى القطاع الخاص؛ تضيفها طبقة الجمعيات
 * (web/app/api.js) إلى bdSpecs_ عند منشأة جمعية. override: تعديل على مؤشر قائم بالرمز نفسه، والباقي مؤشرات جديدة.
 */
function bdNonprofitSpecs_() {
  const num = (key, label, integer) => ({ key: key, label: label, type: 'number', integer: !!integer });
  const name = (label) => ({ key: 'name', label: label, type: 'text' });
  const list = (property, fields, extra) => Object.assign({ property: property, fields: fields, maxRows: 100 }, extra || {});

  const overrides = [
    { indicatorCode: 'BD01', override: true,
      name: 'التبرعات والمنح المحققة مقابل المستهدف',
      definition: 'متابعة التبرعات والمنح المحققة ومدى تحقيق المستهدف.',
      purpose: 'متابعة حجم الموارد المحققة وتحقيق الخطة.',
      formula: 'المحقق ÷ المستهدف × 100.',
      measurementBasis: 'التبرعات والمنح المستلمة خلال الشهر.',
      requiredData: 'قيمة التبرعات والمنح المحققة.',
      fields: [['sales', 'قيمة التبرعات والمنح المحققة / ريال']],
      inputFields: [num('sales', 'قيمة التبرعات والمنح المحققة / ريال')] },

    { indicatorCode: 'BD02', override: true,
      name: 'طلبات المنح حسب المرحلة',
      unit: 'طلب / ريال', // TM5
      definition: 'توزيع عدد وقيمة طلبات المنح على مراحلها.',
      purpose: 'متابعة طلبات المنح حسب مراحلها.',
      formula: 'عرض العدد والقيمة لكل مرحلة وإجماليهما.',
      measurementBasis: 'حالة طلبات المنح بنهاية الشهر؛ كل طلب في مرحلة واحدة.',
      calculationConfig: JSON.stringify({
        roster: ['مقدمة', 'قيد الدراسة', 'مقبولة', 'مرفوضة'].map((stage, i) => ({ id: 'stage' + (i + 1), name: stage }))
      }),
      // TM6: المراحل الأربع ثابتة (لا تُزال ولا تُرتَّب ولا تُعدَّل أسماؤها)، لأن BD03 تُحسب من «مقبولة» و«مرفوضة».
      lockedRoster: ['مقدمة', 'قيد الدراسة', 'مقبولة', 'مرفوضة'].map((stage, i) => ({ id: 'stage' + (i + 1), name: stage })),
      listConfig: list('stages', [
        Object.assign(name('المرحلة'), { readOnly: true }),
        num('count', 'عدد الطلبات', true),
        num('amount', 'قيمة الطلبات / ريال')
      ]) },

    { indicatorCode: 'BD03', override: true,
      name: 'نسبة قبول طلبات المنح',
      definition: 'نسبة طلبات المنح المقبولة من الطلبات المحسومة.',
      purpose: 'متابعة فعالية إعداد طلبات المنح.',
      formula: 'المقبولة ÷ (المقبولة + المرفوضة) × 100.',
      measurementBasis: 'الطلبات المقبولة والمرفوضة في «طلبات المنح حسب المرحلة» للشهر نفسه؛ تُستبعد قيد الدراسة.',
      // TM2: يُقرأ من مرحلتي «مقبولة» و«مرفوضة» في BD02 دون تكرار الإدخال؛ ويُدخل له المستهدف وهامش السماح فقط.
      requiredData: 'تُقرأ من عدد الطلبات المقبولة والمرفوضة في BD02.',
      fields: [], inputFields: [], derived: true },

    { indicatorCode: 'BD04', override: true,
      name: 'التبرعات من متبرعين جدد مقابل متكررين',
      definition: 'إظهار مساهمة المتبرعين الجدد والمتكررين في التبرعات.',
      purpose: 'قياس الاحتفاظ بالمتبرعين ومصادر النمو.',
      formula: 'عرض القيمتين ونسبة كل منهما؛ المجموع يطابق بطاقة التبرعات والمنح.',
      measurementBasis: 'تبرعات الشهر؛ كل تبرع يُصنف مرة واحدة.',
      requiredData: 'تبرعات المتبرعين الجدد، تبرعات المتبرعين المتكررين.',
      messages: {
        salesFirst: 'أدخل التبرعات والمنح المحققة للشهر (البطاقة الأولى) واحفظها أولاً.',
        groupTotal: 'مجموع التصنيف يجب أن يطابق التبرعات والمنح المحققة في البطاقة الأولى.',
        bothTypes: 'أكمل تبرعات المتبرعين الجدد والمتكررين.'
      },
      fields: [['newSales', 'تبرعات المتبرعين الجدد'], ['existingSales', 'تبرعات المتبرعين المتكررين']],
      inputFields: [num('newSales', 'تبرعات المتبرعين الجدد'), num('existingSales', 'تبرعات المتبرعين المتكررين')] },

    { indicatorCode: 'BD05', override: true,
      name: 'التبرعات حسب المصدر والقناة',
      definition: 'توزيع التبرعات حسب المصدر والقناة بصورة مستقلة.',
      purpose: 'معرفة القنوات والمصادر الأكثر إسهاماً.',
      formula: 'عرض مجموع ونسبة كل بند؛ مجموع المصادر ومجموع القنوات يطابقان التبرعات كل منهما على حدة.',
      measurementBasis: 'خلال الشهر؛ لا يُجمع التصنيفان معاً.',
      messages: {
        salesFirst: 'أدخل التبرعات والمنح المحققة للشهر (البطاقة الأولى) واحفظها أولاً.',
        groupTotal: 'مجموع التصنيف يجب أن يطابق التبرعات والمنح المحققة في البطاقة الأولى.',
        bothTypes: 'أكمل تبرعات المتبرعين الجدد والمتكررين.'
      },
      monthlyList: true,
      listConfig: list('items', [
        { key: 'group', label: 'التصنيف', type: 'select', options: [['', 'اختر التصنيف'], ['source', 'مصدر'], ['channel', 'قناة']] },
        name('البند'),
        num('amount', 'التبرعات / ريال')
      ], {
        addLabel: 'بند',
        carry: 'names',
        suggestions: [
          { group: 'channel', name: 'منصات إلكترونية' },
          { group: 'channel', name: 'استقطاع' },
          { group: 'channel', name: 'حملات' },
          { group: 'source', name: 'شركات' }
        ]
      }) },

    { indicatorCode: 'BD06', override: true,
      name: 'أداء فريق تنمية الموارد مقابل مستهدفاته',
      definition: 'مقارنة ما حققه موظفو تنمية الموارد بمستهدفاتهم الشهرية.',
      purpose: 'متابعة تحقيق الفريق وإبراز أعلى وأقل قيمة محققة.',
      formula: 'المحقق لكل موظف ÷ مستهدفه × 100. إجمالاً: مجموع المحقق ÷ مجموع المستهدفات × 100.',
      measurementBasis: 'خلال الشهر؛ يدخل المدير أسماء الموظفين ومستهدفاتهم وما حققوه.',
      listConfig: list('employees', [name('اسم الموظف'), num('target', 'المستهدف / ريال'), num('sales', 'المحقق / ريال')]) },

    { indicatorCode: 'BD07', override: true,
      name: 'المنح والتبرعات المتوقعة خلال الأشهر القادمة',
      definition: 'تقدير المنح والتبرعات المحتمل تحققها خلال الأشهر القادمة.',
      purpose: 'متابعة التوقعات المرجحة.',
      formula: 'القيمة المرجحة = القيمة المتوقعة × احتمال التحقق ÷ 100؛ ثم جمع القيم.',
      measurementBasis: 'المتوقع بنهاية شهر القياس؛ يُستبعد ما تحقق أو أُلغي.',
      listConfig: list('opportunities', [
        name('الجهة أو الحملة'),
        num('amount', 'القيمة المتوقعة / ريال'),
        Object.assign(num('probability', 'احتمال التحقق %'), { max: 100 }),
        { key: 'closeMonth', label: 'الشهر المتوقع', type: 'month' }
      ]) },

    { indicatorCode: 'BD08', override: true,
      name: 'الجهات المانحة والشركاء الجدد وقيمة التزاماتهم',
      definition: 'متابعة استقطاب الجهات المانحة والشركاء الجدد وقيمة التزاماتهم.',
      purpose: 'متابعة نمو قاعدة المانحين والشركاء.',
      formula: 'عرض العدد وقيمة الالتزامات مباشرة؛ التقييم حسب العدد.',
      measurementBasis: 'أول التزام معتمد خلال الشهر؛ الجهة تُحسب مرة واحدة.',
      requiredData: 'عدد الجهات المانحة والشركاء الجدد، قيمة التزاماتهم.',
      evaluationUnit: 'جهة',
      noSalesCap: true,
      fields: [['customers', 'عدد الجهات المانحة والشركاء الجدد'], ['amount', 'قيمة التزاماتهم / ريال']],
      inputFields: [num('customers', 'عدد الجهات المانحة والشركاء الجدد', true), num('amount', 'قيمة التزاماتهم / ريال')] }
  ];

  const added = [
    { indicatorCode: 'BD21', name: 'نسبة الاحتفاظ بالمتبرعين', type: 'مؤشر أداء', unit: '%',
      definition: 'نسبة المتبرعين في الفترة السابقة الذين تبرعوا مجدداً.', purpose: 'قياس ولاء المتبرعين.',
      formula: 'المتبرعون مجدداً ÷ متبرعو الفترة السابقة × 100.', measurementBasis: 'المتبرعون في الفترة السابقة ومن تبرع منهم خلال الشهر.',
      requiredData: 'متبرعو الفترة السابقة، ومن تبرع منهم مجدداً.',
      fields: [], shapes: ['number', 'battery', 'pie'],
      inputFields: [num('previousDonors', 'متبرعو الفترة السابقة', true), num('returningDonors', 'من تبرع منهم مجدداً', true)],
      pairs: [['returningDonors', 'previousDonors']], order: 10 },

    { indicatorCode: 'BD22', name: 'تكلفة جمع الريال الواحد', type: 'مؤشر أداء', unit: 'ريال', performanceDirection: 'lower',
      definition: 'ما تنفقه الجمعية لجمع ريال واحد من التبرعات والمنح.', purpose: 'يقابل تكلفة اكتساب العميل؛ الأقل أفضل.',
      formula: 'مصروفات جمع الأموال (من الاستدامة المالية) ÷ التبرعات والمنح المحققة (البطاقة الأولى).',
      measurementBasis: 'خلال الشهر نفسه. المصروفات تُقرأ تلقائياً من فئة «جمع الأموال».',
      requiredData: 'عدد موظفي جمع التبرعات؛ والمصروفات تُقرأ تلقائياً.',
      fields: [], shapes: ['number'], dependencies: ['BD01'],
      inputFields: [
        { key: 'fundraisingExpenses', label: 'مصروفات جمع الأموال — من الاستدامة المالية (تلقائي)', type: 'number', readOnly: true },
        num('staff', 'عدد موظفي جمع التبرعات', true)
      ], order: 11 },

    { indicatorCode: 'BD23', name: 'أكبر خمسة مانحين', type: 'إحصائية', unit: 'ريال',
      definition: 'أكبر خمسة مانحين وحجم المنح الممنوحة منهم.', purpose: 'مؤشر خطر: الاعتماد على عدد قليل من المانحين.',
      formula: 'قائمة مدخلة؛ حصة كل مانح = منحه ÷ التبرعات والمنح المحققة × 100.', measurementBasis: 'خلال الشهر.',
      requiredData: 'اسم المانح، وقيمة المنح.',
      fields: [], shapes: ['table'], inputFields: [], monthlyList: true,
      listConfig: list('donors', [name('اسم المانح'), num('amount', 'قيمة المنح / ريال')], { maxRows: 5, addLabel: 'مانح', carry: 'names' }),
      order: 12 },

    { indicatorCode: 'BD24', name: 'سريان تراخيص جمع التبرعات', type: 'إحصائية', unit: 'ترخيص',
      definition: 'تراخيص جمع التبرعات وتواريخ انتهائها.', purpose: 'التنبيه قبل انتهاء الترخيص.',
      formula: 'ساري، أو ينتهي خلال 30 يوماً، أو منتهٍ؛ حسب تاريخ الانتهاء.', measurementBasis: 'التراخيص القائمة بنهاية شهر القياس.',
      requiredData: 'اسم الترخيص، وتاريخ انتهائه.',
      fields: [], shapes: ['table'], inputFields: [], monthlyList: true,
      listConfig: list('licenses', [name('اسم الترخيص'), { key: 'endDate', label: 'تاريخ الانتهاء', type: 'date' }], { addLabel: 'ترخيص', carry: 'all' }),
      order: 13 }
  ].map(r => Object.assign({
    domainCode: 'D07', enabled: true, isCustom: false,
    performanceDirection: r.type === 'إحصائية' ? 'none' : 'higher',
    target: '', tolerancePercent: '', displayUnits: 1, displayOrientation: 'horizontal',
    displayWidth: 1, displayHeight: 1, displayShape: r.shapes[0]
  }, r));

  return overrides.concat(added);
}



function bdRoster_(item) {
  const config = financeParse_(
    item.calculationConfig,
    {},
    'إعدادات المؤشر'
  );

  return Array.isArray(config.roster)
    ? config.roster
    : [];
}


function bdWriteSettings_(registry, items) {
  items.forEach(item => {
    const found = registry.rows.filter(r =>
      r.item.domainCode === 'D07' &&
      r.item.indicatorCode === item.indicatorCode
    );

    if (found.length > 1) {
      throw Error('كود مؤشر مكرر.');
    }

    const merged = Object.assign(
      {},
      found.length ? found[0].item : {},
      item
    );

    const values = registry.headers.map(k => {
      let v = merged[k];

      if (v === undefined || v === null) {
        return '';
      }

      if (typeof v === 'object') {
        v = JSON.stringify(v);
      }

      return typeof v === 'string'
        ? sheetText_(v)
        : v;
    });

    const row = found.length
      ? found[0].rowNumber
      : registry.sheet.getLastRow() + 1;

    financeEnsureGrid_(
      registry.sheet,
      row,
      values.length
    );

    registry.sheet.getRange(
      row, 1, 1, values.length
    ).setValues([values]);
  });
}


function bdLoadSettings_(book) {
  let reg = financeRegistry_(book);
  const specs = bdSpecs_();

  const missing = specs.filter(s =>
    !reg.rows.some(r =>
      r.item.domainCode === 'D07' &&
      r.item.indicatorCode === s.indicatorCode
    )
  );

  if (missing.length) {
    bdWriteSettings_(reg, missing);
    reg = financeRegistry_(book);
  }

  const keys = [
    'name',
    'definition',
    'purpose',
    'measurementBasis',
    'enabled',
    'target',
    'tolerancePercent',
    'displayUnits',
    'displayOrientation',
    'displayWidth',
    'displayHeight',
    'displayShape',
    'order'
  ];

  const items = specs.map(s => {
    const found = reg.rows.filter(r =>
      r.item.domainCode === 'D07' &&
      r.item.indicatorCode === s.indicatorCode
    );

    if (found.length !== 1) {
      throw Error('سجل مؤشر مكرر أو مفقود.');
    }

    const item = financeCopy_(s);
    const old = found[0].item;

    keys.forEach(k => {
      if (old[k] !== undefined && old[k] !== '') {
        item[k] = old[k];
      }
    });

    ['target', 'tolerancePercent'].forEach(k => {
      if (old[k] !== undefined) {
        item[k] = old[k];
      }
    });

    if (s.fixedRoster && old.calculationConfig) {
      item.calculationConfig = old.calculationConfig;
    }

    return item;
  });

  reg.rows.filter(r =>
    r.item.domainCode === 'D07' &&
    /^D07_C[A-Za-z0-9]+$/.test(r.item.indicatorCode)
  ).forEach(r => {
    const item = financeCopy_(r.item);

    const fs = financeParse_(
      item.customFields,
      [],
      'حقول المؤشر'
    );

    item.fields = fs.map(f => [f.code, f.label]);

    item.inputFields = fs.map(f => ({
      key: f.code,
      label: f.label,
      type: 'number'
    }));

    item.shapes = item.unit === '%'
      ? ['number', 'battery', 'pie', 'face']
      : ['number', 'table'];

    item.isCustom = true;

    items.push(item);
  });

  const seen = new Set();

  items.forEach(item => {
    if (seen.has(item.indicatorCode)) {
      throw Error('مؤشر مكرر.');
    }

    seen.add(item.indicatorCode);

    item.enabled =
      item.enabled === true ||
      String(item.enabled).toLowerCase() === 'true';

    item.isCustom =
      item.isCustom === true ||
      String(item.isCustom).toLowerCase() === 'true';

    dashboardLayoutSettings_(item, item);

    if (!dashboardShapeOptions_(item).includes(item.displayShape)) {
      item.displayShape = item.shapes[0];
    }

    if (String(item.type).startsWith('إحصائية')) {
      item.target = '';
      item.tolerancePercent = '';
    }

    if (item.indicatorCode === 'BD06') {
      item.target = 100;
    }
  });

  return {
    domainCode: 'D07',
    indicators: items
  };
}


function getBDSettings() {
  return financeWithLock_(() =>
    bdLoadSettings_(
      SpreadsheetApp.openById(
        APP_CONFIG.SPREADSHEET_ID
      )
    )
  );
}


function saveBDSettings(payload) {
  if (
    !payload ||
    payload.domainCode !== 'D07' ||
    !Array.isArray(payload.indicators)
  ) {
    throw Error('إعدادات غير صالحة.');
  }

  return financeWithLock_(() => {
    const book = SpreadsheetApp.openById(
      APP_CONFIG.SPREADSHEET_ID
    );

    const current =
      bdLoadSettings_(book).indicators;

    const seen = new Set();

    let order = Math.max(
      0,
      ...current.map(i => Number(i.order) || 0)
    );

    const changes = payload.indicators.map(change => {
      let item = current.find(i =>
        i.indicatorCode === change.indicatorCode
      );

      if (item) {
        item = financeCopy_(item);
      } else {
        if (change.indicatorCode) {
          throw Error('كود مؤشر غير معروف.');
        }

        item = financeCustomIndicator_(
          change,
          ++order
        );

        item.domainCode = 'D07';

        item.indicatorCode =
          item.indicatorCode.replace(
            /^D04_/,
            'D07_'
          );
      }

      if (seen.has(item.indicatorCode)) {
        throw Error('مؤشر مكرر.');
      }

      seen.add(item.indicatorCode);

      [
        'name',
        'definition',
        'purpose',
        'measurementBasis'
      ].forEach(k => {
        item[k] = financeText_(
          change[k],
          k,
          true,
          k === 'name' ? 180 : 4000
        );
      });

      if (typeof change.enabled !== 'boolean') {
        throw Error('تفعيل غير صالح.');
      }

      item.enabled = change.enabled;

      dashboardLayoutSettings_(item, change);

      if (
        !dashboardShapeOptions_(item).includes(change.displayShape)
      ) {
        throw Error('شكل غير مناسب.');
      }

      item.displayShape = change.displayShape;

      const stat =
        String(item.type).startsWith('إحصائية');

      item.target = stat
        ? ''
        : financeNumber_(
            change.target,
            'المستهدف',
            false
          );

      item.tolerancePercent = stat
        ? ''
        : financeNumber_(
            change.tolerancePercent,
            'هامش السماح',
            false
          );

      if (
        item.unit === '%' &&
        item.target !== '' &&
        item.target > 100
      ) {
        throw Error(
          'المستهدف النسبي لا يتجاوز 100.'
        );
      }

      if (item.fixedRoster) {
        const roster = bdRoster_(change);

        const ids = new Set();
        const names = new Set();

        if (
          roster.length > 100 ||
          (
            item.indicatorCode === 'BD02' &&
            !roster.length
          )
        ) {
          throw Error(
            'أضف مرحلة واحدة على الأقل، وبحد أقصى 100 بند.'
          );
        }

        const clean = roster.map(r => {
          const id = String(r.id || '');

          const name = financeText_(
            r.name,
            'الاسم',
            true,
            180
          );

          const key = name
            .normalize('NFC')
            .replace(/\s+/g, ' ')
            .toLowerCase();

          if (
            !/^[A-Za-z0-9_-]{1,80}$/.test(id) ||
            ids.has(id) ||
            names.has(key)
          ) {
            throw Error(
              'اسم أو معرف مكرر أو غير صالح.'
            );
          }

          ids.add(id);
          names.add(key);

          const o = {id, name};

          if (item.indicatorCode === 'BD06') {
            o.target = financeNumber_(
              r.target,
              'مستهدف الموظف',
              true
            );
          }

          return o;
        });

        // TM6: المراحل الثابتة تُحفظ كما هي دائماً، أياً كان ما أُرسل.
        item.calculationConfig = JSON.stringify({
          roster: Array.isArray(item.lockedRoster)
            ? item.lockedRoster.map(r => ({id: r.id, name: r.name}))
            : clean
        });

        if (item.indicatorCode === 'BD06') {
          item.target = 100;
        }
      }

      return item;
    });

    bdWriteSettings_(
      financeRegistry_(book),
      changes
    );

    return Object.assign(
      {success: true},
      bdLoadSettings_(book)
    );
  });
}


function bdReadData_(book) {
  const sheet =
    book.getSheetByName('BDData') ||
    book.insertSheet('BDData');

  const headers = [
    'period',
    'indicatorCode',
    'dataJSON',
    'updatedAt'
  ];

  financeEnsureGrid_(sheet, 2, 4);

  if (!sheet.getLastRow()) {
    sheet.getRange(
      1, 1, 1, 4
    ).setValues([headers]);

  } else if (
    sheet.getRange(
      1, 1, 1, 4
    ).getValues()[0].some(
      (v, i) => v !== headers[i]
    )
  ) {
    throw Error('عناوين BDData غير مطابقة.');
  }

  const rows = sheet.getLastRow() > 1
    ? sheet.getRange(
        2,
        1,
        sheet.getLastRow() - 1,
        4
      ).getValues()
    : [];

  const months = {};

  rows.forEach(row => {
    if (row.every(v => v === '')) return;

    const p = financePeriod_(
      row[0],
      book.getSpreadsheetTimeZone()
    );

    const code = String(row[1]);

    if (
      !p ||
      !/^(BD0[1-9]|BD2[1-4]|D07_C[A-Za-z0-9]+)$/.test(code)
    ) {
      throw Error('سجل BDData غير صالح.');
    }

    if (!months[p]) months[p] = {};

    if (
      Object.prototype.hasOwnProperty.call(
        months[p],
        code
      )
    ) {
      throw Error('سجل بيانات مكرر.');
    }

    const value = financeParse_(
      row[2],
      {},
      'بيانات المبيعات'
    );

    if (
      !value ||
      typeof value !== 'object' ||
      Array.isArray(value)
    ) {
      throw Error('بيانات غير صالحة.');
    }

    months[p][code] = value;
  });

  return {sheet, rows, months};
}


function getBDData() {
  return financeWithLock_(() => ({
    months: bdReadData_(
      SpreadsheetApp.openById(
        APP_CONFIG.SPREADSHEET_ID
      )
    ).months
  }));
}


function bdNormalize_(item, source, month, period) {
  const number = (v, f, required) => {
    if (
      v === '' ||
      v === null ||
      v === undefined
    ) {
      if (required) {
        throw Error('أكمل ' + f.label);
      }

      return null;
    }

    if (
      !['string', 'number'].includes(typeof v) ||
      (
        typeof v === 'string' &&
        !v.trim()
      )
    ) {
      throw Error(
        'قيمة غير صالحة: ' + f.label
      );
    }

    const n = Number(v);

    if (
      !Number.isFinite(n) ||
      n < 0 ||
      (f.integer && !Number.isInteger(n)) ||
      (
        f.max !== undefined &&
        n > f.max
      )
    ) {
      throw Error(
        'قيمة غير صالحة: ' + f.label
      );
    }

    return n;
  };

  const out = {};
  const code = item.indicatorCode;

  if (item.listConfig) {
    const cfg = item.listConfig;

    const rows =
      source[cfg.property] === undefined
        ? []
        : source[cfg.property];

    const names = new Set();
    const ids = new Set();

    if (
      !Array.isArray(rows) ||
      rows.length > (cfg.maxRows || 100)
    ) {
      throw Error('قائمة غير صالحة.');
    }

    const roster = item.fixedRoster
      ? bdRoster_(item)
      : [];

    if (
      item.fixedRoster &&
      rows.length !== roster.length
    ) {
      throw Error(
        'تغيرت قائمة الإعدادات؛ حدّث البيانات.'
      );
    }

    out[cfg.property] = rows.map(row => {
      if (
        !row ||
        typeof row !== 'object' ||
        Array.isArray(row)
      ) {
        throw Error('بند غير صالح.');
      }

      const r = {};

      const master = item.fixedRoster
        ? roster.find(x => x.id === row.id)
        : null;

      if (item.fixedRoster) {
        if (
          !master ||
          ids.has(master.id)
        ) {
          throw Error(
            'قائمة الإعدادات غير مطابقة.'
          );
        }

        ids.add(master.id);
        r.id = master.id;
      }

      cfg.fields.forEach(f => {
        if (f.key === 'name' && master) {
          r.name = master.name;

        } else if (f.type === 'number') {
          r[f.key] = number(
            row[f.key],
            f,
            true
          );

        } else if (f.type === 'select') {
          if (
            !f.options.some(o =>
              o[0] &&
              o[0] === row[f.key]
            )
          ) {
            throw Error('اختر التصنيف.');
          }

          r[f.key] = row[f.key];

        } else if (f.type === 'date') {
          // تاريخ (مثل انتهاء ترخيص للجمعيات، TN13).
          if (!/^\d{4}-\d{2}-\d{2}$/.test(String(row[f.key] || ''))) {
            throw Error('أدخل تاريخاً صحيحاً: ' + f.label);
          }

          r[f.key] = String(row[f.key]);

        } else {
          r[f.key] = financeText_(
            row[f.key],
            f.label,
            true,
            180
          );
        }
      });

            if (
        code === 'BD06' &&
        master
      ) {
        r.target = master.target;
      }

      const key =
        (r.group || '') + '|' +
        r.name
          .normalize('NFC')
          .replace(/\s+/g, ' ')
          .toLowerCase();

      if (names.has(key)) {
        throw Error(
          'اسم مكرر: ' + r.name
        );
      }

      names.add(key);

      if (
        code === 'BD07' &&
        (
          !/^\d{4}-(0[1-9]|1[0-2])$/
            .test(r.closeMonth) ||
          r.closeMonth < period
        )
      ) {
        throw Error(
          'شهر الإغلاق المتوقع يجب أن يكون شهر القياس أو بعده، بصيغة YYYY-MM.'
        );
      }

      return r;
    });

    if (item.fixedRoster) {
      out[cfg.property].sort((a, b) =>
        roster.findIndex(r => r.id === a.id) -
        roster.findIndex(r => r.id === b.id)
      );
    }

  } else {
    (item.inputFields || [])
      .filter(f => !f.readOnly)
      .forEach(f => {
        out[f.key] = number(
          source[f.key],
          f,
          false
        );
      });

    // حقل للقراءة فقط بلا مصدر في الأداة تملؤه القاعدة (مثل مصروفات جمع الأموال في BD22، TN13): يبقى كما هو.
    (item.inputFields || [])
      .filter(f => f.readOnly && !f.source)
      .forEach(f => {
        const previous = (month[code] || {})[f.key];
        out[f.key] = previous === undefined ? null : previous;
      });

    // الجزء لا يتجاوز الكل (مثل المتبرعين مجدداً، TN13).
    (item.pairs || []).forEach(pair => {
      if (out[pair[0]] !== null && out[pair[1]] !== null && out[pair[0]] > out[pair[1]]) {
        const labels = (item.inputFields || []).reduce((m, f) => { m[f.key] = f.label; return m; }, {});
        throw Error('«' + labels[pair[0]] + '» لا يتجاوز «' + labels[pair[1]] + '».');
      }
    });
  }

  const sales =
    month.BD01 && month.BD01.sales;
  if (
    code === 'BD08' &&
    !item.noSalesCap &&
    out.amount !== null
  ) {
    if (
      sales === undefined ||
      sales === null
    ) {
      throw Error(
        'أدخل المبيعات واحفظها قبل إدخال قيمة تعاقدات العملاء الجدد.'
      );
    }

    const tolerance = Math.max(
      0.005,
      Math.abs(Number(sales)) * 1e-10
    );

    if (
      out.amount >
      Number(sales) + tolerance
    ) {
      throw Error(
        'قيمة تعاقدات العملاء الجدد لا يمكن أن تتجاوز إجمالي المبيعات.'
      );
    }
  }
  if (
    code === 'BD04' ||
    code === 'BD05'
  ) {
    // رسائل بصياغة الجمعيات إن عرّفها المؤشر (bdNonprofitSpecs_، TN13)؛ وإلا فرسائل القطاع الخاص كما هي.
    const say = (key, text) => (item.messages && item.messages[key]) || text;

    if (
      sales === undefined ||
      sales === null
    ) {
      throw Error(
        say('salesFirst', 'أدخل مبيعات الشهر واحفظها أولاً.')
      );
    }

    const check = total => {
      const tolerance = Math.max(
        0.005,
        Math.abs(Number(sales)) * 1e-10
      );

      if (
        Math.abs(
          total - Number(sales)
        ) > tolerance
      ) {
        throw Error(
          say('groupTotal', 'مجموع التصنيف يجب أن يطابق مبيعات البطاقة الأولى.')
        );
      }
    };

    if (code === 'BD04') {
      if (
        out.newSales === null ||
        out.existingSales === null
      ) {
        throw Error(say('bothTypes', 'أكمل نوعي المبيعات.'));
      }

      check(
        out.newSales + out.existingSales
      );

    } else {
      // مجموعات التصنيف من خيارات القائمة (مجال/منطقة للقطاع الخاص، مصدر/قناة للجمعيات).
      const groupField = (item.listConfig.fields || []).find(f => f.key === 'group');
      const groups = groupField
        ? groupField.options.map(o => o[0]).filter(Boolean)
        : ['field', 'region'];

      groups.forEach(g => {
        const rs =
          out.items.filter(r => r.group === g);

        if (!rs.length) return;

        check(
          rs.reduce(
            (t, r) => t + r.amount,
            0
          )
        );
      });
    }
  }

  if (
    code === 'BD09' &&
    out.headcount !== null
  ) {
    if (
      sales === undefined ||
      sales === null
    ) {
      throw Error('أدخل المبيعات أولاً.');
    }

    if (
      out.headcount === 0 &&
      Number(sales) > 0
    ) {
      throw Error(
        'عدد موظفي المبيعات يجب أن يكون موجباً عند وجود مبيعات.'
      );
    }
  }

  return out;
}


function saveBDIndicatorData(payload) {
  if (
    !payload ||
    payload.domainCode !== 'D07' ||
    !payload.data ||
    typeof payload.data !== 'object' ||
    Array.isArray(payload.data) ||
    !payload.expectedData ||
    typeof payload.expectedData !== 'object' ||
    Array.isArray(payload.expectedData)
  ) {
    throw Error('طلب حفظ غير صالح.');
  }

  return financeWithLock_(() => {
    if (
      !financeEntryPeriods_()
        .includes(payload.period)
    ) {
      throw Error(
        'الإدخال متاح للشهر الحالي والسابق فقط.'
      );
    }

    const book = SpreadsheetApp.openById(
      APP_CONFIG.SPREADSHEET_ID
    );

    const item =
      bdLoadSettings_(book).indicators.find(i =>
        i.indicatorCode === payload.indicatorCode
      );

    if (!item || !item.enabled) {
      throw Error(
        'المؤشر غير معروف أو معطل.'
      );
    }

    // TM2: BD03 للجمعيات يُحتسب من BD02.
    if (item.derived) {
      throw Error(
        'هذا المؤشر يُحتسب تلقائياً ولا يقبل إدخال بيانات مستقلة.'
      );
    }

    if (item.fixedRoster) {
      const expectedConfig = financeParse_(
        payload.expectedConfig,
        {},
        'الإعدادات السابقة'
      );

      if (
        unifiedCanonical_(
          bdRoster_(item)
        ) !==
        unifiedCanonical_(
          expectedConfig.roster || []
        )
      ) {
        throw Error(
          'تغيرت المراحل أو الموظفون أو مستهدفاتهم؛ حدّث البيانات.'
        );
      }
    }

    const state = bdReadData_(book);
    const month =
      state.months[payload.period] || {};

    const old =
      month[item.indicatorCode] || {};

    if (
      unifiedCanonical_(old) !==
      unifiedCanonical_(payload.expectedData)
    ) {
      throw Error(
        'تغيرت بيانات البطاقة؛ حدّث البيانات وأعد المحاولة.'
      );
    }

    (item.dependencies || []).forEach(code => {
      if (
        !payload.expectedDependencies ||
        unifiedCanonical_(
          month[code] || {}
        ) !==
        unifiedCanonical_(
          payload.expectedDependencies[code] || {}
        )
      ) {
        throw Error(
          'تغيرت بيانات بطاقة ' + cardTitle_('D07', code) + ' المصدر؛ حدّث البيانات.'
        );
      }
    });

    const data = bdNormalize_(
      item,
      payload.data,
      month,
      payload.period
    );

    const json = JSON.stringify(data);
    const updatedAt =
      new Date().toISOString();

    if (json.length > 45000) {
      throw Error(
        'بيانات البطاقة تتجاوز سعة التخزين.'
      );
    }

    const index =
      state.rows.findIndex(r =>
        financePeriod_(
          r[0],
          book.getSpreadsheetTimeZone()
        ) === payload.period &&
        r[1] === item.indicatorCode
      );

    const row = index < 0
      ? state.sheet.getLastRow() + 1
      : index + 2;

    financeEnsureGrid_(
      state.sheet,
      row,
      4
    );

    state.sheet.getRange(
      row, 1, 1, 4
    ).setValues([[
      "'" + payload.period,
      item.indicatorCode,
      json,
      updatedAt
    ]]);

    SpreadsheetApp.flush();

    return {
      success: true,
      period: payload.period,
      indicatorCode: item.indicatorCode,
      data,
      updatedAt
    };
  });
}

/* ========================================
   سياسة تعديل المستهدفات
   وهامش السماح الافتراضي
======================================== */

function targetOwnerValue_(value) {
  if (
    value === undefined ||
    value === null ||
    value === ''
  ) {
    return 'admin';
  }

  if (!['admin', 'manager'].includes(value)) {
    throw Error(
      'اختر الآدمن أو مدير الإدارة لتحديد المستهدفات.'
    );
  }

  return value;
}


function targetOwnerRead_(book) {
  const sheet = book.getSheetByName(
    'AppPreferences'
  );

  if (!sheet || !sheet.getLastRow()) {
    return 'admin';
  }

  const values =
    sheet.getDataRange().getValues();

  if (
    values[0][0] !== 'key' ||
    values[0][1] !== 'value'
  ) {
    throw Error(
      'عناوين AppPreferences غير مطابقة.'
    );
  }

  const rows = values.slice(1).filter(
    r => r[0] === 'targetOwner'
  );

  if (rows.length > 1) {
    throw Error(
      'إعداد صاحب المستهدفات مكرر.'
    );
  }

  return targetOwnerValue_(
    rows.length ? rows[0][1] : 'admin'
  );
}


function targetOwnerWrite_(book, value) {
  value = targetOwnerValue_(value);

  const sheet =
    book.getSheetByName('AppPreferences') ||
    book.insertSheet('AppPreferences');

  financeEnsureGrid_(sheet, 2, 2);

  if (!sheet.getLastRow()) {
    sheet.getRange(
      1, 1, 1, 2
    ).setValues([['key', 'value']]);
  }

  // التحقق من البنية ومن عدم تكرار المفتاح.
  targetOwnerRead_(book);

  const rows = sheet.getLastRow() > 1
    ? sheet.getRange(
        2,
        1,
        sheet.getLastRow() - 1,
        2
      ).getValues()
    : [];

  const index = rows.findIndex(
    r => r[0] === 'targetOwner'
  );

  const row = index < 0
    ? sheet.getLastRow() + 1
    : index + 2;

  financeEnsureGrid_(sheet, row, 2);

  sheet.getRange(
    row, 1, 1, 2
  ).setValues([[
    'targetOwner',
    value
  ]]);
}


function defaultTolerance_(item) {
  if (
    !String(item.type).startsWith('إحصائية') &&
    (
      item.tolerancePercent === '' ||
      item.tolerancePercent === null ||
      item.tolerancePercent === undefined
    )
  ) {
    item.tolerancePercent = 0;
  }

  if (
    String(item.indicatorCode || '')
      .startsWith('HR')
  ) {
    item.colorRules =
      indicatorColorRules_(item);
  }

  return item;
}


function getIndicatorSettings(domainCode) {
  const result =
    getIndicatorSettingsCore_(domainCode);

  if (domainCode === 'D12') riskNormalizeSettings_(result);

  result.indicators.forEach(
    defaultTolerance_
  );

  return result;
}


function targetFields_(item) {
  if (
    String(item.type).startsWith('إحصائية')
  ) {
    return [];
  }

  if (item.indicatorCode === 'HR10') {
    return [
      'targetLocal',
      'targetExternal',
      'tolerancePercent'
    ];
  }

  // نسبة تحقيق الفريق مستهدفها ثابت 100%.
  // مستهدفات الموظفين الفردية تبقى بيانات شهرية.
  if (item.indicatorCode === 'BD06') {
    return ['tolerancePercent'];
  }

  return [
    'target',
    'tolerancePercent'
  ];
}


function targetValue_(value, key) {
  if (
    value === '' ||
    value === null ||
    value === undefined
  ) {
    return key === 'tolerancePercent'
      ? 0
      : '';
  }

  if (
    !['string', 'number'].includes(typeof value) ||
    (
      typeof value === 'string' &&
      !value.trim()
    )
  ) {
    throw Error(
      'قيمة مستهدف أو هامش سماح غير صالحة.'
    );
  }

  const number = Number(value);

  if (!Number.isFinite(number)) {
    throw Error(
      'قيمة مستهدف أو هامش سماح غير صالحة.'
    );
  }

  return number;
}


function indicatorSourceDisableGuard_(payload) {
  if (!payload || !Array.isArray(payload.indicators)) return;

  const relationsByDomain = {
    D01: {HR01: ['HR04', 'HR05', 'HR14'], HR02: ['HR04']},
    D02: {AD01: ['AD03'], AD05: ['AD09']},
    D03: {PU01: ['PU07'], PU04: ['PU02', 'PU03']},
    D04: {FI01: ['FI04'], FI02: ['FI03', 'FI04']},
    D05: {IT02: ['IT01']},
    D06: {PM01: ['PM02', 'PM03', 'PM06', 'PM07']},
    D07: {BD01: ['BD04', 'BD05', 'BD09']},
    D12: {RK05: ['RK03']},
    D13: {BN07: ['BN08']}
  };
  const sourceDependents = relationsByDomain[payload.domainCode];
  if (!sourceDependents) return;

  const current = (getIndicatorSettings(payload.domainCode) || {}).indicators || [];
  const isDisabled = item => item.enabled === false || String(item.enabled).toLowerCase() === 'false';
  const blocked = [];

  Object.keys(sourceDependents).forEach(sourceCode => {
    const oldSource = current.find(item => item.indicatorCode === sourceCode);
    const newSource = payload.indicators.find(item => item.indicatorCode === sourceCode);
    if (!oldSource || !newSource || isDisabled(oldSource) || !isDisabled(newSource)) return;

    const dependentNames = sourceDependents[sourceCode]
      .map(code => current.find(item => item.indicatorCode === code))
      .filter(item => item && !isDisabled(item))
      .map(item => item.name);
    if (dependentNames.length) blocked.push({source: oldSource.name, dependents: dependentNames});
  });

  if (!blocked.length) return;
  const details = blocked.map(item => '• «' + item.source + '» ← ' + item.dependents.join('، ')).join('\n');
  throw new Error(
    'لا تستطيع تعطيل هذا المؤشر.\n\n' +
    'هذا المؤشر مصدر بيانات تحتاج إليه مؤشرات فعالة أخرى لاحتساب نتائجها:\n' + details + '\n\n' +
    'تعطيله سيمنع احتساب تلك النتائج بشكل صحيح. أبقِ المؤشر مفعّلاً، ويمكنك إعادة ترتيب البطاقات ووضعه في آخر الترتيب. إعادة الترتيب تغيّر مكان البطاقة فقط ولا توقف جمع بياناتها.'
  );
}


function saveIndicatorSettings(payload) {
  if (
    !payload ||
    !Array.isArray(payload.indicators)
  ) {
    throw Error(
      'طلب حفظ إعدادات غير صالح.'
    );
  }

  const owner = targetOwnerRead_(
    SpreadsheetApp.openById(
      APP_CONFIG.SPREADSHEET_ID
    )
  );

  const current = owner === 'manager'
    ? getIndicatorSettings(
        payload.domainCode
      ).indicators
    : [];

  const clean = financeCopy_(payload);

  clean.indicators.forEach(change => {
    defaultTolerance_(change);

    if (owner !== 'manager') return;

    const old = current.find(
      item =>
        item.indicatorCode ===
        change.indicatorCode
    );

    const keys =
      targetFields_(old || change);

    keys.forEach(key => {
      const incoming =
        targetValue_(change[key], key);

      const saved = targetValue_(
        old ? old[key] : '',
        key
      );

      if (incoming !== saved) {
        throw Error(
          'تحديد المستهدفات وهامش السماح متاح لمدير الإدارة حسب إعدادات الشركة.'
        );
      }
    });
  });

  indicatorSourceDisableGuard_(clean);

  const result =
    saveIndicatorSettingsCore_(clean);

  result.indicators.forEach(
    defaultTolerance_
  );

  return result;
}


function targetSettingsInLock_(book, domainCode) {
  const loaders = {
    D03: procurementLoadSettings_,
    D04: financeLoadSettings_,
    D05: itLoadSettings_,
    D06: projectsLoadSettings_,
    D07: bdLoadSettings_
  };

  const result = loaders[domainCode]
    ? loaders[domainCode](book)
    : getIndicatorSettingsCore_(
        domainCode
      );

  result.indicators.forEach(
    defaultTolerance_
  );

  return result;
}


function saveIndicatorTargets(payload) {
  if (
    !payload ||
        ![
      'D01',
      'D02',
      'D03',
      'D04',
      'D05',
      'D06',
      'D07',
      'D08',
      'D10',
      'D11',
      'D12',
      'D13'
    ].includes(payload.domainCode) ||
    !payload.values ||
    typeof payload.values !== 'object' ||
    Array.isArray(payload.values) ||
    !payload.expected ||
    typeof payload.expected !== 'object' ||
    Array.isArray(payload.expected)
  ) {
    throw Error(
      'طلب حفظ المستهدفات غير صالح.'
    );
  }

  return financeWithLock_(() => {
    const book =
      SpreadsheetApp.openById(
        APP_CONFIG.SPREADSHEET_ID
      );

    if (
      targetOwnerRead_(book) !== 'manager'
    ) {
      throw Error(
        'تحديد المستهدفات متاح للآدمن حسب إعدادات الشركة.'
      );
    }

    const settings =
      targetSettingsInLock_(
        book,
        payload.domainCode
      );

    const item =
      settings.indicators.find(
        indicator =>
          indicator.indicatorCode ===
          payload.indicatorCode
      );

    if (
      !item ||
      !(
        item.enabled === true ||
        String(item.enabled).toLowerCase() === 'true'
      )
    ) {
      throw Error(
        'المؤشر غير معروف أو معطل.'
      );
    }

    const keys =
      targetFields_(item);

    if (!keys.length) {
      throw Error(
        'هذه إحصائية دون مستهدفات.'
      );
    }

    if (
      Object.keys(payload.values).length !==
        keys.length ||
      keys.some(key =>
        !Object.prototype.hasOwnProperty.call(
          payload.values,
          key
        )
      ) ||
      Object.keys(payload.expected).length !==
        keys.length ||
      keys.some(key =>
        !Object.prototype.hasOwnProperty.call(
          payload.expected,
          key
        )
      )
    ) {
      // TM3: رسالة تفصيلية بما يطلبه المؤشر وما يفعله المستخدم.
      const labels = {
        target: 'المستهدف',
        targetLocal: 'المستهدف المحلي',
        targetExternal: 'المستهدف الخارجي',
        tolerancePercent: 'هامش السماح %'
      };

      throw Error(
        'لم يُحفظ المستهدف: خانات النافذة لا تطابق إعداد هذا المؤشر الحالي (المطلوب: ' +
        keys.map(key => labels[key] || key).join('، ') +
        '). اضغط «تحديث» أعلى الشاشة لتحميل الإعدادات الحالية، ثم أدخل المستهدف وهامش السماح واحفظ مرة أخرى.'
      );
    }

    const values = {};

    keys.forEach(key => {
      const expected = targetValue_(
        payload.expected[key],
        key
      );

      const current = targetValue_(
        item[key],
        key
      );

      if (expected !== current) {
        throw Error(
          'تغيرت المستهدفات منذ فتح البطاقة. حدّث البيانات وأعد المحاولة.'
        );
      }

      const value = targetValue_(
        payload.values[key],
        key
      );

      const negativeAllowed =
        key === 'target' &&
        (
          item.targetAllowNegative ||
          item.indicatorCode === 'FI03'
        );

      if (
        value !== '' &&
        value < 0 &&
        !negativeAllowed
      ) {
        throw Error(
          'المستهدف وهامش السماح لا يقبلان السالب لهذا المؤشر.'
        );
      }

      if (
        key === 'target' &&
        item.unit === '%' &&
        value !== '' &&
        value > 100
      ) {
        throw Error(
          'المستهدف النسبي لا يتجاوز 100.'
        );
      }

      values[key] = value;
    });

    const registry =
      financeRegistry_(book);

    const found =
      registry.rows.filter(row =>
        row.item.domainCode ===
          payload.domainCode &&
        row.item.indicatorCode ===
          payload.indicatorCode
      );

    if (found.length !== 1) {
      throw Error(
        'سجل المؤشر مكرر أو مفقود.'
      );
    }

    keys.forEach(key => {
      if (
        !registry.headers.includes(key)
      ) {
        registry.headers.push(key);
      }
    });

    financeEnsureGrid_(
      registry.sheet,
      found[0].rowNumber,
      registry.headers.length
    );

    registry.sheet.getRange(
      1,
      1,
      1,
      registry.headers.length
    ).setValues([
      registry.headers
    ]);

    // تحديث حقول المستهدفات فقط.
    // لا يتم استبدال بقية إعدادات المؤشر.
    keys.forEach(key => {
      registry.sheet.getRange(
        found[0].rowNumber,
        registry.headers.indexOf(key) + 1
      ).setValue(
        values[key]
      );
    });

    SpreadsheetApp.flush();

    return Object.assign(
      {success: true},

      targetSettingsInLock_(
        book,
        payload.domainCode
      )
    );
  });
}

/* ========================================
   معرّف ملف بيانات المنشأة
======================================== */












/**
 * المصدر المركزي لمعرف ملف البيانات.
 */
function getDashboardSpreadsheetId_() {
  const currentTenantId = authCurrentTenant_();
  if (!currentTenantId) {
    throw new Error('تعذر تحديد المنشأة. سجّل الدخول من جديد.');
  }
  return getTenantSpreadsheetId_(currentTenantId);
}

function dashboardShapeOptions_(item) {
  const percentageCodes = [
    'HR05', 'HR06', 'HR08', 'HR12', 'HR13',
    'AD03', 'AD04',
    'PU05', 'PU06', 'PU07', 'PU10', 'PU11',
    'FI06', 'FI12',
    'IT03', 'IT06', 'IT09',
    'BD03'
  ];

  const distributionCodes = [
    'HR11',
    'AD01',
    'AD05',
    'AD07',
    'PM01',
    'IT01',
    'IT02',
    'IT08',
    'BD04'
  ];

  const iconCodes = [
    'HR01', 'HR02', 'HR03', 'HR07',
    'AD08', 'FI02', 'PM04', 'PM05',
    'IT07', 'BD08'
  ];

  const overlayCodes = [
    'PM02', 'PM03', 'FI11'
  ];

  const code = item.indicatorCode;

  const base = Array.isArray(item.shapes)
    ? item.shapes
    : [];

  let extra = [];

  if (code === 'LG07') {
    extra = ['pie3dMulti'];

  } else if (percentageCodes.includes(code)) {
    extra = ['pie3d', 'gauge'];

  } else if (distributionCodes.includes(code)) {
    extra = ['pie3dMulti', 'pieFlat'];

  } else if (iconCodes.includes(code)) {
    extra = ['iconValues'];

  } else if (overlayCodes.includes(code)) {
    extra = ['overlayBars', 'overlayColumns'];
  }

  return Array.from(new Set(base.concat(extra, shapeLinked_(code))));
}

/* الأسماء المشتركة بين أشهر الإدخال */
function entryCatalogKey_(domain, code) {
  if (
    domain === 'D01' &&
    ['HR01', 'HR02'].includes(code)
  ) return 'HR_UNITS';

  if (
    domain === 'D06' &&
    ['PM01', 'PM02', 'PM03'].includes(code)
  ) return 'PM_PROJECTS';

  if (
    domain === 'D10' &&
    ['WH01', 'WH02', 'WH04', 'WH08', 'WH09'].includes(code)
  ) return 'WH01';

  return code;
}

function entryCatalogName_(name) {
  return String(name || '')
    .trim()
    .normalize('NFC')
    .replace(/\s+/g, ' ')
    .toLowerCase();
}

function entryCatalogDescriptors_(domain, items) {
  const result = {};

  items.forEach(function (item) {
    if (item.fixedRoster) return;

    let property =
      item.listConfig && item.listConfig.property;

    if (
      domain === 'D01' &&
      ['HR01', 'HR02'].includes(item.indicatorCode)
    ) {
      property = 'units';
    }

    if (item.indicatorCode === 'AD06') {
      property = 'contracts';
    }

    if (property) {
      result[item.indicatorCode] = {
        key: entryCatalogKey_(
          domain,
          item.indicatorCode
        ),
        property: property
      };
    }
  });

  return result;
}

function entryCatalogRevision_(items) {
  return Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(
      Utilities.DigestAlgorithm.SHA_256,
      unifiedCanonical_(items),
      Utilities.Charset.UTF_8
    )
  );
}

function entryCatalogRead_(book, domain, descriptors) {
  const groups = {};

  Object.values(descriptors).forEach(function (d) {
    if (!groups[d.key]) {
      groups[d.key] = { items: [] };
    }
  });

  const registry = book.getSheetByName('EntryRosters');

  if (registry && registry.getLastRow() > 1) {
    registry.getRange(
      2, 1, registry.getLastRow() - 1, 4
    ).getValues().forEach(function (row) {
      const key = String(row[1]);

      if (
        String(row[0]) !== domain ||
        !groups[key]
      ) return;

      let parsed;

      try {
        parsed = JSON.parse(String(row[2]));
      } catch (e) {
        throw new Error('تعذر قراءة سجل الأسماء.');
      }

      if (!Array.isArray(parsed)) {
        throw new Error('سجل الأسماء غير صالح.');
      }

      groups[key].items = parsed;
    });
  }

  function seed(code, row) {
    const descriptor = descriptors[code];

    if (
      !descriptor ||
      !row ||
      row.name === undefined
    ) return;

    const items = groups[descriptor.key].items;
    const name = String(row.name || '').trim();

    const classification = code === 'BD05'
      ? String(row.group || '')
      : '';

    let entity = items.find(function (item) {
      return (
        row.projectId &&
        item.id === String(row.projectId)
      ) || (
        String(item.group || '') === classification &&
        [item.name].concat(item.aliases || [])
          .some(function (alias) {
            return entryCatalogName_(alias) ===
              entryCatalogName_(name);
          })
      );
    });

    if (!entity) {
      const legacyKey =
        descriptor.key === 'PM_PROJECTS'
          ? entryCatalogName_(name)
          : descriptor.key + '|' +
            classification + '|' +
            entryCatalogName_(name);

      entity = {
        id: row.projectId
          ? String(row.projectId)
          : 'legacy:' + encodeURIComponent(legacyKey),

        name: name,
        aliases: [name],
        group: classification
      };

      items.push(entity);
    } else if (
      !(entity.aliases || []).includes(name)
    ) {
      entity.aliases =
        (entity.aliases || []).concat(name);
    }
  }

  const sheetNames = {
  D01: 'HRData',
  D02: 'AdministrativeData',
  D03: 'ProcurementData',
  D04: 'FinanceData',
  D05: 'ITData',
  D06: 'ProjectsData',
  D07: 'BDData',
  D08: 'LegalData',
  D11: 'SharedServicesData',
  D12: 'RiskData',
  D13: 'BeneficiaryData'
};

  const source = book.getSheetByName(
    sheetNames[domain]
  );

  if (source && source.getLastRow() > 1) {
    const width = domain === 'D01' ? 8 : 4;

    source.getRange(
      2, 1, source.getLastRow() - 1, width
    ).getValues().forEach(function (row) {
      const code = String(row[1]);
      const descriptor = descriptors[code];

      if (!descriptor) return;

      if (domain === 'D01') {
        seed(code, {
          name: String(row[3] || '')
        });
        return;
      }

      let monthlyData;

      try {
        monthlyData = JSON.parse(
          String(row[2] || '{}')
        );
      } catch (e) {
        throw new Error(
          'تعذر قراءة بيانات بطاقة ' + cardLabel_(domain, code) + '.'
        );
      }

      const entries =
        monthlyData[descriptor.property];

      if (Array.isArray(entries)) {
        entries.forEach(function (item) {
          seed(code, item);
        });
      }
    });
  }

  Object.values(groups).forEach(function (group) {
    group.revision =
      entryCatalogRevision_(group.items);
  });

  return {
    domainCode: domain,
    groups: groups
  };
}

function getEntryCatalog(domainCode) {
  const domain = String(domainCode || '');

  if (!/^(?:D0[1-8]|D1[0-3]|D\d{3})$/.test(domain)) {
    throw new Error('مجال غير صالح.');
  }

  const settings = getIndicatorSettings(domain);
  const book = SpreadsheetApp.openById(
    APP_CONFIG.SPREADSHEET_ID
  );

  return entryCatalogRead_(
    book,
    domain,
    entryCatalogDescriptors_(
      domain,
      settings.indicators || []
    )
  );
}

function saveEntryCatalog(payload) {
  const domain = String(
    payload && payload.domainCode || ''
  );

  if (!/^(?:D0[1-8]|D1[0-3])$/.test(domain)) {
  throw new Error('مجال غير صالح.');
}

  const settings = getIndicatorSettings(domain);

  const descriptors = entryCatalogDescriptors_(
    domain,
    settings.indicators || []
  );

  const code = String(payload.indicatorCode || '');
  const descriptor = descriptors[code];

  if (
    !descriptor ||
    ['PM02', 'PM03'].includes(code)
  ) {
    throw new Error(
      'تعديل الأسماء غير متاح من هذه البطاقة.'
    );
  }

  const indicator =
    (settings.indicators || []).find(function (item) {
      return item.indicatorCode === code;
    });

  if (!indicator || !indicator.enabled) {
    throw new Error('المؤشر معطل أو غير معروف.');
  }

  return financeWithLock_(function () {
    const book = SpreadsheetApp.openById(
      APP_CONFIG.SPREADSHEET_ID
    );

    const catalog = entryCatalogRead_(
      book,
      domain,
      descriptors
    );

    const current = catalog.groups[descriptor.key];

    if (
      payload.expectedRevision !== current.revision
    ) {
      throw new Error(
        'تغير سجل الأسماء. أغلق المحرر واضغط تحديث ثم أعد المحاولة.'
      );
    }

    if (
      !Array.isArray(payload.items) ||
      payload.items.length > 1000
    ) {
      throw new Error('قائمة الأسماء غير صالحة.');
    }

    const seenIds = new Set();
    const seenNames = new Map();

    const output = payload.items.map(function (row) {
      const id = String(row.id || '');

      const old = current.items.find(function (item) {
        return item.id === id;
      });

      const name = String(row.name || '').trim();

      const classification = code === 'BD05'
        ? String(row.group || '')
        : '';

      if (
        !id ||
        seenIds.has(id) ||
        (!old && !id.startsWith('n_')) ||
        (!name && !(old && old.name === '')) ||
        name.length > 200 ||
        (
          code === 'BD05' &&
          !['field', 'region'].includes(classification)
        )
      ) {
        throw new Error(
          'أكمل اسماً صالحاً وغير مكرر لكل بند.'
        );
      }

      seenIds.add(id);

      const aliases = Array.from(new Set(
        (old ? old.aliases || [] : [])
          .concat(
            old ? [old.name] : [],
            [name]
          )
      ));

      aliases.forEach(function (alias) {
        const key = classification + '|' +
          entryCatalogName_(alias);

        if (
          seenNames.has(key) &&
          seenNames.get(key) !== id
        ) {
          throw new Error(
            'هذا الاسم مستخدم أو كان مستخدماً لبند آخر.'
          );
        }

        seenNames.set(key, id);
      });

      return {
        id: id,
        name: name,
        aliases: aliases,
        group: classification,
        hidden: row.hidden === true
      };
    });

    if (
      current.items.some(function (item) {
        return !seenIds.has(item.id);
      })
    ) {
      throw new Error(
        'لا تحذف الأسماء المرتبطة ببيانات سابقة.'
      );
    }

    const json = JSON.stringify(output);

    if (json.length > 45000) {
      throw new Error(
        'سجل الأسماء يتجاوز السعة المتاحة.'
      );
    }

    let sheet = book.getSheetByName('EntryRosters');

    if (!sheet) {
      sheet = book.insertSheet('EntryRosters');

      sheet.getRange(1, 1, 1, 4).setValues([[
        'domainCode',
        'groupCode',
        'itemsJSON',
        'updatedAt'
      ]]);
    }

    const rows = sheet.getLastRow() > 1
      ? sheet.getRange(
          2, 1, sheet.getLastRow() - 1, 2
        ).getValues()
      : [];

    const index = rows.findIndex(function (row) {
      return String(row[0]) === domain &&
        String(row[1]) === descriptor.key;
    });

    const rowNumber = index < 0
      ? sheet.getLastRow() + 1
      : index + 2;

    if (rowNumber > sheet.getMaxRows()) {
      sheet.insertRowsAfter(
        sheet.getMaxRows(),
        rowNumber - sheet.getMaxRows()
      );
    }

    sheet.getRange(
      rowNumber, 1, 1, 4
    ).setValues([[
      domain,
      descriptor.key,
      json,
      new Date().toISOString()
    ]]);

    SpreadsheetApp.flush();

    return {
      key: descriptor.key,
      group: {
        items: output,
        revision: entryCatalogRevision_(output)
      }
    };
  });
}

function unifiedHRCheckedSource_(
  code,
  source,
  records,
  previousRecords
) {
  const output = Object.assign({}, source);

  function missing(value) {
    return value === '' ||
      value === null ||
      value === undefined;
  }

  function count(key, label) {
    if (missing(output[key])) return null;

    const value = Number(output[key]);

    if (
      !Number.isFinite(value) ||
      value < 0 ||
      !Number.isInteger(value)
    ) {
      throw new Error(
        label + ': أدخل عدداً صحيحاً لا يقل عن صفر.'
      );
    }

    return value;
  }
if (['HR05', 'HR14'].includes(code)) {
  const headcountRows = (records || []).filter(row =>
    row.indicatorCode === 'HR01' &&
    row.fieldCode === 'headcount'
  );

  const complete =
    headcountRows.length > 0 &&
    headcountRows.every(row =>
      !missing(row.value) &&
      Number.isFinite(Number(row.value))
    );

  if (!complete) {
    throw new Error(
      'أكمل عدد الموظفين في جميع الإدارات ' +
      'واحفظ بطاقة عدد الموظفين لهذا الشهر أولاً.'
    );
  }

  output.totalHeadcount = headcountRows.reduce(
    (total, row) => total + Number(row.value),
    0
  );
}
if (code === 'HR04') {
  const previousHeadcounts =
  (previousRecords || []).filter(row =>
    row.indicatorCode === 'HR01' &&
    row.fieldCode === 'headcount'
  );

const previousComplete =
  previousHeadcounts.length > 0 &&
  previousHeadcounts.every(row =>
    !missing(row.value) &&
    Number.isFinite(Number(row.value))
  );

if (previousComplete) {
  output.openingHeadcount =
    previousHeadcounts.reduce(
      (sum, row) => sum + Number(row.value),
      0
    );

} else if (missing(output.openingHeadcount)) {
  throw new Error(
    'لا توجد بيانات مكتملة لعدد الموظفين ' +
    'بنهاية الشهر السابق. أدخل عدد الموظفين ' +
    'أول الشهر كرصيد افتتاحي.'
  );
}
  function sourceTotal(indicatorCode, fieldCode, label) {
    const matches = (records || []).filter(row =>
      row.indicatorCode === indicatorCode &&
      row.fieldCode === fieldCode
    );

    if (
      !matches.length ||
      matches.some(row =>
        missing(row.value) ||
        !Number.isFinite(Number(row.value))
      )
    ) {
      throw new Error(
        'أكمل ' + label +
        ' لجميع الإدارات في بطاقة ' + cardTitle_('D01', indicatorCode) +
        ' واحفظها لهذا الشهر أولاً.'
      );
    }

    return matches.reduce(
      (sum, row) => sum + Number(row.value),
      0
    );
  }

  output.closingHeadcount = sourceTotal(
    'HR01',
    'headcount',
    'عدد الموظفين'
  );

  output.leavers = sourceTotal(
    'HR02',
    'leavers',
    'عدد المغادرين'
  );
}
  if (code === 'HR11') {
    const definitions = [
      ['onTimeRequests', 'الطلبات المنجزة في الموعد'],
      ['lateRequests', 'الطلبات المنجزة مع تأخير'],
      ['pendingRequests', 'الطلبات المعلقة']
    ];

    const values = definitions.map(field =>
      count(field[0], field[1])
    );

    const entered = values.filter(value =>
      value !== null
    ).length;

    if (entered > 0 && entered < values.length) {
      throw new Error(
        'أكمل أعداد الطلبات المنجزة في الموعد، ' +
        'والمنجزة مع تأخير، والمعلقة. ' +
        'اكتب صفراً للحالة التي لا توجد فيها طلبات.'
      );
    }

    output.receivedRequests = entered === 0
      ? null
      : values.reduce(
          (total, value) => total + value,
          0
        );
  }

  if (code === 'HR10') {
    [
      [
        'localFilledJobs',
        'localTotalDays',
        'التوظيف المحلي'
      ],
      [
        'externalFilledJobs',
        'externalTotalDays',
        'التوظيف الخارجي'
      ]
    ].forEach(pair => {
      const jobs = count(
        pair[0],
        'عدد الوظائف — ' + pair[2]
      );

      if (missing(output[pair[1]])) return;

      const days = Number(output[pair[1]]);

      if (!Number.isFinite(days) || days < 0) {
        throw new Error(
          'مجموع أيام ' + pair[2] +
          ' يجب أن يكون رقماً لا يقل عن صفر.'
        );
      }

      if (days > 0 && (jobs === null || jobs === 0)) {
        throw new Error(
          'لا يمكن تسجيل أيام ' + pair[2] +
          ' دون عدد وظائف مشغولة أكبر من صفر.'
        );
      }
    });
  }

  if (code === 'HR14') {
    const total = count(
      'totalHeadcount',
      'إجمالي موظفي المنشأة'
    );

    const service = count(
      'hrServiceHeadcount',
      'عدد موظفي خدمات الموارد البشرية'
    );

    if (
      total !== null &&
      service !== null &&
      service > total
    ) {
      throw new Error(
        'عدد موظفي خدمات الموارد البشرية ' +
        'لا يتجاوز إجمالي موظفي المنشأة.'
      );
    }
  }

  return output;
}

function administrativeSpecs_() {
  const items = administrativeSpecsBase_();

  items.forEach(item => {
    if (['AD01', 'AD05'].includes(item.indicatorCode)) {
      item.fields = [
        ['received', 'إجمالي الطلبات المشمولة بالقياس'],
        ['completed', 'الطلبات المنجزة'],
        ['pending', 'الطلبات المفتوحة']
      ];

      item.requiredData =
        'عدد الطلبات المنجزة والمفتوحة؛ ' +
        'الإجمالي يُحتسب تلقائياً.';

      item.formula =
        'الإجمالي = المنجز + المفتوح. ' +
        'نسبة الإنجاز = المنجز ÷ الإجمالي × 100.';

      item.measurementBasis =
        'مجموعة الطلبات المشمولة بقياس الشهر؛ ' +
        'كل طلب إما منجز أو مفتوح.';
    }
  });

  const original = items.find(item =>
    item.indicatorCode === 'AD03'
  );

  original.requiredData =
    'إجمالي المنجز من بطاقة طلبات الصيانة تلقائياً، ' +
    'وعدد المنجز منه ضمن المدة المحددة.';

  const added = JSON.parse(JSON.stringify(original));

  Object.assign(added, {
    indicatorCode: 'AD09',
    name: 'إنجاز طلبات الخدمات الإدارية ضمن المدة المحددة',

    definition:
      'نسبة طلبات الخدمات الإدارية المنجزة ' +
      'ضمن المدة المعتمدة من إجمالي المنجز.',

    purpose:
      'متابعة سرعة إنجاز الخدمات الإدارية.',

    requiredData:
      'إجمالي المنجز من بطاقة طلبات الخدمات الإدارية ' +
      'تلقائياً، وعدد المنجز منه ضمن المدة المحددة.',

    measurementBasis:
      'الطلبات المنجزة ضمن مجموعة القياس للشهر نفسه.',

    enabled: true,
    target: '',
    tolerancePercent: 0,
    displayShape: 'number',
    displayUnits: 1,
    displayWidth: 1,
    displayHeight: 1,
    displayOrientation: 'horizontal',
    order: 9
  });

  items.push(added);
  return items;
}

function administrativeCheckedEntry_(
  code, source, rows, period
) {
  function number(value, label) {
    if (
      value === '' ||
      value === null ||
      value === undefined
    ) return null;

    const result = Number(value);

    if (
      !Number.isFinite(result) ||
      result < 0 ||
      !Number.isInteger(result)
    ) {
      throw new Error(
        label + ': أدخل عدداً صحيحاً لا يقل عن صفر.'
      );
    }

    return result;
  }

  function stored(indicatorCode) {
    const matches = rows.filter(row =>
      administrativePeriod_(row[0]) === period &&
      String(row[1]) === indicatorCode
    );

    if (matches.length > 1) {
      throw new Error(
        'يوجد سجل مكرر للمؤشر ' + indicatorCode
      );
    }

    return matches.length
      ? JSON.parse(String(matches[0][2] || '{}'))
      : {};
  }

  if (['AD01', 'AD05'].includes(code)) {
    const completed = number(
      source.completed, 'الطلبات المنجزة'
    );

    const pending = number(
      source.pending, 'الطلبات المفتوحة'
    );

    if (
      (completed === null) !== (pending === null)
    ) {
      throw new Error(
        'أكمل المنجز والمفتوح، ' +
        'واكتب صفراً إذا لم توجد طلبات في إحدى الحالتين.'
      );
    }

    const linkedCode = code === 'AD01'
      ? 'AD03'
      : 'AD09';

    const linked = stored(linkedCode);

    const onTime = number(
      linked.onTime, 'المنجز ضمن المدة'
    );

    if (
      onTime !== null &&
      (completed === null || onTime > completed)
    ) {
      const linkedCard = cardTitle_('D02', linkedCode);
      throw new Error(
        'المنجز ضمن المدة المسجل في بطاقة ' + linkedCard +
        ' (' + onTime + ') يتجاوز إجمالي المنجز الجديد' + (completed === null ? '' : ' (' + completed + ')') + '. ' +
        'عدّل بطاقة ' + linkedCard + ' أولاً.'
      );
    }

    return {
      received: completed === null
        ? null
        : completed + pending,

      completed: completed,
      pending: pending
    };
  }

  const sourceCode = code === 'AD03'
    ? 'AD01'
    : 'AD05';

  const parent = stored(sourceCode);

  const completed = number(
    parent.completed, 'إجمالي الطلبات المنجزة'
  );

  if (completed === null) {
    throw new Error(
      'أكمل واحفظ بطاقة ' +
      (
        sourceCode === 'AD01'
          ? 'طلبات الصيانة'
          : 'طلبات الخدمات الإدارية'
      ) +
      ' للشهر نفسه أولاً.'
    );
  }

  const onTime = number(
    source.onTime, 'المنجز ضمن المدة المحددة'
  );

  if (onTime !== null && onTime > completed) {
    throw new Error(
      'المنجز ضمن المدة لا يتجاوز إجمالي المنجز (' +
      completed + ').'
    );
  }

  return {
    completed: completed,
    onTime: onTime
  };
}

function setupAdministrativeServiceIndicator() {
  return financeWithLock_(function () {
    const book = SpreadsheetApp.openById(
      APP_CONFIG.SPREADSHEET_ID
    );

    const sheet = book.getSheetByName('Indicators');
    const values = sheet.getDataRange().getValues();
    const headers = values.shift();

    const domainIndex = headers.indexOf('domainCode');
    const codeIndex = headers.indexOf('indicatorCode');

    if (domainIndex < 0 || codeIndex < 0) {
      throw new Error('عناوين شيت المؤشرات غير مكتملة.');
    }

    const existing = values.find(row =>
      String(row[domainIndex]) === 'D02' &&
      String(row[codeIndex]) === 'AD09'
    );

    if (existing) {
      const customIndex = headers.indexOf('isCustom');

      if (
        customIndex >= 0 &&
        String(existing[customIndex]).toLowerCase() === 'true'
      ) {
        throw new Error(
          'الرمز AD09 مستخدم لمؤشر مخصص؛ لا يمكن استبداله.'
        );
      }

      return 'المؤشر موجود بالفعل؛ لم يُعدل.';
    }

    const item = administrativeSpecs_().find(
      indicator => indicator.indicatorCode === 'AD09'
    );

    const orders = values
      .filter(row => String(row[domainIndex]) === 'D02')
      .map(row => {
        const index = headers.indexOf('order');
        return index < 0 ? 0 : Number(row[index]) || 0;
      });

    item.order = Math.max(0, ...orders) + 1;

    const nextRow = sheet.getLastRow() + 1;

    if (nextRow > sheet.getMaxRows()) {
      sheet.insertRowsAfter(sheet.getMaxRows(), 1);
    }

    sheet.getRange(
      nextRow, 1, 1, headers.length
    ).setValues([
      headers.map(key => {
        const value = item[key];

        if (value === undefined || value === null) {
          return '';
        }

        return typeof value === 'object'
          ? JSON.stringify(value)
          : value;
      })
    ]);

    SpreadsheetApp.flush();
    return 'تمت إضافة مؤشر إنجاز الخدمات الإدارية ضمن المدة.';
  });
}

function getLegalData() {
  const book = SpreadsheetApp.openById(
    APP_CONFIG.SPREADSHEET_ID
  );

  const sheet = book.getSheetByName('LegalData');
  const months = {};

  if (!sheet || sheet.getLastRow() < 2) {
    return { months: months };
  }

  const rows = sheet.getRange(
    2,
    1,
    sheet.getLastRow() - 1,
    4
  ).getValues();

  rows.forEach(function (row) {
    const period = row[0] instanceof Date
      ? Utilities.formatDate(
          row[0],
          'Asia/Riyadh',
          'yyyy-MM'
        )
      : String(row[0] || '')
          .replace(/^'/, '')
          .slice(0, 7);

    const code = String(row[1] || '');

    if (!period || !code) return;

    if (!months[period]) {
      months[period] = {};
    }

    try {
      months[period][code] = JSON.parse(
        String(row[2] || '{}')
      );
    } catch (error) {
      throw new Error(
        'تعذر قراءة بيانات بطاقة ' + cardLabel_('D08', code) + '.'
      );
    }
  });

  return { months: months };
}

function legalSpecs_() {
  const definitions = [
    [
  'LG01',
  'القضايا المرفوعة من الشركة',
  'إحصائية',
  'عرض القضايا التي رفعتها الشركة على أطراف أخرى ومتابعة حالتها ومطالباتها.',
  'متابعة القضايا التي تطالب فيها الشركة أطرافاً أخرى.',
  'اسم القضية، الجهة المرفوع عليها، حالة القضية، المرحلة القانونية، ومبلغ المطالبة. وعند إغلاق القضية: تاريخ الإغلاق والنتيجة.',
  'عرض بيانات القضايا في جدول؛ وتظهر بيانات الإغلاق عند إغلاق القضية.',
  'قضية / ريال',
  'القضايا المسجلة وحالتها بنهاية شهر القياس.',
  'none',
  'table'
],
[
  'LG02',
  'القضايا المرفوعة ضد الشركة',
  'إحصائية',
  'عرض القضايا التي رفعها أطراف آخرون على الشركة ومتابعة حالتها ومطالباتها.',
  'متابعة القضايا المرفوعة ضد الشركة.',
  'اسم القضية، الجهة الرافعة للقضية، حالة القضية، المرحلة القانونية، ومبلغ المطالبة. وعند إغلاق القضية: تاريخ الإغلاق والنتيجة.',
  'عرض بيانات القضايا في جدول؛ وتظهر بيانات الإغلاق عند إغلاق القضية.',
  'قضية / ريال',
  'القضايا المسجلة وحالتها بنهاية شهر القياس.',
  'none',
  'table'
],
    [
      'LG03',
      'القيمة المالية للقضايا المرفوعة ضد الشركة',
      'إحصائية',
      'متابعة قيمة مطالبات الأطراف الأخرى في القضايا القائمة ضد الشركة.',
      'اسم القضية، مبلغ المطالبة، والعملة عند اختلافها عن الريال.',
      'عرض قيمة المطالبة لكل قضية وإجمالي المطالبات.',
      'ريال',
      'مطالبات القضايا القائمة بنهاية الشهر.',
      'none',
      'number'
    ],
    [
      'LG04',
      'القيمة المالية للقضايا المرفوعة من الشركة',
      'إحصائية',
      'متابعة قيمة المبالغ التي تطالب بها الشركة في القضايا القائمة التي رفعتها.',
      'اسم القضية، مبلغ المطالبة، والعملة عند اختلافها عن الريال.',
      'عرض قيمة المطالبة لكل قضية وإجمالي المطالبات.',
      'ريال',
      'مطالبات القضايا القائمة بنهاية الشهر.',
      'none',
      'number'
    ],
    [
      'LG05',
      'العقود القريبة من الانتهاء',
      'إحصائية',
      'تنبيه الإدارة للعقود التي تحتاج إلى قرار تجديد أو إنهاء قريباً.',
      'اسم العقد، تاريخ انتهائه، والجهة المالكة أو المسؤولة عنه.',
      'عرض العقود التي تنتهي خلال الشهرين التاليين لشهر القياس وعددها.',
      'عقد',
      'العقود التي تنتهي خلال الشهرين التاليين لشهر القياس.',
      'none',
      'list'
    ],
    [
      'LG06',
      'متوسط مدة مراجعة العقود',
      'مؤشر أداء',
      'قياس سرعة مراجعة العقود وإعادة النسخة القانونية النهائية.',
      'أيام العمل المستغرقة لكل طلب مكتمل المراجعة.',
      'مجموع أيام العمل ÷ عدد الطلبات المكتملة خلال الشهر.',
      'يوم عمل',
      'العقود التي أُعيدت نسختها النهائية خلال الشهر.',
      'lower',
      'number'
    ],
    [
      'LG07',
      'الاستشارات القانونية',
      'مؤشر أداء',
      'متابعة نسبة إنجاز الاستشارات القانونية الواردة خلال الشهر.',
      'عدد الاستشارات الواردة والمنجزة خلال الشهر، والمفتوحة بنهاية الشهر.',
      'المنجز خلال الشهر ÷ الوارد خلال الشهر × 100.',
      '%',
      'الوارد والمنجز خلال الشهر؛ والمفتوح بنهايته. تُحتسب نسبة الإنجاز من المنجز ÷ الوارد.',
      'higher',
      'donut'
    ],
    [
      'LG08',
      'متوسط مدة الرد على الاستشارات القانونية',
      'مؤشر أداء',
      'قياس سرعة الرد على الاستشارات والطلبات القانونية غير التعاقدية.',
      'نوع الطلب، وأيام العمل حتى إرسال الرد.',
      'متوسط أيام العمل لكل نوع من الطلبات التي أُجيب عنها خلال الشهر.',
      'يوم عمل',
      'الطلبات التي صدر ردها خلال الشهر؛ وتُستثنى مراجعة العقود.',
      'lower',
      'number'
    ],
    [
      'LG09',
      'المخالفات والغرامات القانونية',
      'إحصائية',
      'متابعة المخالفات والغرامات النظامية التي يتولاها الفريق القانوني.',
      'اسم أو نوع المخالفة، تاريخ تسجيلها، قيمة الغرامة، وحالة المعالجة.',
      'عرض عدد المخالفات الجديدة وقيمة غراماتها وحالة معالجتها.',
      'مخالفة / ريال',
      'المخالفات المسجلة خلال الشهر؛ وحالة المعالجة بنهايته.',
      'none',
      'numbers'
    ]
  ];

  return definitions.map(function (row) {
    return {
      domainCode: 'D08',
      indicatorCode: row[0],
      name: row[1],
      type: row[2],
      definition: row[3],
      purpose: row[4],
      requiredData: row[5],
      formula: row[6],
      unit: row[7],
      measurementBasis: row[8],
      performanceDirection: row[9],
      displayShape: row[10],
      displayUnits: 1,
      displayOrientation: 'horizontal',
      enabled: true,
      target: '',
      tolerancePercent: 0,
      customFields: '[]'
    };
  });
}


function legalEnsureSpecs_() {
  const book = SpreadsheetApp.openById(
    APP_CONFIG.SPREADSHEET_ID
  );

  let sheet = book.getSheetByName('Indicators');

  if (!sheet) {
    sheet = book.insertSheet('Indicators');
  }

  const requiredHeaders = [
    'domainCode',
    'indicatorCode',
    'name',
    'type',
    'definition',
    'purpose',
    'requiredData',
    'formula',
    'unit',
    'measurementBasis',
    'performanceDirection',
    'displayShape',
    'displayUnits',
    'displayOrientation',
    'enabled',
    'target',
    'tolerancePercent',
    'customFields'
  ];

  let headers = sheet.getLastRow()
    ? sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
    : [];

  requiredHeaders.forEach(function (header) {
    if (!headers.includes(header)) {
      headers.push(header);
    }
  });

  const oldRows = sheet.getLastRow() > 1
    ? sheet.getRange(
        2,
        1,
        sheet.getLastRow() - 1,
        Math.max(sheet.getLastColumn(), 1)
      ).getValues()
    : [];

  const existingCodes = new Set();

  oldRows.forEach(function (row) {
    const codeIndex = headers.indexOf('indicatorCode');
    if (codeIndex >= 0 && row[codeIndex]) {
      existingCodes.add(String(row[codeIndex]));
    }
  });

  const newRows = legalSpecs_()
    .filter(function (item) {
      return !existingCodes.has(item.indicatorCode);
    })
    .map(function (item) {
      return headers.map(function (header) {
        const value = item[header];
        return value === undefined || value === null
          ? ''
          : value;
      });
    });

  const originalRows = oldRows.map(function (row) {
    return headers.map(function (_, index) {
      return row[index] === undefined ? '' : row[index];
    });
  });

  const outputRows = originalRows.concat(newRows);
  const output = [headers].concat(outputRows);

  if (sheet.getMaxColumns() < headers.length) {
    sheet.insertColumnsAfter(
      sheet.getMaxColumns(),
      headers.length - sheet.getMaxColumns()
    );
  }

  sheet.getRange(
    1,
    1,
    output.length,
    headers.length
  ).setValues(output);
}

function saveLegalIndicatorData(payload) {
  if (
    !payload ||
    payload.domainCode !== 'D08'
  ) {
    throw new Error('طلب حفظ بيانات القانونية غير صالح.');
  }

  const period = String(payload.period || '');

  if (!financeEntryPeriods_().includes(period)) {
    throw new Error(
      'الإدخال متاح للشهر الحالي والسابق فقط.'
    );
  }

    const allowedProperties = {
    LG01: 'companyCases',
    LG02: 'againstCases',
    LG05: 'contracts',
    LG09: 'violations'
  };

  const code = String(payload.indicatorCode || '');
  const property = allowedProperties[code];

    if (!property && !['LG06', 'LG07', 'LG08'].includes(code)) {
    throw new Error(
      'هذا المؤشر يُحتسب من بيانات مؤشر قانوني آخر ولا يقبل إدخالاً مستقلاً.'
    );
  }

  const settings = getIndicatorSettings('D08').indicators;
  const item = settings.find(function (indicator) {
    return indicator.indicatorCode === code;
  });

  if (
    !item ||
    !(
      item.enabled === true ||
      String(item.enabled).toLowerCase() === 'true'
    )
  ) {
    throw new Error('المؤشر غير معروف أو معطّل.');
  }

  const source = payload.data;

  if (
    !source ||
    typeof source !== 'object' ||
    Array.isArray(source)
  ) {
    throw new Error('بيانات المؤشر غير صالحة.');
  }

  let clean;

    if (code === 'LG06' || code === 'LG07' || code === 'LG08') {
    function legalNumberOrNull(value, label, wholeNumber) {
      if (value === '' || value === null || value === undefined) {
        return null;
      }

      const number = Number(value);

      if (
        !Number.isFinite(number) ||
        number < 0 ||
        (wholeNumber && !Number.isInteger(number))
      ) {
        throw new Error('تحقق من قيمة: ' + label + '.');
      }

      return number;
    }

        const fields =
      code === 'LG06'
        ? [
            {
              key: 'totalReviewDays',
              label: 'إجمالي مدة مراجعة العقود',
              wholeNumber: false
            },
            {
              key: 'reviewCount',
              label: 'عدد العقود التي اكتملت مراجعتها',
              wholeNumber: true
            }
          ]
        : code === 'LG07'
          ? [
              {
                key: 'received',
                label: 'عدد الاستشارات الواردة',
                wholeNumber: true
              },
              {
                key: 'completed',
                label: 'عدد الاستشارات المنجزة',
                wholeNumber: true
              },
              {
                key: 'open',
                label: 'عدد الاستشارات المفتوحة',
                wholeNumber: true
              }
            ]
          : [
              {
                key: 'totalResponseDays',
                label: 'إجمالي أيام الرد على الاستشارات',
                wholeNumber: false
              }
            ];

    clean = {};

      fields.forEach(function (field) {
      clean[field.key] = legalNumberOrNull(
        source[field.key],
        field.label,
        field.wholeNumber
      );
    });

    if (code === 'LG07') {
      if (
        clean.received === null ||
        clean.completed === null ||
        clean.open === null
      ) {
        throw new Error(
          'أدخل أعداد الاستشارات الواردة والمنجزة والمفتوحة.'
        );
      }

      if (clean.received !== clean.completed + clean.open) {
        throw new Error(
          'عدد الاستشارات الواردة يجب أن يساوي مجموع الاستشارات المنجزة والمفتوحة.'
        );
      }
    }
  } else {
    if (
      !Array.isArray(source[property]) ||
      source[property].length > 300
    ) {
      throw new Error('قائمة البيانات غير صالحة.');
    }

    clean = JSON.parse(JSON.stringify(source));

    clean[property] = clean[property].map(function (row) {
      if (!row || typeof row !== 'object' || Array.isArray(row)) {
        throw new Error('يوجد صف بيانات غير صالح.');
      }

      const name = String(
        row.name || row.contractName || row.caseName || row.topic || ''
      ).trim();

      if (!name) {
        throw new Error('أدخل الاسم أو وصف البند لكل صف.');
      }

            row.name = name;

      Object.keys(row).forEach(function (key) {
        if (typeof row[key] === 'string') {
          row[key] = row[key].trim();
        }
      });

      if (code === 'LG09') {
        const authority = String(row.authority || '').trim();
        const amount = Number(row.fineAmount);

        if (!authority) {
          throw new Error('أدخل الجهة المخالفة لكل مخالفة.');
        }

        if (
          row.fineAmount === '' ||
          row.fineAmount === null ||
          row.fineAmount === undefined ||
          !Number.isFinite(amount) ||
          amount < 0
        ) {
          throw new Error('أدخل قيمة صحيحة للغرامة.');
        }

        return {
          name: name,
          fineAmount: amount,
          authority: authority
        };
      }

      return row;
    });
  }

  const lock = tenantLock_('data-D08');
  lock.waitLock(30000);

  try {
    const book = SpreadsheetApp.openById(
      APP_CONFIG.SPREADSHEET_ID
    );

    let sheet = book.getSheetByName('LegalData');

    if (!sheet) {
      sheet = book.insertSheet('LegalData');
      sheet.getRange(1, 1, 1, 4).setValues([[
        'period',
        'indicatorCode',
        'dataJSON',
        'updatedAt'
      ]]);
    }

    const lastRow = sheet.getLastRow();
    const rows = lastRow > 1
      ? sheet.getRange(2, 1, lastRow - 1, 4).getValues()
      : [];

    const matches = [];

    rows.forEach(function (row, index) {
      const rowPeriod = row[0] instanceof Date
        ? Utilities.formatDate(
            row[0],
            'Asia/Riyadh',
            'yyyy-MM'
          )
        : String(row[0] || '').replace(/^'/, '').slice(0, 7);

      if (rowPeriod === period && String(row[1]) === code) {
        matches.push(index);
      }
    });

    if (matches.length > 1) {
      throw new Error('يوجد سجل مكرر لهذه البطاقة في الشهر.');
    }

    const oldData = matches.length
      ? JSON.parse(rows[matches[0]][2] || '{}')
      : {};

    if (
      unifiedCanonical_(oldData) !==
      unifiedCanonical_(payload.expectedData || {})
    ) {
      throw new Error(
        'تغيرت البيانات منذ فتح البطاقة. أغلقها وافتحها مجدداً ثم أعد المحاولة.'
      );
    }

    const json = JSON.stringify(clean);

    if (json.length > 45000) {
      throw new Error('حجم بيانات البطاقة يتجاوز السعة المسموحة.');
    }

    const targetRow = matches.length
      ? matches[0] + 2
      : sheet.getLastRow() + 1;

    sheet.getRange(targetRow, 1, 1, 4).setValues([[
      "'" + period,
      code,
      json,
      new Date().toISOString()
    ]]);

    SpreadsheetApp.flush();

    return {
      success: true,
      period: period,
      indicatorCode: code,
      data: clean,
      updatedAt: new Date().toISOString()
    };

  } finally {
    lock.releaseLock();
  }
}

function strategyEnsureSheets_() {
  const book = SpreadsheetApp.openById(
    APP_CONFIG.SPREADSHEET_ID
  );

  let setup = book.getSheetByName('StrategySetup');
  if (!setup) {
    setup = book.insertSheet('StrategySetup');
    setup.getRange(1, 1, 1, 2).setValues([
      ['configJSON', 'updatedAt']
    ]);
    setup.getRange(2, 1, 1, 2).setValues([
      [JSON.stringify({ goals: [] }), new Date()]
    ]);
  }

  let data = book.getSheetByName('StrategyData');
  if (!data) {
    data = book.insertSheet('StrategyData');
    data.getRange(1, 1, 1, 3).setValues([
      ['period', 'dataJSON', 'updatedAt']
    ]);
  }

  return { setup: setup, data: data };
}

function strategyReadConfig_() {
  const sheets = strategyEnsureSheets_();
  const raw = sheets.setup.getRange(2, 1).getValue();

  try {
    const config = JSON.parse(String(raw || '{"goals":[]}'));

     return {
      goals: Array.isArray(config.goals) ? config.goals : [],
      cards: Array.isArray(config.cards) ? config.cards : [],
      cardOrder: Array.isArray(config.cardOrder)
        ? config.cardOrder
        : []
    };
  } catch (error) {
    throw new Error('تعذر قراءة إعدادات الخطة الاستراتيجية.');
  }
}

function getStrategySettings() {
  return strategyReadConfig_();
}

function saveStrategyCardSettings(payload) {
  if (!payload || !/^ST0[1-7]$/.test(String(payload.indicatorCode || ''))) {
    throw new Error('بيانات إعداد المؤشر غير صالحة.');
  }

  const indicatorCode = String(payload.indicatorCode);
  const name = String(payload.name || '').trim();
  const definition = String(payload.definition || '').trim();
  const purpose = String(payload.purpose || '').trim();
  const measurementBasis = String(payload.measurementBasis || '').trim();
  const formula = String(payload.formula || '').trim();
  const type = String(payload.type || '');
  const performanceDirection = String(payload.performanceDirection || '');
  const displayShape = String(payload.displayShape || '');
  const displayWidth = Number(payload.displayWidth);
  const displayHeight = Number(payload.displayHeight);

  if (!name || !definition || !purpose || !measurementBasis || !formula) {
    throw new Error('أكمل اسم المؤشر وتعريفه وهدفه وأساس القياس وشرح الاحتساب.');
  }

  if (!['مؤشر أداء', 'إحصائية'].includes(type)) {
    throw new Error('اختر نوعاً صحيحاً للمؤشر.');
  }

  if (!['higher', 'lower', 'none'].includes(performanceDirection)) {
    throw new Error('اختر اتجاه أداء صحيحاً.');
  }

   const supportedShapes = {
    ST01: ['number', 'battery', 'pie'],
    ST02: ['table'],
    ST03: ['table'],
    ST04: ['donut', 'pie3dMulti', 'table'],
    ST05: ['donut', 'pie3dMulti', 'table'],
    ST06: ['overlayBars', 'overlayColumns', 'table'],
    ST07: ['overlayBars', 'overlayColumns', 'table']
  };

  if (!supportedShapes[indicatorCode].concat(shapeLinked_(indicatorCode)).includes(displayShape)) {
    throw new Error('شكل العرض المختار غير متاح لهذا المؤشر.');
  }

  if (
    !Number.isInteger(displayWidth) ||
    displayWidth < 1 ||
    displayWidth > 4 ||
    !Number.isInteger(displayHeight) ||
    displayHeight < 1 ||
    displayHeight > 4
  ) {
    throw new Error('يجب أن يكون العرض والارتفاع من 1 إلى 4 وحدات.');
  }

  const card = {
    indicatorCode: indicatorCode,
    name: name,
    definition: definition,
    purpose: purpose,
    measurementBasis: measurementBasis,
    formula: formula,
    type: type,
    performanceDirection: performanceDirection,
    displayShape: displayShape,
    displayWidth: displayWidth,
    displayHeight: displayHeight,
    enabled: payload.enabled === true
  };

  const lock = tenantLock_('strategy');
  lock.waitLock(30000);

  try {
    const sheets = strategyEnsureSheets_();
    const config = strategyReadConfig_();
    const cards = config.cards.slice();
    const index = cards.findIndex(function (item) {
      return item.indicatorCode === indicatorCode;
    });

    if (index === -1) cards.push(card);
    else cards[index] = card;

    sheets.setup.getRange(2, 1, 1, 2).setValues([
      [
        JSON.stringify({
          goals: config.goals,
          cards: cards,
          cardOrder: config.cardOrder
        }),
        new Date()
      ]
    ]);

    SpreadsheetApp.flush();

    return {
      success: true,
      cards: cards
    };
  } finally {
    lock.releaseLock();
  }
}
function saveStrategyCustomCard(payload) {
  if (!payload || typeof payload !== 'object') {
    throw new Error('بيانات المؤشر الجديد غير صالحة.');
  }

  const name = String(payload.name || '').trim();
  const definition = String(payload.definition || '').trim();
  const purpose = String(payload.purpose || '').trim();
  const requiredData = String(payload.requiredData || '').trim();
  const measurementBasis = String(payload.measurementBasis || '').trim();
  const formula = String(payload.formula || '').trim();
  const unit = String(payload.unit || '').trim();
  const type = String(payload.type || '');
  const performanceDirection = String(payload.performanceDirection || '');
  const displayShape = String(payload.displayShape || '');
  const displayWidth = Number(payload.displayWidth);
  const displayHeight = Number(payload.displayHeight);
  const fieldsSource = Array.isArray(payload.fields)
    ? payload.fields
    : [];

  if (!name || !definition || !purpose || !requiredData ||
      !measurementBasis || !formula || !unit) {
    throw new Error('أكمل بيانات تعريف المؤشر وحقول الإدخال.');
  }

  if (!['مؤشر أداء', 'إحصائية'].includes(type)) {
    throw new Error('اختر نوعاً صحيحاً للمؤشر.');
  }

  if (!['higher', 'lower', 'none'].includes(performanceDirection)) {
    throw new Error('اختر اتجاه أداء صحيحاً.');
  }

  if (!displayShape) {
    throw new Error('اختر شكل عرض المؤشر.');
  }

  if (
    !Number.isInteger(displayWidth) ||
    displayWidth < 1 ||
    displayWidth > 4 ||
    !Number.isInteger(displayHeight) ||
    displayHeight < 1 ||
    displayHeight > 4
  ) {
    throw new Error('يجب أن يكون عرض البطاقة وارتفاعها من 1 إلى 4.');
  }

  const calculationConfig =
    payload.calculationConfig &&
    typeof payload.calculationConfig === 'object'
      ? payload.calculationConfig
      : {};

  const calculationType = String(calculationConfig.type || 'direct');

  if (!['direct', 'ratio'].includes(calculationType)) {
    throw new Error('طريقة احتساب المؤشر غير صحيحة.');
  }

  const requiredFieldCount = calculationType === 'ratio' ? 2 : 1;

  if (fieldsSource.length !== requiredFieldCount) {
    throw new Error(
      calculationType === 'ratio'
        ? 'مؤشر النسبة يحتاج إلى حقلي إدخال.'
        : 'الإدخال المباشر يحتاج إلى حقل واحد.'
    );
  }

  const fields = fieldsSource.map(function (field, index) {
    const label = String(field.label || '').trim();

    if (!label) {
      throw new Error('اكتب اسم كل حقل إدخال.');
    }

    return {
      key: 'field' + (index + 1),
      label: label
    };
  });

  const target =
    payload.target === '' ||
    payload.target === null ||
    payload.target === undefined
      ? null
      : Number(payload.target);

  const tolerancePercent =
    payload.tolerancePercent === '' ||
    payload.tolerancePercent === null ||
    payload.tolerancePercent === undefined
      ? 0
      : Number(payload.tolerancePercent);

  if (
    target !== null &&
    (!Number.isFinite(target) || target < 0)
  ) {
    throw new Error('أدخل مستهدفاً صحيحاً أو اتركه فارغاً.');
  }

  if (!Number.isFinite(tolerancePercent) || tolerancePercent < 0) {
    throw new Error('أدخل هامش سماح صحيحاً.');
  }

  const requestedCode = String(payload.indicatorCode || '').trim();

  if (requestedCode && !/^STC_[A-Za-z0-9_-]+$/.test(requestedCode)) {
    throw new Error('رمز المؤشر الجديد غير صحيح.');
  }

  const indicatorCode = requestedCode ||
    'STC_' + Utilities.getUuid().replace(/-/g, '');

  const card = {
    indicatorCode: indicatorCode,
    isCustom: true,
    name: name,
    definition: definition,
    purpose: purpose,
    requiredData: requiredData,
    measurementBasis: measurementBasis,
    formula: formula,
    unit: unit,
    type: type,
    performanceDirection: performanceDirection,
    target: target,
    tolerancePercent: tolerancePercent,
    displayShape: displayShape,
    displayWidth: displayWidth,
    displayHeight: displayHeight,
    enabled: payload.enabled !== false,
    fields: fields,
    calculationConfig: calculationType === 'ratio'
      ? {
          type: 'ratio',
          numerator: 'field1',
          denominator: 'field2',
          multiplier: 100
        }
      : {
          type: 'direct',
          numerator: 'field1',
          multiplier: 1
        }
  };

  const lock = tenantLock_('strategy');
  lock.waitLock(30000);

  try {
    const sheets = strategyEnsureSheets_();
    const config = strategyReadConfig_();
    const cards = config.cards.slice();
    const index = cards.findIndex(function (item) {
      return item.indicatorCode === indicatorCode;
    });

    if (index !== -1 && cards[index].isCustom !== true) {
      throw new Error('لا يمكن استبدال مؤشر استراتيجي أساسي بمؤشر جديد.');
    }

    const duplicateName = cards.some(function (item) {
      return item.indicatorCode !== indicatorCode &&
        String(item.name || '').trim().toLocaleLowerCase() ===
          name.toLocaleLowerCase();
    });

    if (duplicateName) {
      throw new Error('يوجد مؤشر آخر بالاسم نفسه.');
    }

    if (index === -1) cards.push(card);
    else cards[index] = card;

    sheets.setup.getRange(2, 1, 1, 2).setValues([
      [
        JSON.stringify({
          goals: config.goals,
          cards: cards,
          cardOrder: config.cardOrder
        }),
        new Date()
      ]
    ]);

    SpreadsheetApp.flush();

    return {
      success: true,
      indicator: card,
      cards: cards
    };
  } finally {
    lock.releaseLock();
  }
}
function saveStrategySettings(payload) {
  if (!payload || !Array.isArray(payload.goals) || !payload.goals.length) {
    throw new Error('أدخل هدفاً استراتيجياً واحداً على الأقل.');
  }

  const goals = [];
  const goalNames = new Set();
  let goalWeightTotal = 0;

  payload.goals.forEach(function (goal) {
    const name = String(goal.name || '').trim();
    const weight = Number(goal.weight);

    if (!name || goalNames.has(name.toLocaleLowerCase())) {
      throw new Error('أسماء الأهداف الاستراتيجية مطلوبة ويجب ألا تتكرر.');
    }

    if (!Number.isFinite(weight) || weight < 0) {
      throw new Error('أدخل وزناً صحيحاً لكل هدف استراتيجي.');
    }

    if (!Array.isArray(goal.kpis) || !goal.kpis.length) {
      throw new Error('اربط مؤشراً واحداً على الأقل بكل هدف.');
    }

    goalNames.add(name.toLocaleLowerCase());
    goalWeightTotal += weight;

    const kpis = [];
    const kpiNames = new Set();
    let kpiWeightTotal = 0;

    goal.kpis.forEach(function (kpi) {
      const kpiName = String(kpi.name || '').trim();
      const unit = String(kpi.unit || '').trim();
      const direction = String(kpi.direction || '');
            const rawTarget = kpi.target;
      const target =
        rawTarget === '' || rawTarget === null || rawTarget === undefined
          ? null
          : Number(rawTarget);
      const kpiWeight = Number(kpi.weight);

      if (!kpiName || kpiNames.has(kpiName.toLocaleLowerCase())) {
        throw new Error('أسماء المؤشرات داخل الهدف مطلوبة ويجب ألا تتكرر.');
      }

      if (!unit || !['higher', 'lower'].includes(direction)) {
        throw new Error('أكمل وحدة المؤشر واتجاهه.');
      }

            if (
        target !== null &&
        (!Number.isFinite(target) || target < 0)
      ) {
        throw new Error('أدخل مستهدفاً صحيحاً للمؤشر: ' + kpiName);
      }

      if (!Number.isFinite(kpiWeight) || kpiWeight < 0) {
        throw new Error('أدخل وزناً صحيحاً للمؤشر: ' + kpiName);
      }

      kpiNames.add(kpiName.toLocaleLowerCase());
      kpiWeightTotal += kpiWeight;

      kpis.push({
        name: kpiName,
        unit: unit,
        direction: direction,
        target: target,
        weight: kpiWeight,
        displayShape: String(kpi.displayShape || 'number')
      });
    });

    if (Math.abs(kpiWeightTotal - 100) > 0.01) {
      throw new Error(
        'يجب أن يكون مجموع أوزان مؤشرات الهدف «' + name + '» مساوياً 100%.'
      );
    }

    goals.push({
      name: name,
      weight: weight,
      kpis: kpis
    });
  });

  if (Math.abs(goalWeightTotal - 100) > 0.01) {
    throw new Error('يجب أن يكون مجموع أوزان الأهداف الاستراتيجية مساوياً 100%.');
  }

  const lock = tenantLock_('strategy');
  lock.waitLock(30000);

  try {
    const sheets = strategyEnsureSheets_();
    const currentConfig = strategyReadConfig_();

    sheets.setup.getRange(2, 1, 1, 2).setValues([
      [
        JSON.stringify({
          goals: goals,
          cards: currentConfig.cards,
          cardOrder: strategyCardOrder_(currentConfig)
        }),
        new Date()
      ]
    ]);

    SpreadsheetApp.flush();

    return {
      success: true,
      goals: goals,
      cards: currentConfig.cards,
      cardOrder: strategyCardOrder_(currentConfig)
    };
  } finally {
    lock.releaseLock();
  }
}

function strategyPeriod_(value) {
  return value instanceof Date
    ? Utilities.formatDate(value, 'Asia/Riyadh', 'yyyy-MM')
    : String(value || '').replace(/^'/, '').slice(0, 7);
}

function getStrategyData() {
  const sheets = strategyEnsureSheets_();
  const sheet = sheets.data;
  const months = {};

  if (sheet.getLastRow() < 2) {
    return { months: months };
  }

  sheet.getRange(2, 1, sheet.getLastRow() - 1, 3)
    .getValues()
    .forEach(function (row) {
      const period = strategyPeriod_(row[0]);
      if (!period) return;

      try {
        months[period] = JSON.parse(String(row[1] || '{}'));
      } catch (error) {
        throw new Error('تعذر قراءة بيانات الاستراتيجية لشهر ' + period + '.');
      }
    });

  return { months: months };
}

function saveStrategyMonthlyData(payload) {
  if (!payload || payload.domainCode !== 'D09') {
    throw new Error('طلب حفظ بيانات الاستراتيجية غير صالح.');
  }

  const period = String(payload.period || '');
  if (!financeEntryPeriods_().includes(period)) {
    throw new Error('الإدخال متاح للشهر الحالي والشهر السابق فقط.');
  }

  const source = payload.data;
  if (!source || typeof source !== 'object' || Array.isArray(source)) {
    throw new Error('بيانات الاستراتيجية غير صالحة.');
  }

  const config = strategyReadConfig_();
  const configuredKpis = [];

  config.goals.forEach(function (goal) {
    (goal.kpis || []).forEach(function (kpi) {
      configuredKpis.push({
        goalName: goal.name,
        kpiName: kpi.name
      });
    });
  });

  const allowedKpis = new Set(
    configuredKpis.map(function (item) {
      return item.goalName + '::' + item.kpiName;
    })
  );

  const kpis = Array.isArray(source.kpis) ? source.kpis : [];
  const seenKpis = new Set();

  const cleanKpis = kpis.map(function (item) {
    const goalName = String(item.goalName || '').trim();
    const kpiName = String(item.kpiName || '').trim();
    const key = goalName + '::' + kpiName;

    if (!allowedKpis.has(key) || seenKpis.has(key)) {
      throw new Error('يوجد مؤشر غير معرّف أو مكرر في بيانات الأداء.');
    }

    seenKpis.add(key);

    if (
      item.target === '' ||
      item.target === null ||
      item.target === undefined
    ) {
      throw new Error('أدخل المستهدف للمؤشر: ' + kpiName);
    }

    const target = Number(item.target);

    if (!Number.isFinite(target) || target < 0) {
      throw new Error('أدخل مستهدفاً صحيحاً للمؤشر: ' + kpiName);
    }

    let actual = null;

    if (item.actual !== '' && item.actual !== null && item.actual !== undefined) {
      actual = Number(item.actual);

      if (!Number.isFinite(actual) || actual < 0) {
        throw new Error('أدخل قيمة فعلية صحيحة للمؤشر: ' + kpiName);
      }
    }

    return {
      goalName: goalName,
      kpiName: kpiName,
      target: target,
      actual: actual
    };
  });

  const risks = Array.isArray(source.risks) ? source.risks : [];
  const riskNames = new Set();
  const allowedSeverities = ['حرج', 'مرتفع', 'متوسط', 'منخفض'];

  const cleanRisks = risks.map(function (risk) {
    const name = String(risk.name || '').trim();
    const severity = String(risk.severity || '').trim();
    const status = String(risk.status || '').trim();
    const key = name.toLocaleLowerCase();

    if (!name || riskNames.has(key)) {
      throw new Error('أسماء المخاطر مطلوبة ويجب ألا تتكرر.');
    }

    if (!allowedSeverities.includes(severity)) {
      throw new Error('اختر مستوى خطورة صحيحاً للخطر: ' + name);
    }

    if (!status) {
      throw new Error('أدخل حالة معالجة الخطر: ' + name);
    }

    riskNames.add(key);
    return { name: name, severity: severity, status: status };
  });

  const initiatives = Array.isArray(source.initiatives)
    ? source.initiatives
    : [];
  const initiativeNames = new Set();
  const allowedStatuses = ['وفق الخطة', 'متأخرة', 'متعثر'];

  function strategyNumber_(value, label, max) {
    const number = Number(value);
    if (
      value === '' ||
      value === null ||
      value === undefined ||
      !Number.isFinite(number) ||
      number < 0 ||
      (max !== undefined && number > max)
    ) {
      throw new Error('أدخل قيمة صحيحة في «' + label + '».');
    }
    return number;
  }

  const cleanInitiatives = initiatives.map(function (initiative) {
    const name = String(initiative.name || '').trim();
    const status = String(initiative.status || '').trim();
    const key = name.toLocaleLowerCase();

    if (!name || initiativeNames.has(key)) {
      throw new Error('أسماء المبادرات مطلوبة ويجب ألا تتكرر.');
    }

    if (!allowedStatuses.includes(status)) {
      throw new Error('اختر حالة صحيحة للمبادرة: ' + name);
    }

    initiativeNames.add(key);

    return {
      name: name,
      status: status,
      plannedProgress: strategyNumber_(
        initiative.plannedProgress,
        'الإنجاز المخطط للمبادرة ' + name,
        100
      ),
      actualProgress: strategyNumber_(
        initiative.actualProgress,
        'الإنجاز الفعلي للمبادرة ' + name,
        100
      ),
      budget: strategyNumber_(
        initiative.budget,
        'موازنة المبادرة ' + name
      ),
      expenditure: strategyNumber_(
        initiative.expenditure,
        'مصروفات المبادرة ' + name
      )
    };
  });

  const customCards = (config.cards || []).filter(function (card) {
    return card.isCustom === true;
  });

  const customSource =
    source.customIndicators &&
    typeof source.customIndicators === 'object' &&
    !Array.isArray(source.customIndicators)
      ? source.customIndicators
      : {};

  const cleanCustomIndicators = {};

  customCards.forEach(function (card) {
    const cardInput =
      customSource[card.indicatorCode] &&
      typeof customSource[card.indicatorCode] === 'object'
        ? customSource[card.indicatorCode]
        : {};

    const cleanFields = {};

    (Array.isArray(card.fields) ? card.fields : []).forEach(function (field) {
      const rawValue = cardInput[field.key];

      if (
        rawValue === '' ||
        rawValue === null ||
        rawValue === undefined
      ) {
        cleanFields[field.key] = null;
        return;
      }

      const value = Number(rawValue);

      if (!Number.isFinite(value)) {
        throw new Error(
          'أدخل قيمة رقمية صحيحة في «' + field.label + '».'
        );
      }

      cleanFields[field.key] = value;
    });

    cleanCustomIndicators[card.indicatorCode] = cleanFields;
  });

  const clean = {
    kpis: cleanKpis,
    risks: cleanRisks,
    initiatives: cleanInitiatives,
    customIndicators: cleanCustomIndicators
  };

  const lock = tenantLock_('strategy');
  lock.waitLock(30000);

  try {
    const sheet = strategyEnsureSheets_().data;
    const lastRow = sheet.getLastRow();
    const rows = lastRow > 1
      ? sheet.getRange(2, 1, lastRow - 1, 3).getValues()
      : [];

    const matches = [];
    rows.forEach(function (row, index) {
      if (strategyPeriod_(row[0]) === period) {
        matches.push(index);
      }
    });

    if (matches.length > 1) {
      throw new Error('يوجد سجل مكرر لهذا الشهر في بيانات الاستراتيجية.');
    }

    const storedData = matches.length
      ? JSON.parse(String(rows[matches[0]][1] || '{}'))
      : {};

    const emptyData = {
      kpis: [],
      risks: [],
      initiatives: []
    };

        const oldData = {
      kpis: Array.isArray(storedData.kpis)
        ? storedData.kpis
        : [],
      risks: Array.isArray(storedData.risks)
        ? storedData.risks
        : [],
      initiatives: Array.isArray(storedData.initiatives)
        ? storedData.initiatives
        : [],
      customIndicators:
        storedData.customIndicators &&
        typeof storedData.customIndicators === 'object' &&
        !Array.isArray(storedData.customIndicators)
          ? storedData.customIndicators
          : {}
    };

    const expectedSource = payload.expectedData || {};

    const expectedData = {
      kpis: Array.isArray(expectedSource.kpis)
        ? expectedSource.kpis
        : [],
      risks: Array.isArray(expectedSource.risks)
        ? expectedSource.risks
        : [],
      initiatives: Array.isArray(expectedSource.initiatives)
        ? expectedSource.initiatives
        : [],
      customIndicators:
        expectedSource.customIndicators &&
        typeof expectedSource.customIndicators === 'object' &&
        !Array.isArray(expectedSource.customIndicators)
          ? expectedSource.customIndicators
          : {}
    };

    if (
      unifiedCanonical_(oldData) !==
      unifiedCanonical_(expectedData)
    ) {
      throw new Error(
        'تغيرت البيانات منذ فتح الشاشة. حدّث الصفحة ثم أعد المحاولة.'
      );
    }

    const targetRow = matches.length
      ? matches[0] + 2
      : sheet.getLastRow() + 1;

    sheet.getRange(targetRow, 1, 1, 3).setValues([[
      "'" + period,
      JSON.stringify(clean),
      new Date()
    ]]);

    SpreadsheetApp.flush();

    return {
      success: true,
      period: period,
      data: clean
    };
  } finally {
    lock.releaseLock();
  }
}

/** عدد المؤشرات المفعّلة المعروضة في الصفحة الرئيسية للآدمن. */
function getAdminHomeIndicatorCount() {
  const settings = getCompanySettings();
  const domains = (settings.domains || []).filter(
    domain => domain.enabled === true
  );

  return domains.reduce((total, domain) => {
    const result = getIndicatorSettingsCore_(domain.code);
    const indicators = Array.isArray(result.indicators)
      ? result.indicators
      : [];

    return total + indicators.filter(
      item => item.enabled === true ||
        String(item.enabled).toLowerCase() === 'true'
    ).length;
  }, 0);
}


/* إعدادات النظام العامة الخاصة بالشركة */
function defaultAdminSystemSettings_() {
  return {
    period: 'monthly',
    closingDay: '',
    defaultTolerance: 0,
    reminders: [
      {id:'rem-1',name:'التذكير الأول',day:'1',time:'08:00',to:'managers',cc:'admin',subject:'استكمال بيانات مؤشرات الأداء للشهر',body:'السلام عليكم،\n\nنأمل استكمال بيانات مؤشرات الأداء الخاصة بمجالكم عن شهر القياس، والتأكد من حفظ البيانات قبل موعد الإغلاق.\n\nشكراً لتعاونكم.'},
      {id:'rem-2',name:'التذكير الثاني',day:'3',time:'08:00',to:'incomplete',cc:'admin',subject:'تذكير باستكمال بيانات مؤشرات الأداء',body:'السلام عليكم،\n\nلا تزال بيانات مؤشرات الأداء لمجالكم غير مكتملة. نأمل الدخول واستكمالها وحفظها في أقرب وقت.\n\nشكراً لتعاونكم.'},
      {id:'rem-3',name:'تقرير الرئيس التنفيذي',day:'after-close',time:'08:00',to:'senior',cc:'managers_admin',subject:'ملخص استكمال إدخال مؤشرات الأداء',body:'السلام عليكم،\n\nمرفق ملخص المجالات التي لم تستكمل بيانات مؤشرات الأداء حتى موعد الإغلاق.\n\nمع التحية.'}
    ]
  };
}

function normalizeAdminSystemSettings_(input) {
  const defaults = defaultAdminSystemSettings_();
  const source = input && typeof input === 'object' ? input : {};
  const tolerance = Number(source.defaultTolerance);
  if (!Number.isFinite(tolerance) || tolerance < 0 || tolerance > 100) {
    throw new Error('هامش السماح يجب أن يكون بين 0 و100.');
  }
  const closeDay = source.closingDay === '' || source.closingDay == null ? '' : String(source.closingDay);
  if (closeDay && (!/^([1-9]|[12]\d|3[01])$/.test(closeDay))) {
    throw new Error('اختر يوم إغلاق صحيحاً من 1 إلى 31.');
  }
  const allowedTo = ['managers','incomplete','senior','admin'];
  const allowedCc = ['none','admin','managers','managers_admin','senior'];
  const reminders = Array.isArray(source.reminders) ? source.reminders : defaults.reminders;
  if (reminders.length > 20) throw new Error('لا يمكن إضافة أكثر من 20 تذكيراً.');
  const clean = reminders.map(function(item,index) {
    const day = String(item.day == null ? '' : item.day);
    if (day !== 'after-close' && !/^([1-9]|[12]\d|3[01])$/.test(day)) throw new Error('يوم الإرسال في التذكير ' + (index+1) + ' غير صحيح.');
    const time = String(item.time || '08:00');
    if (!/^([01]\d|2[0-3]):[0-5]\d$/.test(time)) throw new Error('وقت التذكير ' + (index+1) + ' غير صحيح.');
    const to = allowedTo.indexOf(String(item.to)) >= 0 ? String(item.to) : 'managers';
    const cc = allowedCc.indexOf(String(item.cc)) >= 0 ? String(item.cc) : 'admin';
    return {
      id: String(item.id || ('rem-' + (index+1))).slice(0,60),
      name: String(item.name || ('تذكير ' + (index+1))).slice(0,100),
      day: day, time: time, to: to, cc: cc,
      subject: String(item.subject || '').slice(0,200),
      body: String(item.body || '').slice(0,5000)
    };
  });
  return {period:'monthly',closingDay:closeDay,defaultTolerance:tolerance,reminders:clean};
}

function getAdminSystemSettings() {
  const sheet = getSettingsSheet_();
  if (sheet.getMaxColumns() < 13) sheet.insertColumnsAfter(sheet.getMaxColumns(), 13 - sheet.getMaxColumns());
  const raw = sheet.getRange(2, 13).getValue();
  if (!raw) return defaultAdminSystemSettings_();
  try { return normalizeAdminSystemSettings_(JSON.parse(String(raw))); }
  catch (error) { return defaultAdminSystemSettings_(); }
}

function saveAdminSystemSettings(input) {
  const lock = tenantLock_('config');
  if (!lock.tryLock(20000)) throw new Error('توجد عملية حفظ أخرى. حاول مجدداً بعد لحظات.');
  try {
    const settings = normalizeAdminSystemSettings_(input);
    const sheet = getSettingsSheet_();
    if (sheet.getMaxColumns() < 13) sheet.insertColumnsAfter(sheet.getMaxColumns(), 13 - sheet.getMaxColumns());
    sheet.getRange(1, 13, 2, 1).setValues([['ADMIN_SYSTEM_SETTINGS'], [JSON.stringify(settings)]]);
    SpreadsheetApp.flush();
    return {success:true, settings:settings};
  } finally { lock.releaseLock(); }
}


/* أرقام جوالات مديري المجالات الأساسية: العمود L في ورقة Settings، في صف كل مجال بجانب بريده.
   الصيغة القديمة (JSON في الخلية O2) تُقرأ احتياطياً ثم تُمسح عند أول حفظ. */
var MANAGER_PHONE_COL_ = 12;
function managerPhoneEnsureColumns_(sheet) {
  if (sheet.getMaxColumns() < 15) sheet.insertColumnsAfter(sheet.getMaxColumns(), 15 - sheet.getMaxColumns());
}
function managerPhoneRowOf_(sheet, code) {
  const codes = sheet.getRange(2, 7, APP_CONFIG.DOMAIN_COUNT, 1).getValues();
  for (let i = 0; i < codes.length; i++) if (String(codes[i][0] || '').trim() === String(code)) return i + 2;
  return 0;
}
function managerPhonesRead_(sheet) {
  managerPhoneEnsureColumns_(sheet);
  const rows = sheet.getRange(2, 7, APP_CONFIG.DOMAIN_COUNT, 6).getValues();
  let legacy = {};
  try { const raw = sheet.getRange(2, 15).getValue(); legacy = raw ? JSON.parse(String(raw)) : {}; } catch (error) { legacy = {}; }
  const out = {};
  rows.forEach(function (row) {
    const code = String(row[0] || '').trim();
    if (!code) return;
    const value = String(row[5] == null ? '' : row[5]).trim();
    out[code] = value || String(legacy && legacy[code] || '').trim();
  });
  return out;
}
function managerPhonesWrite_(sheet, phones) {
  managerPhoneEnsureColumns_(sheet);
  const current = managerPhonesRead_(sheet);
  Object.keys(phones || {}).forEach(function (code) { current[String(code)] = String(phones[code] == null ? '' : phones[code]).trim(); });
  const codes = sheet.getRange(2, 7, APP_CONFIG.DOMAIN_COUNT, 1).getValues();
  const column = sheet.getRange(2, MANAGER_PHONE_COL_, APP_CONFIG.DOMAIN_COUNT, 1);
  column.setNumberFormat('@');
  column.setValues(codes.map(function (row) {
    const code = String(row[0] || '').trim();
    return [code ? sheetText_(current[code] || '') : ''];
  }));
  sheet.getRange(1, MANAGER_PHONE_COL_).setValue('رقم الجوال');
  sheet.getRange(1, 15, 2, 1).setValues([[''], ['']]);
}

function getAdminUsersSettings() {
  const sheet = getSettingsSheet_();
  if (sheet.getMaxColumns() < 15) sheet.insertColumnsAfter(sheet.getMaxColumns(), 15 - sheet.getMaxColumns());
  const seniorRaw = sheet.getRange(2, 14).getValue();
  let seniorUsers = [];
  const managerPhones = managerPhonesRead_(sheet);
  try { seniorUsers = seniorRaw ? JSON.parse(String(seniorRaw)) : []; } catch (error) {}
  return { seniorUsers: Array.isArray(seniorUsers) ? seniorUsers : [], managerPhones: managerPhones && typeof managerPhones === 'object' ? managerPhones : {} };
}

function saveAdminUsersSettings(input) {
  const lock = tenantLock_('config');
  if (!lock.tryLock(20000)) throw new Error('توجد عملية حفظ أخرى. حاول مجدداً بعد لحظات.');
  try {
    const sheet = getSettingsSheet_();
    if (sheet.getMaxColumns() < 15) sheet.insertColumnsAfter(sheet.getMaxColumns(), 15 - sheet.getMaxColumns());
    const data = input && typeof input === 'object' ? input : {};
    const seniorUsers = Array.isArray(data.seniorUsers) ? data.seniorUsers.map(function(user) {
      // T75: «عرض مجالات محددة» تحفظ المجالات المختارة؛ وغيرها «عرض كاملة للداشبورد».
      const domains = user.permission === 'domains' && Array.isArray(user.domains) ? user.domains.map(String).filter(Boolean) : [];
      const out = { name: String(user.name || '').trim(), email: String(user.email || '').trim().toLowerCase(), title: String(user.title || '').trim(), permission: user.permission === 'domains' ? 'domains' : 'full' };
      if (out.permission === 'domains') out.domains = domains;
      return out;
    }).filter(function(user) { return user.name || user.email || user.title; }) : [];
    const seen = {};
    seniorUsers.forEach(function(user) {
      if (!user.name || !user.email || user.email.indexOf('@') < 1 || user.email.split('@')[1].indexOf('.') < 1) throw new Error('أدخل اسماً وبريداً إلكترونياً صحيحاً لكل مسؤول أعلى.');
      if (user.permission === 'domains' && !user.domains.length) throw new Error('اختر مجالاً واحداً على الأقل للمسؤول الأعلى «' + user.name + '».');
      if (seen[user.email]) throw new Error('البريد الإلكتروني مكرر في قائمة المسؤولين الأعلى.');
      seen[user.email] = true;
    });
    const managerPhones = data.managerPhones && typeof data.managerPhones === 'object' ? data.managerPhones : {};
    const cleanPhones = {};
    Object.keys(managerPhones).forEach(function(code) { cleanPhones[String(code)] = String(managerPhones[code] || '').trim(); });
    sheet.getRange(1, 14).setValue('ADMIN_SENIOR_USERS');
    sheet.getRange(2, 14).setValue(JSON.stringify(seniorUsers));
    managerPhonesWrite_(sheet, cleanPhones);
    return { success: true };
  } finally {
    lock.releaseLock();
  }
}

/* مصادقة التطبيق. كلمات المرور مخزنة كتجزئة salted والجلسات مؤقتة. */
var AUTH_CONTEXT_ = null;
var AUTH_TENANT_ID_ = '';

function authCurrentTenant_() {
  if (AUTH_CONTEXT_ && AUTH_CONTEXT_.tenantId) {
    return String(AUTH_CONTEXT_.tenantId);
  }
  if (AUTH_TENANT_ID_) {
    return String(AUTH_TENANT_ID_);
  }
  return '';
}

function authProps_() {
  const properties = PropertiesService.getScriptProperties();
  const tenantId = authCurrentTenant_();
  if (!tenantId) {
    return properties;
  }
  const prefix = 'T_' + tenantId + '_';
  return {
    getProperty: function(key) {
      return properties.getProperty(prefix + key);
    },
    setProperty: function(key, value) {
      return properties.setProperty(prefix + key, value);
    },
    deleteProperty: function(key) {
      return properties.deleteProperty(prefix + key);
    }
  };
}
function authHash_(value,salt){return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(salt)+'|'+String(value),Utilities.Charset.UTF_8));}
function authToken_(){return Utilities.getUuid().replace(/-/g,'')+Utilities.getUuid().replace(/-/g,'');}
function authKey_(prefix,code){return prefix+String(code||'').replace(/[^A-Za-z0-9_-]/g,'');}
function authJson_(key){var v=authProps_().getProperty(key);if(!v)return null;try{return JSON.parse(v);}catch(e){return null;}}

function isSupportedManagerDomainCode_(code) {
  var value = String(code || '').trim();

  return /^D(?:0[1-9]|1[0-3])$/.test(value) ||
         /^D\d{3}$/.test(value);
}
function createManagerEntryTicket(sessionToken, traceId) {
  authTrace_(traceId, 'ticket:start');

  try {
    var session = authSession_(String(sessionToken || ''));
    var domainCode = String(session.domainCode || '');

    var validBuiltIn = /^D(?:0[1-9]|1[0-3])$/.test(domainCode);
    var validCustom = /^D\d{3}$/.test(domainCode);

    // تذكرة دخول لمرة واحدة للأدمن والمديرين: تنقل الجلسة إلى صفحة اللوحة عبر الرابط،
    // لأن اللوحة تُعرض في إطار دون بيانات حساب Google، فلا تبقى الجلسة المحفوظة بين صفحتين.
    var isAdmin = session.role === 'admin' || session.role === 'senior';
    if (
      !isAdmin &&
      (session.role !== 'manager' || (!validBuiltIn && !validCustom))
    ) {
      throw new Error('هذا الرابط مخصص لمستخدم مسجل.');
    }
    if (isAdmin) domainCode = '';

    var ticket = authToken_();
    var key =
      'AUTH_MANAGER_ENTRY_' +
      authHash_(ticket, 'manager-entry');

    CacheService
      .getScriptCache()
      .put(
        key,
        JSON.stringify({
          sessionToken: String(sessionToken),
          domainCode: domainCode,
          role: isAdmin ? session.role : 'manager'
        }),
        300
      );

    authTrace_(traceId, 'ticket:success');

    return {
      success: true,
      ticket: ticket,
      domainCode: domainCode,
      page: domainEntryPage_(domainCode)
    };

  } catch (error) {
    authTrace_(traceId, 'ticket:error');
    throw error;
  }
}
function consumeManagerEntryTicket_(ticket) {
  var cache = CacheService.getScriptCache();

  var key =
    'AUTH_MANAGER_ENTRY_' +
    authHash_(String(ticket || ''), 'manager-entry');

  var value = cache.get(key);

  if (!value) return null;

  try {
    var data = JSON.parse(value);
    var session = authSession_(data.sessionToken);
    var domainCode = String(session.domainCode || '');

    var validBuiltIn = /^D(?:0[1-9]|1[0-3])$/.test(domainCode);
    var validCustom = /^D\d{3}$/.test(domainCode);

    cache.remove(key); // تُستخدم مرة واحدة
    if ((session.role === 'admin' || session.role === 'senior') && data.role === session.role) {
      data.domainCode = '';
      return data;
    }
    if (
      session.role === 'manager' &&
      (validBuiltIn || validCustom) &&
      data.domainCode === domainCode
    ) {
      data.role = 'manager';
      return data;
    }

  } catch (error) {}

  return null;
}
function getAuthStatus(){return {needsAdminSetup:!authJson_('AUTH_ADMIN')};}
function requestInitialAdminSetup(){return {success:false,message:'هذه الخدمة غير متاحة.'};
 var p=authProps_();if(authJson_('AUTH_ADMIN'))return {success:false,message:'الحساب الإداري مضبوط بالفعل.'};
 var cfg=globalThis.getCompanySettings.__original(),owner=String(cfg.company&&cfg.company.adminEmail||'').trim().toLowerCase();if(!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(owner))return {success:false,message:'أدخل بريد أدمن الشركة في إعدادات الشركة أولاً.'};
 var now=Date.now(),existing=authJson_('AUTH_SETUP_ADMIN');if(existing&&existing.expires>now)return {success:true};
 var last=Number(p.getProperty('AUTH_ADMIN_SETUP_SENT')||0);if(now-last<1800000)return {success:true};
 var token=authToken_(),salt=authToken_();p.setProperty('AUTH_SETUP_ADMIN',JSON.stringify({hash:authHash_(token,salt),salt:salt,role:'admin',email:owner.toLowerCase(),expires:now+48*60*60*1000}));p.setProperty('AUTH_ADMIN_SETUP_SENT',String(now));
 var url=emailAppUrl_()+'?setup='+encodeURIComponent(token);
 MailApp.sendEmail({to:owner,subject:'رابط إعداد حساب أدمن KPI Central',body:['مرحباً،','','استخدم الرابط التالي لتعيين كلمة مرور حساب الأدمن. الرابط صالح لمدة 48 ساعة ويستخدم مرة واحدة:',url,'','إذا لم تطلب هذا الرابط، تجاهل الرسالة.'].join(String.fromCharCode(10))});return {success:true};
}
function domainEntryPage_(code) {
  var value = String(code || '');

  if (/^D\d{3}$/.test(value)) {
    return 'custom-entry';
  }

  var pages = {
    D01: 'hr-preview',
    D02: 'ad-entry',
    D03: 'proc-entry',
    D04: 'fin-entry',
    D05: 'it-entry',
    D06: 'pm-entry',
    D07: 'bd-entry',
    D08: 'legal-entry',
    D09: 'strategy-entry',
    D10: 'warehouse-entry',
    D11: 'ss-entry',
    D12: 'risk-entry',
    D13: 'ben-entry'
  };

  return pages[value] || 'domain';
}
function domainEntryUrl_(code){
 var base=emailAppUrl_();return base+'?login=1&page='+encodeURIComponent(domainEntryPage_(code))+'&domain='+encodeURIComponent(String(code||''))+tenantQuery_();
}
function replaceReminderPlaceholders_(text,domainName,managerName,periodLabel,url){
 var value=String(text||'');
 return value.replace(/<<\s*اسم المجال\s*>>/g,domainName).replace(/<<\s*المجال\s*>>/g,domainName).replace(/<<\s*اسم الإدارة\s*>>/g,domainName).replace(/<<\s*الإدارة\s*>>/g,domainName).replace(/<<\s*اسم المدير\s*>>/g,managerName).replace(/<<\s*اسم المسؤول\s*>>/g,managerName).replace(/<<\s*شهر القياس\s*>>/g,periodLabel).replace(/<<\s*الشهر\s*>>/g,periodLabel).replace(/<<\s*رابط الأداة\s*>>/g,url).replace(/<<\s*رابط الدخول إلى شاشة إدخال بيانات المجال\s*>>/g,url);
}
function buildDomainReminderMessage_(domainCode,period){
  var code=String(domainCode||'');
  var p=String(period||'');
  var isCustom=/^D\d{3}$/.test(code);
  var isBuiltIn=/^D(?:0[1-9]|1[0-3])$/.test(code);

  if(!isCustom&&!isBuiltIn) {
    throw new Error('رمز المجال غير صحيح.');
  }

  if(!/^[0-9]{4}-(0[1-9]|1[0-2])$/.test(p)) {
    throw new Error('شهر القياس غير صحيح.');
  }

  var domainName='';
  var managerName='';
  var email='';

  if(isCustom){
    var customDomain=customDomainRows_().find(function(d){
      return String(d.domainCode)===code;
    });

    if(!customDomain || customDomain.enabled!==true) {
      throw new Error('المجال المخصص غير مفعّل.');
    }

    if(String(customDomain.accessState||'active')!=='active') {
      throw new Error('المجال المخصص غير نشط لإرسال التذكير.');
    }

    domainName=String(customDomain.name||code).trim();
    managerName=String(customDomain.managerName||'').trim();
    email=String(customDomain.managerEmail||'').trim().toLowerCase();
  }else{
    var settings=getCompanySettings();

    var builtInDomain=(settings.domains||[]).find(function(d){
      return String(d.code)===code;
    });

    if(!builtInDomain ||
       builtInDomain.enabled===false ||
       String(builtInDomain.enabled).toLowerCase()==='false'){
      throw new Error('المجال غير مفعّل.');
    }

    domainName=String(builtInDomain.name||code).trim();
    managerName=String(builtInDomain.responsibleName||'').trim();
    email=String(builtInDomain.responsibleEmail||'').trim().toLowerCase();
  }

  if(!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)){
    throw new Error('أدخل بريداً إلكترونياً صحيحاً لمدير المجال واحفظه أولاً.');
  }

  var parts=p.split('-');
  var monthNames=[
    'يناير','فبراير','مارس','أبريل','مايو','يونيو',
    'يوليو','أغسطس','سبتمبر','أكتوبر','نوفمبر','ديسمبر'
  ];
  var periodLabel=monthNames[Number(parts[1])-1]+' '+parts[0];

  var reminders=getAdminSystemSettings().reminders||[];
  var reminder=reminders.find(function(x){
    return x.id==='rem-1';
  })||reminders[0]||{};

  var subjectTemplate='استكمال بيانات لوحة الأداء - <<اسم الإدارة>>- شهر <<الشهر>>';

  var bodyTemplate=String(reminder.body||'').trim()||[
    'السلام عليكم،',
    '',
    'نذكّركم باستكمال بيانات مؤشرات <<اسم المجال>> عن شهر <<شهر القياس>>.',
    '',
    'رابط الدخول إلى شاشة إدخال بيانات المجال: <<رابط الأداة>>',
    '',
    'مع التحية.'
  ].join(String.fromCharCode(10));

  if(subjectTemplate.indexOf('<<')<0){
    subjectTemplate+=' — <<اسم المجال>> — <<شهر القياس>>';
  }

  if(bodyTemplate.indexOf('<<شهر القياس>>')<0){
    bodyTemplate=bodyTemplate.replace(
      /شهر القياس/g,
      'شهر <<شهر القياس>>'
    );
  }

  if(bodyTemplate.indexOf('<<اسم المجال>>')<0&&bodyTemplate.indexOf('مجالكم')>=0){
    bodyTemplate=bodyTemplate.replace(
      /مجالكم/g,
      'مجال <<اسم المجال>>'
    );
  }

  if(bodyTemplate.indexOf('<<رابط الأداة>>')<0){
    bodyTemplate=bodyTemplate.replace(/\s*$/,'')+
      '\n\nرابط الدخول إلى شاشة إدخال بيانات المجال: <<رابط الأداة>>';
  }

  var url=isCustom
    ? emailAppUrl_()+
      '?login=1&page=custom-domain&domain='+
      encodeURIComponent(code)
    : domainEntryUrl_(code);
  if(isCustom){url+=tenantQuery_();}

  var subject=replaceReminderPlaceholders_(
    subjectTemplate,
    domainName,
    managerName,
    periodLabel,
    url
  );

  var body=replaceReminderPlaceholders_(
    bodyTemplate,
    domainName,
    managerName,
    periodLabel,
    url
  );

  return {
    email:email,
    subject:subject,
    body:body,
    url:url,
    domainName:domainName,
    periodLabel:periodLabel
  };
}
function sendDomainReminder(domainCode,period){
 var message=buildDomainReminderMessage_(domainCode,period);
 var lines=String(message.body||'').split(/\r?\n/).map(function(l){return l.trim();}).filter(function(l){return l&&l.indexOf(message.url)<0&&!/^مع التحية/.test(l);});
 var greeting=lines.length&&/^(السلام|مرحب|الأستاذ|الاستاذ|عزيز)/.test(lines[0])?lines.shift():'';
 var mail={preheader:'تذكير بإدخال بيانات '+message.domainName+' عن شهر '+message.periodLabel+'.',title:'تذكير بإدخال بيانات شهر '+message.periodLabel,greeting:greeting,paragraphs:lines,buttonText:'الدخول إلى شاشة إدخال البيانات',buttonUrl:message.url,details:[['المجال',message.domainName],['شهر القياس',message.periodLabel]],note:'يصلك هذا التذكير لأنك مدير هذا المجال في منشأتك على KPI Central.'};
 var result=resendRequest_('/emails','post',{from:'KPI Central <system@kpi-central.com>',to:[message.email],subject:message.subject,text:kpiEmailText_(mail),html:kpiEmailHtml_(mail),reply_to:'system@kpi-central.com'});
 return {success:true,email:message.email,id:result&&result.id||'',url:message.url};
}
function getDomainReminderPreview(domainCode,period){
 var message=buildDomainReminderMessage_(domainCode,period);return {success:true,email:message.email,subject:message.subject,body:message.body,url:message.url,domainName:message.domainName,periodLabel:message.periodLabel};
}
function sendManagerSetupLink(domainCode){
 var code=String(domainCode||'');if(!/^D(?:0[1-9]|1[0-3])$/.test(code))throw new Error('رمز المجال غير صحيح.');
 var settings=getCompanySettings(),domain=(settings.domains||[]).find(function(d){return String(d.code)===code;});
 if(!domain||domain.enabled===false||String(domain.enabled).toLowerCase()==='false')throw new Error('المجال غير مفعّل.');
 var email=String(domain.responsibleEmail||'').trim().toLowerCase();if(!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email))throw new Error('أدخل بريداً إلكترونياً صحيحاً لمدير المجال واحفظه أولاً.');
 var token=authToken_(),salt=authToken_(),now=Date.now(),p=authProps_();p.setProperty(authKey_('AUTH_SETUP_',code),JSON.stringify({hash:authHash_(token,salt),salt:salt,role:'manager',domainCode:code,email:email,expires:now+48*60*60*1000}));p.deleteProperty(authKey_('AUTH_MANAGER_',code));
 var url=emailAppUrl_()+'?setup='+encodeURIComponent(token)+'&manager=1'+tenantQuery_();
 var managerName=String(domain.responsibleName||'').trim(),domainName=String(domain.name||code).trim();var mail=kpiManagerInviteMail_(managerName,domainName,String(settings&&settings.company&&settings.company.companyName||''),email,url);var sent=resendRequest_('/emails','post',{from:'KPI Central <system@kpi-central.com>',to:[email],subject:'دعوة للانضمام إلى KPI Central — مدير مجال '+domainName,text:kpiEmailText_(mail),html:kpiEmailHtml_(mail),reply_to:'system@kpi-central.com'});if(!sent||!sent.id)throw new Error('لم تؤكد ريسيند قبول رسالة التفعيل.');return {success:true,message:'تم إرسال رابط التعيين إلى البريد المسجل.'};
}
function completeAccountSetup(token,password,tenantHint){
 token=String(token||'');password=String(password||'');
 var hint=String(tenantHint||'').trim().toUpperCase();
 if(/^C\d{4,}$/.test(hint)){if(!getTenantRecord_(hint))throw new Error('المنشأة غير موجودة.');AUTH_TENANT_ID_=hint;}
 var p=authProps_(),record=authJson_('AUTH_SETUP_ADMIN'),key=record?'AUTH_SETUP_ADMIN':'';
 if(AUTH_TENANT_ID_&&(!record||record.expires<=Date.now()||authHash_(token,record.salt)!==record.hash)){var dr=directoryActivationRecord_(AUTH_TENANT_ID_);if(dr&&dr.expires>Date.now()&&authHash_(token,dr.salt)===dr.hash){record={role:'admin',email:dr.email,expires:dr.expires,hash:dr.hash,salt:dr.salt};key='DIRECTORY';}}
 if(!record||record.expires<=Date.now()||authHash_(token,record.salt)!==record.hash){record=null;key='';var settings=globalThis.getCompanySettings.__original();(settings.domains||[]).forEach(function(d){var k=authKey_('AUTH_SETUP_',d.code),r=authJson_(k);if(!record&&r&&r.expires>Date.now()&&authHash_(token,r.salt)===r.hash){record=r;key=k;}});}
 if(!record&&AUTH_TENANT_ID_){var sm=seniorSetupMatch_(token);if(sm){record=sm.record;key=sm.key;}}
 if(!record)throw new Error('الرابط منتهي أو مستخدم أو غير صحيح. اطلب رابطاً جديداً.');if(record.role==='manager'||record.role==='senior'){if(password.length!==4||password.split('').some(function(ch){return ch<'0'||ch>'9'}))throw new Error('كلمة مرور مدير المجال يجب أن تكون أربعة أرقام فقط.');}else if(password.length<10)throw new Error('كلمة المرور يجب أن تتكون من 10 أحرف على الأقل.');
 if(record.role==='manager'){var cfg=globalThis.getCompanySettings.__original(),domain=(cfg.domains||[]).find(function(d){return String(d.code)===record.domainCode;});if(!domain||String(domain.responsibleEmail||'').trim().toLowerCase()!==record.email)throw new Error('تم تغيير بريد المدير. أرسل رابط تعيين جديداً.');var emailKey=String(record.email||'').trim().toLowerCase(),duplicatePassword=(cfg.domains||[]).some(function(d){var otherCode=String(d.code||''),enabled=d.enabled!==false&&String(d.enabled).toLowerCase()!=='false';if(!enabled||otherCode===String(record.domainCode)||String(d.responsibleEmail||'').trim().toLowerCase()!==emailKey)return false;var other=authJson_(authKey_('AUTH_MANAGER_',otherCode));return !!(other&&String(other.email||'').trim().toLowerCase()===emailKey&&authHash_(password,other.salt)===other.hash);});if(duplicatePassword)throw new Error('كلمة المرور مستخدمة لمجال آخر مرتبط بهذا البريد. اختر كلمة مرور مختلفة.');}
 var salt=authToken_(),credential={email:record.email,salt:salt,hash:authHash_(password,salt)};
 if(record.role==='senior')seniorSaveCredential_(record,password);else if(record.role==='admin')p.setProperty('AUTH_ADMIN',JSON.stringify(credential));else p.setProperty(authKey_('AUTH_MANAGER_',record.domainCode),JSON.stringify(Object.assign(credential,{domainCode:record.domainCode})));if(record.role==='manager')loginIndexAdd_(record.email,AUTH_TENANT_ID_);
 if(key==='DIRECTORY'){clearDirectoryActivation_(AUTH_TENANT_ID_);}else{p.deleteProperty(key);}return {success:true,role:record.role,domainCode:record.domainCode||'',page:record.role==='manager'?domainEntryPage_(record.domainCode):''};
}
function authTrace_(traceId, stage) {
 var id=String(traceId||'').replace(/[^A-Za-z0-9_-]/g,'').slice(0,40);
 if(id) console.log('AUTH_TRACE '+id+' '+String(stage||''));
}
function loginApp(email, password, traceId, tenantHint) {
  authTrace_(traceId, 'login:start');
  try {
    email = String(email || '').trim().toLowerCase();
    password = String(password || '');

    const genericMessage = 'البريد الإلكتروني أو كلمة المرور غير صحيحة.';
    const cache = CacheService.getScriptCache();
    const attemptKey = 'AUTH_FAIL_' + authHash_(email, 'login');
    const attempts = Number(cache.get(attemptKey) || 0);

    if (attempts >= 8) {
      authTrace_(traceId, 'login:rate-limited');
      throw new Error('محاولات كثيرة. حاول بعد 15 دقيقة.');
    }

    // تحديد المنشأة: من الرابط (t=) إن وُجد، وإلا من بريد الأدمن في الدليل
    // ومن فهرس بريد المديرين، ثم مطابقة كلمة المرور داخل كل منشأة مرشحة.
    const hint = String(tenantHint || '').trim().toUpperCase();
    const candidates = [];
    if (/^C\d{4,}$/.test(hint)) {
      candidates.push(hint);
    } else {
      const found = findTenantByEmail_(email);
      if (found) candidates.push(found.tenantId);
      loginIndexTenants_(email).forEach(function(id) {
        if (candidates.indexOf(id) < 0) candidates.push(id);
      });
    }

    const found = [];
    let disabledHit = false;
    let disabledTenant = '';
    candidates.forEach(function(candidate) {
      if (!getTenantRecord_(candidate)) return;
      AUTH_TENANT_ID_ = candidate;
      const match = loginMatchCredential_(email, password);
      if (match && match.disabled) { disabledHit = true; disabledTenant = candidate; }
      else if (match) found.push(Object.assign({ tenantId: candidate }, match));
    });
    AUTH_TENANT_ID_ = '';

    if (!found.length && disabledHit) {
      // الاشتراك يُفحص قبل حالة المجال.
      if (!tenantRecordIsActive_(getTenantRecord_(disabledTenant))) {
        authTrace_(traceId, 'login:tenant-inactive');
        return { success: false, message: 'انتهى اشتراك هذه المنشأة أو أُوقف الوصول. تواصل معنا لتجديد الاشتراك.' };
      }
      authTrace_(traceId, 'login:domain-disabled');
      return { success: false, message: 'مجالك معطّل حالياً. تواصل مع أدمن منشأتك.' };
    }

    if (found.length > 1) {
      throw new Error('هذا البريد وكلمة المرور مرتبطان بأكثر من حساب. تواصل مع الأدمن لإصلاح الحسابات.');
    }
    if (!found.length) {
      cache.put(attemptKey, String(attempts + 1), 900);
      authTrace_(traceId, 'login:rejected');
      return { success: false, message: genericMessage };
    }

    const tenantId = found[0].tenantId;
    const role = found[0].role;
    const domainCode = found[0].domainCode;
    const record = getTenantRecord_(tenantId);
    AUTH_TENANT_ID_ = tenantId;

    if (!tenantRecordIsActive_(record)) {
      authTrace_(traceId, 'login:tenant-inactive');
      return {
        success: false,
        message: 'انتهى اشتراك هذه المنشأة أو أُوقف الوصول. تواصل معنا لتجديد الاشتراك.'
      };
    }

    cache.remove(attemptKey);
    const token = authToken_();
    const session = {
      email: email,
      role: role,
      domainCode: domainCode,
      tenantId: tenantId,
      created: Date.now()
    };
    cache.put('AUTH_SESSION_' + authHash_(token, 'session'), JSON.stringify(session), 21600);
    authTrace_(traceId, 'login:success');
    return {
      success: true,
      sessionToken: token,
      role: role,
      domainCode: domainCode,
      page: role === 'manager' ? domainEntryPage_(domainCode) : ''
    };
  } catch (e) {
    authTrace_(traceId, 'login:error');
    throw e;
  }
}
/**
 * مطابقة البريد وكلمة المرور داخل المنشأة الحالية (AUTH_TENANT_ID_):
 * الأدمن، ثم مديرو المجالات الأساسية، ثم مديرو المجالات المخصصة.
 */
function loginMatchCredential_(email, password) {
  const admin = authJson_('AUTH_ADMIN');
  if (admin && admin.email === email && authHash_(password, admin.salt) === admin.hash) {
    return { role: 'admin', domainCode: '' };
  }
  const codes = [];
  let disabledMatch = false; // كلمة المرور صحيحة لكن المجال معطّل
  const settings = globalThis.getCompanySettings.__original();
  (settings.domains || []).forEach(function(d) {
    const code = String(d.code || '');
    const enabled = d.enabled !== false && String(d.enabled).toLowerCase() !== 'false';
    const c = authJson_(authKey_('AUTH_MANAGER_', code));
    if (
      c &&
      String(c.email || '').trim().toLowerCase() === email &&
      String(d.responsibleEmail || '').trim().toLowerCase() === email &&
      authHash_(password, c.salt) === c.hash
    ) {
      if (enabled) codes.push(code); else disabledMatch = true;
    }
  });
  customRuntimeRows_(customRuntimeSheet_('CustomDomains', CUSTOM_DOMAIN_HEADERS_)).forEach(function(d) {
    const code = String(d.domainCode || '');
    if (!/^D\d{3}$/.test(code)) return;
    if (String(d.managerEmail || '').trim().toLowerCase() !== email) return;
    const c = authJson_('AUTH_MANAGER_CUSTOM_' + code);
    if (c && String(c.email || '').trim().toLowerCase() === email && authHash_(password, c.salt) === c.hash) {
      if (customRuntimeBool_(d.enabled)) codes.push(code); else disabledMatch = true;
    }
  });
  if (codes.length > 1) {
    throw new Error('هذا البريد وكلمة المرور مرتبطان بأكثر من مجال. تواصل مع الأدمن لإصلاح الحسابات.');
  }
  if (codes.length) return { role: 'manager', domainCode: codes[0] };
  const senior = seniorLoginMatch_(email, password);
  if (senior) return senior;
  return disabledMatch ? { disabled: true } : null;
}

/** فهرس عام (غير مرتبط بمنشأة) يربط بريد المدير بالمنشآت التي لديه فيها حساب، لتمكين الدخول من رابط الموقع العام. */
function loginIndexKey_(email) {
  return 'LOGIN_INDEX_' + authHash_(String(email || '').trim().toLowerCase(), 'login-index').replace(/[^A-Za-z0-9]/g, '').slice(0, 40);
}
function loginIndexTenants_(email) {
  try {
    const value = PropertiesService.getScriptProperties().getProperty(loginIndexKey_(email));
    const list = value ? JSON.parse(value) : [];
    return Array.isArray(list) ? list.filter(function(id) { return /^C\d{4,}$/.test(String(id)); }) : [];
  } catch (e) {
    return [];
  }
}
function loginIndexAdd_(email, tenantId) {
  if (!/^C\d{4,}$/.test(String(tenantId || ''))) return;
  const list = loginIndexTenants_(email);
  if (list.indexOf(tenantId) >= 0) return;
  list.push(tenantId);
  PropertiesService.getScriptProperties().setProperty(loginIndexKey_(email), JSON.stringify(list.slice(-20)));
}
function authSession_(token){
if(!token)throw new Error('انتهت الجلسة. سجّل الدخول مجدداً.');var value=CacheService.getScriptCache().get('AUTH_SESSION_'+authHash_(token,'session'));if(!value)throw new Error('انتهت الجلسة. سجّل الدخول مجدداً.');var session=JSON.parse(value);if(!session||!/^C\d{4,}$/.test(String(session.tenantId||'')))throw new Error('انتهت الجلسة. سجّل الدخول مجدداً.');if(session.display&&!displaySessionValid_(session))throw new Error('رابط شاشة العرض أُلغي. اطلب رابطاً جديداً من أدمن منشأتك.');authAssertTenantActive_(session.tenantId);return session;}
function authDomainForMethod_(name){var m={getWarehouseData:'D10',saveWarehouseIndicatorData:'D10',getRiskData:'D12',saveRiskIndicatorData:'D12',getBeneficiaryData:'D13',saveBeneficiaryIndicatorData:'D13',getSharedServicesData:'D11',saveSharedServicesIndicatorData:'D11',getHRData:'D01',saveHRData:'D01',getAdministrativeSettings:'D02',getAdministrativeData:'D02',saveAdministrativeData:'D02',getProcurementSettings:'D03',getProcurementData:'D03',saveProcurementData:'D03',getFinanceSettings:'D04',getFinanceData:'D04',saveFinanceIndicatorData:'D04',getProjectsSettings:'D06',getProjectsData:'D06',saveProjectsIndicatorData:'D06',getITSettings:'D05',getITData:'D05',saveITIndicatorData:'D05',getBDSettings:'D07',getBDData:'D07',saveBDIndicatorData:'D07',getLegalData:'D08',saveLegalIndicatorData:'D08',getStrategySettings:'D09',getStrategyData:'D09',saveStrategyMonthlyData:'D09'};return m[name]||'';}
function authAuthorize_(name, args, session) {
  if (session.role === 'admin') return;

  // المسؤول الأعلى: عرض فقط (دوال القراءة)، عدا بيانات المستخدمين والفوترة والتذكير.
  if (session.role === 'senior') {
    if (name === 'saveExecutiveRotation' && !session.display) return;
    if (/^get/.test(name) && ['getAdminUsersSettings', 'getBillingInfo', 'getPlanUsage', 'getDomainReminderPreview'].indexOf(name) < 0) return;
    throw new Error('ليس لديك صلاحية للوصول إلى هذا الإجراء.');
  }

  var required = authDomainForMethod_(name);

  if (required && required === session.domainCode) {
    return;
  }

  if (name === 'getCompanySettings' || name === 'getCustomDomainManagementState' || name === 'getCustomDomainManagersLocal') {
    return;
  }

  if (
    name === 'getIndicatorSettings' &&
    String(args[0] || '') === session.domainCode
  ) {
    return;
  }

  if (
    name === 'getEntryCatalog' &&
    String(args[0] || '') === session.domainCode
  ) {
    return;
  }

  if (
    name === 'saveUnifiedDomainIndicatorData' &&
    args[0] &&
    String(args[0].domainCode || '') === session.domainCode
  ) {
    return;
  }

  if (
    name === 'getCustomDomainRuntime' &&
    String(args[0] || '') === session.domainCode
  ) {
    return;
  }

  if (
    name === 'saveCustomDomainIndicatorValue' &&
    args[0] &&
    String(args[0].domainCode || '') === session.domainCode
  ) {
    return;
  }

  throw new Error('ليس لديك صلاحية للوصول إلى هذا الإجراء.');
}
function authInstall_(onlyNames){
 var names=['getCustomDomainRuntime',
'saveCustomDomainIndicatorValue','getCompanySettings','saveCompanySettings','getHRData','saveHRData','getAdministrativeSettings','saveAdministrativeSettings','getAdministrativeData','saveAdministrativeData','getProcurementSettings','saveProcurementSettings','getProcurementData','saveProcurementData','getFinanceSettings','saveFinanceSettings','getFinanceData','saveFinanceIndicatorData','saveUnifiedDomainIndicatorData','getProjectsSettings','saveProjectsSettings','getProjectsData','saveProjectsIndicatorData','saveDashboardOrder','getITSettings','saveITSettings','getITData','saveITIndicatorData','getBDSettings','saveBDSettings','getBDData','saveBDIndicatorData','getIndicatorSettings','saveIndicatorSettings','saveIndicatorTargets','getEntryCatalog','saveEntryCatalog','setupAdministrativeServiceIndicator','getLegalData','saveLegalIndicatorData','getRiskData','getWarehouseData','getStrategySettings','saveStrategyCardSettings','saveStrategyCustomCard','saveStrategySettings','getStrategyData','saveStrategyMonthlyData','getAdminHomeIndicatorCount','getAdminSystemSettings','saveAdminSystemSettings','getAdminUsersSettings','saveAdminUsersSettings','sendManagerSetupLink','sendDomainReminder','getDomainReminderPreview','saveRiskIndicatorData','saveWarehouseIndicatorData','getBeneficiaryData','saveBeneficiaryIndicatorData','getSharedServicesData','saveSharedServicesIndicatorData'];
 (onlyNames||names).forEach(function(name){var original=globalThis[name];if(typeof original!=='function'||original.__authWrapped)return;var wrapped=function(){var args=Array.prototype.slice.call(arguments),root=!AUTH_CONTEXT_;try{
  
  if(root){
  var token=((name==='getCustomDomainRuntime'||name==='saveCustomDomainIndicatorValue')&&args.length&&!/^D\d{3}$/.test(String(args[0]&&args[0].domainCode||args[0]||'')))?args.shift():args.pop();

  AUTH_CONTEXT_=authSession_(token);
  authAuthorize_(name,args,AUTH_CONTEXT_);

  if(
    name === 'getCustomDomainRuntime' ||
    name === 'saveCustomDomainIndicatorValue'
  ){
    args.unshift(token);
  }
}

var result=original.apply(this,args);
  
  if(root&&AUTH_CONTEXT_.role==='manager'&&(name==='getCompanySettings'||name==='getCustomDomainManagementState'||name==='getCustomDomainManagersLocal')&&result&&Array.isArray(result.domains))result=Object.assign({},result,{domains:result.domains.filter(function(d){return String(d.code||d.domainCode)===AUTH_CONTEXT_.domainCode;})});return result;}finally{if(root)AUTH_CONTEXT_=null;}};wrapped.__authWrapped=true;wrapped.__original=original;globalThis[name]=wrapped;});
}
authInstall_();


/**
 * اتصال ريسيند: يستخدم مفتاحاً محفوظاً في خصائص النص البرمجي، ولا يرسل رسالة.
 * اسم الخاصية المطلوبة: RESEND_API_KEY
 */
function resendRequest_(path, method, payload) {
  var apiKey = String(PropertiesService.getScriptProperties().getProperty('RESEND_API_KEY') || '').trim();
  if (!apiKey) throw new Error('لم يُضبط مفتاح ريسيند في خصائص النص البرمجي باسم RESEND_API_KEY.');
  var options = {
    method: method || 'get',
    headers: { Authorization: 'Bearer ' + apiKey },
    muteHttpExceptions: true
  };
  if (payload !== undefined) {
    options.contentType = 'application/json';
    options.payload = JSON.stringify(payload);
  }
  var response = UrlFetchApp.fetch('https://api.resend.com' + path, options);
  var status = response.getResponseCode();
  var text = response.getContentText();
  var data;
  try { data = JSON.parse(text); } catch (e) { data = { raw: text }; }
  if (status < 200 || status >= 300) {
    var detail = data && (data.message || data.name || data.error) || text || 'استجابة غير معروفة.';
    throw new Error('فشل اتصال ريسيند (' + status + '): ' + String(detail).slice(0, 300));
  }
  return data;
}




/* ========================================
   المخاطر والالتزام والمراجعة الداخلية — D12
======================================== */
/* =========================================================
   «المستفيدون والتطوع» للجمعيات (TN12): مجال بلا مقابل في القطاع الخاص.
   تراه الأداة برمز D13 (المجال N13 في القاعدة، family = D13)، ولا يوجد إلا عند الجمعيات.
   التعريفات وقواعد الإدخال هنا؛ والبيانات في ورقة BeneficiaryData كبقية المجالات.
========================================================= */

function beneficiarySpecs_() {
  const num = (key, label, extra) => Object.assign({ key: key, label: label, type: 'number', integer: true }, extra || {});
  const pct = (key, label) => ({ key: key, label: label, type: 'number', max: 100 });
  return [
    { indicatorCode: 'BN01', name: 'المستفيدون الفعليون مقابل المستهدف', type: 'مؤشر أداء', unit: 'مستفيد',
      definition: 'عدد المستفيدين الفعليين خلال الشهر مقارنة بالمستهدف.', purpose: 'متابعة الوصول إلى المستفيدين المستهدفين.',
      requiredData: 'عدد المستفيدين الفعليين خلال الشهر؛ والمستهدف يضعه الأدمن.', formula: 'العدد الفعلي مقارنة بالمستهدف.',
      performanceDirection: 'higher', displayShape: 'number', shapes: ['number', 'battery'],
      inputFields: [num('beneficiaries', 'عدد المستفيدين الفعليين خلال الشهر')],
      calculationConfig: { type: 'direct', numerator: 'beneficiaries' } },
    { indicatorCode: 'BN02', name: 'رضا المستفيدين', type: 'مؤشر أداء', unit: '%',
      definition: 'نسبة رضا المستفيدين من الاستبيان.', purpose: 'متابعة جودة الخدمة من منظور المستفيد.',
      requiredData: 'نسبة رضا المستفيدين من الاستبيان.', formula: 'قيمة مدخلة مباشرة.',
      performanceDirection: 'higher', displayShape: 'number', shapes: ['number', 'battery', 'pie', 'face'],
      inputFields: [pct('satisfaction', 'نسبة رضا المستفيدين %')],
      calculationConfig: { type: 'direct', numerator: 'satisfaction' } },
    { indicatorCode: 'BN03', name: 'متوسط زمن معالجة طلب المستفيد', type: 'مؤشر أداء', unit: 'يوم',
      definition: 'متوسط عدد الأيام لمعالجة طلب المستفيد.', purpose: 'متابعة سرعة الاستجابة للمستفيدين.',
      requiredData: 'عدد الطلبات المعالجة، وإجمالي أيام معالجتها.', formula: 'إجمالي أيام المعالجة ÷ عدد الطلبات المعالجة.',
      performanceDirection: 'lower', displayShape: 'number', shapes: ['number'],
      inputFields: [num('requests', 'عدد الطلبات المعالجة'), num('totalDays', 'إجمالي أيام معالجتها', { integer: false })],
      calculationConfig: { type: 'ratio', numerator: 'totalDays', denominator: 'requests', multiplier: 1 } },
    { indicatorCode: 'BN04', name: 'نسبة التحول من الرعاية إلى التمكين', type: 'مؤشر أداء', unit: '%',
      definition: 'نسبة المستفيدين المتحولين من الرعاية إلى التمكين من المستهدفين بالتمكين.', purpose: 'أبسط مؤشر للأثر.',
      requiredData: 'المستفيدون المستهدفون بالتمكين، والمتحولون منهم.', formula: 'المتحولون ÷ المستهدفون بالتمكين × 100.',
      performanceDirection: 'higher', displayShape: 'number', shapes: ['number', 'battery', 'pie'],
      inputFields: [num('targeted', 'المستفيدون المستهدفون بالتمكين'), num('empowered', 'المتحولون منهم إلى التمكين')],
      calculationConfig: { type: 'ratio', numerator: 'empowered', denominator: 'targeted', multiplier: 100 },
      pairs: [['empowered', 'targeted']] },
    { indicatorCode: 'BN05', name: 'توزيع المستفيدين حسب الفئة والمنطقة', type: 'إحصائية', unit: 'مستفيد',
      definition: 'أعداد المستفيدين موزعة على الفئات والمناطق.', purpose: 'معرفة من نخدم وأين.',
      requiredData: 'الفئة، والمنطقة، وعدد المستفيدين لكل منهما (نص حر).', formula: 'قائمة مدخلة؛ الإجمالي مجموع الأعداد.',
      performanceDirection: 'none', displayShape: 'table', shapes: ['table', 'columns', 'donut'], displayUnits: 2,
      monthlyList: true, inputFields: [],
      listConfig: { property: 'items', maxRows: 200, addLabel: 'فئة ومنطقة', chartLabel: 'المستفيدون', totalKey: 'count', totalLabel: 'إجمالي المستفيدين', emptyText: 'لا توجد بيانات توزيع مسجلة', fields: [
        { key: 'name', label: 'الفئة', type: 'text' },
        { key: 'region', label: 'المنطقة', type: 'text' },
        num('count', 'عدد المستفيدين')] } },
    { indicatorCode: 'BN06', name: 'نسبة الطلبات المقبولة', type: 'إحصائية', unit: '%',
      definition: 'نسبة الطلبات المقبولة من الطلبات المدروسة.', purpose: 'متابعة معايير القبول وحجم الطلب.',
      requiredData: 'الطلبات المدروسة، والمقبول منها.', formula: 'المقبولة ÷ المدروسة × 100.',
      performanceDirection: 'none', displayShape: 'number', shapes: ['number', 'pie'],
      inputFields: [num('studied', 'الطلبات المدروسة'), num('accepted', 'المقبول منها')],
      calculationConfig: { type: 'ratio', numerator: 'accepted', denominator: 'studied', multiplier: 100 },
      pairs: [['accepted', 'studied']] },
    { indicatorCode: 'BN07', name: 'المتطوعون النشطون وساعات التطوع', type: 'إحصائية', unit: 'متطوع / ساعة',
      definition: 'عدد المتطوعين النشطين وساعات التطوع خلال الشهر.', purpose: 'متابعة حجم العمل التطوعي.',
      requiredData: 'عدد المتطوعين النشطين، وعدد ساعات التطوع.', formula: 'قيمتان مدخلتان مباشرة.',
      performanceDirection: 'none', displayShape: 'numbers', shapes: ['numbers', 'table'],
      inputFields: [num('volunteers', 'عدد المتطوعين النشطين'), num('hours', 'عدد ساعات التطوع', { integer: false })] },
    { indicatorCode: 'BN08', name: 'القيمة الاقتصادية للتطوع', type: 'إحصائية', unit: 'ريال',
      definition: 'القيمة الاقتصادية لساعات التطوع.', purpose: 'تُعرض للمانحين إسهاماً عينياً.',
      requiredData: 'قيمة ساعة التطوع / ريال؛ والساعات تُقرأ من مؤشر المتطوعين النشطين وساعات التطوع.',
      formula: 'ساعات التطوع × قيمة ساعة التطوع.', performanceDirection: 'none', displayShape: 'number', shapes: ['number'],
      dependencies: ['BN07'],
      productOf: { indicator: 'BN07', field: 'hours', factor: 'hourValue', caption: 'الساعات × قيمة الساعة' },
      inputFields: [
        { key: 'hours', label: 'ساعات التطوع — من مؤشر المتطوعين النشطين', type: 'number', readOnly: true, source: { indicatorCode: 'BN07', fields: ['hours'] } },
        { key: 'hourValue', label: 'قيمة ساعة التطوع / ريال', type: 'number' }] },
    { indicatorCode: 'BN09', name: 'نسبة استمرار المتطوعين', type: 'مؤشر أداء', unit: '%',
      definition: 'نسبة المتطوعين المستمرين من المتطوعين في بداية الفترة.', purpose: 'متابعة الاحتفاظ بالمتطوعين.',
      requiredData: 'المتطوعون في بداية الفترة، والمستمرون منهم.', formula: 'المستمرون ÷ المتطوعون في بداية الفترة × 100.',
      performanceDirection: 'higher', displayShape: 'number', shapes: ['number', 'battery', 'pie'],
      inputFields: [num('startVolunteers', 'المتطوعون في بداية الفترة'), num('retained', 'المستمرون منهم')],
      calculationConfig: { type: 'ratio', numerator: 'retained', denominator: 'startVolunteers', multiplier: 100 },
      pairs: [['retained', 'startVolunteers']] },
    { indicatorCode: 'BN10', name: 'نسبة شغل الفرص التطوعية المنشورة', type: 'مؤشر أداء', unit: '%',
      definition: 'نسبة الفرص التطوعية المشغولة من الفرص المنشورة.', purpose: 'متابعة جاذبية الفرص التطوعية.',
      requiredData: 'الفرص التطوعية المنشورة، والمشغول منها.', formula: 'المشغولة ÷ المنشورة × 100.',
      performanceDirection: 'higher', displayShape: 'number', shapes: ['number', 'battery', 'pie'],
      inputFields: [num('published', 'الفرص التطوعية المنشورة'), num('filled', 'المشغول منها')],
      calculationConfig: { type: 'ratio', numerator: 'filled', denominator: 'published', multiplier: 100 },
      pairs: [['filled', 'published']] },
    { indicatorCode: 'BN11', name: 'رضا المتطوعين', type: 'مؤشر أداء', unit: '%',
      definition: 'نسبة رضا المتطوعين من الاستبيان.', purpose: 'متابعة تجربة المتطوعين.',
      requiredData: 'نسبة رضا المتطوعين من الاستبيان.', formula: 'قيمة مدخلة مباشرة.',
      performanceDirection: 'higher', displayShape: 'number', shapes: ['number', 'battery', 'pie', 'face'],
      inputFields: [pct('satisfaction', 'نسبة رضا المتطوعين %')],
      calculationConfig: { type: 'direct', numerator: 'satisfaction' } }
  ].map((item, index) => Object.assign({
    domainCode: 'D13', enabled: true, isCustom: false, displayUnits: 1, displayOrientation: 'horizontal',
    target: '', tolerancePercent: '', order: index + 1, measurementBasis: 'خلال شهر القياس.'
  }, item));
}

/*
 * «الموارد والخدمات المشتركة» للجمعيات (TN15): مجال واحد يدمج N01 وN02 وN03 وN05، تراه الأداة برمز D11
 * (لا يوجد إلا عند الجمعيات). مؤشراته SS01–SS14 مبنية على مؤشرات الموارد البشرية والشؤون الإدارية
 * والمشتريات وتقنية المعلومات، مبسطة لحجم الجمعيات.
 */
function sharedSpecs_() {
  const num = (key, label, extra) => Object.assign({ key: key, label: label, type: 'number' }, extra || {});
  const int = (key, label) => num(key, label, { integer: true });
  const ratio = (top, bottom) => ({ type: 'ratio', numerator: top, denominator: bottom, multiplier: 100 });
  const base = (code, name, type, unit, extra) => Object.assign({
    indicatorCode: code, name: name, type: type, unit: unit,
    performanceDirection: type === 'إحصائية' ? 'none' : 'higher',
    displayShape: 'number', shapes: ['number']
  }, extra);
  return [
    base('SS01', 'أعداد الموظفين وإجمالي الرواتب', 'إحصائية', 'موظف / ريال', {
      definition: 'عدد الموظفين القائمين وإجمالي رواتبهم الشهرية، لكل وحدة تنظيمية.', purpose: 'إظهار حجم القوى العاملة والرواتب وتوزيعهما.',
      requiredData: 'لكل وحدة تنظيمية: عدد الموظفين، وإجمالي الرواتب.', formula: 'جمع أعداد الموظفين وجمع الرواتب لكل الوحدات.',
      displayShape: 'table', shapes: ['table', 'columns', 'donut'], displayUnits: 2, monthlyList: true, inputFields: [],
      listConfig: { property: 'units', maxRows: 100, addLabel: 'وحدة تنظيمية', layout: 'monthsGrid', totalKey: 'headcount', chartLabel: 'الموظفون',
        totals: [['headcount', 'موظف'], ['grossPayroll', 'ريال']],
        fields: [{ key: 'name', label: 'الوحدة التنظيمية', type: 'text' }, int('headcount', 'عدد الموظفين'), num('grossPayroll', 'إجمالي الرواتب / ريال')] } }),
    base('SS02', 'التعيينات مقابل المغادرين', 'إحصائية', 'موظف', {
      definition: 'أعداد المنضمين والمغادرين خلال الشهر.', purpose: 'متابعة حركة القوى العاملة.',
      requiredData: 'عدد التعيينات، وعدد المغادرين.', formula: 'قيمتان مدخلتان مباشرة.',
      displayShape: 'numbers', shapes: ['numbers', 'columns', 'table'],
      inputFields: [int('hires', 'عدد التعيينات'), int('leavers', 'عدد المغادرين')],
      calculationConfig: { type: 'direct', numerator: 'hires' } }),
    base('SS03', 'زيادات الرواتب', 'إحصائية', 'موظف / ريال شهرياً', {
      definition: 'عدد المستفيدين من زيادات الرواتب ومجموع الزيادة الشهرية.', purpose: 'متابعة أثر الزيادات على تكلفة الرواتب.',
      requiredData: 'عدد المستفيدين، ومجموع الزيادة الشهرية.', formula: 'قيمتان مدخلتان مباشرة.',
      displayShape: 'numbers', shapes: ['numbers', 'table'],
      inputFields: [int('beneficiaries', 'عدد المستفيدين'), num('increaseAmount', 'مجموع الزيادة الشهرية / ريال')],
      calculationConfig: { type: 'direct', numerator: 'increaseAmount' } }),
    base('SS04', 'التحول إلى الخدمات الإلكترونية', 'مؤشر أداء', '%', {
      definition: 'نسبة إجراءات الموارد البشرية المحولة إلى خدمات إلكترونية.', purpose: 'متابعة أتمتة الخدمات.',
      requiredData: 'الإجراءات القابلة للأتمتة، والمكتمل تحويلها.', formula: 'المكتمل تحويلها ÷ القابلة للأتمتة × 100.',
      shapes: ['number', 'battery', 'pie', 'face'],
      inputFields: [int('eligibleProcedures', 'الإجراءات القابلة للأتمتة'), int('digitizedProcedures', 'الإجراءات المكتمل تحويلها')],
      calculationConfig: ratio('digitizedProcedures', 'eligibleProcedures'), pairs: [['digitizedProcedures', 'eligibleProcedures']] }),
    base('SS05', 'تكلفة العمل الإضافي', 'مؤشر أداء', 'ريال', {
      definition: 'عدد المستفيدين من العمل الإضافي وتكلفته خلال الشهر.', purpose: 'ضبط تكلفة العمل الإضافي.',
      requiredData: 'عدد المستفيدين، وتكلفة العمل الإضافي.', formula: 'التقييم حسب التكلفة؛ الأقل أفضل.',
      performanceDirection: 'lower', displayShape: 'numbers', shapes: ['numbers', 'table'],
      inputFields: [int('beneficiaries', 'عدد المستفيدين'), num('overtimeAmount', 'تكلفة العمل الإضافي / ريال')],
      calculationConfig: { type: 'direct', numerator: 'overtimeAmount' } }),
    base('SS06', 'تكلفة الصيانة', 'مؤشر أداء', 'ريال', {
      definition: 'إجمالي تكلفة الصيانة خلال الشهر.', purpose: 'ضبط تكلفة صيانة المقرات والمرافق.',
      requiredData: 'إجمالي تكلفة الصيانة.', formula: 'قيمة مدخلة مباشرة؛ الأقل أفضل.',
      performanceDirection: 'lower', shapes: ['number', 'table'], inputFields: [num('cost', 'إجمالي تكلفة الصيانة / ريال')],
      calculationConfig: { type: 'direct', numerator: 'cost' } }),
    base('SS07', 'العقود والاتفاقيات التي تنتهي خلال الشهرين القادمين', 'إحصائية', 'عقد', {
      definition: 'العقود والاتفاقيات (إيجار، منح، شراكات) التي تنتهي خلال الشهرين التاليين لشهر القياس.',
      purpose: 'التنبيه المبكر لتجديد العقود والاتفاقيات.', requiredData: 'اسم العقد أو الاتفاقية، وتاريخ انتهائه.',
      formula: 'عرض القائمة وعدد العقود.', displayShape: 'table', shapes: ['table'], displayUnits: 2, monthlyList: true, inputFields: [],
      listConfig: { property: 'contracts', maxRows: 100, addLabel: 'عقد', dateWithinMonths: 2, emptyText: 'لا توجد عقود تنتهي خلال الشهرين القادمين',
        fields: [
          { key: 'name', label: 'العقد أو الاتفاقية', type: 'text' },
          { key: 'endDate', label: 'تاريخ الانتهاء', type: 'date' }] } }),
    base('SS08', 'حالة التراخيص والوثائق', 'إحصائية', 'وثيقة', {
      definition: 'حالة شهادة تسجيل الجمعية وتراخيص جمع التبرعات ووثائق المقر.',
      purpose: 'أهم مؤشر في المجال للجمعيات؛ انتهاء ترخيص جمع التبرعات يُعد مخالفة.',
      requiredData: 'عدد الوثائق السارية لأكثر من 30 يوماً، والتي تنتهي خلال 30 يوماً، والمنتهية فعلياً.',
      formula: 'عرض الأعداد والإجمالي.', displayShape: 'numbers', shapes: ['numbers', 'donut', 'columns', 'table'],
      chartColors: ['#16a34a', '#d5a524', '#c94b4b'],
      inputFields: [int('valid', 'سارية لأكثر من 30 يوماً'), int('expiring', 'تنتهي خلال 30 يوماً'), int('expired', 'منتهية فعلياً')],
      calculationConfig: { type: 'direct', numerator: 'expired' } }),
    base('SS09', 'المخالفات والغرامات الجديدة', 'إحصائية', 'مخالفة / ريال', {
      definition: 'المخالفات الجديدة خلال الشهر: اسم كل مخالفة والجهة المسؤولة عنها وقيمة غرامتها.', purpose: 'يرتبط بمعيار الامتثال والالتزام.',
      requiredData: 'اسم المخالفة، والجهة المسؤولة، وقيمة الغرامة.', formula: 'عدد المخالفات، وإجمالي الغرامات = مجموع قيمها.',
      displayShape: 'table', shapes: ['table', 'columns'], displayUnits: 2, monthlyList: true, inputFields: [],
      listConfig: { property: 'violations', maxRows: 100, addLabel: 'مخالفة', allowDuplicates: true, countLabel: 'مخالفة',
        totals: [['amount', 'ريال']], chartKey: 'amount', chartLabel: 'الغرامة', emptyText: 'لا توجد مخالفات جديدة',
        fields: [{ key: 'name', label: 'اسم المخالفة', type: 'text' }, { key: 'department', label: 'الجهة المسؤولة', type: 'text' }, num('amount', 'قيمة الغرامة / ريال')] } }),
    base('SS10', 'قيمة المشتريات', 'إحصائية', 'ريال', {
      definition: 'قيمة أوامر الشراء خلال الشهر مقارنة بموازنة المشتريات.', purpose: 'متابعة حجم المشتريات واستهلاك موازنتها.',
      requiredData: 'قيمة أوامر الشراء، وموازنة المشتريات.', formula: 'القيمة، ونسبتها من الموازنة.',
      displayShape: 'numbers', shapes: ['numbers', 'battery', 'columns', 'table'],
      inputFields: [num('amount', 'قيمة أوامر الشراء / ريال'), num('budget', 'موازنة المشتريات / ريال')],
      pairPercent: { numerator: 'amount', denominator: 'budget', label: 'من الموازنة' },
      calculationConfig: { type: 'direct', numerator: 'amount' } }),
    base('SS11', 'الالتزام بالحصول على عروض أسعار', 'مؤشر أداء', '%', {
      definition: 'نسبة أوامر الشراء الخاضعة لشرط عروض الأسعار المستوفية لعدد العروض المطلوب.',
      purpose: 'دليل على سلامة الصرف أمام المانحين والجهة المشرفة.',
      requiredData: 'الأوامر الخاضعة لشرط عروض الأسعار، والمستوفي منها.', formula: 'المستوفي ÷ الخاضعة × 100.',
      shapes: ['number', 'battery', 'pie', 'face'],
      inputFields: [int('eligibleOrders', 'الأوامر الخاضعة لشرط عروض الأسعار'), int('compliantOrders', 'المستوفي منها لعدد العروض المطلوب')],
      calculationConfig: ratio('compliantOrders', 'eligibleOrders'), pairs: [['compliantOrders', 'eligibleOrders']] }),
    base('SS12', 'أكبر خمسة أصناف مشتراة', 'إحصائية', 'ريال', {
      definition: 'أكبر خمسة أصناف من حيث قيمة الشراء خلال الشهر.', purpose: 'معرفة أين تذهب قيمة المشتريات.',
      requiredData: 'الصنف، وقيمة شرائه.', formula: 'قائمة مدخلة؛ الإجمالي مجموع القيم.',
      displayShape: 'table', shapes: ['table', 'columns', 'donut'], displayUnits: 2, monthlyList: true, inputFields: [],
      listConfig: { property: 'items', maxRows: 5, addLabel: 'صنف', carry: 'names', totalKey: 'value', totalLabel: 'ريال', chartLabel: 'قيمة الشراء',
        fields: [{ key: 'name', label: 'الصنف', type: 'text' }, num('value', 'قيمة شراء الصنف / ريال')] } }),
    base('SS13', 'مستحقات الموردين ومدفوعاتهم', 'مؤشر أداء', '%', {
      definition: 'نسبة ما سُدّد من مستحقات الموردين.', purpose: 'متابعة الالتزام بالسداد للموردين.',
      requiredData: 'إجمالي مستحقات الموردين، والمسدد منها.', formula: 'المسدد ÷ المستحقات × 100.',
      shapes: ['number', 'battery', 'pie', 'face'],
      inputFields: [num('dueTotal', 'إجمالي مستحقات الموردين / ريال'), num('paidAgainstDue', 'المسدد من المستحقات / ريال')],
      calculationConfig: ratio('paidAgainstDue', 'dueTotal'), pairs: [['paidAgainstDue', 'dueTotal']] }),
    base('SS14', 'نجاح النسخ الاحتياطي/تقنية المعلومات', 'مؤشر أداء', '%', {
      definition: 'نسبة عمليات النسخ الاحتياطي الناجحة من المجدولة.', purpose: 'مهم لحماية بيانات المستفيدين والمتبرعين.',
      requiredData: 'العمليات المجدولة، والناجحة منها.', formula: 'الناجحة ÷ المجدولة × 100.',
      shapes: ['number', 'battery', 'pie', 'face'],
      inputFields: [int('scheduled', 'العمليات المجدولة'), int('successful', 'الناجحة منها')],
      calculationConfig: ratio('successful', 'scheduled'), pairs: [['successful', 'scheduled']] })
  ].map((item, index) => Object.assign({
    domainCode: 'D11', enabled: true, isCustom: false, displayUnits: 1, displayOrientation: 'horizontal',
    target: '', tolerancePercent: '', order: index + 1, measurementBasis: 'خلال شهر القياس.'
  }, item));
}

// مجالات الجمعيات بالمحرك العام (TN12، TN15): التعريفات وورقة البيانات لكل رمز في الأداة.
function npDomain_(toolCode) {
  const domains = {
    D13: { specs: beneficiarySpecs_, sheet: 'BeneficiaryData' },
    D11: { specs: sharedSpecs_, sheet: 'SharedServicesData' }
  };
  const d = domains[toolCode];
  if (!d) throw new Error('مجال غير صالح.');
  return d;
}

// بنية المؤشر من التعريف فوق إعداداته المحفوظة (الاسم والنصوص والمستهدف والشكل يضبطها الأدمن).
function npDomainApplySpec_(toolCode, result) {
  const spec = npDomain_(toolCode).specs().find(x => x.indicatorCode === result.indicatorCode);
  if (!spec) return result;
  ['inputFields', 'listConfig', 'calculationConfig', 'shapes', 'monthlyList', 'dependencies', 'pairs', 'pairPercent', 'productOf', 'chartColors', 'requiredData', 'formula']
    .forEach(key => { if (spec[key] !== undefined) result[key] = JSON.parse(JSON.stringify(spec[key])); });
  ['definition', 'purpose', 'measurementBasis'].forEach(key => { if (!result[key]) result[key] = spec[key]; });
  result.type = spec.type;
  result.unit = result.unit || spec.unit;
  result.performanceDirection = spec.type === 'إحصائية' ? 'none' : (result.performanceDirection === 'lower' || result.performanceDirection === 'higher' ? result.performanceDirection : spec.performanceDirection);
  result.derived = false;
  if (!spec.shapes.concat(shapeLinked_(spec.indicatorCode)).includes(result.displayShape)) result.displayShape = spec.displayShape;
  return result;
}

function npDomainData_(toolCode) {
  const book = SpreadsheetApp.openById(APP_CONFIG.SPREADSHEET_ID);
  const sheet = book.getSheetByName(npDomain_(toolCode).sheet);
  const months = {};
  if (sheet && sheet.getLastRow() >= 2) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues().forEach(row => {
      const period = row[0] instanceof Date
        ? Utilities.formatDate(row[0], 'Asia/Riyadh', 'yyyy-MM')
        : String(row[0] || '').replace(/^'/, '').slice(0, 7);
      const code = String(row[1] || '');
      if (!period || !code) return;
      if (!months[period]) months[period] = {};
      try {
        months[period][code] = JSON.parse(String(row[2] || '{}'));
      } catch (e) {
        throw new Error('تعذر قراءة بيانات بطاقة ' + code + '.');
      }
    });
  }
  return { months: months };
}

function npDomainSave_(toolCode, payload) {
  if (!payload || payload.domainCode !== toolCode) throw new Error('طلب حفظ غير صالح.');
  const period = String(payload.period || '');
  if (!financeEntryPeriods_().includes(period)) throw new Error('الإدخال متاح للشهر الحالي والسابق فقط.');
  const code = String(payload.indicatorCode || '');
  const item = getIndicatorSettings(toolCode).indicators.find(x => x.indicatorCode === code);
  if (!item || !(item.enabled === true || String(item.enabled).toLowerCase() === 'true')) throw new Error('المؤشر غير معروف أو معطل.');
  const src = payload.data;
  if (!src || typeof src !== 'object' || Array.isArray(src)) throw new Error('بيانات المؤشر غير صالحة.');

  const number = (value, field, required) => {
    if (value === '' || value === null || value === undefined) {
      if (required) throw new Error('أكمل ' + field.label + '.');
      return null;
    }
    const n = Number(value);
    if ((typeof value !== 'number' && typeof value !== 'string') || !Number.isFinite(n) || n < 0) throw new Error('أدخل رقماً صحيحاً غير سالب في: ' + field.label);
    if (field.integer && !Number.isInteger(n)) throw new Error('أدخل عدداً صحيحاً في: ' + field.label);
    if (field.max !== undefined && n > field.max) throw new Error('القيمة في «' + field.label + '» لا تتجاوز ' + field.max + '.');
    return n;
  };
  const text = (value, field) => {
    const s = String(value || '').trim();
    if (!s) throw new Error('أكمل ' + field.label + '.');
    if (s.length > 200) throw new Error('النص في ' + field.label + ' أطول من المسموح.');
    return s;
  };

  const clean = {};
  if (item.listConfig) {
    const config = item.listConfig;
    const rows = src[config.property] === undefined ? [] : src[config.property];
    if (!Array.isArray(rows) || rows.length > (config.maxRows || 200)) throw new Error('القائمة غير صالحة.');
    const seen = new Set();
    const lastMonth = (() => {
      const d = new Date(period + '-01T12:00:00Z');
      d.setUTCMonth(d.getUTCMonth() + Number(config.dateWithinMonths || 0));
      return d.toISOString().slice(0, 7);
    })();
    clean[config.property] = rows.map((row, index) => {
      if (!row || typeof row !== 'object' || Array.isArray(row)) throw new Error('بيانات البند ' + (index + 1) + ' غير صالحة.');
      const out = {};
      config.fields.forEach(field => {
        if (field.type === 'number') {
          out[field.key] = number(row[field.key], field, true);
        } else if (field.type === 'select') {
          if (!(field.options || []).some(o => o[0] && o[0] === row[field.key])) throw new Error('اختر ' + field.label + '.');
          out[field.key] = row[field.key];
        } else if (field.type === 'date') {
          const value = String(row[field.key] || '');
          if (!/^\d{4}-\d{2}-\d{2}$/.test(value)) throw new Error('أدخل تاريخاً صحيحاً: ' + field.label);
          if (config.dateWithinMonths && (value.slice(0, 7) <= period || value.slice(0, 7) > lastMonth)) {
            throw new Error('تاريخ الانتهاء يجب أن يكون خلال الشهرين التاليين لشهر القياس.');
          }
          out[field.key] = value;
        } else {
          out[field.key] = text(row[field.key], field);
        }
      });
      const key = config.fields.filter(f => f.type === 'text').map(f => String(out[f.key]).normalize('NFC').replace(/\s+/g, ' ').toLowerCase()).join('|');
      if (seen.has(key) && !config.allowDuplicates) throw new Error('بند مكرر: ' + config.fields.filter(f => f.type === 'text').map(f => out[f.key]).join(' / '));
      seen.add(key);
      return out;
    });
  } else {
    (item.inputFields || []).filter(field => !field.readOnly).forEach(field => {
      clean[field.key] = number(src[field.key], field, false);
    });
    (item.pairs || []).forEach(pair => {
      if (clean[pair[0]] !== null && clean[pair[1]] !== null && clean[pair[0]] > clean[pair[1]]) {
        const labels = (item.inputFields || []).reduce((m, f) => { m[f.key] = f.label; return m; }, {});
        throw new Error('«' + labels[pair[0]] + '» لا يتجاوز «' + labels[pair[1]] + '».');
      }
    });
  }

  const lock = tenantLock_('data-' + toolCode);
  lock.waitLock(30000);
  try {
    const sheetName = npDomain_(toolCode).sheet;
    const book = SpreadsheetApp.openById(APP_CONFIG.SPREADSHEET_ID);
    let sheet = book.getSheetByName(sheetName);
    if (!sheet) {
      sheet = book.insertSheet(sheetName);
      sheet.getRange(1, 1, 1, 4).setValues([['period', 'indicatorCode', 'dataJSON', 'updatedAt']]);
    }
    const rows = sheet.getLastRow() > 1 ? sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues() : [];
    const matches = [];
    rows.forEach((r, i) => {
      const p = r[0] instanceof Date ? Utilities.formatDate(r[0], 'Asia/Riyadh', 'yyyy-MM') : String(r[0] || '').replace(/^'/, '').slice(0, 7);
      if (p === period && String(r[1]) === code) matches.push(i);
    });
    if (matches.length > 1) throw new Error('يوجد سجل مكرر لهذه البطاقة في الشهر.');
    const old = matches.length ? JSON.parse(rows[matches[0]][2] || '{}') : {};
    if (unifiedCanonical_(old) !== unifiedCanonical_(payload.expectedData || {})) {
      throw new Error('تغيرت بيانات البطاقة منذ فتحها. أغلقها وافتحها مجدداً ثم أعد المحاولة.');
    }
    const json = JSON.stringify(clean);
    if (json.length > 45000) throw new Error('حجم بيانات البطاقة يتجاوز السعة المسموحة.');
    const row = matches.length ? matches[0] + 2 : sheet.getLastRow() + 1;
    const updatedAt = new Date().toISOString();
    sheet.getRange(row, 1, 1, 4).setValues([["'" + period, code, json, updatedAt]]);
    SpreadsheetApp.flush();
    return { success: true, period: period, indicatorCode: code, data: clean, updatedAt: updatedAt };
  } finally {
    lock.releaseLock();
  }
}

function beneficiaryApplySpec_(result) { return npDomainApplySpec_('D13', result); }
function getBeneficiaryData() { return npDomainData_('D13'); }
function saveBeneficiaryIndicatorData(payload) { return npDomainSave_('D13', payload); }
function sharedApplySpec_(result) { return npDomainApplySpec_('D11', result); }
function getSharedServicesData() { return npDomainData_('D11'); }
function saveSharedServicesIndicatorData(payload) { return npDomainSave_('D11', payload); }


/*
 * «الحوكمة والامتثال» للجمعيات (TN14): لا تدخل في riskSpecs_، فلا تصل إلى القطاع الخاص؛ تضيفها طبقة الجمعيات
 * (web/app/api.js) إلى riskSpecs_ عند منشأة جمعية، وتحذف منها RK01 وRK03 وRK05 وRK06. np: بنية المؤشر من هنا.
 */
function riskNonprofitSpecs_() {
  const count = (key, label) => ({ key: key, label: label, type: 'number', integer: true });
  const standard = (code, name, order) => ({
    indicatorCode: code, name: name, type: 'مؤشر أداء', unit: '%',
    definition: 'نسبة البنود المستوفاة من بنود ' + name.replace('نسبة استيفاء ', '') + '.',
    purpose: 'مرتبط مباشرة بتقييم المركز الوطني لتنمية القطاع غير الربحي.',
    requiredData: 'عدد بنود المعيار، والمستوفى منها.',
    formula: 'البنود المستوفاة ÷ بنود المعيار × 100.',
    measurementBasis: 'حالة الاستيفاء بنهاية شهر القياس.',
    performanceDirection: 'higher', displayShape: 'number', shapes: ['number', 'battery', 'pie'],
    inputFields: [count('total', 'عدد بنود المعيار'), count('met', 'البنود المستوفاة')],
    calculationConfig: { type: 'ratio', numerator: 'met', denominator: 'total', multiplier: 100 },
    pairs: [['met', 'total']], order: order
  });
  return [
    { indicatorCode: 'RK21', name: 'ملاحظات المراجعة ومعالجتها', type: 'مؤشر أداء', unit: 'ملاحظة / %', evaluationUnit: '%',
      definition: 'ملاحظات المراجعة الداخلية والمراجع الخارجي والجهة المشرفة، والمفتوح منها، ونسبة إغلاقها.',
      purpose: 'متابعة معالجة الملاحظات من مصادرها الثلاثة.',
      requiredData: 'لكل مصدر: إجمالي الملاحظات، والمفتوح منها.',
      formula: 'نسبة الإغلاق = (الإجمالي − المفتوح) ÷ الإجمالي × 100، لكل مصدر وإجمالاً.',
      measurementBasis: 'الملاحظات القائمة بنهاية شهر القياس.',
      performanceDirection: 'higher', displayShape: 'table', shapes: ['table'], displayUnits: 2, displayWidth: 2, displayHeight: 1, monthlyList: true,
      listConfig: { property: 'sources', maxRows: 3, fixedRows: ['المراجعة الداخلية', 'المراجع الخارجي', 'الجهة المشرفة'],
        fields: [{ key: 'name', label: 'مصدر الملاحظات', type: 'text' }, count('total', 'إجمالي الملاحظات'), count('open', 'الملاحظات المفتوحة')] },
      order: 3 },
    standard('RK22', 'نسبة استيفاء معيار الامتثال والالتزام', 4),
    standard('RK23', 'نسبة استيفاء معيار الشفافية والإفصاح', 5),
    standard('RK24', 'نسبة استيفاء معيار السلامة المالية', 6),
    { indicatorCode: 'RK25', name: 'الدرجة التقديرية للحوكمة', type: 'مؤشر أداء', unit: '%',
      definition: 'متوسط نسب استيفاء معايير الامتثال والالتزام والشفافية والإفصاح والسلامة المالية.',
      purpose: 'مدخل البيع الأساسي: صورة واحدة لجاهزية الجمعية.',
      requiredData: 'تُحسب تلقائياً من المعايير الثلاثة.', formula: 'متوسط نسب المعايير الثلاثة.',
      measurementBasis: 'الشهر نفسه، دون تكرار الإدخال.', performanceDirection: 'higher',
      displayShape: 'number', shapes: ['number', 'battery', 'pie'], inputFields: [], derived: true,
      dependencies: ['RK22', 'RK23', 'RK24'], order: 7 },
    { indicatorCode: 'RK26', name: 'نسبة اكتمال الشواهد المرفوعة', type: 'مؤشر أداء', unit: '%',
      definition: 'نسبة الشواهد المرفوعة من الشواهد المطلوبة.', purpose: 'الجاهزية قبل نافذة التقييم.',
      requiredData: 'الشواهد المطلوبة، والمرفوع منها.', formula: 'المرفوعة ÷ المطلوبة × 100.',
      measurementBasis: 'بنهاية شهر القياس.', performanceDirection: 'higher',
      displayShape: 'number', shapes: ['number', 'battery', 'pie'],
      inputFields: [count('required', 'الشواهد المطلوبة'), count('uploaded', 'الشواهد المرفوعة')],
      calculationConfig: { type: 'ratio', numerator: 'uploaded', denominator: 'required', multiplier: 100 },
      pairs: [['uploaded', 'required']], order: 8 },
    { indicatorCode: 'RK27', name: 'أعضاء الجمعية العمومية مقابل العدد المستهدف', type: 'مؤشر أداء', unit: 'عضو', evaluationUnit: 'عضو',
      definition: 'عدد أعضاء الجمعية العمومية مقارنة بالمستهدف.', purpose: 'يمنح درجة إضافية في التقييم.',
      requiredData: 'عدد أعضاء الجمعية العمومية؛ والمستهدف يضعه الأدمن.', formula: 'العدد مقارنة بالمستهدف.',
      measurementBasis: 'بنهاية شهر القياس.', performanceDirection: 'higher', displayShape: 'number', shapes: ['number'],
      inputFields: [count('members', 'عدد أعضاء الجمعية العمومية')],
      calculationConfig: { type: 'direct', numerator: 'members' }, order: 9 },
    { indicatorCode: 'RK28', name: 'نشر القوائم المالية والتقرير السنوي على الموقع', type: 'إحصائية', unit: 'نعم / لا',
      definition: 'هل نُشرت القوائم المالية والتقرير السنوي على موقع الجمعية؟', purpose: 'جزء من معيار الشفافية والإفصاح.',
      requiredData: 'نعم أو لا لكل منهما.', formula: 'قيمتان: نعم أو لا.', measurementBasis: 'بنهاية شهر القياس.',
      performanceDirection: 'none', displayShape: 'number', shapes: ['number'],
      inputFields: [
        { key: 'statements', label: 'هل نُشرت القوائم المالية على الموقع؟', type: 'boolean' },
        { key: 'annualReport', label: 'هل نُشر التقرير السنوي على الموقع؟', type: 'boolean' }
      ], order: 10 },
    { indicatorCode: 'RK29', name: 'نسبة تحديث السياسات واللوائح الإلزامية', type: 'مؤشر أداء', unit: '%',
      definition: 'نسبة السياسات واللوائح الإلزامية المحدّثة.', purpose: 'متابعة جاهزية السياسات المطلوبة نظاماً.',
      requiredData: 'السياسات واللوائح الإلزامية، والمحدّث منها.', formula: 'المحدّثة ÷ الإلزامية × 100.',
      measurementBasis: 'بنهاية شهر القياس.', performanceDirection: 'higher',
      displayShape: 'number', shapes: ['number', 'battery', 'pie'],
      inputFields: [count('mandatory', 'السياسات واللوائح الإلزامية'), count('updated', 'المحدّث منها')],
      calculationConfig: { type: 'ratio', numerator: 'updated', denominator: 'mandatory', multiplier: 100 },
      pairs: [['updated', 'mandatory']], order: 11 }
  ].map(item => Object.assign({
    domainCode: 'D12', enabled: true, isCustom: false, displayUnits: 1, displayOrientation: 'horizontal',
    target: '', tolerancePercent: 0, customFields: '[]', np: true
  }, item));
}

// بنية مؤشر الجمعيات من تعريفه فوق إعداداته المحفوظة (TN14).
function riskNonprofitApply_(result) {
  const spec = riskSpecs_().find(x => x.indicatorCode === result.indicatorCode);
  if (!spec || !spec.np) return result;
  ['inputFields', 'listConfig', 'calculationConfig', 'shapes', 'monthlyList', 'dependencies', 'pairs', 'evaluationUnit', 'requiredData', 'formula', 'derived']
    .forEach(key => { if (spec[key] !== undefined) result[key] = JSON.parse(JSON.stringify(spec[key])); else delete result[key]; });
  result.type = spec.type;
  result.unit = spec.unit;
  result.np = true;
  // نصوص المؤشر الأساسية من التعريف إن خلت في القاعدة، حتى لا يُرفض حفظ الإعدادات (فحص 102، TN32).
  ['name', 'definition', 'purpose', 'measurementBasis'].forEach(key => {
    if ((result[key] === undefined || result[key] === null || String(result[key]).trim() === '') && spec[key]) result[key] = spec[key];
  });
  if (spec.type === 'إحصائية') result.performanceDirection = 'none';
  if (!spec.shapes.concat(shapeLinked_(spec.indicatorCode)).includes(result.displayShape)) result.displayShape = spec.displayShape;
  return result;
}

// قواعد حفظ مؤشرات الجمعيات (TN14).
function riskNonprofitClean_(item, src) {
  if (item.derived) throw new Error('هذا المؤشر يُحتسب تلقائياً ولا يقبل إدخال بيانات مستقلة.');
  const number = (value, field) => {
    if (value === '' || value === null || value === undefined) return null;
    const n = Number(value);
    if ((typeof value !== 'number' && typeof value !== 'string') || !Number.isFinite(n) || n < 0 || (field.integer && !Number.isInteger(n))) {
      throw new Error('أدخل عدداً صحيحاً غير سالب في: ' + field.label);
    }
    return n;
  };
  const clean = {};
  if (item.listConfig) {
    const cfg = item.listConfig;
    const rows = Array.isArray(src[cfg.property]) ? src[cfg.property] : [];
    if (rows.length > (cfg.maxRows || 100)) throw new Error('القائمة غير صالحة.');
    clean[cfg.property] = rows.map(row => {
      const name = String((row && row.name) || '').trim();
      if ((cfg.fixedRows || []).length && !cfg.fixedRows.includes(name)) throw new Error('مصدر غير معروف: ' + name);
      const out = { name: name };
      cfg.fields.filter(f => f.type === 'number').forEach(f => {
        out[f.key] = number(row[f.key], f);
        if (out[f.key] === null) throw new Error('أكمل ' + f.label + ' — ' + name + '.');
      });
      if (out.open !== undefined && out.total !== undefined && out.open > out.total) throw new Error('الملاحظات المفتوحة لا تتجاوز إجمالي الملاحظات — ' + name + '.');
      return out;
    });
    (cfg.fixedRows || []).forEach(fixed => {
      if (!clean[cfg.property].some(r => r.name === fixed)) throw new Error('أكمل بيانات: ' + fixed + '.');
    });
    return clean;
  }
  (item.inputFields || []).filter(f => !f.readOnly).forEach(f => {
    if (f.type === 'boolean') {
      const v = src[f.key];
      clean[f.key] = v === true || v === 'true' ? true : v === false || v === 'false' ? false : null;
    } else {
      clean[f.key] = number(src[f.key], f);
    }
  });
  (item.pairs || []).forEach(pair => {
    if (clean[pair[0]] !== null && clean[pair[1]] !== null && clean[pair[0]] > clean[pair[1]]) {
      const labels = (item.inputFields || []).reduce((m, f) => { m[f.key] = f.label; return m; }, {});
      throw new Error('«' + labels[pair[0]] + '» لا يتجاوز «' + labels[pair[1]] + '».');
    }
  });
  return clean;
}

function riskSpecs_() {
  const name = { key: 'name', label: 'اسم الخطر', type: 'text' };
  const department = { key: 'name', label: 'اسم الإدارة', type: 'text' };
  const count = (key, label) => ({ key: key, label: label, type: 'number', integer: true });
  const select = (key, label, options) => ({ key: key, label: label, type: 'select', options: [['', 'اختر'], ...options] });
  const severity = select('severity', 'درجة الخطورة', [['low','منخفضة'],['medium','متوسطة'],['high','مرتفعة'],['critical','حرجة']]);
    const status = select('status', 'حالة المعالجة', [['open','مفتوحة'],['inProgress','قيد المعالجة'],['closed','مغلقة']]);
  const riskStatus = select('status', 'حالة الخطر', [['open','مفتوحة'],['closed','مغلقة']]);
  const list = (property, fields, maxRows) => ({ property: property, fields: fields, maxRows: maxRows || 300 });
  return [
    {indicatorCode:'RK01',name:'سجل المخاطر',type:'إحصائية',definition:'حصر المخاطر المسجلة وتصنيفها حسب مستوى الخطورة وحالة المعالجة، مع إبراز المخاطر المرتفعة والحرجة المفتوحة.',purpose:'متابعة حجم التعرض للمخاطر وتوجيه الانتباه إلى المخاطر الأشد.',requiredData:'اسم الخطر؛ مستوى الخطورة: منخفضة أو متوسطة أو مرتفعة أو حرجة؛ حالة الخطر: مفتوح أو مغلق.',formula:'إجمالي المخاطر = مجموع المخاطر حسب مستوى الخطورة. يُعرض عدد المفتوحة وأسماء المخاطر المرتفعة والحرجة المفتوحة.',unit:'خطر',measurementBasis:'سجل المخاطر كما هو في نهاية شهر القياس؛ كل خطر مرة واحدة حسب تصنيفه وحالته الحالية.',performanceDirection:'none',displayShape:'table',listConfig:list('risks',[name,severity,riskStatus]),shapes:['table','pie3dMulti','pieFlat']},
    {indicatorCode:'RK02',name:'المخالفات والغرامات التنظيمية',type:'إحصائية',definition:'عرض المخالفات المسجلة مع اسم كل مخالفة وتاريخها والإدارة المسؤولة والمبلغ.',purpose:'متابعة مخاطر عدم الالتزام وآثارها المالية.',requiredData:'اسم المخالفة؛ تاريخ المخالفة؛ الإدارة المسؤولة؛ مبلغ الغرامة أو الجزاء بالريال.',formula:'إجمالي المبلغ = مجموع مبالغ الغرامات والجزاءات المسجلة للمخالفات.',unit:'مخالفة / ريال',measurementBasis:'المخالفات المسجلة خلال شهر القياس، مع توثيق تاريخها والإدارة المسؤولة والمبلغ بالريال.',performanceDirection:'none',displayShape:'table',listConfig:list('violations',[{key:'name',label:'اسم المخالفة',type:'text'},{key:'date',label:'تاريخ المخالفة',type:'date'},{key:'department',label:'الإدارة المسؤولة',type:'text'},{key:'fineAmount',label:'المبلغ / ريال',type:'number'}]),shapes:['table']},
    {indicatorCode:'RK03',name:'الإجراءات التصحيحية للالتزام',type:'مؤشر أداء',definition:'عرض إجمالي الملاحظات وعدد الملاحظات قيد المعالجة لكل إدارة.',purpose:'متابعة الملاحظات قيد المعالجة وقياس نسبة معالجتها حسب الإدارة.',requiredData:'اسم الإدارة وإجمالي الملاحظات من مؤشر ملاحظات المراجعة حسب الإدارة؛ وعدد الملاحظات قيد المعالجة فقط.',formula:'المعالجة = إجمالي الملاحظات − الملاحظات قيد المعالجة؛ نسبة المعالجة = المعالجة ÷ الإجمالي × 100.',unit:'ملاحظة / %',measurementBasis:'إجمالي الملاحظات حسب الإدارة من RK05 وعدد الملاحظات قيد المعالجة في نهاية الشهر.',performanceDirection:'higher',displayShape:'stackedColumns',dependencies:['RK05'],derived:false,listConfig:list('departments',[{key:'name',label:'اسم الإدارة',type:'text',readOnly:true},{key:'total',label:'إجمالي الملاحظات',type:'number',integer:true,readOnly:true},count('inProgress','قيد المعالجة')]),shapes:['stackedColumns','table','columns','stackedHorizontal']},

    {indicatorCode:'RK05',name:'ملاحظات المراجعة حسب الإدارة',type:'إحصائية',definition:'إجمالي الملاحظات الحرجة والمتوسطة والعادية لكل إدارة، دون عرض تفاصيل الملاحظات.',purpose:'مقارنة الإدارات من حيث عدد الملاحظات الحرجة والمتوسطة والعادية.',requiredData:'اسم الإدارة؛ عدد الملاحظات الحرجة؛ عدد الملاحظات المتوسطة؛ عدد الملاحظات العادية. تُدخل الأعداد كقيم صحيحة فقط دون تفاصيل الملاحظات.',formula:'تُعرض ثلاثة أعداد لكل إدارة: ملاحظات حرجة، ومتوسطة، وعادية.',unit:'ملاحظة',measurementBasis:'الأعداد الإجمالية للملاحظات حسب الإدارة ودرجة الخطورة في نهاية شهر القياس، دون عرض تفاصيل الملاحظات.',performanceDirection:'none',displayShape:'table',listConfig:list('departments',[department,count('critical','ملاحظات حرجة'),count('medium','ملاحظات متوسطة'),count('normal','ملاحظات عادية')]),shapes:['stackedColumns','table'],displayShape:'stackedColumns'},
    {indicatorCode:'RK06',name:'ملاحظات المراجعة ومعالجتها حسب الإدارة',type:'مؤشر أداء',definition:'عرض إجمالي الملاحظات لكل إدارة وعدد الملاحظات قيد المعالجة ونسبة المعالجة.',purpose:'متابعة عدد الملاحظات قيد المعالجة ومعدل إنجاز معالجتها حسب الإدارة.',requiredData:'يُجلب اسم الإدارة وإجمالي الملاحظات تلقائياً من مؤشر ملاحظات المراجعة حسب الإدارة؛ ويُدخل عدد الملاحظات قيد المعالجة فقط.',formula:'الملاحظات المعالجة = إجمالي الملاحظات − الملاحظات قيد المعالجة؛ نسبة المعالجة = الملاحظات المعالجة ÷ إجمالي الملاحظات × 100.',unit:'ملاحظة / %',measurementBasis:'إجمالي الملاحظات حسب الإدارة من مؤشر RK05، وعدد الملاحظات قيد المعالجة في نهاية شهر القياس.',performanceDirection:'higher',displayShape:'stackedColumns',dependencies:['RK05'],derived:false,listConfig:list('departments',[{key:'name',label:'اسم الإدارة',type:'text',readOnly:true},{key:'total',label:'إجمالي الملاحظات',type:'number',integer:true,readOnly:true},count('inProgress','قيد المعالجة')]),shapes:['stackedColumns','table']},
    {indicatorCode:'RK07',name:'هل يتطلب الأمر تدخلاً من الإدارة العليا؟',type:'إحصائية',definition:'تحديد وجود موضوع جوهري أو ملاحظة تستدعي قراراً أو تدخلاً من الإدارة العليا.',purpose:'لفت انتباه الإدارة العليا إلى الموضوعات التي تتطلب قراراً أو تدخلاً.',requiredData:'اختيار «نعم» أو «لا» فقط.',formula:'اختيار نعم عند وجود موضوع يتطلب تدخلاً؛ وإلا اختيار لا. تعرض إحدى القيمتين فقط.',unit:'نعم / لا',measurementBasis:'مراجعة الموضوعات والملاحظات الجوهرية القائمة في نهاية شهر القياس.',performanceDirection:'none',displayShape:'number',listConfig:list('answers',[select('value','هل يتطلب الأمر تدخلاً؟',[['yes','نعم'],['no','لا']])],1),shapes:['number']}
  ].map((item,index)=>Object.assign({domainCode:'D12',enabled:true,isCustom:false,displayUnits:1,displayOrientation:'horizontal',target:item.type==='مؤشر أداء'?100:'',tolerancePercent:0,order:index+1,customFields:'[]'},item));
}

function riskEnsureSpecs_() {
  const book=SpreadsheetApp.openById(APP_CONFIG.SPREADSHEET_ID);
  let sheet=book.getSheetByName('Indicators');
  if(!sheet) sheet=book.insertSheet('Indicators');
  const required=['domainCode','indicatorCode','name','type','definition','purpose','requiredData','formula','unit','measurementBasis','performanceDirection','displayShape','displayUnits','displayOrientation','enabled','target','tolerancePercent','customFields','dependencies','isCustom','order'];
  let headers=sheet.getLastRow()?sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0]:[];
  required.forEach(h=>{if(!headers.includes(h))headers.push(h);});
  const rows=sheet.getLastRow()>1?sheet.getRange(2,1,sheet.getLastRow()-1,Math.max(sheet.getLastColumn(),1)).getValues():[];
  const index=headers.indexOf('indicatorCode');
  const codes=new Set(rows.map(r=>String(r[index]||'')));
  const newRows=riskSpecs_().filter(x=>!codes.has(x.indicatorCode)).map(item=>headers.map(h=>{let v=item[h];if(v&&typeof v==='object')v=JSON.stringify(v);return v===undefined||v===null?'':v;}));
  const out=[headers].concat(rows.map(r=>headers.map((_,i)=>r[i]===undefined?'':r[i])),newRows);
  if(sheet.getMaxColumns()<headers.length)sheet.insertColumnsAfter(sheet.getMaxColumns(),headers.length-sheet.getMaxColumns());
  sheet.getRange(1,1,out.length,headers.length).setValues(out);
}

function riskEntryListConfig_(code) {
  const spec=riskSpecs_().find(x=>x.indicatorCode===code);
  return spec&&spec.listConfig?JSON.parse(JSON.stringify(spec.listConfig)):null;
}

function riskNormalizeSettings_(result) {
  result.indicators = result.indicators.filter(item => item.indicatorCode !== 'RK06');
  result.indicators.forEach(item => {
    if (!String(item.indicatorCode).startsWith('RK')) return;

    item.listConfig = riskEntryListConfig_(item.indicatorCode);
    if (item.indicatorCode === 'RK01') item.displayHeight = 2;

    item.shapes = item.indicatorCode === 'RK03'
      ? ['columns', 'table', 'stackedColumns', 'stackedHorizontal']
      : ['RK05', 'RK06'].includes(item.indicatorCode)
        ? ['stackedColumns', 'table']
        : item.indicatorCode === 'RK07'
          ? ['number']
          : ['table'];

    if (item.indicatorCode === 'RK05') {
      if (!['stackedColumns', 'table'].concat(shapeLinked_(item.indicatorCode)).includes(item.displayShape)) item.displayShape = 'stackedColumns';
      item.definition = 'إجمالي الملاحظات الحرجة والمتوسطة والعادية لكل إدارة، دون عرض تفاصيل الملاحظات.';
      item.purpose = 'مقارنة الإدارات من حيث عدد الملاحظات الحرجة والمتوسطة والعادية.';
      item.requiredData = 'اسم الإدارة؛ عدد الملاحظات الحرجة؛ عدد الملاحظات المتوسطة؛ عدد الملاحظات العادية.';
      item.formula = 'تُعرض ثلاثة أعداد لكل إدارة: ملاحظات حرجة، ومتوسطة، وعادية.';
      item.measurementBasis = 'الأعداد الإجمالية للملاحظات حسب الإدارة ودرجة الخطورة في نهاية شهر القياس، دون عرض تفاصيل الملاحظات.';
    }

    if (item.indicatorCode === 'RK06') {
      item.derived = false;
      item.dependencies = ['RK05'];
      if (!['stackedColumns', 'table'].concat(shapeLinked_(item.indicatorCode)).includes(item.displayShape)) item.displayShape = 'stackedColumns';
      item.type = 'مؤشر أداء';
      item.performanceDirection = 'higher';
      item.unit = 'ملاحظة / %';
      item.requiredData = 'اسم الإدارة وإجمالي الملاحظات من RK05؛ وعدد الملاحظات قيد المعالجة.';
      item.formula = 'الملاحظات المعالجة = الإجمالي − قيد المعالجة؛ نسبة المعالجة = المعالجة ÷ الإجمالي × 100.';
      item.measurementBasis = 'إجمالي الملاحظات حسب الإدارة من RK05، وعدد الملاحظات قيد المعالجة في نهاية الشهر.';
    }

    if (item.indicatorCode === 'RK03') {
      item.type = 'مؤشر أداء';
      item.derived = false;
      item.dependencies = ['RK05'];
      item.performanceDirection = 'higher';
      item.unit = 'ملاحظة / %';
      if (!['stackedColumns', 'table', 'columns', 'stackedHorizontal'].concat(shapeLinked_(item.indicatorCode)).includes(item.displayShape)) item.displayShape = 'stackedColumns';
      item.requiredData = 'اسم الإدارة وإجمالي الملاحظات من RK05؛ وعدد الملاحظات قيد المعالجة فقط.';
      item.formula = 'المعالجة = إجمالي الملاحظات − قيد المعالجة؛ نسبة المعالجة = المعالجة ÷ الإجمالي × 100.';
      item.measurementBasis = 'إجمالي الملاحظات حسب الإدارة من RK05، وعدد الملاحظات قيد المعالجة في نهاية الشهر.';
    }
  });

  const source = result.indicators.find(item => item.indicatorCode === 'RK05');
  const linked = result.indicators.find(item => item.indicatorCode === 'RK03');
  if (source && linked) linked.order = Number(source.order || 0) + 0.1;

  result.indicators.forEach(riskNonprofitApply_);

  return result;
}

function riskBuildFindingsRows_(sourceData, progressData) {
  const sourceRows = sourceData && Array.isArray(sourceData.departments)
    ? sourceData.departments
    : [];
  const progressRows = progressData && Array.isArray(progressData.departments)
    ? progressData.departments
    : [];
  const key = value => String(value || '').trim().replace(/\s+/g, ' ');

  return sourceRows.map(source => {
    const name = String(source.name || source.department || '').trim();
    const total = ['critical', 'medium', 'normal'].reduce(
      (sum, field) => sum + (Number(source[field]) || 0), 0
    );
    const saved = progressRows.find(row =>
      key(row.name || row.department) === key(name)
    );
    const inProgress = saved && saved.inProgress !== '' && saved.inProgress !== undefined && saved.inProgress !== null
      ? Number(saved.inProgress)
      : null;

    return {name: name, department: name, total: total, inProgress: inProgress};
  });
}

function getRiskData() {
  const book = SpreadsheetApp.openById(APP_CONFIG.SPREADSHEET_ID);
  const sheet = book.getSheetByName('RiskData');
  const months = {};
  if (sheet && sheet.getLastRow() >= 2) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues().forEach(row => {
      const period = row[0] instanceof Date
        ? Utilities.formatDate(row[0], 'Asia/Riyadh', 'yyyy-MM')
        : String(row[0] || '').replace(/^'/, '').slice(0, 7);
      const code = String(row[1] || '');
      if (!period || !code) return;
      if (!months[period]) months[period] = {};
      try {
        months[period][code] = JSON.parse(String(row[2] || '{}'));
      } catch (e) {
        throw new Error('تعذر قراءة بيانات بطاقة ' + cardLabel_('D12', code) + '.');
      }
    });
  }

  Object.keys(months).forEach(period => {
    const month = months[period];
    const sourceRows = month.RK05 && Array.isArray(month.RK05.departments)
      ? month.RK05.departments.map(row => Object.assign({}, row, {
          name: row.name || row.department || ''
        }))
      : [];
    if (month.RK05) month.RK05.departments = sourceRows;
    month.RK03 = {
      departments: riskBuildFindingsRows_(
        {departments: sourceRows},
        month.RK03 || {}
      )
    };
  });

  return {months: months};
}

function saveRiskIndicatorData(payload) {
  if(!payload||payload.domainCode!=='D12')throw new Error('طلب حفظ بيانات المخاطر غير صالح.');
  const period=String(payload.period||'');
  if(!financeEntryPeriods_().includes(period))throw new Error('الإدخال متاح للشهر الحالي والسابق فقط.');
  const code=String(payload.indicatorCode||''),spec=riskSpecs_().find(x=>x.indicatorCode===code);
  if(!spec)throw new Error('رمز مؤشر المخاطر غير صالح.');
  const item=getIndicatorSettings('D12').indicators.find(x=>x.indicatorCode===code);
  if(!item||!(item.enabled===true||String(item.enabled).toLowerCase()==='true'))throw new Error('المؤشر غير معروف أو معطل.');
  const src=payload.data;if(!src||typeof src!=='object'||Array.isArray(src))throw new Error('بيانات المؤشر غير صالحة.');
  const num=(v,label)=>{if(v===''||v===null||v===undefined)throw new Error('أكمل حقل '+label+'.');const n=Number(v);if(!Number.isFinite(n)||n<0||!Number.isInteger(n))throw new Error('أدخل عدداً صحيحاً موجباً في '+label+'.');return n;};
  const text=(v,label)=>{const s=String(v||'').trim();if(!s)throw new Error('أكمل حقل '+label+'.');if(s.length>500)throw new Error('النص في '+label+' أطول من المسموح.');return s;};
  const allowed=['low','medium','high','critical'],states=['open','inProgress','closed'];let clean={};
  if(code==='RK01'){
    if(!Array.isArray(src.risks)||src.risks.length>300)throw new Error('قائمة المخاطر غير صالحة.');
    clean.risks=src.risks.map(r=>{const name=text(r.name,'اسم الخطر');if(!allowed.includes(r.severity)||!['open','closed'].includes(r.status))throw new Error('حدد درجة خطورة وحالة صحيحة لكل خطر.');return {name:name,severity:r.severity,status:r.status};});
  } else if(code==='RK02'){
    if(!Array.isArray(src.violations)||src.violations.length>300)throw new Error('قائمة المخالفات غير صالحة.');
    clean.violations=src.violations.map(r=>{const date=String(r.date||'');if(!/^\d{4}-\d{2}-\d{2}$/.test(date))throw new Error('أدخل تاريخاً صحيحاً لكل مخالفة.');const amount=(r.fineAmount===''||r.fineAmount===null||r.fineAmount===undefined)?0:Number(r.fineAmount);if(!Number.isFinite(amount)||amount<0)throw new Error('أدخل مبلغاً صحيحاً غير سالب.');return {name:text(r.name,'اسم المخالفة'),date:date,department:text(r.department,'الإدارة المسؤولة'),fineAmount:amount};});
  } else if (code === 'RK03') {
    if (!Array.isArray(src.departments) || src.departments.length > 100) throw new Error('قائمة الإدارات غير صالحة.');
    const riskMonth = getRiskData().months[period] || {};
    const sourceRows = riskBuildFindingsRows_(riskMonth.RK05 || {}, {});
    if (!sourceRows.length) throw new Error('أدخل بيانات ملاحظات المراجعة حسب الإدارة أولاً.');
    if (src.departments.length !== sourceRows.length) throw new Error('تغيرت قائمة الإدارات في مؤشر ملاحظات المراجعة حسب الإدارة. أعد فتح الإدخال.');
    const rowKey = value => String(value || '').trim().replace(/\s+/g, ' ');
    clean.departments = sourceRows.map(source => {
      const input = src.departments.find(row => rowKey(row.name || row.department) === rowKey(source.name));
      if (!input) throw new Error('لم يتم العثور على إدخال قيد المعالجة للإدارة ' + source.name + '.');
      const inProgress = num(input.inProgress, 'الملاحظات قيد المعالجة — ' + source.name);
      if (inProgress > source.total) throw new Error('عدد الملاحظات قيد المعالجة لا يمكن أن يتجاوز إجمالي ملاحظات ' + source.name + '.');
      return {name: source.name, inProgress: inProgress};
    });
  } else if (code === 'RK05') {
    if (!Array.isArray(src.departments) || src.departments.length > 100) throw new Error('قائمة الإدارات غير صالحة.');
    clean.departments = src.departments.map(r => ({
      name: text(r.name || r.department, 'اسم الإدارة'),
      critical: num(r.critical, 'الملاحظات الحرجة'),
      medium: num(r.medium, 'الملاحظات المتوسطة'),
      normal: num(r.normal, 'الملاحظات العادية')
    }));
  } else if(code==='RK07'){
    if(!Array.isArray(src.answers)||src.answers.length!==1||!['yes','no'].includes(src.answers[0].value))throw new Error('اختر «نعم» أو «لا» فقط.');clean.answers=[{value:src.answers[0].value}];
  } else if (spec.np) {
    clean = riskNonprofitClean_(item, src);
  } else throw new Error('رمز مؤشر المخاطر غير صالح.');
  const lock=tenantLock_('data-D12');lock.waitLock(30000);
  try{
    const book=SpreadsheetApp.openById(APP_CONFIG.SPREADSHEET_ID);let sheet=book.getSheetByName('RiskData');if(!sheet){sheet=book.insertSheet('RiskData');sheet.getRange(1,1,1,4).setValues([['period','indicatorCode','dataJSON','updatedAt']]);}
    const rows=sheet.getLastRow()>1?sheet.getRange(2,1,sheet.getLastRow()-1,4).getValues():[],matches=[];rows.forEach((r,i)=>{const p=r[0] instanceof Date?Utilities.formatDate(r[0],'Asia/Riyadh','yyyy-MM'):String(r[0]||'').replace(/^'/,'').slice(0,7);if(p===period&&String(r[1])===code)matches.push(i);});if(matches.length>1)throw new Error('يوجد سجل مكرر لهذه البطاقة في الشهر.');const old=matches.length?JSON.parse(rows[matches[0]][2]||'{}'):{};let expectedCurrent = old;
    if (code === 'RK03') {
      const sourceRecord = rows.find(r => {
        const sourcePeriod = r[0] instanceof Date
          ? Utilities.formatDate(r[0], 'Asia/Riyadh', 'yyyy-MM')
          : String(r[0] || '').replace(/^'/, '').slice(0, 7);
        return sourcePeriod === period && String(r[1]) === 'RK05';
      });
      const sourceData = sourceRecord ? JSON.parse(String(sourceRecord[2] || '{}')) : {};
      expectedCurrent = {departments: riskBuildFindingsRows_(sourceData, old)};
    }
    const snapshot = value => {
 const rows = value && Array.isArray(value.departments) ? value.departments : [];
 if (code === 'RK05') return {departments: rows.map(row => ({name: String(row.name || row.department || '').trim(), critical: Number(row.critical) || 0, medium: Number(row.medium) || 0, normal: Number(row.normal) || 0}))};
 if (code === 'RK03') return {departments: rows.map(row => ({name: String(row.name || row.department || '').trim(), total: Number(row.total) || 0, inProgress: row.inProgress === '' || row.inProgress === undefined || row.inProgress === null ? null : Number(row.inProgress)}))};
 return value || {};
};
if (unifiedCanonical_(snapshot(expectedCurrent)) !== unifiedCanonical_(snapshot(payload.expectedData || {}))) throw new Error('تغيرت بيانات البطاقة منذ فتحها. أغلقها وافتحها مجدداً ثم أعد المحاولة.');const json=JSON.stringify(clean);if(json.length>45000)throw new Error('حجم بيانات البطاقة يتجاوز السعة المسموحة.');const row=matches.length?matches[0]+2:sheet.getLastRow()+1;sheet.getRange(row,1,1,4).setValues([["'"+period,code,json,new Date().toISOString()]]);SpreadsheetApp.flush();
    const responseData = code === 'RK03'
      ? {departments: riskBuildFindingsRows_(((getRiskData().months[period] || {}).RK05 || {}), clean)}
      : clean;
    return {success:true,period:period,indicatorCode:code,data:responseData,updatedAt:new Date().toISOString()};
  }finally{lock.releaseLock();}
}


function warehousePeriodKey_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) return Utilities.formatDate(value,'Asia/Riyadh','yyyy-MM');
  const text=String(value||'').trim();
  const match=text.match(/^(\d{4})[-/](\d{1,2})/);
  if(match)return match[1]+'-'+('0'+match[2]).slice(-2);
  const parsed=new Date(text);
  return !isNaN(parsed.getTime())?Utilities.formatDate(parsed,'Asia/Riyadh','yyyy-MM'):text.slice(0,7);
}

/* بيانات مجال المستودعات والمخزون D10 */
function getWarehouseData() {
  const book = SpreadsheetApp.openById(APP_CONFIG.SPREADSHEET_ID);
  const sheet = book.getSheetByName('WarehouseData');
  const months = {};
  if (sheet && sheet.getLastRow() >= 2) {
    sheet.getRange(2,1,sheet.getLastRow()-1,4).getValues().forEach(r => {
      const rawPeriod=r[0],period=warehousePeriodKey_(rawPeriod),code=String(r[1]||'');if(!period||!code)return;
      let value={}; try { value=JSON.parse(String(r[2]||'{}')); } catch(e) { value={}; }
      if(!months[period])months[period]={}; months[period][code]=value;
    });
  }
  const period=Utilities.formatDate(new Date(),'Asia/Riyadh','yyyy-MM');
  let settings={domainCode:'D10',indicators:[]};
  try { settings=getIndicatorSettings('D10')||settings; } catch(e) {}
  return {domainCode:'D10',period:period,months:months,settings:settings.indicators||[]};
}

function saveWarehouseIndicatorData(payload) {
  if(!payload||payload.domainCode!=='D10')throw new Error('المجال غير صالح.');
  const code=String(payload.indicatorCode||'');
  if(!/^WH(0[1-9]|21)$/.test(code))throw new Error('رمز مؤشر المستودعات غير صالح.');
  const period=String(payload.period||'');
  if(!financeEntryPeriods_().includes(period))throw new Error('الإدخال متاح للشهر الحالي والسابق فقط.');
  const data=payload.data; if(!data||typeof data!=='object'||Array.isArray(data))throw new Error('بيانات المؤشر غير صالحة.');
  // TN36: التبرعات العينية في المستودعات (WH21 للجمعيات): قيمة غير سالبة لكل مستودع.
  if(code==='WH21'&&Array.isArray(data.warehouses))data.warehouses.forEach(function(r){var v=r&&r.value;if(v===null||v===undefined||v==='')return;if(!Number.isFinite(Number(v))||Number(v)<0)throw new Error('أدخل قيمة صحيحة للتبرعات العينية في: '+(r.name||'المستودع'));});
  const lock=tenantLock_('data-D10');lock.waitLock(30000);
  try {
    const book=SpreadsheetApp.openById(APP_CONFIG.SPREADSHEET_ID);
    let sheet=book.getSheetByName('WarehouseData');
    if(!sheet){sheet=book.insertSheet('WarehouseData');sheet.getRange(1,1,1,4).setValues([['period','indicatorCode','dataJSON','updatedAt']]);}
    const last=sheet.getLastRow();let row=0;
    if(last>=2){const keys=sheet.getRange(2,1,last-1,2).getValues();for(let i=0;i<keys.length;i++)if(warehousePeriodKey_(keys[i][0])===period&&String(keys[i][1])===code){row=i+2;}}
    // TN38: التبرعات العينية في المستودع (WH21) جزء من قيمة مخزونه (WH01) للشهر نفسه، فلا تتجاوزها.
    if(code==='WH01'||code==='WH21'){
      const other=warehouseStoredData_(sheet,period,code==='WH01'?'WH21':'WH01');
      if(other)warehouseCheckInKind_(code==='WH01'?data:other,code==='WH21'?data:other,code);
    }
    const values=["'"+period,code,JSON.stringify(data),new Date()];if(row)sheet.getRange(row,1,1,4).setValues([values]);else sheet.appendRow(values);
    return {ok:true,success:true,period:period,indicatorCode:code,data:data,updatedAt:new Date().toISOString()};
  } finally {lock.releaseLock();}
}


function warehouseStoredData_(sheet,period,code){
  const last=sheet.getLastRow();if(last<2)return null;
  const rows=sheet.getRange(2,1,last-1,3).getValues();let found=null;
  rows.forEach(function(r){if(warehousePeriodKey_(r[0])===period&&String(r[1])===code)found=r[2];});
  if(!found)return null;try{return JSON.parse(found);}catch(e){return null;}
}
function warehouseCheckInKind_(stock,inKind,savedCode){
  const key=function(n){return String(n||'').trim().normalize('NFC').replace(/\s+/g,' ').toLowerCase();};
  const values={};(Array.isArray(stock&&stock.warehouses)?stock.warehouses:[]).forEach(function(r){if(r)values[key(r.name)]=Number(r.value);});
  (Array.isArray(inKind&&inKind.warehouses)?inKind.warehouses:[]).forEach(function(r){
    if(!r||r.value===null||r.value===undefined||r.value==='')return;
    const v=values[key(r.name)];if(!Number.isFinite(v))return;
    if(Number(r.value)>v)throw new Error(savedCode==='WH21'
      ?'التبرعات العينية في «'+r.name+'» ('+Number(r.value).toLocaleString('en-US')+' ريال) أكبر من قيمة مخزونه ('+v.toLocaleString('en-US')+' ريال).'
      :'قيمة مخزون «'+r.name+'» ('+v.toLocaleString('en-US')+' ريال) أقل من التبرعات العينية فيه ('+Number(r.value).toLocaleString('en-US')+' ريال). عدّل التبرعات العينية أولاً.');
  });
}

/* مؤشرات المستودعات الخاصة بالجمعيات (TN36): تضيفها طبقة الجمعيات (web/app/api.js) إلى warehouseSpecs_ للجمعية وحدها. */
function warehouseNonprofitSpecs_(){
 return [{
  indicatorCode:'WH21', name:'التبرعات العينية في المستودعات', type:'إحصائية', unit:'ريال',
  definition:'قيمة ما في كل مستودع من تبرعات عينية، وإجماليها ونسبتها من قيمة المخزون.',
  purpose:'معرفة حجم المخزون الذي مصدره التبرعات العينية وتوزيعه على المستودعات.',
  requiredData:'لكل مستودع من مستودعات «قيمة المخزون»: قيمة ما فيه من تبرعات عينية بالريال.',
  formula:'الإجمالي = مجموع قيم التبرعات العينية في المستودعات؛ ونسبتها = الإجمالي ÷ قيمة المخزون × 100.',
  measurementBasis:'الرصيد بنهاية شهر القياس.', performanceDirection:'none',
  displayShape:'columns', shapes:['columns','table','pieFlat'],
  listConfig:{property:'warehouses',maxRows:300,fields:[{key:'name',label:'اسم المستودع',type:'text'},{key:'value',label:'قيمة التبرعات العينية',type:'number',integer:false}]},
  domainCode:'D10', enabled:true, isCustom:false, displayUnits:1, displayOrientation:'horizontal', target:'', tolerancePercent:0, order:2, customFields:'[]'
 }];
}

/* تعريفات مجال المستودعات والمخزون D10 */
function warehouseSpecs_(){
 const text=(key,label)=>({key:key,label:label,type:'text'});
 const num=(key,label,integer)=>({key:key,label:label,type:'number',integer:!!integer});
 const date=(key,label)=>({key:key,label:label,type:'date'});
 const choice=(key,label)=>({key:key,label:label,type:'select',options:[['','اختر'],['yes','نعم'],['no','لا']]});
 const list=(property,fields,maxRows)=>({property:property,fields:fields,maxRows:maxRows||300});
 const items=[
  {indicatorCode:'WH01',name:'قيمة المخزون وتوزيعه على المستودعات',type:'إحصائية',definition:'إجمالي القيمة المالية للمخزون، مع قيمة مخزون كل مستودع ونسبته من الإجمالي.',purpose:'معرفة حجم رأس المال المرتبط بالمخزون وتوزيعه بين المستودعات.',requiredData:'اسم المستودع، قيمة المخزون.',formula:'يعرض قيمة المخزون في كل مستودع ونسبته من إجمالي قيمة المخزون.',unit:'ريال، %',measurementBasis:'قيمة المخزون المسجلة لكل مستودع في نهاية شهر القياس.',performanceDirection:'none',displayShape:'table',shapes:['table','columns','stackedColumns','pieFlat','pie3dMulti'],listConfig:list('warehouses',[text('name','اسم المستودع'),num('value','قيمة المخزون')])},
  {indicatorCode:'WH02',name:'معدل دوران المخزون',type:'مؤشر أداء',definition:'عدد مرات استهلاك أو بيع متوسط قيمة المخزون خلال فترة القياس.',purpose:'قياس سرعة حركة المخزون وكفاءة استخدام رأس المال المخزون.',requiredData:'تكلفة المواد المصروفة، قيمة مخزون أول الفترة وآخرها.',formula:'متوسط المخزون = (قيمة أول الفترة + قيمة آخرها) ÷ 2؛ معدل الدوران = تكلفة المواد المصروفة ÷ متوسط المخزون.',unit:'مرة خلال الفترة',performanceDirection:'higher',displayShape:'number',shapes:['number'],listConfig:list('summary',[num('consumedCost','تكلفة المواد المصروفة'),num('openingValue','قيمة مخزون أول الفترة'),num('closingValue','قيمة مخزون آخر الفترة')],1)},
  {indicatorCode:'WH03',name:'المخزون الراكد وبطيء الحركة',type:'مؤشر أداء',definition:'عدد وقيمة الأصناف التي لم تتحرك أو كانت حركتها أقل من الحد المعتمد، موزعة حسب مدة الركود.',purpose:'تحديد المخزون المعرض للتقادم وتقليل الأموال المجمدة ومساحات التخزين المشغولة.',requiredData:'الصنف، المستودع، الكمية، تكلفة الوحدة، تاريخ آخر حركة.',formula:'كل صنف مُدخل يصنف راكداً أو بطيء الحركة؛ القيمة = الكمية × تكلفة الوحدة؛ ومدة الركود بالأيام = تاريخ القياس − تاريخ آخر حركة.',unit:'صنف، وحدة، ريال، يوم',performanceDirection:'lower',displayShape:'table',shapes:['table','pieFlat','pie3dMulti'],listConfig:list('items',[text('name','اسم الصنف'),text('warehouse','اسم المستودع'),num('quantity','الكمية'),num('unitCost','تكلفة الوحدة'),date('lastMovement','تاريخ آخر حركة')])},
  {indicatorCode:'WH04',name:'فروقات الجرد',type:'مؤشر أداء',definition:'قياس تطابق نتائج الجرد الفعلي مع أرصدة المخزون المسجلة لكل مستودع.',purpose:'قياس دقة سجلات المخزون وتحديد المستودعات التي تحتاج إلى معالجة.',requiredData:'اسم المستودع، عدد الأصناف المطابقة تماماً، إجمالي عدد الأصناف المفحوصة.',formula:'دقة كل مستودع = (الأصناف المطابقة تماماً ÷ الأصناف المفحوصة) × 100؛ النتيجة الإجمالية = المتوسط الحسابي لدقة المستودعات.',unit:'%',performanceDirection:'higher',displayShape:'table',shapes:['table','statusDots','statusSquares'],listConfig:list('warehouses',[text('name','اسم المستودع'),num('matched','عدد الأصناف المطابقة تماماً',true),num('inspected','إجمالي الأصناف المفحوصة',true)])},
  {indicatorCode:'WH05',name:'المخزون التالف والمنتهي الصلاحية',type:'مؤشر أداء',definition:'عدد وقيمة الأصناف التالفة أو المنتهية، ونسبتها من إجمالي قيمة المخزون.',purpose:'متابعة الخسائر وتقليل قيمة المخزون غير الصالح للاستخدام.',requiredData:'اسم الصنف، المستودع، الكمية، تكلفة الوحدة.',formula:'بدون احتساب؛ تعرض الأصناف التالفة والمنتهية في قائمة واحدة موحدة دون فصلها إلى نوعين.',unit:'صنف، ريال',performanceDirection:'lower',displayShape:'table',shapes:['table','pieFlat','pie3dMulti'],listConfig:list('items',[text('name','اسم الصنف التالف أو المنتهي'),text('warehouse','اسم المستودع'),num('quantity','الكمية'),num('unitCost','تكلفة الوحدة')])},
  {indicatorCode:'WH06',name:'متوسط زمن تجهيز وصرف الطلبات',type:'مؤشر أداء',definition:'متوسط الوقت من اعتماد طلب الصرف حتى تجهيز الأصناف وتسليمها للجهة المستفيدة.',purpose:'قياس سرعة إنجاز طلبات الصرف ومتابعة التأخير في التجهيز والتسليم.',requiredData:'متوسط زمن التجهيز والصرف بالأيام.',formula:'يُدخل متوسط الزمن بالأيام للفترة.',unit:'يوم',performanceDirection:'lower',displayShape:'number',shapes:['number'],listConfig:list('summary',[num('days','متوسط الزمن بالأيام')],1)},
  {indicatorCode:'WH07',name:'معدل تلبية طلبات الصرف',type:'مؤشر أداء',definition:'نسبة طلبات الصرف المستحقة التي تم تسليم جميع أصنافها وكمياتها المطلوبة.',purpose:'قياس قدرة المستودع على تلبية احتياجات الجهات المستفيدة بالكامل وفي الوقت المطلوب.',requiredData:'عدد الطلبات الملباة بالكامل، عدد الطلبات المستحقة للتنفيذ.',formula:'عدد الطلبات الملباة بالكامل ÷ عدد الطلبات المستحقة للتنفيذ × 100؛ تستبعد الطلبات الملغاة وغير المستحقة.',unit:'%',performanceDirection:'higher',displayShape:'number',shapes:['number'],listConfig:list('summary',[num('fulfilled','الطلبات الملباة بالكامل',true),num('due','الطلبات المستحقة للتنفيذ',true)],1)},
  {indicatorCode:'WH08',name:'نسبة استغلال الطاقة التخزينية',type:'مؤشر أداء',definition:'نسبة السعة التخزينية المستخدمة فعلياً إلى السعة المتاحة للاستخدام في كل مستودع.',purpose:'متابعة كفاءة استخدام المساحات والسعات والتخطيط للاحتياج أو إعادة التوزيع.',requiredData:'اسم المستودع، نسبة الإشغال.',formula:'تُعرض نسبة الإشغال لكل مستودع.',unit:'%',performanceDirection:'higher',displayShape:'stackedColumns',shapes:['table','columns','stackedColumns','stackedHorizontal'],listConfig:list('warehouses',[text('name','اسم المستودع'),num('utilization','نسبة الإشغال %')])},
  {indicatorCode:'WH09',name:'التأمين وأنظمة السلامة في المستودعات',type:'إحصائية',definition:'حالة توفر وصلاحية التأمين، وحالة توفر وجاهزية أنظمة السلامة لكل مستودع، كلٌ في خانة مستقلة.',purpose:'متابعة تغطية المخاطر والتأكد من توفر متطلبات السلامة في جميع المستودعات.',requiredData:'اسم المستودع، حالة التأمين، حالة نظام السلامة.',formula:'يعرض لكل مستودع وضع التأمين ووضع السلامة منفصلين؛ أخضر عند التوفر والصلاحية والجاهزية، وأحمر عند عدم التوفر أو انتهاء الصلاحية أو عدم الجاهزية.',unit:'حالة',performanceDirection:'higher',displayShape:'table',shapes:['table','statusDots','statusSquares'],listConfig:list('warehouses',[text('name','اسم المستودع'),choice('insurance','التأمين متوفر وصالح'),choice('safety','أنظمة السلامة جاهزة')])}
 ];
 return items.map((item,index)=>Object.assign({domainCode:'D10',enabled:true,isCustom:false,displayUnits:1,displayOrientation:'horizontal',target:item.type==='مؤشر أداء'?(item.indicatorCode==='WH04'||item.indicatorCode==='WH07'?100:''): '',tolerancePercent:0,order:index+1,customFields:'[]'},item));
}

function warehouseIndicatorSettings_(){
 const specs=warehouseSpecs_();
 const sheet=SpreadsheetApp.openById(APP_CONFIG.SPREADSHEET_ID).getSheetByName('Indicators');
 if(!sheet||sheet.getLastRow()<2)return specs;
 const values=sheet.getDataRange().getValues(),headers=values.shift();
 values.forEach(row=>{if(String(row[headers.indexOf('domainCode')]||'')!=='D10')return;const code=String(row[headers.indexOf('indicatorCode')]||'');const item=specs.find(x=>x.indicatorCode===code);if(!item)return;headers.forEach((key,i)=>{if(key&&row[i]!==''&&row[i]!==null&&row[i]!==undefined)item[key]=row[i];});item.enabled=String(item.enabled).toLowerCase()!=='false'&&item.enabled!==false;});
 return specs;
}


/** Custom-domain manager onboarding and login. */
function customManagerDomain_(code){var c=String(code||'');if(!/^D\d{3}$/.test(c))throw new Error('رمز المجال غير صالح.');var rows=customRuntimeRows_(customRuntimeSheet_('CustomDomains',CUSTOM_DOMAIN_HEADERS_));var d=rows.find(function(x){return String(x.domainCode)===c&&customRuntimeBool_(x.enabled);});if(!d)throw new Error('المجال المخصص غير موجود أو غير مفعل.');var email=String(d.managerEmail||'').trim().toLowerCase();if(!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email))throw new Error('سجّل بريد مدير المجال أولاً.');return {code:c,domain:d,email:email};}
function createCustomDomainManagerSetupLink(sessionToken,domainCode){var a=AUTH_CONTEXT_||authSession_(String(sessionToken||''));if(a.role!=='admin')throw new Error('هذه العملية متاحة لمسؤول المنصة فقط.');if(a.tenantId)AUTH_TENANT_ID_=a.tenantId;var x=customManagerDomain_(domainCode),token=authToken_(),salt=authToken_(),p=authProps_();p.setProperty('AUTH_SETUP_CUSTOM_'+x.code,JSON.stringify({hash:authHash_(token,salt),salt:salt,email:x.email,domainCode:x.code,expires:Date.now()+48*60*60*1000}));var base=emailAppUrl_();return {success:true,url:base+'?login=1&page=custom-domain&domain='+encodeURIComponent(x.code)+'&customSetup='+encodeURIComponent(token)+tenantQuery_(),email:x.email,expiresInHours:48};}
function completeCustomDomainManagerSetup(domainCode,setupToken,password,tenantHint){customDomainBindTenant_(tenantHint);var x=customManagerDomain_(domainCode),p=authProps_(),key='AUTH_SETUP_CUSTOM_'+x.code,r=authJson_(key),pass=String(password||'');if(!r||r.expires<Date.now()||r.email!==x.email||authHash_(String(setupToken||''),r.salt)!==r.hash)throw new Error('رابط التفعيل منتهي أو غير صحيح. اطلب رابطاً جديداً.');if(!/^\d{4}$/.test(pass))throw new Error('كلمة المرور يجب أن تكون أربعة أرقام.');var salt=authToken_();p.setProperty('AUTH_MANAGER_CUSTOM_'+x.code,JSON.stringify({email:x.email,domainCode:x.code,salt:salt,hash:authHash_(pass,salt)}));p.deleteProperty(key);loginIndexAdd_(x.email,AUTH_TENANT_ID_);return {success:true};}
function loginCustomDomainManager(domainCode,email,password,tenantHint){var tenant=customDomainBindTenant_(tenantHint),x=customManagerDomain_(domainCode),e=String(email||'').trim().toLowerCase(),c=authJson_('AUTH_MANAGER_CUSTOM_'+x.code),cache=CacheService.getScriptCache(),attemptKey='AUTH_FAIL_'+authHash_(e+'|'+tenant+'|'+x.code,'login'),attempts=Number(cache.get(attemptKey)||0);if(attempts>=8)throw new Error('محاولات كثيرة. حاول بعد 15 دقيقة.');if(e!==x.email||!c||c.email!==e||authHash_(String(password||''),c.salt)!==c.hash){cache.put(attemptKey,String(attempts+1),900);return {success:false,message:'البريد أو كلمة المرور غير صحيحين.'};}cache.remove(attemptKey);authAssertTenantActive_(tenant);var token=authToken_(),s={email:e,role:'manager',domainCode:x.code,tenantId:tenant,created:Date.now()};CacheService.getScriptCache().put('AUTH_SESSION_'+authHash_(token,'session'),JSON.stringify(s),21600);return {success:true,sessionToken:token,domainCode:x.code,domainName:String(x.domain.name||x.code)};}



const CENTRAL_DIRECTORY_SPREADSHEET_ID = '';
const CENTRAL_DIRECTORY_SHEET_NAME = 'Requests';
var TENANT_ID_MEMO_ = {};

function getTenantSpreadsheetId_(tenantId) {
  const id = String(tenantId || '').trim().toUpperCase();
  if (!/^C\d{4,}$/.test(id)) {
    throw new Error('رمز المنشأة غير صالح.');
  }
  if (TENANT_ID_MEMO_[id]) {
    return TENANT_ID_MEMO_[id];
  }

  const cache = CacheService.getScriptCache();
  const cacheKey = 'TENANT_SS_' + id;
  const cached = cache.get(cacheKey);
  if (cached) {
    TENANT_ID_MEMO_[id] = cached;
    return cached;
  }

  const sheet = SpreadsheetApp
    .openById(CENTRAL_DIRECTORY_SPREADSHEET_ID)
    .getSheetByName(CENTRAL_DIRECTORY_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) {
    throw new Error('تعذر قراءة دليل العملاء.');
  }

  const lastColumn = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0]
    .map(function(header) { return String(header || '').trim(); });
  const idColumn = headers.indexOf('organization_id');
  const fileColumn = headers.indexOf('customer_spreadsheet_id');
  if (idColumn < 0 || fileColumn < 0) {
    throw new Error('أعمدة دليل العملاء غير مكتملة.');
  }

  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, lastColumn).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][idColumn] || '').trim().toUpperCase() === id) {
      const fileId = String(rows[i][fileColumn] || '').trim();
      if (!fileId) {
        throw new Error('لم يُجهَّز ملف هذه المنشأة بعد.');
      }
      cache.put(cacheKey, fileId, 600);
      TENANT_ID_MEMO_[id] = fileId;
      return fileId;
    }
  }
  throw new Error('المنشأة غير موجودة.');
}




function readTenantDirectory_() {
  const sheet = SpreadsheetApp
    .openById(CENTRAL_DIRECTORY_SPREADSHEET_ID)
    .getSheetByName(CENTRAL_DIRECTORY_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) {
    return [];
  }

  const lastColumn = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0]
    .map(function(header) { return String(header || '').trim(); });
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, lastColumn).getValues();

  return rows.map(function(row) {
    const item = {};
    headers.forEach(function(header, index) {
      if (header) item[header] = row[index];
    });
    let accessUntil = 0;
    if (item.access_until instanceof Date) {
      accessUntil = item.access_until.getTime();
    } else if (item.access_until) {
      accessUntil = new Date(item.access_until).getTime() || 0;
    }
    return {
      tenantId: String(item.organization_id || '').trim().toUpperCase(),
      ownerEmail: String(item.owner_email || '').trim().toLowerCase(),
      spreadsheetId: String(item.customer_spreadsheet_id || '').trim(),
      subscriptionStatus: String(item.subscription_status || '').trim().toLowerCase(),
      accessUntil: accessUntil
    };
  }).filter(function(record) { return record.tenantId; });
}

function getTenantRecord_(tenantId) {
  const id = String(tenantId || '').trim().toUpperCase();
  if (!/^C\d{4,}$/.test(id)) {
    return null;
  }

  const cache = CacheService.getScriptCache();
  const cacheKey = 'TENANT_REC_' + id;
  const cached = cache.get(cacheKey);
  if (cached) {
    try {
      return JSON.parse(cached);
    } catch (error) {}
  }

  const found = readTenantDirectory_().filter(function(record) {
    return record.tenantId === id;
  })[0] || null;

  if (found) {
    cache.put(cacheKey, JSON.stringify(found), 300); // 5 دقائق: يقلل قراءة ورقة Requests دون أثر ملموس
  }
  return found;
}

function findTenantByEmail_(email) {
  const value = String(email || '').trim().toLowerCase();
  if (!value) {
    return null;
  }
  return readTenantDirectory_().filter(function(record) {
    return record.ownerEmail === value;
  })[0] || null;
}

function tenantRecordIsActive_(record) {
  if (!record) {
    return false;
  }
  const blocked = ['cancelled', 'canceled', 'suspended', 'expired'];
  if (blocked.indexOf(record.subscriptionStatus) >= 0) {
    return false;
  }
  return Number(record.accessUntil) > Date.now();
}

function authAssertTenantActive_(tenantId) {
  if (!tenantRecordIsActive_(getTenantRecord_(tenantId))) {
    throw new Error('انتهى اشتراك هذه المنشأة أو أُوقف الوصول. تواصل معنا لتجديد الاشتراك.');
  }
}






function tenantHintFromParams_(params) {
  const value = String((params && params.t) || '').trim().toUpperCase();
  return /^C\d{4,}$/.test(value) ? value : '';
}

function tenantQuery_() {
  const tenantId = authCurrentTenant_();
  return tenantId ? '&t=' + encodeURIComponent(tenantId) : '';
}


function directoryActivationRecord_(tenantId) {
  const sheet = SpreadsheetApp.openById(CENTRAL_DIRECTORY_SPREADSHEET_ID).getSheetByName(CENTRAL_DIRECTORY_SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  const h = data[0].map(function (x) { return String(x).trim(); });
  const iOrg = h.indexOf('organization_id');
  const iHash = h.indexOf('activation_hash');
  const iSalt = h.indexOf('activation_salt');
  const iExp = h.indexOf('activation_expires');
  const iMail = h.indexOf('owner_email');
  if (iOrg < 0 || iHash < 0 || iSalt < 0 || iExp < 0 || iMail < 0) return null;
  for (let r = 1; r < data.length; r++) {
    if (String(data[r][iOrg]).trim() !== tenantId) continue;
    const raw = String(data[r][iHash] || '');
    if (raw.indexOf('h1:') !== 0) return null;
    return {
      hash: raw.substring(3),
      salt: String(data[r][iSalt] || ''),
      expires: Number(data[r][iExp]) || 0,
      email: String(data[r][iMail] || '').trim().toLowerCase()
    };
  }
  return null;
}

function clearDirectoryActivation_(tenantId) {
  const sheet = SpreadsheetApp.openById(CENTRAL_DIRECTORY_SPREADSHEET_ID).getSheetByName(CENTRAL_DIRECTORY_SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  const h = data[0].map(function (x) { return String(x).trim(); });
  const iOrg = h.indexOf('organization_id');
  for (let r = 1; r < data.length; r++) {
    if (String(data[r][iOrg]).trim() !== tenantId) continue;
    ['activation_hash', 'activation_salt', 'activation_expires'].forEach(function (name) {
      const c = h.indexOf(name);
      if (c >= 0) sheet.getRange(r + 1, c + 1).setValue('');
    });
    return;
  }
}



function customDomainBindTenant_(tenantHint) {
  const hint = String(tenantHint || '').trim().toUpperCase();
  if (!/^C\d{4,}$/.test(hint) || !getTenantRecord_(hint)) {
    throw new Error('المنشأة غير موجودة.');
  }
  AUTH_TENANT_ID_ = hint;
  return hint;
}






// ---- ActivationResend.js ----
/**
 * إعادة إرسال رابط تفعيل حساب أدمن المنشأة (عند عدم وصوله أو انتهاء مدته 48 ساعة).
 * - دالة عامة تُستدعى من صفحة الدخول دون جلسة.
 * - ترد دائماً بالرسالة نفسها حتى لا تكشف هل البريد مسجل أم لا.
 * - تعمل قبل التفعيل (رابط تفعيل صالح 48 ساعة) وبعده كـ«نسيت كلمة المرور» (رابط إعادة تعيين صالح ساعتين).
 * - لا ترسل إلا إلى بريد الأدمن المسجل في Requests، ولمنشأة اشتراكها فعّال، ومرة واحدة كل 10 دقائق لكل بريد.
 * - كلمة المرور الحالية تبقى صالحة حتى يُستخدم الرابط.
 * - الرابط الجديد يُبطل الرابط السابق.
 */
function requestActivationResend(email) {
  var generic = {
    success: true,
    message: 'إذا كان هذا البريد مسجلاً لأدمن منشأة، فسيصله خلال دقائق رابط لتعيين كلمة المرور. تحقق من صندوق الوارد والبريد غير المرغوب.'
  };
  var value = String(email || '').trim().toLowerCase();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(value) || value.length > 254) {
    return { success: false, message: 'أدخل بريداً إلكترونياً صحيحاً.' };
  }

  var cache = CacheService.getScriptCache();
  var rateKey = 'ACT_RESEND_' + authHash_(value, 'activation-resend');
  if (cache.get(rateKey)) return generic;
  cache.put(rateKey, '1', 600);

  var lock = tenantLock_('activation-resend');
  lock.waitLock(15000);
  try {
    var sheet = SpreadsheetApp.openById(CENTRAL_DIRECTORY_SPREADSHEET_ID).getSheetByName(CENTRAL_DIRECTORY_SHEET_NAME);
    if (!sheet || sheet.getLastRow() < 2) return generic;
    var data = sheet.getDataRange().getValues();
    var h = data[0].map(function (x) { return String(x).trim(); });
    var col = function (name) { return h.indexOf(name); };
    var required = ['organization_id', 'organization_name', 'owner_name', 'owner_email',
      'customer_spreadsheet_id', 'activation_hash', 'activation_salt', 'activation_expires'];
    if (required.some(function (name) { return col(name) < 0; })) {
      console.error('activation-resend: missing directory columns');
      return generic;
    }

    var rowIndex = -1;
    for (var r = 1; r < data.length; r++) {
      if (String(data[r][col('owner_email')] || '').trim().toLowerCase() === value) { rowIndex = r; break; }
    }
    if (rowIndex < 0) return generic;

    var row = data[rowIndex];
    var tenantId = String(row[col('organization_id')] || '').trim().toUpperCase();
    if (!/^C\d{4,}$/.test(tenantId) || !String(row[col('customer_spreadsheet_id')] || '').trim()) return generic;
    if (!tenantRecordIsActive_(getTenantRecord_(tenantId))) return generic;

    AUTH_TENANT_ID_ = tenantId;
    var isReset = !!authJson_('AUTH_ADMIN'); // الحساب مفعّل مسبقاً: الرابط لإعادة تعيين كلمة المرور
    var validHours = isReset ? 2 : 48;

    var token = authToken_();
    var salt = authToken_();
    var sheetRow = rowIndex + 1;
    sheet.getRange(sheetRow, col('activation_hash') + 1).setValue('h1:' + authHash_(token, salt));
    sheet.getRange(sheetRow, col('activation_salt') + 1).setValue(salt);
    sheet.getRange(sheetRow, col('activation_expires') + 1).setValue(Date.now() + validHours * 60 * 60 * 1000);
    SpreadsheetApp.flush();

    var orgName = String(row[col('organization_name')] || '').trim();
    var ownerName = String(row[col('owner_name')] || '').trim();
    var url = emailAppUrl_() + '?setup=' + encodeURIComponent(token) + '&t=' + encodeURIComponent(tenantId);
    var mail = isReset ? {
      preheader: 'رابط لإعادة تعيين كلمة مرور حسابك على KPI Central، صالح ساعتين.',
      title: 'إعادة تعيين كلمة المرور',
      greeting: 'مرحباً ' + ownerName + '،',
      paragraphs: [
        'استلمنا طلباً لإعادة تعيين كلمة مرور حساب أدمن منشأة «' + orgName + '» على KPI Central.',
        'استخدم الزر أدناه لتعيين كلمة مرور جديدة. تبقى كلمة المرور الحالية صالحة حتى تستخدم هذا الرابط.'
      ],
      buttonText: 'تعيين كلمة مرور جديدة',
      buttonUrl: url,
      details: [['اسم المستخدم', value], ['المنشأة', orgName], ['صلاحية الرابط', 'ساعتان، ويُستخدم مرة واحدة']],
      note: 'إذا لم تطلب ذلك، تجاهل هذه الرسالة؛ لن يتغير شيء في حسابك.'
    } : {
      preheader: 'رابط تفعيل جديد لحساب منشأتك على KPI Central، صالح 48 ساعة.',
      title: 'رابط تفعيل جديد لحسابك',
      greeting: 'مرحباً ' + ownerName + '،',
      paragraphs: [
        'استلمنا طلباً بإرسال رابط تفعيل جديد لحساب منشأة «' + orgName + '» على KPI Central.',
        'استخدم الزر أدناه لتعيين كلمة المرور. أُلغي أي رابط سابق، فاستخدم هذا الرابط فقط.'
      ],
      buttonText: 'تفعيل الحساب وتعيين كلمة المرور',
      buttonUrl: url,
      details: [['اسم المستخدم', value], ['المنشأة', orgName], ['صلاحية الرابط', '48 ساعة، ويُستخدم مرة واحدة']],
      note: 'إذا لم تطلب هذا الرابط، تجاهل هذه الرسالة؛ لن يتغير شيء في حسابك.'
    };
    resendRequest_('/emails', 'post', {
      from: 'KPI Central <system@kpi-central.com>',
      to: [value],
      subject: (isReset ? 'إعادة تعيين كلمة المرور — KPI Central — ' : 'رابط تفعيل جديد — KPI Central — ') + orgName,
      text: kpiEmailText_(mail),
      html: kpiEmailHtml_(mail),
      reply_to: 'system@kpi-central.com'
    });
    return generic;
  } catch (error) {
    console.error('activation-resend failed: ' + (error && error.message ? error.message : error));
    return generic;
  } finally {
    AUTH_TENANT_ID_ = '';
    lock.releaseLock();
  }
}


// ---- BillingServer.js ----
/**
 * صفحة «الاشتراك والفوترة» لأدمن المنشأة.
 * المصدر: ملف المنصة المركزي (Requests وPayments وPlans) وبيانات الأداة لحساب الاستخدام.
 * الدوال العامة تستقبل رمز الجلسة في آخر وسيط (تضيفه الواجهة تلقائياً) وترفض غير الأدمن.
 */
var BILLING_FIELDS_ = ['billing_legal_name', 'billing_vat_number', 'billing_cr_number', 'billing_address', 'billing_email'];
var BILLING_PAY_BASE_ = 'https://kpi-central.com/pay/';

function billingWithAdmin_(token, fn) {
  var root = !AUTH_CONTEXT_;
  try {
    if (root) AUTH_CONTEXT_ = authSession_(token);
    if (!AUTH_CONTEXT_ || AUTH_CONTEXT_.role !== 'admin') {
      throw new Error('ليس لديك صلاحية للوصول إلى هذا الإجراء.');
    }
    return fn(String(AUTH_CONTEXT_.tenantId));
  } finally {
    if (root) AUTH_CONTEXT_ = null;
  }
}

function billingBook_() {
  return SpreadsheetApp.openById(CENTRAL_DIRECTORY_SPREADSHEET_ID);
}

function billingTable_(sheet) {
  if (!sheet || sheet.getLastRow() < 1) return { headers: [], rows: [] };
  var values = sheet.getDataRange().getValues();
  var headers = values[0].map(function (h) { return String(h || '').trim(); });
  var rows = values.slice(1).map(function (row, i) {
    var o = { __row: i + 2 };
    headers.forEach(function (h, c) { if (h) o[h] = row[c]; });
    return o;
  });
  return { headers: headers, rows: rows };
}

/** يعيد رقم العمود (1-based)، ويضيفه في آخر الأعمدة إن لم يوجد. */
function billingEnsureColumn_(sheet, name) {
  var lastCol = sheet.getLastColumn();
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) { return String(h || '').trim(); });
  var idx = headers.indexOf(name);
  if (idx >= 0) return idx + 1;
  var col = lastCol + 1;
  if (sheet.getMaxColumns() < col) sheet.insertColumnsAfter(sheet.getMaxColumns(), col - sheet.getMaxColumns());
  sheet.getRange(1, col).setValue(name);
  return col;
}

function billingIso_(v) {
  if (v instanceof Date) return isNaN(v.getTime()) ? '' : v.toISOString();
  var s = String(v == null ? '' : v).trim();
  if (!s) return '';
  var d = new Date(s);
  return isNaN(d.getTime()) ? s : d.toISOString();
}

function billingText_(v) {
  return String(v == null ? '' : v).trim();
}

function billingSafeCell_(v) {
  var s = String(v == null ? '' : v);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function billingDigits_(v) {
  return String(v == null ? '' : v)
    .replace(/[٠-٩]/g, function (d) { return String(d.charCodeAt(0) - 0x0660); })
    .replace(/[۰-۹]/g, function (d) { return String(d.charCodeAt(0) - 0x06F0); })
    .replace(/\s+/g, '');
}

function billingRequestRow_(table, tenantId) {
  return table.rows.filter(function (r) {
    return billingText_(r.organization_id).toUpperCase() === tenantId;
  })[0] || null;
}

function billingPayUrl_(tenantId, token, plan, interval) {
  return BILLING_PAY_BASE_ + '?t=' + encodeURIComponent(tenantId) + '&k=' + encodeURIComponent(token) +
    '&plan=' + encodeURIComponent(plan || '') + '&interval=' + encodeURIComponent(interval || 'monthly');
}

/* ===== حدود الباقة: حساب واحد مشترك لصفحة الفوترة والمنع ===== */

/** حالة التعيينات الحالية: المجالات الأساسية والمخصصة (الرمز، التفعيل، بريد المدير). */
function planUsageState_() {
  var settings = readSettings_(getSettingsSheet_());
  var builtIn = (settings.domains || []).map(function (d) {
    return { code: String(d.code), enabled: d.enabled === true, email: billingText_(d.responsibleEmail).toLowerCase() };
  });
  var custom = [];
  try {
    customRuntimeRows_(customRuntimeSheet_('CustomDomains', CUSTOM_DOMAIN_HEADERS_)).forEach(function (d) {
      var code = billingText_(d.domainCode);
      if (!/^D\d{3}$/.test(code)) return;
      custom.push({ code: code, enabled: customRuntimeBool_(d.enabled), email: billingText_(d.managerEmail).toLowerCase() });
    });
  } catch (e) {
    console.warn('plan usage custom domains: ' + (e && e.message));
  }
  return { builtIn: builtIn, custom: custom };
}

/** مدخلو البيانات: بريد مديري المجالات المفعّلة بلا تكرار. المجالات الجديدة: كل صفوف CustomDomains. */
function planUsageCount_(state) {
  var emails = {};
  state.builtIn.concat(state.custom).forEach(function (d) {
    if (d.enabled && d.email) emails[d.email] = true;
  });
  return { dataEntryUsers: Object.keys(emails).length, customDomains: state.custom.length };
}

function billingUsage_() {
  return planUsageCount_(planUsageState_());
}

/** حدود باقة المنشأة الحالية من Plans حسب plan_code في Requests. null = مفتوح. */
function planLimits_() {
  var tenantId = authCurrentTenant_();
  var cache = CacheService.getScriptCache();
  var key = 'PLAN_LIMITS_' + tenantId;
  var cached = cache.get(key);
  if (cached) { try { return JSON.parse(cached); } catch (e) {} }
  var book = billingBook_();
  var req = billingRequestRow_(billingTable_(book.getSheetByName(CENTRAL_DIRECTORY_SHEET_NAME)), tenantId);
  var planCode = req ? billingText_(req.plan_code).toLowerCase() : '';
  var plan = billingTable_(book.getSheetByName('Plans')).rows.filter(function (p) {
    return billingText_(p.plan_code).toLowerCase() === planCode;
  })[0] || {};
  var num = function (v) { var t = billingText_(v); if (t === '') return null; var n = Number(t); return isNaN(n) ? null : n; };
  var limits = { planCode: planCode, dataEntry: num(plan.data_entry_limit), customDomains: num(plan.custom_domain_limit) };
  cache.put(key, JSON.stringify(limits), 120);
  return limits;
}

function planLimitMessage_(used, limit) {
  return 'وصلت إلى حد باقتك (' + used + ' من ' + limit + '). رقِّ باقتك من صفحة «الاشتراك والفوترة» لإضافة المزيد.';
}

/**
 * يطبّق التغيير المقترح على نسخة من الحالة، ويمنعه إن رفع عدداً فوق حده.
 * ما تجاوز الحد سابقاً يبقى؛ يُمنع فقط ما يزيد العدد.
 */
function planGuardChange_(mutate) {
  var state = planUsageState_();
  var before = planUsageCount_(state);
  var next = JSON.parse(JSON.stringify(state));
  mutate(next);
  var after = planUsageCount_(next);
  var limits = planLimits_();
  if (limits.dataEntry !== null && after.dataEntryUsers > limits.dataEntry && after.dataEntryUsers > before.dataEntryUsers) {
    throw new Error(planLimitMessage_(before.dataEntryUsers, limits.dataEntry));
  }
  if (limits.customDomains !== null && after.customDomains > limits.customDomains && after.customDomains > before.customDomains) {
    throw new Error(planLimitMessage_(before.customDomains, limits.customDomains));
  }
}

/** يحدّث مجالاً في نسخة الحالة (أساسي أو مخصص). */
function planSetDomain_(state, code, enabled, email) {
  var list = /^D\d{3}$/.test(code) ? state.custom : state.builtIn;
  var d = list.filter(function (x) { return x.code === code; })[0];
  if (!d) { d = { code: code }; list.push(d); }
  d.enabled = !!enabled;
  d.email = billingText_(email).toLowerCase();
}

/** للواجهة: الاستخدام والحدود الحالية (الأدمن فقط). */
function getPlanUsage(token) {
  return billingWithAdmin_(token, function () {
    var limits = planLimits_();
    return { usage: billingUsage_(), limits: { dataEntry: limits.dataEntry, customDomains: limits.customDomains }, planCode: limits.planCode };
  });
}

function getBillingInfo(token) {
  return billingWithAdmin_(token, function (tenantId) {
    var book = billingBook_();
    var reqSheet = book.getSheetByName(CENTRAL_DIRECTORY_SHEET_NAME);
    var req = billingRequestRow_(billingTable_(reqSheet), tenantId);
    if (!req) throw new Error('لم يُعثر على سجل اشتراك المنشأة.');

    // رمز صفحة الدفع
    var payToken = billingText_(req.pay_token);
    if (!payToken) {
      var lock = LockService.getScriptLock();
      lock.waitLock(15000);
      try {
        var col = billingEnsureColumn_(reqSheet, 'pay_token');
        var cell = reqSheet.getRange(req.__row, col);
        payToken = billingText_(cell.getValue());
        if (!payToken) {
          payToken = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 40);
          cell.setNumberFormat('@').setValue(payToken);
          SpreadsheetApp.flush();
        }
      } finally {
        lock.releaseLock();
      }
    }

    // الباقة
    var planCode = billingText_(req.plan_code).toLowerCase();
    var plans = billingTable_(book.getSheetByName('Plans')).rows;
    var plan = plans.filter(function (p) { return billingText_(p.plan_code).toLowerCase() === planCode; })[0] || {};
    var limit = function (v) { var s = billingText_(v); return s === '' ? null : Number(s); };

    // المدفوعات
    var payments = billingTable_(book.getSheetByName('Payments')).rows
      .filter(function (p) { return billingText_(p.organization_id).toUpperCase() === tenantId; })
      .map(function (p) {
        return {
          paymentId: billingText_(p.payment_id),
          paidAt: billingIso_(p.paid_at),
          recordedAt: billingIso_(p.recorded_at),
          amount: billingText_(p.amount),
          interval: billingText_(p.billing_interval),
          periodFrom: billingIso_(p.period_from),
          periodTo: billingIso_(p.period_to),
          method: billingText_(p.method),
          reference: billingText_(p.reference),
          status: billingText_(p.status).toLowerCase(),
          notes: billingText_(p.notes),
          planCode: billingText_(p.plan_code),
          invoiceNumber: billingText_(p.invoice_number),
          invoiceUrl: billingText_(p.invoice_url),
          creditNoteUrl: billingText_(p.credit_note_url)
        };
      });
    var sortKey = function (p) { return new Date(p.paidAt || p.recordedAt || 0).getTime() || 0; };
    payments.sort(function (a, b) { return sortKey(b) - sortKey(a); });

    var approved = payments.filter(function (p) { return p.status === 'approved' && p.periodFrom; })
      .sort(function (a, b) { return new Date(a.periodFrom) - new Date(b.periodFrom); });
    var lastRejected = payments.filter(function (p) { return p.status === 'rejected'; })[0];

    var billing = {};
    BILLING_FIELDS_.forEach(function (f) { billing[f] = billingText_(req[f]); });
    if (!billing.billing_email) billing.billing_email_default = billingText_(req.owner_email);

    return {
      tenantId: tenantId,
      organizationName: billingText_(req.organization_name),
      planCode: planCode,
      planName: billingText_(plan.name) || planCode,
      billingInterval: billingText_(req.billing_interval).toLowerCase() || 'monthly',
      subscriptionStatus: billingText_(req.subscription_status).toLowerCase(),
      paymentStatus: billingText_(req.payment_status).toLowerCase(),
      rejectedReason: lastRejected ? lastRejected.notes : '',
      accessUntil: billingIso_(req.access_until),
      startedAt: approved.length ? approved[0].periodFrom : billingIso_(req.requested_at),
      limits: { dataEntry: limit(plan.data_entry_limit), customDomains: limit(plan.custom_domain_limit) }, // المصدر نفسه في planLimits_
      usage: billingUsage_(),
      payments: payments,
      billing: billing,
      billingComplete: BILLING_FIELDS_.every(function (f) { return !!billing[f]; }),
      payUrls: {
        renew: billingPayUrl_(tenantId, payToken, planCode, billingText_(req.billing_interval).toLowerCase() || 'monthly'),
        upgrade: billingPayUrl_(tenantId, payToken, 'professional', billingText_(req.billing_interval).toLowerCase() || 'monthly'),
        annual: billingPayUrl_(tenantId, payToken, planCode, 'annual')
      }
    };
  });
}

function saveBillingDetails(payload, token) {
  return billingWithAdmin_(token, function (tenantId) {
    var p = payload || {};
    var v = {
      billing_legal_name: billingText_(p.billing_legal_name),
      billing_vat_number: billingDigits_(p.billing_vat_number),
      billing_cr_number: billingDigits_(p.billing_cr_number),
      billing_address: billingText_(p.billing_address),
      billing_email: billingText_(p.billing_email).toLowerCase()
    };
    if (v.billing_legal_name.length < 2 || v.billing_legal_name.length > 180) throw new Error('الاسم القانوني مطلوب (من 2 إلى 180 حرفاً).');
    if (!/^3\d{13}3$/.test(v.billing_vat_number)) throw new Error('الرقم الضريبي 15 رقماً، يبدأ بـ 3 وينتهي بـ 3.');
    if (!/^\d{10}$/.test(v.billing_cr_number)) throw new Error('السجل التجاري 10 أرقام.');
    if (!v.billing_address || v.billing_address.length > 300) throw new Error('العنوان الوطني مطلوب (حتى 300 حرف).');
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v.billing_email) || v.billing_email.length > 254) throw new Error('أدخل بريد فواتير صحيحاً.');

    var sheet = billingBook_().getSheetByName(CENTRAL_DIRECTORY_SHEET_NAME);
    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var cols = {};
      BILLING_FIELDS_.forEach(function (f) { cols[f] = billingEnsureColumn_(sheet, f); });
      var req = billingRequestRow_(billingTable_(sheet), tenantId);
      if (!req) throw new Error('لم يُعثر على سجل اشتراك المنشأة.');
      BILLING_FIELDS_.forEach(function (f) {
        sheet.getRange(req.__row, cols[f]).setNumberFormat('@').setValue(billingSafeCell_(v[f]));
      });
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
    return { success: true, message: 'تم حفظ بيانات الفوترة.', billing: v };
  });
}


// ---- CustomDomainManagement.js ----
/** Subscription-aware management for custom domains. */
const CUSTOM_DOMAIN_PLATFORM_BASE_ = 'https://kpi-central-subscriptions.vercel.app';
const CUSTOM_DOMAIN_TOKEN_PROPERTY_ = 'KPI_CENTRAL_INTEGRATION_TOKEN';
const CUSTOM_DOMAIN_HEADERS_ = ['domainCode','name','description','enabled','accessState','displayOrder','managerName','managerEmail','managerPhone','createdAt','updatedAt'];

function customDomainPlatformRequest_(method, path, body) {
  var token = PropertiesService.getScriptProperties().getProperty(CUSTOM_DOMAIN_TOKEN_PROPERTY_);
    if (!token) throw new Error('رمز ربط المنصة غير مُعدّ.');
      var options = {method:method,headers:{Authorization:'Bearer '+token,Accept:'application/json'},muteHttpExceptions:true};
        if (body) { options.contentType='application/json'; options.payload=JSON.stringify(body); }
          var response=UrlFetchApp.fetch(CUSTOM_DOMAIN_PLATFORM_BASE_+path,options), status=response.getResponseCode();
            if (status<200 || status>=300) throw new Error('تعذر التحقق من الاشتراك أو اعتماد العملية.');
              var data=JSON.parse(response.getContentText()||'{}');
                if (!data || typeof data!=='object') throw new Error('استجابة المنصة غير صالحة.');
                  return data;
                  }
                 function customDomainPermissions_() {
  return {
    has_access: true,
    entitlements: {
      custom_domain_limit: null,
      data_entry_assignment_limit: null
    },
    effective_plan_code: '',
    access_until: '',
    subscription_status: 'active'
  };
}
                        function customDomainRows_() {
                          var s=customDomainBook_().getSheetByName('CustomDomains');
                            if (!s) throw new Error('ورقة تخزين المجالات غير موجودة.');
                              var a=s.getDataRange().getValues(); if (!a.length) return [];
                                var h=a[0].map(String);
                                  return a.slice(1).filter(function(r){return r.some(function(v){return v!==''&&v!==null;});}).map(function(r){var o={};h.forEach(function(k,i){o[k]=r[i];});o.enabled=o.enabled===true||String(o.enabled).toLowerCase()==='true';o.displayOrder=Number(o.displayOrder)||0;return o;});
                                  }
                                  function customDomainActiveCount_(rows) { return rows.filter(function(d){return d.enabled&&d.accessState==='active';}).length; }
                                  function getCustomDomainManagementState() {
                                    var domains=customDomainRows_();
  domains=JSON.parse(JSON.stringify(domains)); // التواريخ تمنع إرسال النتيجة إلى الواجهة
                                      try { var p=customDomainPermissions_(), limit=p.entitlements&&p.entitlements.custom_domain_limit; return {connected:true,domains:domains,activeCount:customDomainActiveCount_(domains),customDomainLimit:limit==null?null:Number(limit),effectivePlanCode:p.effective_plan_code||'',accessUntil:p.access_until||'',subscriptionStatus:p.subscription_status||''}; }
                                        catch(e) { return {connected:false,domains:domains,activeCount:customDomainActiveCount_(domains),message:String(e&&e.message||'تعذر الاتصال بمنصة الاشتراكات.')}; }
                                        }
                                        function authorizeCustomDomainChange_(operation,count) {
  return {
    allowed: true,
    operation: operation,
    projectedUsage: count
  };
}
                                              function createManagedCustomDomain(payload) {
                                                payload=payload||{}; var name=String(payload.name||'').trim();
                                                  if (!name||name.length>80) throw new Error('أدخل اسم المجال بحد أقصى 80 حرفاً.');
                                                    var lock=tenantLock_('config'); lock.waitLock(20000);
                                                      try {
                                                          var rows=customDomainRows_();
                                                              if (rows.some(function(d){return String(d.name).trim().toLowerCase()===name.toLowerCase();})) throw new Error('يوجد مجال بهذا الاسم بالفعل.');
                                                                  authorizeCustomDomainChange_('create_custom_domain',customDomainActiveCount_(rows)); planGuardChange_(function(st){st.custom.push({code:'__new__',enabled:false,email:''});});
                                                                      var used={}; rows.forEach(function(d){used[String(d.domainCode)]=true;}); var n=13,code;
                                                                          do {code='D'+('00'+n).slice(-3);n++;} while(used[code]&&n<1000);
                                                                              if (used[code]) throw new Error('تعذر إنشاء رمز فريد للمجال.');
                                                                                  var now=new Date(), rec={domainCode:code,name:name,description:String(payload.description||'').trim(),enabled:false,accessState:'read_only',displayOrder:rows.length+1,managerName:'',managerEmail:'',managerPhone:'',createdAt:now,updatedAt:now};
                                                                                      customDomainBook_().getSheetByName('CustomDomains').appendRow(CUSTOM_DOMAIN_HEADERS_.map(function(h){return rec[h]==null?'':rec[h];}));
                                                                                          return {success:true,domain:rec};
                                                                                            } finally {lock.releaseLock();}
                                                                                            }
                                                                                            function setManagedCustomDomainState(domainCode,nextState) {
                                                                                              domainCode=String(domainCode||'').trim(); nextState=String(nextState||'').trim();
                                                                                                if (!/^D\d{3}$/.test(domainCode)||['active','read_only'].indexOf(nextState)<0) throw new Error('طلب تغيير حالة المجال غير صالح.');
                                                                                                  var lock=tenantLock_('config'); lock.waitLock(20000);
                                                                                                    try {
                                                                                                        var s=customDomainBook_().getSheetByName('CustomDomains'); if(!s) throw new Error('ورقة تخزين المجالات غير موجودة.');
                                                                                                            var a=s.getDataRange().getValues(); if(a.length<2) throw new Error('المجال غير موجود.'); var h=a[0].map(String), c=h.indexOf('domainCode'),st=h.indexOf('accessState'),en=h.indexOf('enabled'),up=h.indexOf('updatedAt');
                                                                                                                if([c,st,en,up].some(function(i){return i<0;})) throw new Error('بنية ورقة المجالات غير مكتملة.');
                                                                                                                    var row=-1; for(var i=1;i<a.length;i++) if(String(a[i][c])===domainCode){row=i+1;break;} if(row<0) throw new Error('المجال غير موجود.');
                                                                                                                        var rows=customDomainRows_(),target=rows.filter(function(d){return String(d.domainCode)===domainCode;})[0],count=customDomainActiveCount_(rows);
                                                                                                                            planGuardChange_(function(stt){planSetDomain_(stt,domainCode,nextState==='active',String(target&&target.managerEmail||''));});
if(nextState==='active'&&!(target.enabled&&target.accessState==='active')) authorizeCustomDomainChange_('activate_custom_domain',count+1); else customDomainPermissions_();
                                                                                                                                s.getRange(row,st+1).setValue(nextState); s.getRange(row,en+1).setValue(nextState==='active'); s.getRange(row,up+1).setValue(new Date());
                                                                                                                                    return {success:true,domainCode:domainCode,accessState:nextState};
                                                                                                                                      } finally {lock.releaseLock();}
                                                                                                                                      }
                                                                                                                                       

/** Custom-domain manager assignments are counted per domain, even when emails repeat. */
function customDomainDataEntryAssignmentCount_() {
  var settings = getCompanySettings();
  var builtIn = (settings.domains || []).filter(function(d){ return String(d.responsibleEmail || '').trim() !== ''; }).length;
  var custom = customDomainRows_().filter(function(d){ return String(d.managerEmail || '').trim() !== ''; }).length;
  return builtIn + custom;
}
function getCustomDomainAssignmentState() {
  var rows = customDomainRows_();
  rows = JSON.parse(JSON.stringify(rows)); // التواريخ تمنع إرسال النتيجة إلى الواجهة
  try {
    var p = customDomainPermissions_();
    var limit = p.entitlements && p.entitlements.data_entry_assignment_limit;
    return {connected:true, domains:rows, assignmentCount:customDomainDataEntryAssignmentCount_(), assignmentLimit:limit == null ? null : Number(limit)};
  } catch (e) {
    return {connected:false, domains:rows, assignmentCount:customDomainDataEntryAssignmentCount_(), message:String(e && e.message || 'تعذر الاتصال بمنصة الاشتراكات.')};
  }
}
function saveCustomDomainManagerAssignment(payload) {
  payload = payload || {};
  var code = String(payload.domainCode || '').trim();
  var name = String(payload.managerName || '').trim();
  var email = String(payload.managerEmail || '').trim().toLowerCase();
  var phone = String(payload.managerPhone || '').trim();
  if (!/^D\d{3}$/.test(code)) throw new Error('رمز المجال المخصص غير صالح.');
  if (email && (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || !name)) throw new Error('أدخل اسم المدير وبريده الإلكتروني الصحيح.');
  if (!email && (name || phone)) throw new Error('أفرغ الاسم والهاتف مع البريد لإلغاء التعيين.');
  var lock = tenantLock_('config'); lock.waitLock(20000);
  try {
    var sheet = customDomainBook_().getSheetByName('CustomDomains');
    if (!sheet) throw new Error('ورقة تخزين المجالات غير موجودة.');
    var values = sheet.getDataRange().getValues(); if (values.length < 2) throw new Error('المجال غير موجود.');
    var headers = values[0].map(String), codeCol = headers.indexOf('domainCode'), nameCol = headers.indexOf('managerName'), emailCol = headers.indexOf('managerEmail'), phoneCol = headers.indexOf('managerPhone'), updatedCol = headers.indexOf('updatedAt');
    if ([codeCol,nameCol,emailCol,phoneCol,updatedCol].some(function(i){return i < 0;})) throw new Error('بنية ورقة المجالات غير مكتملة.');
    var row = -1, currentEmail = '';
    for (var i=1;i<values.length;i++) if (String(values[i][codeCol]) === code) { row=i+1; currentEmail=String(values[i][emailCol]||'').trim(); break; }
    if (row < 0) throw new Error('المجال غير موجود.');
    var enabledIdx = headers.indexOf('enabled');
    var rowEnabled = enabledIdx >= 0 && customRuntimeBool_(values[row - 1][enabledIdx]);
    planGuardChange_(function (st) { planSetDomain_(st, code, rowEnabled, email); });
    if (email) {
      var projected = customDomainDataEntryAssignmentCount_() + (currentEmail ? 0 : 1);
      authorizeCustomDomainChange_('assign_data_entry', projected);
    } else {
      customDomainPermissions_();
    }
    sheet.getRange(row,nameCol+1).setValue(name);
    sheet.getRange(row,emailCol+1).setValue(email);
    sheet.getRange(row,phoneCol+1).setValue(phone);
    sheet.getRange(row,updatedCol+1).setValue(new Date());
    SpreadsheetApp.flush();
    return {success:true,domainCode:code,assignmentCount:customDomainDataEntryAssignmentCount_()};
  } finally { lock.releaseLock(); }
}

function getCustomDomainManagersLocal() {
  var rows = customDomainRows_().map(function(row){return {domainCode:String(row.domainCode||''),name:String(row.name||row.domainCode||''),enabled:row.enabled===true||String(row.enabled).toLowerCase()==='true',accessState:String(row.accessState||''),displayOrder:Number(row.displayOrder)||0,managerName:String(row.managerName||''),managerEmail:String(row.managerEmail||''),managerPhone:String(row.managerPhone||'')};});

  return {
    connected: true,
    domains: rows,
    assignmentCount: rows.filter(function (row) {
      return String(row.managerEmail || '').trim() !== '';
    }).length,
    assignmentLimit: null,
    message: ''
  };
}

function saveCustomDomainManagerLocal(payload) {
  payload = payload || {};

  var code = String(payload.domainCode || '').trim();
  var name = String(payload.managerName || '').trim();
  var email = String(payload.managerEmail || '').trim().toLowerCase();
  var phone = String(payload.managerPhone || '').trim();
  var enabled =
    payload.enabled === true ||
    String(payload.enabled).toLowerCase() === 'true' ||
    String(payload.enabled) === '1';

  if (!/^D\d{3}$/.test(code)) {
    throw new Error('رمز المجال المخصص غير صالح.');
  }

  if (
    email &&
    (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || !name)
  ) {
    throw new Error('أدخل اسم المدير وبريده الإلكتروني الصحيح.');
  }

  if (!email && (name || phone)) {
    throw new Error('أفرغ الاسم والهاتف مع البريد لإلغاء التعيين.');
  }

  var lock = tenantLock_('config');
  lock.waitLock(20000);

  try {
    planGuardChange_(function (st) { planSetDomain_(st, code, enabled, email); });
    var sheet = customRuntimeSheet_(
      'CustomDomains',
      CUSTOM_DOMAIN_HEADERS_
    );

    var values = sheet.getDataRange().getValues();

    if (values.length < 2) {
      throw new Error('المجال غير موجود.');
    }

    var headers = values[0].map(String);

    var codeCol = headers.indexOf('domainCode');
    var enabledCol = headers.indexOf('enabled');
    var stateCol = headers.indexOf('accessState');
    var nameCol = headers.indexOf('managerName');
    var emailCol = headers.indexOf('managerEmail');
    var phoneCol = headers.indexOf('managerPhone');
    var updatedCol = headers.indexOf('updatedAt');

    if (
      [
        codeCol,
        enabledCol,
        stateCol,
        nameCol,
        emailCol,
        phoneCol,
        updatedCol
      ].some(function (index) {
        return index < 0;
      })
    ) {
      throw new Error('بنية ورقة المجالات غير مكتملة.');
    }

    var rowNumber = -1;
    var previousEmail = '';

    for (var i = 1; i < values.length; i++) {
      if (String(values[i][codeCol]) === code) {
        rowNumber = i + 1;
        previousEmail = String(values[i][emailCol] || '')
          .trim()
          .toLowerCase();
        break;
      }
    }

    if (rowNumber < 0) {
      throw new Error('المجال غير موجود.');
    }

    sheet.getRange(rowNumber, enabledCol + 1).setValue(enabled);
    sheet
      .getRange(rowNumber, stateCol + 1)
      .setValue(enabled ? 'active' : 'read_only');

    sheet.getRange(rowNumber, nameCol + 1).setValue(name);
    sheet.getRange(rowNumber, emailCol + 1).setValue(email);
    sheet.getRange(rowNumber, phoneCol + 1).setValue(phone);
    sheet.getRange(rowNumber, updatedCol + 1).setValue(new Date());

    if (previousEmail !== email) {
      var properties = authProps_();

      properties.deleteProperty('AUTH_MANAGER_CUSTOM_' + code);
      properties.deleteProperty('AUTH_SETUP_CUSTOM_' + code);
    }

    SpreadsheetApp.flush();

    return {
      success: true,
      domainCode: code,
      enabled: enabled,
      accessState: enabled ? 'active' : 'read_only'
    };
  } finally {
    lock.releaseLock();
  }
}

function sendCustomDomainManagerSetupLinkLocal(domainCode) {
  var code = String(domainCode || '').trim();

  if (!/^D\d{3}$/.test(code)) {
    throw new Error('رمز المجال المخصص غير صالح.');
  }

  var domainInfo = customManagerDomain_(code);
  var setup = createCustomDomainManagerSetupLink('', code);

  var domainName = String(
    domainInfo.domain.name || code
  ).trim();

  var managerName = String(
    domainInfo.domain.managerName || ''
  ).trim();

  var companyName = '';
  try { companyName = String(globalThis.getCompanySettings.__original().company.companyName || ''); } catch (e) {}
  var mail = kpiManagerInviteMail_(managerName, domainName, companyName, domainInfo.email, setup.url);
  var sent = resendRequest_('/emails', 'post', {
    from: 'KPI Central <system@kpi-central.com>',
    to: [domainInfo.email],
    subject: 'دعوة للانضمام إلى KPI Central — مدير مجال ' + domainName,
    text: kpiEmailText_(mail),
    html: kpiEmailHtml_(mail),
    reply_to: 'system@kpi-central.com'
  });

  if (!sent || !sent.id) {
    throw new Error('لم يتم تأكيد قبول رسالة التفعيل.');
  }

  return {
    success: true,
    message: 'تم إرسال رابط تعيين كلمة المرور إلى بريد مدير المجال.'
  };
}

/** Runtime for custom-domain indicator entry and dashboard (groups 4 and 5). */
const CUSTOM_INDICATOR_HEADERS_ = ['indicatorId','domainCode','name','metricType','unit','inputSchemaJson','calculationJson','targetValue','direction','visualization','displayOrder','enabled','createdAt','updatedAt'];
const CUSTOM_DATA_HEADERS_ = ['recordId','domainCode','indicatorId','period','inputValuesJson','calculatedValue','completionStatus','notes','updatedBy','updatedAt'];
function customRuntimeSheet_(name, headers) {
  var ss = customDomainBook_(); var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) sh.getRange(1,1,1,headers.length).setValues([headers]);
  return sh;
}
function customRuntimeRows_(sh) {
  var values = sh.getDataRange().getValues(); if (values.length < 2) return [];
  var headers = values[0].map(String);
  return values.slice(1).filter(function(r){return r.some(function(v){return v!=='' && v!==null;});}).map(function(r){var o={};headers.forEach(function(h,i){o[h]=r[i];});return o;});
}
function customRuntimeBool_(v) { return v === true || String(v).toLowerCase() === 'true' || String(v) === '1'; }
function customRuntimePeriod_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(
      value,
      Session.getScriptTimeZone(),
      'yyyy-MM'
    );
  }

  var text = String(
    value === null || value === undefined
      ? ''
      : value
  ).trim();

  text = text.replace(/^'/, '');

  var match = text.match(/^(\d{4})[-\/](\d{1,2})/);

  if (match) {
    return match[1] + '-' + ('0' + match[2]).slice(-2);
  }

  return text;
}
function customRuntimeIndicatorDefinitions_(domainCode) {
  var code = String(domainCode || '').trim();
  var source = [];

  var sheet = SpreadsheetApp
    .openById(APP_CONFIG.SPREADSHEET_ID)
    .getSheetByName('Indicators');

  if (sheet && sheet.getLastRow() > 1) {
    var values = sheet.getDataRange().getValues();
    var headers = values.shift().map(function (value) {
      return String(value).trim();
    });

    source = values
      .filter(function (row) {
        return row.some(function (value) {
          return value !== '' && value !== null;
        });
      })
      .map(function (row) {
        var item = {};
        headers.forEach(function (header, index) {
          item[header] = row[index];
        });
        return item;
      })
      .filter(function (item) {
        return String(item.domainCode || '') === code;
      });
  }

  /*
   * الاحتفاظ بقراءة التخزين القديم إذا لم توجد مؤشرات
   * في المصدر الموحد.
   */
  if (!source.length) {
    source = customRuntimeRows_(
      customRuntimeSheet_(
        'CustomIndicators',
        CUSTOM_INDICATOR_HEADERS_
      )
    ).filter(function (item) {
      return String(item.domainCode || '') === code;
    });
  }

  return source
    .map(function (item, index) {
      var schema = customRuntimeJson_(
        item.inputSchemaJson,
        null
      );

      var fields = schema &&
        Array.isArray(schema.fields)
        ? schema.fields
        : customRuntimeJson_(
            item.customFields,
            []
          );

      if (!Array.isArray(fields) || !fields.length) {
        fields = [{
          key: 'value',
          label: 'القيمة',
          type: 'number',
          required: true
        }];
      }

      fields = fields.map(function (field, fieldIndex) {
        field = field || {};

        return {
          key: String(
            field.key ||
            field.code ||
            field.property ||
            ('field' + (fieldIndex + 1))
          ),
          label: String(
            field.label ||
            field.name ||
            field.key ||
            ('الحقل ' + (fieldIndex + 1))
          ),
          type: String(field.type || 'number').toLowerCase(),
          required: field.required !== false,
          options: field.options || field.values || [],
          min: field.min,
          max: field.max
        };
      });

      var indicatorType = String(item.type || '');
      var isStatistic = indicatorType.indexOf('إحصائية') === 0;

      var enabled = item.enabled;
      if (enabled === '' || enabled === null || enabled === undefined) {
        enabled = true;
      } else {
        enabled = customRuntimeBool_(enabled);
      }

      var indicatorId = String(
        item.indicatorId ||
        item.indicatorCode ||
        ''
      ).trim();

      return {
        indicatorId: indicatorId,
        domainCode: code,
        name: String(item.name || ''),
        metricType: String(
          item.metricType ||
          (isStatistic ? 'text' : 'number')
        ),
        unit: String(item.unit || ''),
        inputSchemaJson: {
          fields: fields
        },
        targetValue: Object.prototype.hasOwnProperty.call(
          item,
          'targetValue'
        )
          ? item.targetValue
          : item.target,
        direction: String(
          item.direction ||
          (
            item.performanceDirection === 'lower'
              ? 'lower_is_better'
              : isStatistic
                ? 'none'
                : 'higher_is_better'
          )
        ),
        visualization: String(
          item.visualization ||
          item.displayShape ||
          'number'
        ),
        displayOrder: Number(
          item.displayOrder ||
          item.order ||
          (index + 1)
        ),
        enabled: enabled
      };
    })
    .filter(function (item) {
      return item.indicatorId && item.enabled;
    });
}
function customRuntimeDomain_(code) {
  if (!/^D\d{3}$/.test(String(code||''))) throw new Error('رمز المجال غير صالح.');
  var rows=customRuntimeRows_(customRuntimeSheet_('CustomDomains',CUSTOM_DOMAIN_HEADERS_));
  var d=rows.filter(function(x){return String(x.domainCode)===String(code);})[0];
  if(!d || !customRuntimeBool_(d.enabled)) throw new Error('المجال غير موجود أو غير مفعل.');
  return d;
}
function customRuntimePlatformAccess_() {
  return {
    has_access: true,
    subscription_status: 'active'
  };
}

function customRuntimeJson_(value, fallback) {
  if (value === null || value === undefined || value === '') return fallback;
  if (typeof value === 'object') return value;
  try { return JSON.parse(String(value)); } catch (e) { return fallback; }
}
function customRuntimeInputFields_(indicator) {
  var schema = customRuntimeJson_(indicator && indicator.inputSchemaJson, null);
  var fields = [];
  if (Array.isArray(schema)) fields = schema;
  else if (schema && Array.isArray(schema.fields)) fields = schema.fields;
  else if (schema && (schema.key || schema.property)) fields = [schema];
  else fields = [{ key: 'value', label: 'القيمة', type: String(indicator && indicator.metricType || 'number') }];
  return fields.map(function (field, index) {
    var normalized = Object.assign({}, field || {});
    normalized.key = String(normalized.key || normalized.property || ('field' + (index + 1)));
    normalized.label = String(normalized.label || normalized.name || normalized.key);
    return normalized;
  });
}
function customRuntimeRevision_(record) {
  if (!record) return '';
  // الشهر يُوحَّد إلى YYYY-MM لأن Google Sheets يحوّل «2026-11» إلى تاريخ عند التخزين.
  var raw = [record.recordId, record.domainCode, record.indicatorId, customRuntimePeriod_(record.period), record.inputValuesJson, record.calculatedValue, record.completionStatus, record.notes].map(function (v) { return String(v == null ? '' : v); }).join('\u001f');
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw);
  return bytes.map(function (b) { var n = b < 0 ? b + 256 : b; return ('0' + n.toString(16)).slice(-2); }).join('');
}
function customRuntimeValidateField_(field, value, path) {
  field = field || {};
  var label = String(field.label || field.name || field.key || path || 'الحقل');
  var type = String(field.type || field.dataType || 'text').toLowerCase();
  var empty = value === null || value === undefined || value === '';
  if (empty) { if (field.required === true) throw new Error('الحقل «' + label + '» مطلوب.'); return; }
  if (type === 'list' || type === 'array' || type === 'table') {
    if (!Array.isArray(value)) throw new Error('الحقل «' + label + '» يجب أن يكون قائمة.');
    if (field.maxRows != null && value.length > Number(field.maxRows)) throw new Error('تجاوزت قائمة «' + label + '» العدد المسموح.');
    var children = field.fields || field.itemFields || [];
    value.forEach(function (row, index) {
      if (children.length) {
        if (!row || typeof row !== 'object' || Array.isArray(row)) throw new Error('صف القائمة «' + label + '» غير صالح.');
        children.forEach(function (child) { customRuntimeValidateField_(child, row[child.key], label + ' / ' + (index + 1)); });
      } else if (typeof row === 'string' && row.length > 2000) throw new Error('إحدى قيم «' + label + '» أطول من المسموح.');
    });
    return;
  }
  if (type === 'number' || type === 'numeric' || type === 'decimal' || type === 'integer' || type === 'percentage' || type === 'percent' || type === 'currency') {
    var number = Number(value);
    if (!isFinite(number)) throw new Error('أدخل رقماً صحيحاً في «' + label + '».');
    if (type === 'integer' && Math.floor(number) !== number) throw new Error('الحقل «' + label + '» يجب أن يكون رقماً صحيحاً.');
    if (field.min != null && number < Number(field.min)) throw new Error('قيمة «' + label + '» أقل من الحد المسموح.');
    if (field.max != null && number > Number(field.max)) throw new Error('قيمة «' + label + '» أكبر من الحد المسموح.');
    return;
  }
  if (type === 'date' && !/^\d{4}-\d{2}-\d{2}$/.test(String(value))) throw new Error('التاريخ في «' + label + '» غير صالح.');
  if (type === 'month' && !/^\d{4}-(0[1-9]|1[0-2])$/.test(String(value))) throw new Error('الشهر في «' + label + '» غير صالح.');
  if (type === 'select' || type === 'dropdown' || type === 'choice') {
    var options = field.options || field.values || [];
    if (Array.isArray(options) && options.length && options.map(function (option) { return Array.isArray(option) ? String(option[0]) : String(option); }).indexOf(String(value)) < 0) throw new Error('القيمة المختارة في «' + label + '» غير صالحة.');
  }
  if (type === 'boolean' && value !== true && value !== false && String(value) !== 'true' && String(value) !== 'false') throw new Error('قيمة «' + label + '» غير صالحة.');
  if (typeof value === 'string' && value.length > 2000) throw new Error('قيمة «' + label + '» أطول من المسموح.');
}
function customRuntimeValidateInputs_(indicator, inputs) {
  if (!inputs || typeof inputs !== 'object' || Array.isArray(inputs)) throw new Error('قيم الإدخال غير صالحة.');
  customRuntimeInputFields_(indicator).forEach(function (field) { customRuntimeValidateField_(field, inputs[field.key], field.key); });
  return inputs;
}
function getCustomDomainRuntime(sessionToken, domainCode, period) {
  var ctx=customRuntimeSession_(sessionToken,domainCode,false);
  var p=String(period||Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyy-MM'));
  if(!/^\d{4}-(0[1-9]|1[0-2])$/.test(p)) throw new Error('الفترة يجب أن تكون بصيغة YYYY-MM.');
  var indicators = customRuntimeIndicatorDefinitions_(domainCode);

indicators.sort(function (a, b) {
  return Number(a.displayOrder || 0) -
    Number(b.displayOrder || 0);
});
  var all=customRuntimeRows_(customRuntimeSheet_('CustomIndicatorData',CUSTOM_DATA_HEADERS_));
  var records = all.filter(function (r) {
  return String(r.domainCode) === String(domainCode) &&
    customRuntimePeriod_(r.period) === p;
});
  var byId={}; records.forEach(function(r){byId[String(r.indicatorId)]=r;});
  return {domain:{domainCode:ctx.domain.domainCode,name:ctx.domain.name,accessState:ctx.domain.accessState||'active'},period:p,indicators:indicators.map(function(i){var r=byId[String(i.indicatorId)];var vals=customRuntimeJson_(r&&r.inputValuesJson,{});return {indicatorId:String(i.indicatorId),name:String(i.name||''),metricType:String(i.metricType||'number'),unit:String(i.unit||''),targetValue:i.targetValue,direction:String(i.direction||''),visualization:String(i.visualization||'number'),inputSchema:customRuntimeJson_(i.inputSchemaJson,{}),inputValues:vals,calculatedValue:r?r.calculatedValue:'',completionStatus:r?String(r.completionStatus||'pending'):'pending',notes:r?String(r.notes||''):'',revision:r?customRuntimeRevision_(r):'',updatedAt:r?String(r.updatedAt||''):''};})};
}
function saveCustomDomainIndicatorValue(sessionToken, payload) {
  payload=payload||{}; var code=String(payload.domainCode||''); var ctx=customRuntimeSession_(sessionToken,code,true);
  var period=String(payload.period||''); if(!/^\d{4}-(0[1-9]|1[0-2])$/.test(period)) throw new Error('الفترة يجب أن تكون بصيغة YYYY-MM.');
  var id = String(payload.indicatorId || '');
var indicators = customRuntimeIndicatorDefinitions_(code);
  var indicator=indicators.filter(function(i){return String(i.indicatorId)===id&&String(i.domainCode)===code&&customRuntimeBool_(i.enabled);})[0];
  if(!indicator) throw new Error('المؤشر غير موجود أو غير مفعل لهذا المجال.');
  var inputs=customRuntimeValidateInputs_(indicator,payload.inputValues||{});
  if(!Object.prototype.hasOwnProperty.call(payload,'expectedRevision')) throw new Error('أعد تحميل بطاقة المؤشر قبل الحفظ.');
  var expectedRevision=String(payload.expectedRevision||'');
  var calculated=payload.calculatedValue;
  if(calculated===undefined||calculated===null||calculated==='') calculated=(inputs.value!==undefined&&inputs.value!==''?inputs.value:'');
  var metricType=String(indicator.metricType||'number').toLowerCase();
  var numericMetric=/number|numeric|decimal|integer|percentage|percent|currency/.test(metricType);
  if(numericMetric && calculated!=='' && (isNaN(Number(calculated))||!isFinite(Number(calculated)))) throw new Error('القيمة المحسوبة يجب أن تكون رقماً.');
  var storedCalculated=calculated===''?'':(numericMetric?Number(calculated):String(calculated).slice(0,2000));
  var sh=customRuntimeSheet_('CustomIndicatorData',CUSTOM_DATA_HEADERS_); var lock=tenantLock_('custom-data'); lock.waitLock(15000);
  try {
    var rows=customRuntimeRows_(sh); var ix = rows.findIndex(function (r) {
  return String(r.domainCode) === code &&
    String(r.indicatorId) === id &&
    customRuntimePeriod_(r.period) === period;
});
    var currentRevision=ix>=0?customRuntimeRevision_(rows[ix]):'';
    if(expectedRevision!==currentRevision) throw new Error('تغيّرت بيانات هذا المؤشر منذ فتح النموذج. أعد تحميل البطاقة ثم حاول مرة أخرى.');
    var now=new Date(); var recordId=ix>=0?String(rows[ix].recordId):Utilities.getUuid(); var row=[recordId,code,id,period,JSON.stringify(inputs),storedCalculated,String(payload.completionStatus||'complete'),String(payload.notes||'').slice(0,2000),String(ctx.session.email||''),now];
    if(ix>=0) sh.getRange(ix+2,1,1,CUSTOM_DATA_HEADERS_.length).setValues([row]); else sh.appendRow(row);
    var saved={recordId:recordId,domainCode:code,indicatorId:id,period:period,inputValuesJson:JSON.stringify(inputs),calculatedValue:storedCalculated,completionStatus:row[6],notes:row[7],updatedAt:now};
    return {success:true,recordId:recordId,period:period,hasAccess:true,revision:customRuntimeRevision_(saved)};
  } finally {lock.releaseLock();}
}
// Enforce platform subscription access for both custom-domain reads and writes.
function customRuntimeSession_(token, code, write) {
  if(!token) throw new Error('انتهت الجلسة. سجّل الدخول مجدداً.');
  var s=authSession_(token); if(s.tenantId)AUTH_TENANT_ID_=s.tenantId; var d=customRuntimeDomain_(code);
  if(s.role!=='admin' && !(s.role==='senior' && !write) && (s.role!=='manager' || String(s.domainCode)!==String(code) || String(s.email||'').toLowerCase()!==String(d.managerEmail||'').toLowerCase())) throw new Error('ليس لديك صلاحية لهذا المجال.');
  if(write && String(d.accessState||'active')!=='active') throw new Error('المجال للقراءة فقط.');
  customRuntimePlatformAccess_();
  return {session:s,domain:d};
}


/** إنشاء مجال مخصص من داخل الأداة دون الاعتماد على منصة خارجية. */
function getCustomDomainAssignmentStateLocal() {
  var rows = customDomainRows_();
  return {
    connected: true,
    domains: rows,
    assignmentCount: customDomainDataEntryAssignmentCount_(),
    assignmentLimit: null,
    message: ''
  };
}

function createCustomDomainLocal(payload) {
  payload = payload || {};
  var name = String(payload.name || '').trim();
  var description = String(payload.description || '').trim();
  if (!name) throw new Error('اسم المجال مطلوب.');

  planGuardChange_(function (st) { st.custom.push({ code: '__new__', enabled: true, email: '' }); });

  var existing = customDomainStorageRead_('domains');
  var duplicate = existing.some(function (row) {
    return String(row.name || '').trim().toLowerCase() === name.toLowerCase();
  });
  if (duplicate) throw new Error('يوجد مجال مخصص بهذا الاسم مسبقاً.');

  var nextOrder = existing.reduce(function (max, row) {
    return Math.max(max, Number(row.displayOrder) || 0);
  }, 0) + 1;
  var now = new Date().toISOString();

  var domain = customDomainStorageUpsert_('domains', {
    domainCode: nextCustomDomainCode_(),
    name: name,
    description: description,
    enabled: true,
    accessState: 'active',
    displayOrder: nextOrder,
    managerName: '',
    managerEmail: '',
    managerPhone: '',
    createdAt: now,
    updatedAt: now
  });

  return { ok: true, domain: domain };
}


/** حفظ بيانات مدير مجال واحد من الجدول الموحد. */
function saveDomainManagerRowLocal(payload) {
  payload = payload || {};
  var code = String(payload.domainCode || '').trim();
  var managerName = String(payload.managerName || '').trim();
  var managerEmail = String(payload.managerEmail || '').trim().toLowerCase();
  var managerPhone = String(payload.managerPhone || '').trim();
  var enabled = payload.enabled === true || String(payload.enabled).toLowerCase() === 'true' || String(payload.enabled) === '1';

  if (!/^D\d{2,3}$/.test(code)) throw new Error('رمز المجال غير صالح.');
  if (managerEmail && (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(managerEmail) || !managerName)) {
    throw new Error('أدخل اسم المدير وبريده الإلكتروني الصحيح.');
  }
  if (!managerEmail && (managerName || managerPhone)) {
    throw new Error('أفرغ الاسم والهاتف مع البريد لإلغاء التعيين.');
  }

  var codeNumber = Number(code.substring(1));
  var lock = tenantLock_('config');
  lock.waitLock(20000);
  try {
    planGuardChange_(function (st) { planSetDomain_(st, code, enabled, managerEmail); });
    if (/^D\d{2}$/.test(code)) {
      var settingsSheet = getSettingsSheet_();
      var domainRow = managerPhoneRowOf_(settingsSheet, code); // صف المجال حسب رمزه (D12 في الصف 12، لعدم وجود D11)
      if (!domainRow) throw new Error('المجال غير موجود.');
      var current = readSettings_(settingsSheet);
      if (payload.revision && String(payload.revision) !== String(current.revision)) {
        throw new Error('تغيرت الإعدادات منذ فتح الصفحة. أعد تحميل البيانات قبل الحفظ.');
      }
      var target = (current.domains || []).filter(function (domain) {
        return String(domain.code) === code;
      })[0];
      if (!target) throw new Error('المجال غير موجود.');
      if (enabled && (!managerName || !managerEmail)) {
        throw new Error('أدخل اسم وبريد مدير المجال قبل تفعيله.');
      }

      settingsSheet.getRange(domainRow, 8, 1, 4).setValues([[
        String(target.name || code),
        enabled ? 'نعم' : 'لا',
        managerName,
        managerEmail
      ]]);

      var phoneUpdate = {};
      phoneUpdate[code] = managerPhone;
      managerPhonesWrite_(settingsSheet, phoneUpdate);
      SpreadsheetApp.flush();
      var saved = readSettings_(settingsSheet);
      return {success: true, domainCode: code, revision: saved.revision, kind: 'built_in'};
    }

    if (!/^D\d{3}$/.test(code)) throw new Error('رمز المجال المخصص غير صالح.');
    var customSheet = customRuntimeSheet_('CustomDomains', CUSTOM_DOMAIN_HEADERS_);
    var values = customSheet.getDataRange().getValues();
    if (values.length < 2) throw new Error('المجال غير موجود.');
    var headers = values[0].map(String);
    var codeCol = headers.indexOf('domainCode');
    var enabledCol = headers.indexOf('enabled');
    var stateCol = headers.indexOf('accessState');
    var nameCol = headers.indexOf('managerName');
    var emailCol = headers.indexOf('managerEmail');
    var phoneCol = headers.indexOf('managerPhone');
    var orderCol = headers.indexOf('displayOrder');
    var updatedCol = headers.indexOf('updatedAt');
    if ([codeCol, enabledCol, stateCol, nameCol, emailCol, phoneCol, updatedCol].some(function (index) { return index < 0; })) {
      throw new Error('بنية ورقة المجالات غير مكتملة.');
    }
    var rowNumber = -1;
    var previousEmail = '';
    for (var i = 1; i < values.length; i++) {
      if (String(values[i][codeCol]) === code) {
        rowNumber = i + 1;
        previousEmail = String(values[i][emailCol] || '').trim().toLowerCase();
        break;
      }
    }
    if (rowNumber < 0) throw new Error('المجال غير موجود.');
    customSheet.getRange(rowNumber, enabledCol + 1).setValue(enabled);
    customSheet.getRange(rowNumber, stateCol + 1).setValue(enabled ? 'active' : 'read_only');
    customSheet.getRange(rowNumber, nameCol + 1).setValue(managerName);
    customSheet.getRange(rowNumber, emailCol + 1).setValue(managerEmail);
    customSheet.getRange(rowNumber, phoneCol + 1).setValue(managerPhone);
    if (orderCol >= 0 && payload.displayOrder !== undefined) customSheet.getRange(rowNumber, orderCol + 1).setValue(Number(payload.displayOrder) || 0);
    customSheet.getRange(rowNumber, updatedCol + 1).setValue(new Date());
    if (previousEmail !== managerEmail) {
      var properties = authProps_();
      properties.deleteProperty('AUTH_MANAGER_CUSTOM_' + code);
      properties.deleteProperty('AUTH_SETUP_CUSTOM_' + code);
    }
    SpreadsheetApp.flush();
    return {success: true, domainCode: code, kind: 'custom'};
  } finally {
    lock.releaseLock();
  }
}


function customDomainBook_() {
  return SpreadsheetApp.openById(getDashboardSpreadsheetId_());
}

if (typeof authInstall_ === 'function') {
    authInstall_([
    'getCustomDomainRuntime',
    'saveCustomDomainIndicatorValue',
    'getCustomDomainManagementState',
    'createManagedCustomDomain',
    'setManagedCustomDomainState',
    'getCustomDomainAssignmentState',
    'saveCustomDomainManagerAssignment',
    'getCustomDomainManagersLocal',
    'saveCustomDomainManagerLocal',
    'sendCustomDomainManagerSetupLinkLocal',
    'getCustomDomainAssignmentStateLocal',
    'createCustomDomainLocal',
    'saveDomainManagerRowLocal'
  ]);
}




// ---- CustomDomainStorage.js ----
/**
 * KPI Central - Custom domain storage foundation.
 * This file keeps custom-domain data separate from the existing Settings range
 * and built-in domain sheets. No delete helpers are provided.
 */
var CUSTOM_DOMAIN_STORAGE_TABLES_ = {
  domains: {
    sheetName: 'CustomDomains',
    keyField: 'domainCode',
    headers: [
      'domainCode', 'name', 'description', 'enabled', 'accessState',
      'displayOrder', 'managerName', 'managerEmail', 'managerPhone',
      'createdAt', 'updatedAt'
    ]
  },
  indicators: {
    sheetName: 'CustomIndicators',
    keyField: 'indicatorId',
    headers: [
      'indicatorId', 'domainCode', 'name', 'metricType', 'unit',
      'inputSchemaJson', 'calculationJson', 'targetValue', 'direction',
      'visualization', 'displayOrder', 'enabled', 'createdAt', 'updatedAt'
    ]
  },
  entries: {
    sheetName: 'CustomIndicatorData',
    keyField: 'recordId',
    headers: [
      'recordId', 'domainCode', 'indicatorId', 'period',
      'inputValuesJson', 'calculatedValue', 'completionStatus',
      'notes', 'updatedBy', 'updatedAt'
    ]
  }
};

/**
 * Run once from the Apps Script editor to create the three empty storage sheets.
 * Existing sheets and rows are never cleared or rewritten.
 */
function initializeCustomDomainStorage_() {
  var lock = tenantLock_('custom-storage');
  lock.waitLock(30000);
  try {
    var spreadsheetId = APP_CONFIG.SPREADSHEET_ID;
    if (!spreadsheetId) throw new Error('معرّف جدول البيانات غير متوفر.');
    var ss = SpreadsheetApp.openById(spreadsheetId);
    var created = [];
    var checked = [];
    Object.keys(CUSTOM_DOMAIN_STORAGE_TABLES_).forEach(function (key) {
      var config = CUSTOM_DOMAIN_STORAGE_TABLES_[key];
      var sheet = ss.getSheetByName(config.sheetName);
      if (!sheet) {
        sheet = ss.insertSheet(config.sheetName);
        sheet.getRange(1, 1, 1, config.headers.length).setValues([config.headers]);
        sheet.setFrozenRows(1);
        created.push(config.sheetName);
        return;
      }
      if (sheet.getLastRow() === 0) {
        sheet.getRange(1, 1, 1, config.headers.length).setValues([config.headers]);
        sheet.setFrozenRows(1);
        checked.push(config.sheetName);
        return;
      }
      var existingHeaders = sheet.getRange(1, 1, 1, config.headers.length)
        .getDisplayValues()[0].map(function (value) { return String(value).trim(); });
      var matches = config.headers.every(function (header, index) {
        return existingHeaders[index] === header;
      });
      if (!matches) {
        throw new Error('عناوين ورقة ' + config.sheetName + ' لا تطابق المخطط المتوقع؛ لم يتم تعديلها.');
      }
      checked.push(config.sheetName);
    });
    return { created: created, checked: checked };
  } finally {
    lock.releaseLock();
  }
}

function customDomainStorageSpreadsheet_() {
  var spreadsheetId = APP_CONFIG.SPREADSHEET_ID;
  if (!spreadsheetId) throw new Error('معرّف جدول البيانات غير متوفر.');
  return SpreadsheetApp.openById(spreadsheetId);
}

function customDomainStorageConfig_(tableKey) {
  var config = CUSTOM_DOMAIN_STORAGE_TABLES_[tableKey];
  if (!config) throw new Error('نوع سجل تخزين غير معروف.');
  return config;
}

function customDomainStorageRead_(tableKey, filters) {
  var config = customDomainStorageConfig_(tableKey);
  initializeCustomDomainStorage_();
  var sheet = customDomainStorageSpreadsheet_().getSheetByName(config.sheetName);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var values = sheet.getRange(2, 1, lastRow - 1, config.headers.length).getValues();
  var records = values.map(function (row) {
    var record = {};
    config.headers.forEach(function (header, index) {
      var value = row[index];
      record[header] = value instanceof Date ? value.toISOString() : value;
    });
    return record;
  });
  if (!filters) return records;
  return records.filter(function (record) {
    return Object.keys(filters).every(function (key) {
      return String(record[key] == null ? '' : record[key]) === String(filters[key] == null ? '' : filters[key]);
    });
  });
}

function customDomainStorageValue_(value) {
  if (value === null || value === undefined) return '';
  if (value instanceof Date) return value.toISOString();
  if (typeof value === 'object') return JSON.stringify(value);
  return value;
}

/** Upsert by a stable key. Missing fields preserve their previous values. */
function customDomainStorageUpsert_(tableKey, record) {
  var config = customDomainStorageConfig_(tableKey);
  if (!record || !record[config.keyField]) {
    throw new Error('المعرّف الثابت للسجل مطلوب: ' + config.keyField);
  }
  initializeCustomDomainStorage_();
  var lock = tenantLock_('custom-storage');
  lock.waitLock(30000);
  try {
    var sheet = customDomainStorageSpreadsheet_().getSheetByName(config.sheetName);
    var lastRow = sheet.getLastRow();
    var values = lastRow > 1
      ? sheet.getRange(2, 1, lastRow - 1, config.headers.length).getValues()
      : [];
    var keyIndex = config.headers.indexOf(config.keyField);
    var existingRow = -1;
    var existing = {};
    for (var i = 0; i < values.length; i++) {
      if (String(values[i][keyIndex]) === String(record[config.keyField])) {
        existingRow = i + 2;
        config.headers.forEach(function (header, index) { existing[header] = values[i][index]; });
        break;
      }
    }
    var saved = Object.assign({}, existing, record);
    if (config.headers.indexOf('createdAt') >= 0 && !saved.createdAt) {
      saved.createdAt = new Date().toISOString();
    }
    if (config.headers.indexOf('updatedAt') >= 0) {
      saved.updatedAt = new Date().toISOString();
    }
    var row = config.headers.map(function (header) {
      return customDomainStorageValue_(saved[header]);
    });
    if (existingRow > 0) {
      sheet.getRange(existingRow, 1, 1, row.length).setValues([row]);
    } else {
      sheet.getRange(sheet.getLastRow() + 1, 1, 1, row.length).setValues([row]);
    }
    return saved;
  } finally {
    lock.releaseLock();
  }
}

function nextCustomDomainCode_() {
  initializeCustomDomainStorage_();
  var lock = tenantLock_('custom-storage');
  lock.waitLock(30000);
  try {
    var props = authProps_();
    var stored = Number(props.getProperty('CUSTOM_DOMAIN_CODE_SEQUENCE') || 0);
    var domains = customDomainStorageReadWithoutInitialize_('domains');
    var greatest = domains.reduce(function (max, domain) {
      var match = String(domain.domainCode || '').match(/^[CD](\d+)$/);
      return match ? Math.max(max, Number(match[1])) : max;
    }, stored);
    var next = greatest + 1;
    props.setProperty('CUSTOM_DOMAIN_CODE_SEQUENCE', String(next));
    return 'D' + String(next).padStart(3, '0');
  } finally {
    lock.releaseLock();
  }
}

function customDomainStorageReadWithoutInitialize_(tableKey) {
  var config = customDomainStorageConfig_(tableKey);
  var sheet = customDomainStorageSpreadsheet_().getSheetByName(config.sheetName);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var values = sheet.getRange(2, 1, lastRow - 1, config.headers.length).getValues();
  return values.map(function (row) {
    var record = {};
    config.headers.forEach(function (header, index) { record[header] = row[index]; });
    return record;
  });
}

/** Internal creation helper. A public caller must authorize the subscription first. */
function createCustomDomainRecord_(payload) {
  var name = String(payload && payload.name || '').trim();
  if (!name) throw new Error('اسم المجال مطلوب.');
  var existing = customDomainStorageRead_('domains');
  var nextOrder = existing.reduce(function (max, item) {
    return Math.max(max, Number(item.displayOrder) || 0);
  }, 0) + 1;
  var now = new Date().toISOString();
  return customDomainStorageUpsert_('domains', {
    domainCode: nextCustomDomainCode_(),
    name: name,
    description: String(payload.description || '').trim(),
    enabled: false,
    accessState: 'read_only',
    displayOrder: Number(payload.displayOrder) || nextOrder,
    managerName: String(payload.managerName || '').trim(),
    managerEmail: String(payload.managerEmail || '').trim(),
    managerPhone: String(payload.managerPhone || '').trim(),
    createdAt: now
  });
}

/** Update descriptive fields only; entitlement state is controlled by the access layer. */
function updateCustomDomainRecord_(payload) {
  var code = String(payload && payload.domainCode || '').trim();
  if (!/^(?:C|D)\d{3,}$/.test(code)) throw new Error('كود المجال المخصص غير صالح.');
  var current = customDomainStorageRead_('domains', { domainCode: code })[0];
  if (!current) throw new Error('المجال المخصص غير موجود.');
  var allowed = ['name', 'description', 'displayOrder', 'managerName', 'managerEmail', 'managerPhone'];
  var update = { domainCode: code };
  allowed.forEach(function (key) {
    if (Object.prototype.hasOwnProperty.call(payload, key)) update[key] = payload[key];
  });
  if (Object.prototype.hasOwnProperty.call(update, 'name')) {
    update.name = String(update.name || '').trim();
    if (!update.name) throw new Error('اسم المجال مطلوب.');
  }
  if (Object.prototype.hasOwnProperty.call(update, 'description')) update.description = String(update.description || '').trim();
  if (Object.prototype.hasOwnProperty.call(update, 'displayOrder')) update.displayOrder = Number(update.displayOrder) || 0;
  ['managerName', 'managerEmail', 'managerPhone'].forEach(function (key) {
    if (Object.prototype.hasOwnProperty.call(update, key)) update[key] = String(update[key] || '').trim();
  });
  return customDomainStorageUpsert_('domains', update);
}

/** Internal definition helper. The definition is stored as data, not executable code. */
function saveCustomIndicatorDefinition_(payload) {
  var domainCode = String(payload && payload.domainCode || '').trim();
  if (!/^(?:C|D)\d{3,}$/.test(domainCode)) throw new Error('كود المجال المخصص غير صالح.');
  if (!customDomainStorageRead_('domains', { domainCode: domainCode }).length) {
    throw new Error('المجال المخصص غير موجود.');
  }
  var name = String(payload.name || '').trim();
  if (!name) throw new Error('اسم المؤشر مطلوب.');
  var indicatorId = String(payload.indicatorId || ('CI-' + Utilities.getUuid().replace(/-/g, '').slice(0, 12).toUpperCase()));
  return customDomainStorageUpsert_('indicators', {
    indicatorId: indicatorId,
    domainCode: domainCode,
    name: name,
    metricType: String(payload.metricType || 'number'),
    unit: String(payload.unit || ''),
    inputSchemaJson: payload.inputSchemaJson || {},
    calculationJson: payload.calculationJson || {},
    targetValue: payload.targetValue == null ? '' : payload.targetValue,
    direction: String(payload.direction || 'higher_is_better'),
    visualization: String(payload.visualization || 'kpi'),
    displayOrder: Number(payload.displayOrder) || 0,
    enabled: payload.enabled === false ? false : true
  });
}

/** Internal monthly-data helper. One row is maintained per domain, indicator, and month. */
function saveCustomIndicatorEntry_(payload) {
  var domainCode = String(payload && payload.domainCode || '').trim();
  var indicatorId = String(payload && payload.indicatorId || '').trim();
  var period = String(payload && payload.period || '').trim();
  if (!/^(?:C|D)\d{3,}$/.test(domainCode)) throw new Error('كود المجال المخصص غير صالح.');
  if (!indicatorId) throw new Error('معرّف المؤشر مطلوب.');
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(period)) throw new Error('الشهر يجب أن يكون بصيغة YYYY-MM.');
  var indicator = customDomainStorageRead_('indicators', {
    domainCode: domainCode,
    indicatorId: indicatorId
  })[0];
  if (!indicator) throw new Error('المؤشر غير موجود ضمن هذا المجال.');
  var recordId = domainCode + '|' + indicatorId + '|' + period;
  return customDomainStorageUpsert_('entries', {
    recordId: recordId,
    domainCode: domainCode,
    indicatorId: indicatorId,
    period: period,
    inputValuesJson: payload.inputValuesJson || {},
    calculatedValue: payload.calculatedValue == null ? '' : payload.calculatedValue,
    completionStatus: String(payload.completionStatus || 'incomplete'),
    notes: String(payload.notes || ''),
    updatedBy: String(payload.updatedBy || '')
  });
}


/** One-time, idempotent bootstrap; it only creates missing custom storage sheets. */
function initializeCustomDomainStorageOnce_() {
  return initializeCustomDomainStorage_();
}


// ---- Display.js ----
/**
 * «رابط شاشة العرض»: رابط قصير يفتح «لوحة الأداء الكلية» على تلفزيون الرئيس دون بريد أو كلمة مرور.
 * - الرابط: kpi-central.com/tv?رمز (6 أحرف)، أو kpi-central.com/tv ثم كتابة الرمز.
 * - ينشئه الأدمن (من «معاينة الداشبورد الكلي» أو «إدارة مدراء المجالات»)، ويمكنه استبداله أو إلغاؤه؛ القديم يتوقف فوراً.
 * - الجلسة الناتجة «عرض فقط» (قراءة المسؤول الأعلى دون أي حفظ)، وتُجدَّد تلقائياً كل 4 ساعات.
 */

var DISPLAY_LINK_KEY_ = 'DISPLAY_LINK';
var DISPLAY_CODE_ALPHABET_ = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789'; // دون الأحرف المتشابهة (O/0، I/1/L)

function displayCodeNormalize_(code) {
  return String(code || '').trim().toUpperCase().replace(/[\s-]/g, '');
}
function displayCodeValid_(code) {
  return new RegExp('^[' + DISPLAY_CODE_ALPHABET_ + ']{6}$').test(code);
}
/** فهرس عام: الرمز ← المنشأة (الرمز فريد على مستوى المنصة). */
function displayCodeIndexKey_(code) { return 'DISPLAY_CODE_' + code; }

function displayLinkRecord_() {
  var r = authJson_(DISPLAY_LINK_KEY_);
  return r && displayCodeValid_(String(r.code || '')) ? r : null;
}

function displayLinkState_(r) {
  if (!r) return { active: false, code: '', url: '', shortUrl: '', createdAt: '' };
  return { active: true, code: r.code, url: 'https://kpi-central.com/tv?' + r.code, shortUrl: 'kpi-central.com/tv?' + r.code, createdAt: r.createdAt || '' };
}

function displayRequireAdmin_() {
  if (!AUTH_CONTEXT_ || AUTH_CONTEXT_.role !== 'admin') throw new Error('ليس لديك صلاحية للوصول إلى هذا الإجراء.');
}

function displayDropCurrent_() {
  var old = displayLinkRecord_();
  if (old) PropertiesService.getScriptProperties().deleteProperty(displayCodeIndexKey_(old.code));
  authProps_().deleteProperty(DISPLAY_LINK_KEY_);
}

/** حالة الرابط (للأدمن). */
function getDisplayLink() {
  displayRequireAdmin_();
  return displayLinkState_(displayLinkRecord_());
}

/** إنشاء رابط جديد (يُلغي الرابط السابق فوراً). */
function createDisplayLink() {
  displayRequireAdmin_();
  var tenantId = authCurrentTenant_();
  if (!/^C\d{4,}$/.test(tenantId)) throw new Error('تعذر تحديد المنشأة.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var props = PropertiesService.getScriptProperties(), code = '';
    for (var attempt = 0; attempt < 20 && !code; attempt++) {
      var c = '';
      var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, authToken_());
      for (var i = 0; i < 6; i++) c += DISPLAY_CODE_ALPHABET_.charAt((bytes[i] & 255) % DISPLAY_CODE_ALPHABET_.length);
      if (!props.getProperty(displayCodeIndexKey_(c))) code = c;
    }
    if (!code) throw new Error('تعذر إنشاء الرابط. حاول مرة أخرى.');
    displayDropCurrent_();
    var r = { code: code, createdAt: new Date().toISOString(), by: String(AUTH_CONTEXT_.email || '') };
    props.setProperty(displayCodeIndexKey_(code), tenantId);
    authProps_().setProperty(DISPLAY_LINK_KEY_, JSON.stringify(r));
    return displayLinkState_(r);
  } finally {
    lock.releaseLock();
  }
}

/** إلغاء الرابط: تتوقف الشاشة فوراً. */
function revokeDisplayLink() {
  displayRequireAdmin_();
  displayDropCurrent_();
  return displayLinkState_(null);
}

/** يتحقق من رمز العرض ويصدر جلسة عرض فقط. يعيد null إن كان الرمز غير صالح. */
function displayLinkSession_(code) {
  code = displayCodeNormalize_(code);
  if (!displayCodeValid_(code)) return null;
  var cache = CacheService.getScriptCache();
  // حماية من تخمين الرموز: بعد محاولات فاشلة كثيرة تتوقف المطابقة مؤقتاً.
  var fails = Number(cache.get('DISPLAY_FAILS') || 0);
  if (fails >= 60) return null;
  var tenantId = PropertiesService.getScriptProperties().getProperty(displayCodeIndexKey_(code)) || '';
  var previous = AUTH_TENANT_ID_;
  try {
    if (!/^C\d{4,}$/.test(tenantId) || !getTenantRecord_(tenantId)) { cache.put('DISPLAY_FAILS', String(fails + 1), 600); return null; }
    AUTH_TENANT_ID_ = tenantId;
    var r = displayLinkRecord_();
    if (!r || r.code !== code) { cache.put('DISPLAY_FAILS', String(fails + 1), 600); return null; }
    if (!tenantRecordIsActive_(getTenantRecord_(tenantId))) return null;
    var session = { email: 'display', role: 'senior', display: true, link: authHash_(r.code + '|' + r.createdAt, 'display-link'), domainCode: '', tenantId: tenantId, created: Date.now() };
    var sessionToken = authToken_();
    cache.put('AUTH_SESSION_' + authHash_(sessionToken, 'session'), JSON.stringify(session), 21600);
    return { sessionToken: sessionToken, tenantId: tenantId, code: code };
  } catch (e) {
    return null;
  } finally {
    AUTH_TENANT_ID_ = previous;
  }
}

/** جلسة العرض تبقى صالحة فقط ما دام رابطها هو الرابط الفعّال (الإلغاء أو الاستبدال يوقفها فوراً). */
function displaySessionValid_(session) {
  try {
    var v = PropertiesService.getScriptProperties().getProperty('T_' + session.tenantId + '_' + DISPLAY_LINK_KEY_);
    var r = v ? JSON.parse(v) : null;
    return !!(r && r.code && authHash_(r.code + '|' + r.createdAt, 'display-link') === session.link);
  } catch (e) { return false; }
}

/** تجديد جلسة شاشة العرض (تستدعيه الشاشة كل 4 ساعات). */
function renewDisplaySession(code) {
  var s = displayLinkSession_(code);
  if (!s) throw new Error('رابط شاشة العرض لم يعد صالحاً. اطلب رابطاً جديداً من الأدمن.');
  return { sessionToken: s.sessionToken };
}

if (typeof authInstall_ === 'function') {
  authInstall_(['getDisplayLink', 'createDisplayLink', 'revokeDisplayLink']);
}


// ---- EmailTemplate.js ----
/**
 * قالب البريد الموحّد لـ KPI Central (نسخة مطابقة في مشروع الأتمتة).
 * مبني بجداول وأنماط مضمّنة ليعمل في Outlook وGmail وتطبيقات الجوال.
 *
 * o = {
 *   preheader, title, greeting, paragraphs: [],
 *   buttonText, buttonUrl,
 *   details: [[label, value], ...],
 *   note
 * }
 */
function kpiEmailHtml_(o) {
  var esc = function (v) {
    return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  };
  var font = "font-family:Tahoma,'Segoe UI',Arial,sans-serif;";
  var navy = '#0c3354', gold = '#13a8ab', ink = '#13243a', muted = '#5d6f86';
  var LOGO_URL = 'https://kpi-central.com/assets/brand/kpi-central-logo-email.png';

  var bar = function (h, color) {
    return '<td valign="bottom" style="padding:0 2px 0 0;"><div style="width:5px;height:' + h + 'px;background:' + color + ';border-radius:2px;font-size:0;line-height:0;">&nbsp;</div></td>';
  };
  var logo =
    '<table role="presentation" cellpadding="0" cellspacing="0" border="0" style="display:inline-table;"><tr>' +
      '<td valign="middle" style="padding:0 0 0 10px;">' +
        '<table role="presentation" cellpadding="0" cellspacing="0" border="0" style="background:#173f6b;border-radius:8px;"><tr><td style="padding:7px 7px 6px 7px;">' +
          '<table role="presentation" cellpadding="0" cellspacing="0" border="0" dir="ltr"><tr>' + bar(7, '#7fa6d6') + bar(11, gold) + bar(16, '#ffffff') + '</tr></table>' +
        '</td></tr></table>' +
      '</td>' +
      '<td valign="middle" dir="ltr" style="' + font + 'font-size:20px;font-weight:bold;color:#ffffff;letter-spacing:.3px;">KPI <span style="color:' + gold + ';">Central</span></td>' +
    '</tr></table>';

  var paragraphs = (o.paragraphs || []).map(function (p) {
    return '<p style="margin:0 0 14px;' + font + 'font-size:15px;line-height:1.9;color:#3d4f66;">' + esc(p) + '</p>';
  }).join('');

  var button = '';
  if (o.buttonUrl) {
    button =
      '<tr><td align="right" style="padding:10px 36px 6px;">' +
        '<table role="presentation" cellpadding="0" cellspacing="0" border="0"><tr>' +
          '<td align="center" bgcolor="' + navy + '" style="border-radius:10px;background:' + navy + ';">' +
            '<a href="' + esc(o.buttonUrl) + '" target="_blank" style="display:inline-block;padding:15px 36px;' + font + 'font-size:16px;font-weight:bold;color:#ffffff;text-decoration:none;border-radius:10px;">' + esc(o.buttonText || 'متابعة') + '</a>' +
          '</td>' +
        '</tr></table>' +
      '</td></tr>';
  }

  var details = '';
  if (o.details && o.details.length) {
    details =
      '<tr><td style="padding:18px 36px 4px;">' +
        '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="background:#f5f7fb;border:1px solid #e3e9f1;border-radius:12px;">' +
          o.details.map(function (d, i) {
            return '<tr><td style="padding:' + (i ? '0' : '14px') + ' 18px 12px;' + font + 'font-size:13px;color:' + muted + ';text-align:right;" dir="rtl">' +
              esc(d[0]) + ':&nbsp; <strong style="color:' + ink + ';font-size:14px;">' + esc(d[1]) + '</strong></td></tr>';
          }).join('') +
        '</table>' +
      '</td></tr>';
  }

  var fallback = '';
  if (o.buttonUrl) {
    fallback =
      '<tr><td dir="rtl" style="padding:16px 36px 0;text-align:right;' + font + 'font-size:12px;line-height:1.8;color:' + muted + ';">' +
        'إذا لم يعمل الزر، انسخ الرابط التالي والصقه في المتصفح:<br>' +
        '<a href="' + esc(o.buttonUrl) + '" style="color:#173f6b;word-break:break-all;" dir="ltr">' + esc(o.buttonUrl) + '</a>' +
      '</td></tr>';
  }

  var note = o.note
    ? '<tr><td dir="rtl" style="padding:16px 36px 0;text-align:right;' + font + 'font-size:12px;line-height:1.8;color:' + muted + ';">' + esc(o.note) + '</td></tr>'
    : '';

  return '<!doctype html><html lang="ar" dir="rtl"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>' + esc(o.title || 'KPI Central') + '</title></head>' +
    '<body style="margin:0;padding:0;background:#eef2f7;">' +
    '<div style="display:none;max-height:0;overflow:hidden;opacity:0;color:transparent;">' + esc(o.preheader || '') + '</div>' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" bgcolor="#eef2f7" style="background:#eef2f7;"><tr><td align="center" style="padding:32px 12px;">' +
      '<table role="presentation" width="600" cellpadding="0" cellspacing="0" border="0" style="width:100%;max-width:600px;background:#ffffff;border-radius:16px;overflow:hidden;border:1px solid #e1e7ef;">' +
        '<tr><td align="right" dir="rtl" style="padding:26px 34px 20px;background:#ffffff;">' +
          '<img src="' + LOGO_URL + '" width="190" alt="KPI Central" style="display:block;border:0;outline:none;width:190px;max-width:60%;height:auto;' + font + 'font-size:20px;font-weight:bold;color:' + navy + ';">' +
        '</td></tr>' +
        '<tr><td bgcolor="' + gold + '" style="height:4px;line-height:4px;font-size:0;background:' + gold + ';background-image:linear-gradient(90deg,' + navy + ',' + gold + ');">&nbsp;</td></tr>' +
        '<tr><td dir="rtl" style="padding:34px 36px 4px;text-align:right;">' +
          '<h1 style="margin:0 0 18px;' + font + 'font-size:22px;line-height:1.5;color:' + ink + ';">' + esc(o.title || '') + '</h1>' +
          (o.greeting ? '<p style="margin:0 0 14px;' + font + 'font-size:15px;line-height:1.9;color:' + ink + ';font-weight:bold;">' + esc(o.greeting) + '</p>' : '') +
          paragraphs +
        '</td></tr>' +
        button + details + fallback + note +
        '<tr><td style="padding:30px 36px 0;"><div style="border-top:1px solid #e6ecf3;font-size:0;line-height:0;">&nbsp;</div></td></tr>' +
        '<tr><td dir="rtl" style="padding:16px 36px 28px;text-align:right;' + font + 'font-size:12px;line-height:1.9;color:#8a99ad;">' +
          'مع التحية،<br><strong style="color:' + ink + ';">فريق KPI Central</strong><br>' +
          '<a href="https://kpi-central.com" style="color:#173f6b;text-decoration:none;">kpi-central.com</a>' +
          '&nbsp;·&nbsp; هذه رسالة آلية، يمكنك الرد عليها للتواصل معنا.' +
        '</td></tr>' +
      '</table>' +
    '</td></tr></table>' +
    '</body></html>';
}

/** نص بديل بسيط للرسالة نفسها (لبرامج البريد التي لا تعرض HTML). */
function kpiEmailText_(o) {
  var lines = [];
  if (o.title) lines.push(o.title, '');
  if (o.greeting) lines.push(o.greeting, '');
  (o.paragraphs || []).forEach(function (p) { lines.push(p, ''); });
  if (o.buttonUrl) lines.push((o.buttonText || 'الرابط') + ':', o.buttonUrl, '');
  (o.details || []).forEach(function (d) { lines.push(d[0] + ': ' + d[1]); });
  if (o.details && o.details.length) lines.push('');
  if (o.note) lines.push(o.note, '');
  lines.push('مع التحية،', 'فريق KPI Central', 'https://kpi-central.com');
  return lines.join('\n');
}

/** محتوى دعوة مدير المجال (الأساسي والمخصص). */
function kpiManagerInviteMail_(managerName, domainName, companyName, email, url) {
  return {
    preheader: 'تمت إضافتك مديراً لمجال ' + domainName + ' على KPI Central.',
    title: 'تمت إضافتك مديراً لمجال «' + domainName + '»',
    greeting: 'مرحباً' + (managerName ? ' ' + managerName : '') + '،',
    paragraphs: [
      'أضافك أدمن ' + (companyName ? 'منشأة «' + companyName + '»' : 'منشأتك') + ' مديراً لمجال «' + domainName + '» على منصة KPI Central، لتتولى إدخال بيانات مؤشرات المجال شهرياً.',
      'ابدأ بتعيين كلمة المرور لحسابك، وهي أربعة أرقام. بعدها يمكنك الدخول من زر «دخول العملاء» في kpi-central.com.'
    ],
    buttonText: 'تعيين كلمة المرور',
    buttonUrl: url,
    details: [['اسم المستخدم', email], ['المجال', domainName], ['صلاحية الرابط', '48 ساعة، ويُستخدم مرة واحدة']],
    note: 'إعادة إرسال الدعوة تُلغي الرابط السابق. إذا لم تكن تتوقع هذه الرسالة، تواصل مع أدمن منشأتك.'
  };
}


// ---- Senior.js ----
/**
 * حساب «المسؤول الأعلى»: دخول بالبريد وكلمة مرور من أربعة أرقام، وعرض فقط لكل المجالات.
 * القائمة يحفظها الأدمن في «إدارة مدراء المجالات» (Settings!N2 بصيغة JSON).
 * ومدة تقليب شاشة العرض (بالدقائق) لكل منشأة.
 */

/** قائمة المسؤولين الأعلى في المنشأة الحالية (تُقرأ دون المرور بمغلّف الصلاحيات). */
function seniorUsersRead_() {
  var sheet = getSettingsSheet_();
  if (sheet.getMaxColumns() < 14) return [];
  var list = [];
  try { list = JSON.parse(String(sheet.getRange(2, 14).getValue() || '[]')); } catch (e) { list = []; }
  return (Array.isArray(list) ? list : []).map(function (u) {
    return { name: String(u && u.name || '').trim(), email: String(u && u.email || '').trim().toLowerCase(), title: String(u && u.title || '').trim() };
  }).filter(function (u) { return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(u.email); });
}

function seniorKeyPart_(email) {
  return authHash_(String(email || '').trim().toLowerCase(), 'senior').replace(/[^A-Za-z0-9]/g, '').slice(0, 32);
}
function seniorCredKey_(email) { return 'AUTH_SENIOR_' + seniorKeyPart_(email); }
function seniorSetupKey_(email) { return 'AUTH_SETUP_SENIOR_' + seniorKeyPart_(email); }

/** إرسال رابط تعيين كلمة المرور لمسؤول أعلى (للأدمن). */
function sendSeniorSetupLink(email) {
  var value = String(email || '').trim().toLowerCase();
  var user = seniorUsersRead_().filter(function (u) { return u.email === value; })[0];
  if (!user) throw new Error('احفظ بيانات المسؤول الأعلى أولاً، ثم أرسل الرابط.');
  if (!user.name) throw new Error('أدخل اسم المسؤول الأعلى واحفظه أولاً.');

  var token = authToken_(), salt = authToken_(), p = authProps_();
  p.setProperty(seniorSetupKey_(value), JSON.stringify({
    hash: authHash_(token, salt), salt: salt, role: 'senior', email: value,
    expires: Date.now() + 48 * 60 * 60 * 1000
  }));
  p.deleteProperty(seniorCredKey_(value));

  var url = emailAppUrl_() + '?setup=' + encodeURIComponent(token) + '&manager=1' + tenantQuery_();
  var settings = globalThis.getCompanySettings.__original();
  var company = String(settings && settings.company && settings.company.companyName || '').trim();
  var mail = {
    preheader: 'تمت إضافتك مسؤولاً أعلى على KPI Central لمتابعة لوحة أداء ' + (company || 'منشأتك') + '.',
    title: 'تمت إضافتك مسؤولاً أعلى',
    greeting: 'مرحباً ' + user.name + '،',
    paragraphs: [
      'أضافك أدمن ' + (company ? 'منشأة «' + company + '»' : 'منشأتك') + ' مسؤولاً أعلى على منصة KPI Central، لتتابع لوحة أداء كل المجالات.',
      'ابدأ بتعيين كلمة المرور لحسابك، وهي أربعة أرقام. بعدها يمكنك الدخول من زر «دخول العملاء» في kpi-central.com.'
    ],
    buttonText: 'تعيين كلمة المرور',
    buttonUrl: url,
    details: [['اسم المستخدم', value], ['الصلاحية', 'عرض لوحات كل المجالات'], ['صلاحية الرابط', '48 ساعة، ويُستخدم مرة واحدة']],
    note: 'إعادة إرسال الرابط تُلغي الرابط السابق. إذا لم تكن تتوقع هذه الرسالة، تواصل مع أدمن منشأتك.'
  };
  var sent = resendRequest_('/emails', 'post', {
    from: 'KPI Central <system@kpi-central.com>', to: [value],
    subject: 'دعوة للانضمام إلى KPI Central — مسؤول أعلى' + (company ? ' — ' + company : ''),
    text: kpiEmailText_(mail), html: kpiEmailHtml_(mail), reply_to: 'system@kpi-central.com'
  });
  if (!sent || !sent.id) throw new Error('لم تؤكد خدمة البريد قبول الرسالة.');
  return { success: true, message: 'تم إرسال رابط تعيين كلمة المرور إلى ' + value + '.' };
}

/** يبحث عن رابط تعيين صالح لمسؤول أعلى (يُستدعى من completeAccountSetup). */
function seniorSetupMatch_(token) {
  var now = Date.now(), found = null;
  seniorUsersRead_().forEach(function (u) {
    if (found) return;
    var key = seniorSetupKey_(u.email), r = authJson_(key);
    if (r && r.expires > now && r.email === u.email && authHash_(token, r.salt) === r.hash) found = { record: r, key: key };
  });
  return found;
}

/** يحفظ كلمة مرور المسؤول الأعلى بعد التحقق من أنه ما زال في القائمة. */
function seniorSaveCredential_(record, password) {
  var still = seniorUsersRead_().some(function (u) { return u.email === record.email; });
  if (!still) throw new Error('لم يعد هذا البريد ضمن المسؤولين الأعلى. تواصل مع أدمن منشأتك.');
  var salt = authToken_();
  authProps_().setProperty(seniorCredKey_(record.email), JSON.stringify({ email: record.email, salt: salt, hash: authHash_(password, salt) }));
  loginIndexAdd_(record.email, AUTH_TENANT_ID_);
}

/** مطابقة دخول المسؤول الأعلى داخل المنشأة الحالية. */
function seniorLoginMatch_(email, password) {
  var listed = seniorUsersRead_().some(function (u) { return u.email === email; });
  if (!listed) return null;
  var c = authJson_(seniorCredKey_(email));
  if (c && c.email === email && authHash_(password, c.salt) === c.hash) return { role: 'senior', domainCode: '' };
  return null;
}

/** مدة تقليب شاشة العرض بالدقائق (الافتراضي 5). */
function getExecutiveRotation() {
  var v = Number(authProps_().getProperty('EXEC_ROTATE_MINUTES'));
  return { minutes: v >= 1 && v <= 60 ? v : 5 };
}

function saveExecutiveRotation(minutes) {
  if (!AUTH_CONTEXT_ || (AUTH_CONTEXT_.role !== 'admin' && AUTH_CONTEXT_.role !== 'senior')) throw new Error('ليس لديك صلاحية للوصول إلى هذا الإجراء.');
  var n = Math.round(Number(minutes));
  if (!(n >= 1 && n <= 60)) throw new Error('أدخل مدة بين 1 و60 دقيقة.');
  authProps_().setProperty('EXEC_ROTATE_MINUTES', String(n));
  return { success: true, minutes: n };
}

if (typeof authInstall_ === 'function') {
  authInstall_(['sendSeniorSetupLink', 'getExecutiveRotation', 'saveExecutiveRotation']);
}


// ---- ShapeLinks.js ----
// ملف ربط الأشكال (SH): الأشكال الجديدة المتاحة لكل مؤشر، ومن أين يقرأ الشكل قيمه.
// نسخة واحدة يقرؤها الخادم (فحص الحفظ) والصفحة (قائمة الأشكال والرسم)؛ tools/port/build.mjs يضعها في الاثنين.
// لكل مجال جزؤه: لا تعدّل محادثة إلا الجزء الذي يحمل رمزها. الشرح في docs/SHAPES_LIBRARY.md، القسم الرابع.
// مثال:
//   HR05: { shapes: ['waffle', 'peopleRow'], data: { value: { ratio: ['saudiHeadcount', 'totalHeadcount'] } } },
function shapeLinks_() {
  return {
    // ===== SH-HR: الموارد البشرية =====
    HR01: {
      shapes: ['butterfly', 'lollipop', 'changeArrow'],
      data: {
        value: { sum: ['units', 'headcount'] },
        unit: 'موظف',
        rows: { list: 'units', value: 'headcount', second: 'grossPayroll', valueLabel: 'الموظفون', secondLabel: 'الرواتب / ريال' }
      }
    },
    HR02: {
      shapes: ['pill', 'butterfly'],
      data: {
        rows: { list: 'units', value: 'hires', second: 'leavers', valueLabel: 'التعيينات', secondLabel: 'المغادرون', sameScale: true },
        byShape: { pill: { rows: { fields: [[{ sum: ['units', 'hires'] }, 'التعيينات'], [{ sum: ['units', 'leavers'] }, 'المغادرون']] } } }
      }
    },
    HR03: { shapes: ['changeArrow'], data: { value: 'increaseAmount', unit: 'ريال' } },
    HR04: { shapes: ['bullet'], data: { value: { ratio: ['leavers', { div: [{ add: ['openingHeadcount', 'closingHeadcount'] }, 2] }] } } },
    HR05: {
      shapes: ['peopleRow', 'waffle', 'pill', 'bullet'],
      data: {
        value: { ratio: ['saudiHeadcount', 'totalHeadcount'] },
        rows: { fields: [['saudiHeadcount', 'سعوديون'], [{ diff: ['totalHeadcount', 'saudiHeadcount'] }, 'غير سعوديين']] }
      }
    },
    HR06: { shapes: ['stars', 'tickRing', 'bullet'], data: { value: 'satisfactionPercent' } },
    HR07: { shapes: ['bullet'], data: { value: 'overtimeAmount', unit: 'ريال' } },
    HR08: { shapes: ['tickRing', 'waffle', 'bullet'], data: { value: { ratio: ['compliantCases', 'requiredCases'] } } },
    HR09: { shapes: ['spanTree', 'bullet'], data: { value: { div: ['executiveHeadcount', 'supervisoryHeadcount'] }, unit: 'موظف لكل مشرف', decimals: 1 } },
    HR11: {
      shapes: ['stack100', 'statusFiles', 'tickRing', 'bullet'],
      data: {
        value: { ratio: [{ add: ['onTimeRequests', 'lateRequests'] }, 'receivedRequests'] },
        rows: { fields: [['onTimeRequests', 'في الموعد', '#508c99'], ['lateRequests', 'متأخر', '#bf9650'], ['pendingRequests', 'معلق', '#b7c5d3']] }
      }
    },
    HR12: { shapes: ['stars', 'tickRing', 'bullet'], data: { value: 'satisfactionPercent' } },
    HR13: { shapes: ['liquid', 'flag', 'waffle'], data: { value: { ratio: ['digitizedProcedures', 'eligibleProcedures'] } } },
    HR14: { shapes: ['spanTree', 'bullet'], data: { value: { div: ['totalHeadcount', 'hrServiceHeadcount'] }, unit: 'موظف لكل مختص', decimals: 1 } },
    // ===== نهاية SH-HR =====

    // ===== SH-AD: الشؤون الإدارية =====
    AD01: {
      shapes: ['pill', 'tickRing', 'statusFiles', 'bullet'],
      data: {
        value: { ratio: ['completed', 'received'] },
        rows: { fields: [['completed', 'منجزة', '#508c99'], ['pending', 'مفتوحة', '#b7c5d3']] }
      }
    },
    AD02: { shapes: ['bullet', 'changeArrow'], data: { value: 'cost' } },
    AD03: {
      shapes: ['tickRing', 'pill', 'waffle', 'bullet'],
      data: {
        value: { ratio: ['onTime', 'completed'] },
        rows: { fields: [['onTime', 'ضمن المدة', '#508c99'], [{ diff: ['completed', 'onTime'] }, 'بعد المدة', '#bf9650']] }
      }
    },
    AD04: { shapes: ['tickRing', 'waffle', 'flag', 'bullet'], data: { value: { ratio: ['onTime', 'scheduled'] } } },
    AD05: {
      shapes: ['pill', 'tickRing', 'statusFiles', 'bullet'],
      data: {
        value: { ratio: ['completed', 'received'] },
        rows: { fields: [['completed', 'منجزة', '#508c99'], ['pending', 'مفتوحة', '#b7c5d3']] }
      }
    },
    AD07: {
      shapes: ['statusFiles', 'halfDonut', 'stack100'],
      data: { rows: { fields: [['valid', 'سارية', '#498775'], ['expiring', 'خلال 30 يوماً', '#bf9650'], ['expired', 'منتهية', '#b87070']] } }
    },
    AD08: { shapes: ['changeArrow'], data: { value: 'amount', unit: 'ريال' } },
    AD09: {
      shapes: ['pill', 'bullet', 'tickRing'],
      data: {
        value: { ratio: ['onTime', 'completed'] },
        rows: { fields: [['onTime', 'ضمن المدة', '#508c99'], [{ diff: ['completed', 'onTime'] }, 'بعد المدة', '#bf9650']] }
      }
    },
    // ===== نهاية SH-AD =====

    // ===== SH-PU: المشتريات =====
    PU01: {
      shapes: ['statusFiles', 'pill', 'changeArrow'],
      data: {
        value: 'received',
        unit: 'طلب وارد',
        rows: { fields: [['received', 'طلبات واردة', '#294b68'], ['completed', 'طلبات منجزة', '#508c99'], ['open', 'طلبات مفتوحة', '#bf9650'], ['purchaseOrders', 'أوامر صادرة', '#788ca3']] },
        byShape: { pill: { rows: { fields: [['completed', 'طلبات منجزة', '#508c99'], ['open', 'طلبات مفتوحة', '#b7c5d3']] } } }
      }
    },
    PU02: { shapes: ['changeArrow'], data: { value: 'amount' } },
    PU03: { shapes: ['flag', 'bullet'], data: { value: { ratio: [{ diff: ['referenceAmount', 'purchaseAmount'] }, 'referenceAmount'] } } },
    PU04: {
      shapes: ['butterfly'],
      data: { rows: { list: 'categories', value: 'prValue', second: 'poValue', valueLabel: 'طلبات الشراء / ريال', secondLabel: 'أوامر الشراء / ريال', sameScale: true } }
    },
    PU05: {
      shapes: ['tickRing', 'pill', 'bullet'],
      data: {
        value: { ratio: ['withinSla', 'completed'] },
        rows: { fields: [['withinSla', 'ضمن المدة', '#508c99'], [{ diff: ['completed', 'withinSla'] }, 'بعد المدة', '#bf9650']] }
      }
    },
    PU06: {
      shapes: ['waffle', 'tickRing', 'statusFiles', 'bullet'],
      data: {
        value: { ratio: ['compliantOrders', 'eligibleOrders'] },
        rows: { fields: [['compliantOrders', 'أوامر مستوفية', '#508c99'], [{ diff: ['eligibleOrders', 'compliantOrders'] }, 'غير مستوفية', '#bf9650']] }
      }
    },
    PU07: { shapes: ['liquid', 'flag', 'bullet'], data: { value: { ratio: ['automated', 'completed'] } } },
    PU08: { shapes: ['lollipop'], data: { rows: { list: 'items', value: 'value', note: 'القيم بالريال' } } },
    PU09: {
      shapes: ['butterfly'],
      data: { rows: { list: 'suppliers', value: 'value', second: 'evaluation', valueLabel: 'المشتريات / ريال', secondLabel: 'التقييم %' } }
    },
    PU10: {
      shapes: ['pill', 'tickRing', 'bullet'],
      data: {
        value: { ratio: ['onTime', 'dueOrders'] },
        rows: { fields: [['onTime', 'سُلّمت في موعدها', '#508c99'], [{ diff: ['dueOrders', 'onTime'] }, 'لم تُسلّم في موعدها', '#bf9650']] }
      }
    },
    PU11: {
      shapes: ['waffle', 'pill', 'bullet'],
      data: {
        value: { ratio: ['acceptedFirstTime', 'inspected'] },
        rows: { fields: [['acceptedFirstTime', 'قُبلت من أول فحص', '#508c99'], [{ diff: ['inspected', 'acceptedFirstTime'] }, 'لم تُقبل من أول فحص', '#bf9650']] }
      }
    },
    PU12: {
      shapes: ['pill', 'tickRing', 'bullet'],
      data: {
        value: { ratio: ['paidAgainstDue', 'dueTotal'] },
        unit: '%',
        rows: { fields: [['paidAgainstDue', 'المسدد / ريال', '#508c99'], [{ diff: ['dueTotal', 'paidAgainstDue'] }, 'غير المسدد / ريال', '#bf9650']] }
      }
    },
    // ===== نهاية SH-PU =====

    // ===== SH-FI: الشؤون المالية / الاستدامة المالية =====
    // FI01 وFI02 وFI04 تختلف بنيتها أو حسابها في الجمعيات بالرمز نفسه، فلها وصف nonprofit.
    FI01: {
      shapes: ['changeArrow'],
      data: { value: 'revenue' },
      // المصادر يسميها المستخدم وقد تطول، فلا شريط مكدّس: مفتاحه لا يتسع في البطاقة الصغيرة. والمصاصة على صفحات.
      nonprofit: {
        shapes: ['lollipop', 'changeArrow'],
        data: {
          value: { sum: ['items', 'amount'] },
          rows: { list: 'items', value: 'amount', note: 'إيراد كل مصدر بالريال' },
          byShape: { changeArrow: { rows: null } }
        }
      }
    },
    // المصروف قد يكون سالباً في القطاع الخاص: الكبسولة تكتب رسالة بدل الرسم، والسهم لمجموع القيمتين، وهو قيمة المؤشر في الأداة.
    FI02: {
      shapes: ['pill', 'changeArrow'],
      data: {
        value: { add: ['administrative', 'operating'] },
        rows: { fields: [['administrative', 'إدارية / ريال', '#508c99'], ['operating', 'تشغيلية / ريال', '#bf9650']] },
        byShape: { changeArrow: { rows: null } }
      },
      nonprofit: {
        shapes: ['lollipop', 'stack100', 'halfDonut', 'changeArrow'],
        data: {
          value: { sum: ['items', 'amount'] },
          // الفئات الثلاث المقترحة، وما أضافه المستخدم مجموعاً، فيبقى المفتاح أربعة أسطر. والمصاصة تعرض الفئات كلها.
          rows: { fields: [
            [{ sum: ['items', 'amount'], where: { name: 'البرامج والأنشطة' } }, 'البرامج والأنشطة', '#508c99'],
            [{ sum: ['items', 'amount'], where: { name: 'الإدارية والعمومية' } }, 'الإدارية والعمومية', '#bf9650'],
            [{ sum: ['items', 'amount'], where: { name: 'جمع الأموال' } }, 'جمع الأموال', '#294b68'],
            [{ diff: [{ sum: ['items', 'amount'] }, { sum: ['items', 'amount'], where: { name: ['البرامج والأنشطة', 'الإدارية والعمومية', 'جمع الأموال'] } }] }, 'فئات أخرى', '#c3cfda']
          ] },
          byShape: { lollipop: { rows: { list: 'items', value: 'amount', note: 'مصروف كل فئة بالريال' } }, changeArrow: { rows: null } }
        }
      }
    },
    // الفعلي من سجل FI02: قائمة في الجمعيات وحقلان في القطاع الخاص. والموازنة رقم واحد، أو مجموع بنود في السجلات القديمة.
    // النسبة سالبة حين يقل الصرف عن الموازنة، فلا شكل يبدأ من الصفر: الانحراف بالريال، والسهم بالنسبة.
    FI03: {
      shapes: ['deviation', 'changeArrow'],
      data: {
        value: {
          ratio: [
            { diff: [{ of: 'FI02', value: { first: [{ sum: ['items', 'amount'] }, { add: ['administrative', 'operating'] }] } }, { first: ['budget', { sum: ['items', 'budget'] }] }] },
            { first: ['budget', { sum: ['items', 'budget'] }] }
          ]
        },
        byShape: {
          deviation: {
            unit: 'ريال',
            rows: { fields: [[{ of: 'FI02', value: { first: [{ sum: ['items', 'amount'] }, { add: ['administrative', 'operating'] }] } }, 'الفعلي عن الموازنة / ريال', '', { first: ['budget', { sum: ['items', 'budget'] }] }]] }
          }
        }
      }
    },
    // لا سجل لـFI04 وFI24، فيُقرآن من سجل FI02. القطاع الخاص يقسم على الإيرادات، والجمعيات على إجمالي المصروفات.
    FI04: {
      shapes: ['bullet', 'changeArrow'],
      data: { source: 'FI02', value: { ratio: ['administrative', { of: 'FI01', value: 'revenue' }] } },
      nonprofit: {
        // العنوان أربعة أسطر، فلا يتسع معه السهم.
        shapes: ['pill', 'bullet'],
        data: {
          source: 'FI02',
          value: { ratio: [{ sum: ['items', 'amount'], where: { name: 'الإدارية والعمومية' }, must: true }, { sum: ['items', 'amount'] }] },
          byShape: {
            pill: { rows: { fields: [
              [{ sum: ['items', 'amount'], where: { name: 'الإدارية والعمومية' }, must: true }, 'إدارية / ريال', '#508c99'],
              [{ diff: [{ sum: ['items', 'amount'] }, { sum: ['items', 'amount'], where: { name: 'الإدارية والعمومية' }, must: true }] }, 'غيرها / ريال', '#b7c5d3']
            ] } }
          }
        }
      }
    },
    // FI05 تاريخ، فيبقى كما هو.
    FI06: {
      shapes: ['pill', 'tickRing', 'bullet'],
      data: {
        value: { ratio: ['completed', 'required'] },
        rows: { fields: [['completed', 'حسابات مكتملة التسوية', '#508c99'], [{ diff: ['required', 'completed'] }, 'حسابات لم تكتمل', '#bf9650']] }
      }
    },
    // الرصيد قد يكون سالباً: المصاصة تذكر عدد السالب، والشريط المكدّس يكتب رسالة بدل الرسم، والسهم للإجمالي كله.
    FI07: {
      shapes: ['lollipop', 'stack100', 'changeArrow'],
      data: {
        value: { sum: ['accounts', 'balance'] },
        rows: { list: 'accounts', value: 'balance', note: 'الأرصدة بالريال' },
        // السهم بلا بنود، فلا تحل رسالة «كل القيم صفر» محل رسالة غياب الشهر السابق.
        byShape: { changeArrow: { rows: null } }
      }
    },
    FI08: {
      shapes: ['pill', 'flag', 'tickRing', 'bullet'],
      data: {
        value: { ratio: ['collected', 'due'] },
        unit: '%',
        rows: { fields: [['collected', 'محصل / ريال', '#508c99'], [{ diff: ['due', 'collected'] }, 'متبقي / ريال', '#bf9650']] }
      }
    },
    // درجات لون واحد من الفاتح إلى الداكن: كلما طال التأخير زاد اللون.
    FI09: {
      shapes: ['stack100', 'halfDonut', 'changeArrow'],
      data: {
        value: { add: ['notDue', 'days1to30', 'days31to60', 'days61to90', 'over90'] },
        rows: { fields: [['notDue', 'غير مستحق', '#c3d5dc'], ['days1to30', '1–30 يوماً', '#8fb3bd'], ['days31to60', '31–60 يوماً', '#5b919e'], ['days61to90', '61–90 يوماً', '#3a6c7e'], ['over90', 'أكثر من 90 يوماً', '#243f58']] },
        byShape: { changeArrow: { rows: null } }
      }
    },
    FI10: { shapes: ['bullet', 'changeArrow'], data: { value: { div: ['totalDays', 'requests'] } } },
    // القيمة هي الرصيد المتبقي = قيم القروض − المسدد منها، كما في الأداة.
    FI11: {
      shapes: ['stack100', 'lollipop', 'pill', 'changeArrow'],
      data: {
        value: { diff: [{ sum: ['loans', 'loanAmount'] }, { sum: ['loans', 'paid'] }] },
        byShape: {
          stack100: { rows: { list: 'loans', parts: [['paid', 'المسدد / ريال', '#508c99'], [{ diff: ['loanAmount', 'paid'] }, 'المتبقي / ريال', '#c98a1f']] } },
          lollipop: { rows: { list: 'loans', value: { diff: ['loanAmount', 'paid'] }, note: 'الرصيد المتبقي من كل قرض بالريال' } },
          pill: { rows: { fields: [[{ sum: ['loans', 'paid'] }, 'المسدد / ريال', '#508c99'], [{ diff: [{ sum: ['loans', 'loanAmount'] }, { sum: ['loans', 'paid'] }] }, 'المتبقي / ريال', '#c98a1f']] } }
        }
      }
    },
    FI12: {
      shapes: ['pill', 'bullet'],
      data: {
        value: { ratio: ['administrativePayroll', 'totalPayroll'] },
        rows: { fields: [['administrativePayroll', 'إداريون / ريال', '#508c99'], [{ diff: ['totalPayroll', 'administrativePayroll'] }, 'غيرهم / ريال', '#b7c5d3']] }
      }
    },
    // للجمعيات وحدها: FI21 وFI22 وFI23 وFI24.
    FI21: { shapes: ['flag', 'bullet', 'changeArrow'], data: { value: 'months' } },
    // المحقق قد يتجاوز المطلوب، فلا كبسولة ولا مربعات مئة.
    FI22: { shapes: ['liquid', 'thermo', 'bullet'], data: { value: { ratio: ['achieved', 'required'] } } },
    FI23: {
      shapes: ['lollipop', 'stack100', 'changeArrow'],
      data: {
        value: { sum: ['items', 'value'] },
        rows: { list: 'items', value: 'value', note: 'قيمة كل صنف بالريال', none: 'لا توجد تبرعات عينية مسجلة' },
        byShape: { changeArrow: { rows: null } }
      }
    },
    FI24: {
      shapes: ['pill', 'tickRing', 'flag', 'bullet'],
      data: {
        source: 'FI02',
        value: { ratio: [{ sum: ['items', 'amount'], where: { name: 'البرامج والأنشطة' }, must: true }, { sum: ['items', 'amount'] }] },
        byShape: {
          pill: { rows: { fields: [
            [{ sum: ['items', 'amount'], where: { name: 'البرامج والأنشطة' }, must: true }, 'البرامج / ريال', '#508c99'],
            [{ diff: [{ sum: ['items', 'amount'] }, { sum: ['items', 'amount'], where: { name: 'البرامج والأنشطة' }, must: true }] }, 'غيرها / ريال', '#b7c5d3']
          ] } }
        }
      }
    },
    // ===== نهاية SH-FI =====

    // ===== SH-IT: تقنية المعلومات =====
    IT01: {
      shapes: ['pill', 'tickRing', 'statusFiles', 'bullet'],
      data: {
        value: { ratio: [{ diff: [{ of: 'IT02', value: { sum: ['categories', 'count'], where: {} } }, 'pending'], positive: true }, { of: 'IT02', value: { sum: ['categories', 'count'], where: {} } }] },
        rows: { fields: [[{ diff: [{ of: 'IT02', value: { sum: ['categories', 'count'], where: {} } }, 'pending'], positive: true }, 'منجزة', '#508c99'], ['pending', 'مفتوحة', '#b7c5d3']] },
        byShape: {
          statusFiles: { rows: { fields: [[{ diff: [{ of: 'IT02', value: { sum: ['categories', 'count'], where: {} } }, 'pending'], positive: true }, 'منجزة', '#498775'], [{ diff: ['pending', 'overdue'], positive: true }, 'مفتوحة غير متأخرة', '#516e96'], ['overdue', 'مفتوحة متأخرة', '#b87070']] } }
        }
      }
    },
    IT02: {
      shapes: ['lollipop', 'stack100', 'rose', 'changeArrow'],
      data: {
        value: { sum: ['categories', 'count'] },
        unit: 'تذكرة',
        rows: { list: 'categories', value: 'count' }
      }
    },
    IT03: {
      shapes: ['pill', 'tickRing', 'bullet'],
      data: {
        value: { ratio: ['onTime', 'closed'] },
        rows: { fields: [['onTime', 'ضمن المدة', '#508c99'], [{ diff: ['closed', 'onTime'] }, 'بعد المدة', '#bf9650']] }
      }
    },
    IT04: { shapes: ['bullet', 'changeArrow'], data: { value: { div: ['totalHours', 'closed'] } } },
    IT05: {
      shapes: ['lollipop', 'bullet', 'changeArrow'],
      data: {
        value: { sum: ['systems', 'hours'] },
        rows: { list: 'systems', value: 'hours', note: 'ساعات التوقف غير المخطط' }
      }
    },
    IT06: {
      shapes: ['statusFiles', 'tickRing', 'bullet'],
      data: {
        value: { ratio: ['successful', 'scheduled'] },
        rows: { fields: [['successful', 'ناجحة', '#508c99'], [{ diff: ['scheduled', 'successful'] }, 'غير ناجحة', '#bf9650']] }
      }
    },
    IT07: {
      shapes: ['statusFiles', 'changeArrow'],
      data: {
        value: 'incidents',
        rows: { fields: [['incidents', 'الحوادث خلال الشهر', '#508c99'], ['open', 'المفتوحة بنهاية الشهر', '#bf9650']] }
      }
    },
    IT08: {
      shapes: ['statusBadges', 'statusFiles', 'bullet'],
      data: {
        value: { ratio: [{ count: 'projects', where: { status: 'onTrack' } }, { count: 'projects' }] },
        rows: { list: 'projects', by: 'status', values: [['onTrack', 'وفق المخطط', '#498775'], ['overdue', 'متأخر', '#bf9650'], ['stuck', 'متعثر', '#b87070']] },
        byShape: {
          statusBadges: { rows: { list: 'projects', status: 'status', statuses: [['onTrack', 'وفق المخطط', '#498775'], ['overdue', 'متأخر', '#bf9650'], ['stuck', 'متعثر', '#b87070']], order: ['status', ['stuck', 'overdue']] } }
        }
      }
    },
    IT09: { shapes: ['stars', 'tickRing', 'bullet'], data: { value: 'satisfaction' } },
    IT10: { shapes: ['spanTree', 'bullet'], data: { value: { div: ['users', 'support'] }, unit: 'مستخدم / موظف' } },
    // ===== نهاية SH-IT =====

    // ===== SH-PM: المشاريع / البرامج والمشاريع =====
    // PM01 وPM06 بعدّ الحالات (count) لا بـby: القائمة المسجلة الفارغة صفر كما تعرضها الأداة، لا «لم تُدخل بيانات».
    PM01: {
      shapes: ['statusBadges', 'statusFiles', 'stack100'],
      data: {
        rows: { fields: [[{ count: 'projects', where: { status: 'onTrack' } }, 'وفق الخطة', '#6d9b86'], [{ count: 'projects', where: { status: 'overdue' } }, 'متأخر', '#d0ad61'], [{ count: 'projects', where: { status: 'stuck' } }, 'متعثر', '#bc7777']] },
        byShape: {
          statusBadges: { rows: { list: 'projects', status: 'status', statuses: [['onTrack', 'وفق الخطة', '#6d9b86'], ['overdue', 'متأخر', '#d0ad61'], ['stuck', 'متعثر', '#bc7777']], order: ['status', ['stuck', 'overdue']] } }
        }
      }
    },
    PM02: {
      shapes: ['deviation', 'lollipop'],
      data: { roster: true, unit: '%', rows: { list: 'projects', value: 'actual', target: 'planned', note: 'نسبة الإنجاز الفعلي' } }
    },
    PM03: {
      shapes: ['butterfly', 'deviation', 'lollipop'],
      data: {
        roster: true,
        unit: 'ريال',
        rows: { list: 'projects', value: 'budget', second: 'spent', valueLabel: 'الموازنة / ريال', secondLabel: 'المصروف / ريال', sameScale: true },
        byShape: {
          deviation: { rows: { list: 'projects', value: 'spent', target: 'budget' } },
          lollipop: { unit: '%', rows: { list: 'projects', value: { ratio: ['spent', 'budget'] }, note: 'نسبة المصروف من الموازنة' } }
        }
      }
    },
    PM04: { shapes: ['changeArrow'], data: { value: 'count', unit: 'طلب' } },
    // «المحصلة» تصير «المستلمة» في الجمعيات من طبقة تسميات البطاقة نفسها (api.js).
    PM05: {
      shapes: ['pill', 'tickRing', 'bullet'],
      data: {
        value: { ratio: ['collected', 'invoiced'] },
        rows: { fields: [['collected', 'المحصلة / ريال', '#508c99'], [{ diff: ['invoiced', 'collected'] }, 'غير المحصلة / ريال', '#bf9650']] }
      }
    },
    // roster: يُهمل خطر مشروع حُذف من حالة المشاريع، كما في الجدول.
    PM06: {
      shapes: ['riskPyramid', 'statusFiles', 'changeArrow'],
      data: {
        roster: true,
        value: { count: 'risks' },
        rows: { fields: [[{ count: 'risks', where: { severity: 'high' } }, 'عالٍ', '#e47a33'], [{ count: 'risks', where: { severity: 'medium' } }, 'متوسط', '#d5a524'], [{ count: 'risks', where: { severity: 'low' } }, 'منخفض', '#16a34a']] },
        // السهم بلا بنود، فلا تحل رسالة «كل القيم صفر» محل رسالة غياب الشهر السابق.
        byShape: { changeArrow: { rows: null } }
      }
    },
    PM07: {
      shapes: ['pill', 'changeArrow'],
      data: {
        roster: true,
        value: { count: 'projects' },
        byShape: {
          pill: { roster: false, source: 'PM01', rows: { fields: [[{ count: 'projects', where: { status: 'stuck' } }, 'متعثر', '#bc7777'], [{ diff: [{ count: 'projects' }, { count: 'projects', where: { status: 'stuck' } }] }, 'غير متعثر', '#b7c5d3']] } }
        }
      }
    },
    // مؤشرا الجمعيات: تقارير المانحين في موعدها، وتكلفة البرنامج للمستفيد (رمزهما في القاعدة N06_C، وتراه الأداة D06_C).
    D06_Cdonorreports: {
      shapes: ['pill', 'tickRing', 'bullet'],
      data: {
        value: { config: true },
        rows: { fields: [['input2', 'سُلّمت في موعدها', '#508c99'], [{ diff: ['input1', 'input2'] }, 'لم تُسلّم في موعدها', '#bf9650']] }
      }
    },
    D06_Cbeneficiarycost: { shapes: ['changeArrow'], data: { value: { config: true } } },
    // ===== نهاية SH-PM =====

    // ===== SH-BD: المبيعات / تنمية الموارد المالية =====
    // BD05 تصنيفان مستقلان لا يُجمعان ولا يُرتّبان معاً، وBD24 تواريخ؛ فيبقيان كما هما.
    // BD01: بلا ميزان، لأنه يُقص في بطاقة 1×1 للجمعيات (العنوان ثلاثة أسطر).
    BD01: { shapes: ['bullet', 'flag', 'changeArrow'], data: { value: 'sales', unit: 'ريال' } },
    // «العدد» و«القيمة» لا «الفرص»: هي في الجمعيات طلبات منح.
    BD02: {
      shapes: ['butterfly', 'stack100', 'lollipop'],
      data: {
        unit: '',
        rows: { list: 'stages', value: 'count', second: 'amount', valueLabel: 'العدد', secondLabel: 'القيمة / ريال' },
        byShape: { lollipop: { unit: 'ريال', rows: { list: 'stages', value: 'amount', note: 'قيمة كل مرحلة بالريال' } } }
      }
    },
    // في الجمعيات بلا سجل: من مرحلتي «مقبولة» و«مرفوضة» في BD02، بالرمز ثم بالاسم كما في bd03FromStages (BD.html).
    BD03: {
      shapes: ['pill', 'tickRing', 'bullet'],
      data: {
        value: { ratio: ['won', { add: ['won', 'lost'] }] },
        rows: { fields: [['won', 'رابحة', '#508c99'], ['lost', 'خاسرة', '#bf9650']] }
      },
      nonprofit: {
        data: {
          source: 'BD02',
          value: {
            ratio: [
              { first: [{ sum: ['stages', 'count'], where: { id: 'stage3' }, must: true }, { sum: ['stages', 'count'], where: { name: 'مقبولة' }, must: true }] },
              { add: [
                { first: [{ sum: ['stages', 'count'], where: { id: 'stage3' }, must: true }, { sum: ['stages', 'count'], where: { name: 'مقبولة' }, must: true }] },
                { first: [{ sum: ['stages', 'count'], where: { id: 'stage4' }, must: true }, { sum: ['stages', 'count'], where: { name: 'مرفوضة' }, must: true }] }
              ] }
            ]
          },
          rows: {
            fields: [
              [{ first: [{ sum: ['stages', 'count'], where: { id: 'stage3' }, must: true }, { sum: ['stages', 'count'], where: { name: 'مقبولة' }, must: true }] }, 'مقبولة', '#508c99'],
              [{ first: [{ sum: ['stages', 'count'], where: { id: 'stage4' }, must: true }, { sum: ['stages', 'count'], where: { name: 'مرفوضة' }, must: true }] }, 'مرفوضة', '#bf9650']
            ]
          }
        }
      }
    },
    // «عملاء جدد» و«عملاء حاليون» تصيران «متبرعون جدد» و«متبرعون متكررون» في الجمعيات من طبقة تسميات البطاقة نفسها (api.js).
    BD04: { shapes: ['pill'], data: { unit: 'ريال', rows: { fields: [['newSales', 'عملاء جدد', '#508c99'], ['existingSales', 'عملاء حاليون', '#b7c5d3']] } } },
    // الحلقة لتحقيق الفريق كله (رقم المؤشر)، وبقية الأشكال لكل موظف.
    BD06: {
      shapes: ['bullet', 'deviation', 'lollipop', 'tickRing'],
      data: {
        value: { sumRatio: ['employees', 'sales', 'target'] },
        unit: '%',
        byShape: {
          bullet: { unit: 'ريال', rows: { list: 'employees', value: 'sales', target: 'target' } },
          deviation: { unit: 'ريال', rows: { list: 'employees', value: 'sales', target: 'target' } },
          lollipop: { rows: { list: 'employees', value: { ratio: ['sales', 'target'] }, note: 'نسبة تحقيق كل موظف لمستهدفه' } }
        }
      }
    },
    // القيمة المرجحة = القيمة × الاحتمال ÷ 100، وتُكتب: (القيمة × (الاحتمال + 1) − القيمة) ÷ 100، ليبقى الاحتمال الصفري صفراً لا قيمة ناقصة.
    BD07: {
      shapes: ['butterfly', 'lollipop', 'stack100'],
      data: {
        unit: 'ريال',
        rows: { list: 'opportunities', value: { div: [{ diff: [{ div: ['amount', { div: [1, { add: ['probability', 1] }] }] }, 'amount'] }, 100] }, note: 'القيمة المرجحة بالريال = القيمة × الاحتمال' },
        byShape: { butterfly: { rows: { list: 'opportunities', value: 'amount', second: 'probability', valueLabel: 'القيمة / ريال', secondLabel: 'الاحتمال %' } } }
      }
    },
    // العدد هو أساس التقييم والمستهدف. «عميل جديد» تصير «جهة جديدة» في الجمعيات.
    BD08: { shapes: ['bullet', 'flag', 'changeArrow'], data: { value: 'customers', unit: 'عميل جديد' } },
    // للقطاع الخاص وحده.
    BD09: { shapes: ['flag', 'bullet', 'changeArrow'], data: { value: { div: [{ of: 'BD01', value: 'sales' }, 'headcount'] }, unit: 'ريال' } },
    // للجمعيات وحدها: BD21 وBD22 وBD23.
    BD21: {
      shapes: ['peopleRow', 'pill', 'tickRing', 'bullet'],
      data: {
        value: { ratio: ['returningDonors', 'previousDonors'] },
        rows: { fields: [['returningDonors', 'تبرعوا مجدداً', '#508c99'], [{ diff: ['previousDonors', 'returningDonors'] }, 'لم يتبرعوا مجدداً', '#b7c5d3']] }
      }
    },
    BD22: { shapes: ['bullet', 'changeArrow'], data: { value: { div: ['fundraisingExpenses', { of: 'BD01', value: 'sales' }] }, unit: 'ريال لكل ريال' } },
    // بلا أشكال الأجزاء: نسبها من مجموع الخمسة، ونسبة الأداة من التبرعات كلها.
    BD23: {
      shapes: ['lollipop', 'changeArrow'],
      data: {
        value: { sum: ['donors', 'amount'] },
        rows: { list: 'donors', value: 'amount', note: 'قيمة المنح بالريال' },
        byShape: { changeArrow: { rows: null } }
      }
    },
    // ===== نهاية SH-BD =====

    // ===== SH-LG: الشؤون القانونية =====
    // «مغلقة» هي كل قضية ليست قائمة، كما تعرضها الأداة في الجدول.
    LG01: {
      shapes: ['statusBadges', 'pill', 'halfDonut', 'lollipop'],
      data: {
        rows: { list: 'companyCases', value: 'claimAmount', note: 'مبالغ المطالبات بالريال' },
        byShape: {
          statusBadges: { rows: { list: 'companyCases', status: 'status', statuses: [['open', 'قائمة', '#508c99'], ['closed', 'مغلقة', '#788ca3'], ['', 'مغلقة', '#788ca3']] } },
          pill: { rows: { fields: [[{ count: 'companyCases', where: { status: 'open' } }, 'قائمة', '#508c99'], [{ diff: [{ count: 'companyCases' }, { count: 'companyCases', where: { status: 'open' } }] }, 'مغلقة', '#b7c5d3']] } },
          halfDonut: {
            rows: {
              fields: [
                [{ count: 'companyCases', where: { status: 'open' } }, 'قائمة', '#508c99'],
                [{ count: 'companyCases', where: { status: 'closed', outcome: 'لصالح الشركة' } }, 'مغلقة لصالح الشركة', '#5b6bc4'],
                [{ count: 'companyCases', where: { status: 'closed', outcome: 'ضد الشركة' } }, 'مغلقة ضد الشركة', '#a65aa8'],
                [{ count: 'companyCases', where: { status: 'closed', outcome: 'تسوية' } }, 'مغلقة بتسوية', '#8a7a1a'],
                [{ diff: [{ count: 'companyCases' }, { add: [{ count: 'companyCases', where: { status: 'open' } }, { count: 'companyCases', where: { status: 'closed', outcome: 'لصالح الشركة' } }, { count: 'companyCases', where: { status: 'closed', outcome: 'ضد الشركة' } }, { count: 'companyCases', where: { status: 'closed', outcome: 'تسوية' } }] }] }, 'مغلقة بلا نتيجة مسجلة', '#c3cfda']
              ]
            }
          }
        }
      }
    },
    LG02: {
      shapes: ['statusBadges', 'pill', 'halfDonut', 'lollipop'],
      data: {
        rows: { list: 'againstCases', value: 'claimAmount', note: 'مبالغ المطالبات بالريال' },
        byShape: {
          statusBadges: { rows: { list: 'againstCases', status: 'status', statuses: [['open', 'قائمة', '#508c99'], ['closed', 'مغلقة', '#788ca3'], ['', 'مغلقة', '#788ca3']] } },
          pill: { rows: { fields: [[{ count: 'againstCases', where: { status: 'open' } }, 'قائمة', '#508c99'], [{ diff: [{ count: 'againstCases' }, { count: 'againstCases', where: { status: 'open' } }] }, 'مغلقة', '#b7c5d3']] } },
          halfDonut: {
            rows: {
              fields: [
                [{ count: 'againstCases', where: { status: 'open' } }, 'قائمة', '#508c99'],
                [{ count: 'againstCases', where: { status: 'closed', outcome: 'لصالح الشركة' } }, 'مغلقة لصالح الشركة', '#5b6bc4'],
                [{ count: 'againstCases', where: { status: 'closed', outcome: 'ضد الشركة' } }, 'مغلقة ضد الشركة', '#a65aa8'],
                [{ count: 'againstCases', where: { status: 'closed', outcome: 'تسوية' } }, 'مغلقة بتسوية', '#8a7a1a'],
                [{ diff: [{ count: 'againstCases' }, { add: [{ count: 'againstCases', where: { status: 'open' } }, { count: 'againstCases', where: { status: 'closed', outcome: 'لصالح الشركة' } }, { count: 'againstCases', where: { status: 'closed', outcome: 'ضد الشركة' } }, { count: 'againstCases', where: { status: 'closed', outcome: 'تسوية' } }] }] }, 'مغلقة بلا نتيجة مسجلة', '#c3cfda']
              ]
            }
          }
        }
      }
    },
    // كما في الأداة: القضايا القائمة وحدها، من سجل LG02.
    LG03: {
      shapes: ['changeArrow', 'lollipop'],
      data: {
        source: 'LG02',
        value: { sum: ['againstCases', 'claimAmount'], where: { status: 'open' } },
        unit: 'ريال',
        rows: { list: 'againstCases', where: { status: 'open' }, value: 'claimAmount', note: 'مبالغ المطالبات بالريال', none: 'لا توجد قضايا قائمة' }
      }
    },
    // كما في الأداة: القضايا القائمة وحدها، من سجل LG01.
    LG04: {
      shapes: ['changeArrow', 'lollipop'],
      data: {
        source: 'LG01',
        value: { sum: ['companyCases', 'claimAmount'], where: { status: 'open' } },
        unit: 'ريال',
        rows: { list: 'companyCases', where: { status: 'open' }, value: 'claimAmount', note: 'مبالغ المطالبات بالريال', none: 'لا توجد قضايا قائمة' }
      }
    },
    LG06: { shapes: ['bullet', 'changeArrow'], data: { value: { div: ['totalReviewDays', 'reviewCount'] }, unit: 'يوم عمل' } },
    LG07: {
      shapes: ['statusFiles', 'pill', 'tickRing', 'bullet'],
      data: {
        value: { ratio: ['completed', 'received'] },
        rows: { fields: [['received', 'واردة', '#294b68'], ['completed', 'منجزة', '#508c99'], ['open', 'مفتوحة', '#bf9650']] },
        byShape: { pill: { rows: { fields: [['completed', 'منجزة', '#508c99'], ['open', 'مفتوحة', '#b7c5d3']] } } }
      }
    },
    LG08: { shapes: ['bullet', 'changeArrow'], data: { value: { div: ['totalResponseDays', { of: 'LG07', value: 'completed' }] }, unit: 'يوم عمل' } },
    LG09: {
      shapes: ['lollipop', 'stack100', 'changeArrow'],
      data: {
        value: { sum: ['violations', 'fineAmount'], where: {} },
        unit: 'ريال',
        rows: { list: 'violations', value: 'fineAmount', note: 'قيمة الغرامات بالريال', none: 'لا توجد مخالفات مسجلة' }
      }
    },
    // ===== نهاية SH-LG =====

    // ===== SH-ST: الاستراتيجية =====
    // ST01–ST03: النتيجة التي حسبتها الشاشة نفسها (results) من أوزان الأهداف واتجاه مؤشراتها، والمستهدف 100 كما في بطاقاتها.
    ST01: {
      shapes: ['tickRing', 'bullet', 'changeArrow'],
      data: { results: true, value: 'overall', target: 100, unit: '%' }
    },
    ST02: {
      shapes: ['lollipop', 'bullet'],
      data: { results: true, unit: '%', rows: { list: 'goals', value: 'score', target: 100, note: 'نسبة تحقيق كل هدف' } }
    },
    ST03: {
      shapes: ['lollipop'],
      data: { results: true, unit: '%', rows: { list: 'kpis', label: ['name', 'goal'], join: ' — ', value: 'result', note: 'نتيجة تحقيق كل مؤشر' } }
    },
    // ST04–ST07: السجل هو الشهر كله (whole).
    // الأعداد بـcount: الشهر المسجل بلا مخاطر أو مبادرات صفر كما تعرضه الأداة، والشهر غير المسجل «لم تُدخل بيانات».
    ST04: {
      shapes: ['statusFiles', 'riskPyramid', 'statusBadges', 'stack100', 'changeArrow'],
      data: {
        whole: true,
        value: { count: 'risks' },
        unit: 'خطر',
        rows: { fields: [[{ count: 'risks', where: { severity: 'حرج' } }, 'حرج', '#d93025'], [{ count: 'risks', where: { severity: 'مرتفع' } }, 'مرتفع', '#ef7d22'], [{ count: 'risks', where: { severity: 'متوسط' } }, 'متوسط', '#f0c419'], [{ count: 'risks', where: { severity: 'منخفض' } }, 'منخفض', '#16c653']] },
        byShape: {
          statusBadges: { rows: { list: 'risks', status: 'severity', statuses: [['حرج', 'حرج', '#d93025'], ['مرتفع', 'مرتفع', '#ef7d22'], ['متوسط', 'متوسط', '#f0c419'], ['منخفض', 'منخفض', '#16c653']] } },
          // السهم بلا بنود، فلا تحل رسالة «كل القيم صفر» محل رسالة غياب الشهر السابق.
          changeArrow: { rows: null }
        }
      }
    },
    ST05: {
      shapes: ['statusBadges', 'statusFiles', 'stack100'],
      data: {
        whole: true,
        rows: { fields: [[{ count: 'initiatives', where: { status: 'وفق الخطة' } }, 'وفق الخطة', '#498775'], [{ count: 'initiatives', where: { status: 'متأخرة' } }, 'متأخرة', '#bf9650'], [{ count: 'initiatives', where: { status: 'متعثر' } }, 'متعثر', '#b87070']] },
        byShape: {
          statusBadges: { rows: { list: 'initiatives', status: 'status', statuses: [['وفق الخطة', 'وفق الخطة', '#498775'], ['متأخرة', 'متأخرة', '#bf9650'], ['متعثر', 'متعثر', '#b87070']], order: ['status', ['متعثر', 'متأخرة']] } }
        }
      }
    },
    ST06: {
      shapes: ['deviation', 'lollipop'],
      data: { whole: true, unit: '%', rows: { list: 'initiatives', value: 'actualProgress', target: 'plannedProgress', note: 'نسبة الإنجاز الفعلي' } }
    },
    ST07: {
      shapes: ['butterfly', 'deviation', 'lollipop'],
      data: {
        whole: true,
        unit: 'ريال',
        rows: { list: 'initiatives', value: 'budget', second: 'expenditure', valueLabel: 'الموازنة / ريال', secondLabel: 'المصروفات / ريال', sameScale: true },
        byShape: {
          deviation: { rows: { list: 'initiatives', value: 'expenditure', target: 'budget' } },
          lollipop: { unit: '%', rows: { list: 'initiatives', value: { ratio: ['expenditure', 'budget'] }, note: 'نسبة المصروفات من الموازنة', zero: ['budget', 'بموازنة صفر، بلا نسبة'] } }
        }
      }
    },
    // ===== نهاية SH-ST =====

    // ===== SH-WH: المستودعات =====
    WH01: {
      shapes: ['lollipop', 'stack100', 'halfDonut', 'changeArrow'],
      data: {
        value: { sum: ['warehouses', 'value'] },
        unit: 'ريال',
        rows: { list: 'warehouses', value: 'value', note: 'القيم بالريال' },
        // السهم بلا بنود، فلا تحل رسالة «كل القيم صفر» محل رسالة غياب الشهر السابق.
        byShape: { changeArrow: { rows: null } }
      }
    },
    // معدل الدوران = مجموع المصروف ÷ متوسط المخزون (أول الفترة وآخرها) لكل المستودعات.
    WH02: {
      shapes: ['flag', 'bullet', 'changeArrow'],
      data: { value: { div: [{ sum: ['summary', 'consumedCost'] }, { div: [{ add: [{ sum: ['summary', 'openingValue'] }, { sum: ['summary', 'closingValue'] }] }, 2] }] }, unit: 'مرة' }
    },
    // القيمة في القطاع الخاص عدد الأصناف (مجموع 1 لكل صنف، فالقائمة الفارغة بلا قيمة)، وفي الجمعيات مجموع الكمية × التكلفة بالريال.
    WH03: {
      shapes: ['lollipop', 'stack100', 'changeArrow', 'bullet'],
      data: {
        value: { sum: ['items', 1] },
        unit: 'صنف',
        rows: { list: 'items', value: { mul: ['quantity', 'unitCost'] }, note: 'قيمة الصنف الراكد بالريال' },
        byShape: { changeArrow: { rows: null }, bullet: { rows: null } }
      },
      nonprofit: {
        data: {
          value: { sum: ['items', { mul: ['quantity', 'unitCost'] }] },
          unit: 'ريال',
          rows: { list: 'items', value: { mul: ['quantity', 'unitCost'] }, note: 'قيمة الصنف الراكد بالريال' },
          byShape: { changeArrow: { rows: null }, bullet: { rows: null } }
        }
      }
    },
    // القيمة متوسط دقة المستودعات كما في الأداة، لا مجموع المطابق ÷ مجموع المفحوص.
    WH04: {
      shapes: ['bullet', 'tickRing', 'butterfly', 'lollipop', 'changeArrow'],
      data: {
        value: { avg: ['warehouses', { ratio: ['matched', 'inspected'] }] },
        rows: { list: 'warehouses', value: { ratio: ['matched', 'inspected'] }, target: { item: 'target' }, note: 'دقة الجرد في كل مستودع' },
        byShape: {
          changeArrow: { rows: null },
          butterfly: { unit: 'صنف', rows: { list: 'warehouses', value: 'matched', second: 'inspected', valueLabel: 'مطابق تماماً', secondLabel: 'مفحوص', sameScale: true } }
        }
      }
    },
    WH05: {
      shapes: ['lollipop', 'stack100', 'bullet', 'changeArrow'],
      data: {
        value: { sum: ['items', { mul: ['quantity', 'unitCost'] }] },
        unit: 'ريال',
        rows: { list: 'items', value: { mul: ['quantity', 'unitCost'] }, note: 'قيمة الصنف التالف أو المنتهي بالريال' },
        byShape: { changeArrow: { rows: null }, bullet: { rows: null } }
      }
    },
    WH06: { shapes: ['bullet', 'changeArrow'], data: { value: { div: ['totalDays', 'requestCount'] } } },
    // النسبة من الطلبات الواردة في WH06 كما في الأداة، لا من مجموع الأجزاء؛ لذلك ملفات الحالة بالأعداد فقط.
    WH07: {
      shapes: ['statusFiles', 'tickRing', 'bullet'],
      data: {
        value: { ratio: ['completedOnTime', { first: [{ of: 'WH06', value: 'requestCount' }, 'totalIncoming'] }] },
        byShape: { statusFiles: { unit: '', rows: { fields: [['completedOnTime', 'خلال المدة', '#508c99'], ['completedLate', 'مع تأخير', '#bf9650'], ['open', 'مفتوحة', '#788ca3']] } } }
      }
    },
    // القيمة متوسط إشغال المستودعات المسجلة كما في الأداة.
    WH08: {
      shapes: ['bullet', 'lollipop', 'liquid', 'changeArrow'],
      data: {
        value: { avg: ['warehouses', 'utilization'] },
        rows: { list: 'warehouses', value: 'utilization', target: { item: 'target' }, note: 'نسبة الإشغال في كل مستودع' },
        byShape: { changeArrow: { rows: null } }
      }
    },
    // القسمة على (المسجل ÷ المسجل) تجعل القائمة الفارغة، أو التي لم تُسجَّل فيها أي حالة، «لم تُدخل بيانات» لا أصفاراً.
    WH09: {
      shapes: ['statusFiles'],
      data: {
        rows: {
          fields: [
            [{ div: [{ count: 'warehouses', where: { insurance: 'yes' } }, { div: [{ add: [{ count: 'warehouses', where: { insurance: 'yes' } }, { count: 'warehouses', where: { insurance: 'no' } }, { count: 'warehouses', where: { safety: 'yes' } }, { count: 'warehouses', where: { safety: 'no' } }] }, { add: [{ count: 'warehouses', where: { insurance: 'yes' } }, { count: 'warehouses', where: { insurance: 'no' } }, { count: 'warehouses', where: { safety: 'yes' } }, { count: 'warehouses', where: { safety: 'no' } }] }] }] }, 'تأمين صالح', '#498775'],
            [{ div: [{ count: 'warehouses', where: { insurance: 'no' } }, { div: [{ add: [{ count: 'warehouses', where: { insurance: 'yes' } }, { count: 'warehouses', where: { insurance: 'no' } }, { count: 'warehouses', where: { safety: 'yes' } }, { count: 'warehouses', where: { safety: 'no' } }] }, { add: [{ count: 'warehouses', where: { insurance: 'yes' } }, { count: 'warehouses', where: { insurance: 'no' } }, { count: 'warehouses', where: { safety: 'yes' } }, { count: 'warehouses', where: { safety: 'no' } }] }] }] }, 'بلا تأمين', '#b87070'],
            [{ div: [{ count: 'warehouses', where: { safety: 'yes' } }, { div: [{ add: [{ count: 'warehouses', where: { insurance: 'yes' } }, { count: 'warehouses', where: { insurance: 'no' } }, { count: 'warehouses', where: { safety: 'yes' } }, { count: 'warehouses', where: { safety: 'no' } }] }, { add: [{ count: 'warehouses', where: { insurance: 'yes' } }, { count: 'warehouses', where: { insurance: 'no' } }, { count: 'warehouses', where: { safety: 'yes' } }, { count: 'warehouses', where: { safety: 'no' } }] }] }] }, 'سلامة جاهزة', '#498775'],
            [{ div: [{ count: 'warehouses', where: { safety: 'no' } }, { div: [{ add: [{ count: 'warehouses', where: { insurance: 'yes' } }, { count: 'warehouses', where: { insurance: 'no' } }, { count: 'warehouses', where: { safety: 'yes' } }, { count: 'warehouses', where: { safety: 'no' } }] }, { add: [{ count: 'warehouses', where: { insurance: 'yes' } }, { count: 'warehouses', where: { insurance: 'no' } }, { count: 'warehouses', where: { safety: 'yes' } }, { count: 'warehouses', where: { safety: 'no' } }] }] }] }, 'سلامة غير جاهزة', '#b87070']
          ]
        }
      }
    },
    // الكبسولة: التبرعات العينية من قيمة المخزون (WH01) للشهر نفسه، كالنسبة المكتوبة أسفل البطاقة.
    WH21: {
      shapes: ['lollipop', 'pill', 'stack100', 'changeArrow'],
      data: {
        value: { sum: ['warehouses', 'value'] },
        unit: 'ريال',
        rows: { list: 'warehouses', value: 'value', note: 'القيم بالريال' },
        byShape: {
          changeArrow: { rows: null },
          pill: { rows: { fields: [[{ sum: ['warehouses', 'value'] }, 'تبرعات عينية / ريال', '#508c99'], [{ diff: [{ of: 'WH01', value: { sum: ['warehouses', 'value'] } }, { sum: ['warehouses', 'value'] }], positive: true }, 'بقية المخزون / ريال', '#b7c5d3']] } }
        }
      }
    },
    // ===== نهاية SH-WH =====

    // ===== SH-RK: المخاطر / الحوكمة والامتثال =====
    // العدّ (count) لا by: السجل الفارغ المسجل صفر كما تعرضه الأداة، لا «لم تُدخل بيانات».
    RK01: {
      shapes: ['riskPyramid', 'statusFiles', 'statusBadges', 'pill', 'changeArrow'],
      data: {
        value: { count: 'risks' },
        rows: {
          fields: [
            [{ count: 'risks', where: { severity: 'critical' } }, 'حرجة', '#c94b4b'],
            [{ count: 'risks', where: { severity: 'high' } }, 'مرتفعة', '#e47a33'],
            [{ count: 'risks', where: { severity: 'medium' } }, 'متوسطة', '#d5a524'],
            [{ count: 'risks', where: { severity: 'low' } }, 'منخفضة', '#16a34a']
          ]
        },
        byShape: {
          statusBadges: { rows: { list: 'risks', status: 'status', statuses: [['open', 'مفتوحة', '#bf9650'], ['closed', 'مغلقة', '#788ca3']],
            tag: ['severity', [['critical', 'حرجة', '#c94b4b'], ['high', 'مرتفعة', '#e47a33'], ['medium', 'متوسطة', '#d5a524'], ['low', 'منخفضة', '#16a34a']]],
            order: ['severity', ['critical', 'high', 'medium', 'low']] } },
          pill: { rows: { fields: [[{ count: 'risks', where: { status: 'open' } }, 'مفتوحة', '#bf9650'], [{ diff: [{ count: 'risks' }, { count: 'risks', where: { status: 'open' } }] }, 'مغلقة', '#b7c5d3']] } },
          // السهم بلا بنود، فلا تحل رسالة «كل القيم صفر» محل رسالة غياب الشهر السابق.
          changeArrow: { rows: null }
        }
      }
    },
    // السهم لإجمالي الغرامات كما تجمعه الأداة: الشهر المسجل بلا مخالفات صفر، والمخالفة بلا مبلغ صفر.
    RK02: {
      shapes: ['lollipop', 'stack100', 'changeArrow'],
      data: {
        rows: { list: 'violations', value: 'fineAmount', note: 'مبالغ الغرامات بالريال', none: 'لا توجد مخالفات مسجلة' },
        byShape: { changeArrow: { value: { sum: ['violations', { first: ['fineAmount', 0] }], where: {} }, unit: 'ريال', rows: null } }
      }
    },
    // نسبة المعالجة = (مجموع الملاحظات − مجموع قيد المعالجة) ÷ مجموع الملاحظات، لكل الإدارات معاً.
    RK03: {
      shapes: ['tickRing', 'bullet', 'pill', 'lollipop', 'changeArrow'],
      data: {
        value: { ratio: [{ diff: [{ sum: ['departments', 'total'] }, { sum: ['departments', 'inProgress'] }] }, { sum: ['departments', 'total'] }] },
        unit: '%',
        byShape: {
          pill: { rows: { fields: [[{ diff: [{ sum: ['departments', 'total'] }, { sum: ['departments', 'inProgress'] }] }, 'مكتملة', '#2f855a'], [{ sum: ['departments', 'inProgress'] }, 'قيد المعالجة', '#e0a51b']] } },
          lollipop: { unit: '', rows: { list: 'departments', value: 'inProgress', note: 'عدد الملاحظات قيد المعالجة' } }
        }
      }
    },
    RK05: {
      shapes: ['stack100', 'halfDonut', 'statusFiles', 'lollipop', 'changeArrow'],
      data: {
        value: { add: [{ sum: ['departments', 'critical'] }, { sum: ['departments', 'medium'] }, { sum: ['departments', 'normal'] }] },
        rows: { fields: [[{ sum: ['departments', 'critical'] }, 'حرجة', '#d94a4a'], [{ sum: ['departments', 'medium'] }, 'متوسطة', '#e1aa13'], [{ sum: ['departments', 'normal'] }, 'عادية', '#a7d7f3']] },
        byShape: {
          stack100: { rows: { list: 'departments', parts: [['critical', 'حرجة', '#d94a4a'], ['medium', 'متوسطة', '#e1aa13'], ['normal', 'عادية', '#a7d7f3']] } },
          lollipop: { rows: { list: 'departments', value: { add: ['critical', 'medium', 'normal'] }, note: 'إجمالي الملاحظات في كل إدارة' } },
          changeArrow: { rows: null }
        }
      }
    },
    // نسبة الإغلاق الإجمالية للمصادر الثلاثة. الشريط المكدّس بالأعداد، فالمصدر بلا ملاحظات يظهر صفراً.
    RK21: {
      shapes: ['stack100', 'pill', 'tickRing', 'bullet', 'changeArrow'],
      data: {
        value: { ratio: [{ diff: [{ sum: ['sources', 'total'] }, { sum: ['sources', 'open'] }] }, { sum: ['sources', 'total'] }] },
        unit: '%',
        byShape: {
          stack100: { unit: '', rows: { list: 'sources', parts: [[{ diff: ['total', 'open'] }, 'مغلقة', '#2f855a'], ['open', 'مفتوحة', '#e0a51b']] } },
          pill: { rows: { fields: [[{ diff: [{ sum: ['sources', 'total'] }, { sum: ['sources', 'open'] }] }, 'مغلقة', '#2f855a'], [{ sum: ['sources', 'open'] }, 'مفتوحة', '#e0a51b']] } }
        }
      }
    },
    RK22: { shapes: ['waffle', 'pill', 'bullet', 'changeArrow'], data: { value: { ratio: ['met', 'total'] }, byShape: { pill: { rows: { fields: [['met', 'مستوفاة', '#508c99'], [{ diff: ['total', 'met'] }, 'غير مستوفاة', '#bf9650']] } } } } },
    RK23: { shapes: ['waffle', 'pill', 'bullet', 'changeArrow'], data: { value: { ratio: ['met', 'total'] }, byShape: { pill: { rows: { fields: [['met', 'مستوفاة', '#508c99'], [{ diff: ['total', 'met'] }, 'غير مستوفاة', '#bf9650']] } } } } },
    RK24: { shapes: ['waffle', 'pill', 'bullet', 'changeArrow'], data: { value: { ratio: ['met', 'total'] }, byShape: { pill: { rows: { fields: [['met', 'مستوفاة', '#508c99'], [{ diff: ['total', 'met'] }, 'غير مستوفاة', '#bf9650']] } } } } },
    // RK25 بلا سجل يخصه: متوسط نسب المعايير الثلاثة من سجلاتها للشهر نفسه، ونقص واحد منها يعني بلا قيمة.
    RK25: {
      shapes: ['arcs3', 'bullet', 'flag', 'changeArrow'],
      data: {
        whole: true,
        value: { div: [{ add: [{ of: 'RK22', value: { ratio: ['met', 'total'] } }, { of: 'RK23', value: { ratio: ['met', 'total'] } }, { of: 'RK24', value: { ratio: ['met', 'total'] } }] }, 3] },
        byShape: {
          arcs3: { rows: { fields: [[{ of: 'RK22', value: { ratio: ['met', 'total'] } }, 'الامتثال والالتزام', '#2e5a72'], [{ of: 'RK23', value: { ratio: ['met', 'total'] } }, 'الشفافية والإفصاح', '#508c99'], [{ of: 'RK24', value: { ratio: ['met', 'total'] } }, 'السلامة المالية', '#bf9650']] } }
        }
      }
    },
    RK26: { shapes: ['liquid', 'flag', 'pill', 'changeArrow'], data: { value: { ratio: ['uploaded', 'required'] }, byShape: { pill: { rows: { fields: [['uploaded', 'مرفوعة', '#508c99'], [{ diff: ['required', 'uploaded'] }, 'غير مرفوعة', '#bf9650']] } } } } },
    RK27: { shapes: ['peopleRow', 'flag', 'bullet', 'changeArrow'], data: { value: 'members' } },
    RK29: { shapes: ['pill', 'bullet', 'changeArrow'], data: { value: { ratio: ['updated', 'mandatory'] }, byShape: { pill: { rows: { fields: [['updated', 'محدّثة', '#508c99'], [{ diff: ['mandatory', 'updated'] }, 'غير محدّثة', '#bf9650']] } } } } },
    // ===== نهاية SH-RK =====

    // ===== SH-SS: الموارد والخدمات المشتركة =====
    // SS07 أسماء وتواريخ انتهاء بلا قيم، فيبقى جدولاً.
    // noPrevious في SS02 وSS03 وSS08: سطر «القياس السابق» يعرض قيمة واحدة من قيمها أو بوحدة مختلطة، فيُخفى مع الأشكال الجديدة (باعتماد عبدالرحمن).
    SS01: {
      shapes: ['butterfly', 'lollipop', 'peopleRow', 'changeArrow'],
      data: {
        value: { sum: ['units', 'headcount'] },
        unit: 'موظف',
        rows: { list: 'units', value: 'headcount', second: 'grossPayroll', valueLabel: 'الموظفون', secondLabel: 'الرواتب / ريال', note: 'عدد الموظفين في كل وحدة' },
        // السهم وصف الأشخاص للإجمالي، فبلا بنود.
        byShape: { peopleRow: { rows: null }, changeArrow: { rows: null } }
      }
    },
    SS02: { shapes: ['pill'], noPrevious: true, data: { rows: { fields: [['hires', 'التعيينات', '#508c99'], ['leavers', 'المغادرون', '#bf9650']] } } },
    SS03: { shapes: ['changeArrow'], noPrevious: true, data: { value: 'increaseAmount', unit: 'ريال' } },
    SS04: { shapes: ['liquid', 'flag', 'waffle'], data: { value: { ratio: ['digitizedProcedures', 'eligibleProcedures'] } } },
    SS05: { shapes: ['bullet', 'changeArrow'], data: { value: 'overtimeAmount' } },
    SS06: { shapes: ['bullet', 'changeArrow'], data: { value: 'cost' } },
    SS08: {
      shapes: ['statusFiles', 'halfDonut', 'stack100'],
      noPrevious: true,
      data: { rows: { fields: [['valid', 'سارية', '#16a34a'], ['expiring', 'خلال 30 يوماً', '#d5a524'], ['expired', 'منتهية', '#c94b4b']] } }
    },
    // السهم لعدد المخالفات (count): الشهر المسجل بلا مخالفات صفر كما تعرضه الأداة.
    SS09: {
      shapes: ['lollipop', 'stack100', 'changeArrow'],
      data: {
        value: { count: 'violations' },
        unit: 'مخالفة',
        byShape: {
          lollipop: { unit: 'ريال', rows: { list: 'violations', value: 'amount', note: 'قيمة الغرامات بالريال', none: 'لا توجد مخالفات جديدة' } },
          stack100: { unit: 'ريال', rows: { list: 'violations', value: 'amount', none: 'لا توجد مخالفات جديدة' } }
        }
      }
    },
    // إحصائية بلا مستهدف: الموازنة مخطط، فالانحراف عنها يصلح ولا يصلح شريط الهدف. وإن تجاوزت المشتريات الموازنة لا تُرسم الكبسولة.
    SS10: {
      shapes: ['pill', 'deviation', 'changeArrow'],
      data: {
        value: 'amount',
        unit: 'ريال',
        byShape: {
          pill: { rows: { fields: [['amount', 'المشتريات / ريال', '#508c99'], [{ diff: ['budget', 'amount'] }, 'المتبقي من الموازنة / ريال', '#b7c5d3']] } },
          deviation: { rows: { fields: [['amount', 'المشتريات عن الموازنة / ريال', '', 'budget']] } }
        }
      }
    },
    SS11: {
      shapes: ['waffle', 'tickRing', 'statusFiles', 'bullet'],
      data: {
        value: { ratio: ['compliantOrders', 'eligibleOrders'] },
        rows: { fields: [['compliantOrders', 'أوامر مستوفية', '#508c99'], [{ diff: ['eligibleOrders', 'compliantOrders'] }, 'غير مستوفية', '#bf9650']] }
      }
    },
    // بلا أشكال الأجزاء: نسبها من مجموع الأصناف الخمسة، لا من المشتريات كلها.
    SS12: { shapes: ['lollipop'], data: { rows: { list: 'items', value: 'value', note: 'القيم بالريال' } } },
    SS13: {
      shapes: ['pill', 'tickRing', 'bullet'],
      data: {
        value: { ratio: ['paidAgainstDue', 'dueTotal'] },
        rows: { fields: [['paidAgainstDue', 'المسدد / ريال', '#508c99'], [{ diff: ['dueTotal', 'paidAgainstDue'] }, 'غير المسدد / ريال', '#bf9650']] }
      }
    },
    SS14: {
      shapes: ['statusFiles', 'tickRing', 'bullet'],
      data: {
        value: { ratio: ['successful', 'scheduled'] },
        rows: { fields: [['successful', 'ناجحة', '#508c99'], [{ diff: ['scheduled', 'successful'] }, 'غير ناجحة', '#bf9650']] }
      }
    },
    // ===== نهاية SH-SS =====

    // ===== SH-BN: المستفيدون والتطوع =====
    // بلا أشكال جديدة، فيبقيان كما هما (جولة 2026-12-29):
    // وBN07 قيمتان بوحدتين وسطر «القياس السابق» يظهر معه فارغاً، وBN08 حاصل ضرب من سجلين.
    BN01: { shapes: ['bullet', 'peopleRow', 'changeArrow', 'flag'], data: { value: 'beneficiaries' } },
    BN02: { shapes: ['stars', 'tickRing', 'bullet'], data: { value: 'satisfaction' } },
    BN03: { shapes: ['bullet', 'changeArrow'], data: { value: { div: ['totalDays', 'requests'] }, zeroBase: ['requests', 'لا طلبات معالجة هذا الشهر، فلا متوسط.'] } },
    // القمع يعرض الأعداد لا النسبة، فبلا وحدة.
    BN04: {
      shapes: ['peopleRow', 'pill', 'flowFunnel', 'bullet'],
      data: {
        value: { ratio: ['empowered', 'targeted'] },
        rows: { fields: [['empowered', 'تحولوا إلى التمكين', '#508c99'], [{ diff: ['targeted', 'empowered'] }, 'لم يتحولوا بعد', '#bf9650']] },
        byShape: { flowFunnel: { unit: '', rows: { fields: [['targeted', 'المستهدفون بالتمكين'], ['empowered', 'المتحولون']] } } }
      }
    },
    // الفئة قد تتكرر في أكثر من منطقة، فالاسم منهما معاً كما في أعمدة المؤشر وحلقته.
    // بلا الوردة: يُقص مفتاحها مع هذه الأسماء، ومع أقل من ثلاثة بنود تكتب «لم تُدخل بيانات».
    BN05: {
      shapes: ['lollipop', 'stack100'],
      data: { rows: { list: 'items', label: ['name', 'region'], value: 'count', note: 'عدد المستفيدين', none: 'لا توجد بيانات توزيع مسجلة' } }
    },
    BN06: {
      shapes: ['pill', 'statusFiles', 'waffle'],
      data: {
        value: { ratio: ['accepted', 'studied'] },
        rows: { fields: [['accepted', 'مقبولة', '#508c99'], [{ diff: ['studied', 'accepted'] }, 'غير مقبولة', '#b7c5d3']] }
      }
    },
    BN09: {
      shapes: ['peopleRow', 'pill', 'waffle', 'bullet'],
      data: {
        value: { ratio: ['retained', 'startVolunteers'] },
        rows: { fields: [['retained', 'مستمرون', '#508c99'], [{ diff: ['startVolunteers', 'retained'] }, 'غير مستمرين', '#bf9650']] }
      }
    },
    BN10: {
      shapes: ['liquid', 'statusFiles', 'flag', 'bullet'],
      data: {
        value: { ratio: ['filled', 'published'] },
        rows: { fields: [['filled', 'مشغولة', '#508c99'], [{ diff: ['published', 'filled'] }, 'شاغرة', '#bf9650']] }
      }
    },
    BN11: { shapes: ['stars', 'tickRing', 'bullet'], data: { value: 'satisfaction' } },
    // ===== نهاية SH-BN =====
  };
}

function shapeLinked_(code) {
  const link = shapeLinks_()[code];
  // الخادم يقبل أشكال القطاعين للرمز؛ والصفحة لا تعرض إلا أشكال قطاع المنشأة.
  return link ? (link.shapes || []).concat((link.nonprofit || {}).shapes || []) : [];
}


// ---- TenantLock.js ----
/**
 * قفل لكل منشأة ولكل نوع من البيانات.
 *
 * المشكلة: LockService.getScriptLock() قفل واحد لكل المنصة، فكانت عمليات الحفظ
 * في كل المنشآت تنتظر بعضها، وتتعثر خدمة القفل عند كثرة الطلبات المتزامنة.
 *
 * الحل: نحجز «قفل المنشأة» في CacheService. لا نمسك قفل Google العام إلا لجزء من
 * الثانية لفحص الحجز وتسجيله، ثم نتركه فوراً. لكل منشأة ولكل مورد مفتاح مستقل، فلا
 * ينتظر عميل عميلاً آخر، ولا ينتظر حفظ القيم حفظ الإعدادات.
 *
 * الواجهة مطابقة لقفل Google: waitLock(ms) و tryLock(ms) و releaseLock() و hasLock().
 * القفل قابل للدخول المتداخل داخل التنفيذ نفسه، ويُفك تلقائياً بعد TENANT_LOCK_TTL_ ثانية
 * إن توقف التنفيذ قبل تحريره.
 */
var TENANT_LOCK_TTL_ = 45;
var TENANT_LOCK_HELD_ = {};
var TENANT_LOCK_BUSY_MESSAGE_ = 'يجري حفظ آخر الآن، أعد المحاولة بعد ثوانٍ.';

function tenantLock_(resource) {
  var tenant = '';
  try { tenant = authCurrentTenant_(); } catch (e) { tenant = ''; }
  var key = 'TLOCK_' + (tenant || 'GLOBAL') + '_' + String(resource || 'default').replace(/[^A-Za-z0-9_-]/g, '');
  var owned = false;

  function acquire(timeoutMs) {
    if (TENANT_LOCK_HELD_[key]) {          // دخول متداخل داخل التنفيذ نفسه
      TENANT_LOCK_HELD_[key].depth++;
      owned = true;
      return true;
    }
    var cache = CacheService.getScriptCache();
    var token = Utilities.getUuid();
    var deadline = Date.now() + Math.max(0, Number(timeoutMs) || 0);
    var pause = 100;
    while (true) {
      var global = LockService.getScriptLock();
      if (global.tryLock(5000)) {
        var got = false;
        try {
          if (!cache.get(key)) {
            cache.put(key, token, TENANT_LOCK_TTL_);
            got = true;
          }
        } finally {
          global.releaseLock();
        }
        if (got) {
          TENANT_LOCK_HELD_[key] = { token: token, depth: 1 };
          owned = true;
          return true;
        }
      }
      if (Date.now() >= deadline) return false;
      Utilities.sleep(pause);
      pause = Math.min(pause * 2, 800);
    }
  }

  return {
    tryLock: function (timeoutMs) { return acquire(timeoutMs); },
    waitLock: function (timeoutMs) {
      if (!acquire(timeoutMs)) throw new Error(TENANT_LOCK_BUSY_MESSAGE_);
    },
    hasLock: function () { return owned && !!TENANT_LOCK_HELD_[key]; },
    releaseLock: function () {
      if (!owned) return;
      owned = false;
      var held = TENANT_LOCK_HELD_[key];
      if (!held) return;
      held.depth--;
      if (held.depth > 0) return;
      delete TENANT_LOCK_HELD_[key];
      try {
        var cache = CacheService.getScriptCache();
        if (cache.get(key) === held.token) cache.remove(key);
      } catch (e) {}
    }
  };
}


return function (expr) { return eval(expr); };
};
