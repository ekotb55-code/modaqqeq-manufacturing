/**
 * مدقق للتصنيع — كود السيرفر
 * البيانات في نفس جوجل شيت. التابات الجديدة كلها بتبدأ بـ «م_»
 * والتابات القديمة بتاعة AppSheet مش بتتلمس.
 */

var SH = {
  ITEMS: 'م_الأصناف',
  BOM: 'م_الريسبي',
  ORDERS: 'م_أوامر_التصنيع',
  LINES: 'م_سطور_الأوامر',
  ISSUE: 'م_الصرف',
  SETTINGS: 'م_الإعدادات'
};

var HEAD = {
  ITEMS: ['كود_الصنف', 'اسم_الصنف', 'نوع_الصنف', 'وحدة_القياس', 'يظهر', 'آخر_تعديل'],
  BOM: ['كود_المنتج', 'كمية_الناتج', 'كود_الخامة', 'الكمية', 'اسم_غير_مربوط'],
  ORDERS: ['رقم_الأمر', 'التاريخ', 'الحالة', 'ملاحظات', 'أنشأه', 'تاريخ_الإنشاء', 'آخر_تعديل', 'عدله'],
  LINES: ['رقم_الأمر', 'كود_المنتج', 'الكمية_المطلوبة', 'الكمية_المنتجة'],
  ISSUE: ['رقم_الأمر', 'كود_الصنف', 'النوع', 'الكمية_المحسوبة', 'الكمية_المصروفة'],
  SETTINGS: ['المفتاح', 'القيمة']
};

var ITEM_TYPES = ['خامات', 'مواد تعبئة و تغليف', 'منتجات وسيطة', 'منتج نهائي'];
var STATUSES = ['جديد', 'تم الصرف', 'تم الإنتاج', 'ملغي'];

/* ===================== فتح التطبيق ===================== */

var APP_URL = 'https://ekotb55-code.github.io/modaqqeq-manufacturing/';

function doGet() {
  return HtmlService.createHtmlOutput('<div dir="rtl" style="font-family:Tahoma;padding:40px;text-align:center">تطبيق مدقق للتصنيع اتنقل هنا:<br><br><a href="' + APP_URL + '" target="_top">' + APP_URL + '</a></div>')
    .setTitle('مدقق للتصنيع');
}

/** مدخل الطلبات اللي جاية من التطبيق على GitHub */
var API_FNS = ['api_load', 'api_saveItem', 'api_saveRecipe', 'api_linkUnmatched', 'api_saveOrder', 'mfg_config', 'mfg_saveConfig', 'mfg_setPin', 'mfg_hasPin', 'mfg_state', 'mfg_savePlan', 'mfg_deletePlan', 'mfg_step', 'mfg_whoami', 'mfg_staffPins', 'mfg_recv', 'mfg_recvDecide',
  'api_issueOrder', 'api_produceOrder', 'api_cancelOrder', 'api_getIssues', 'api_saveSettings'];

function doPost(e) {
  var out;
  try {
    var req = JSON.parse(e.postData.contents);
    if (API_FNS.indexOf(req.fn) < 0) throw new Error('طلب مش معروف.');
    out = { ok: true, data: globalThis[req.fn].apply(null, req.args || []) };
  } catch (err) {
    var msg = String((err && err.message) || err);
    if (/[A-Za-z]{3,}/.test(msg)) msg = 'حصلت مشكلة في الاتصال بالسيستم. جرّب تاني، ولو اتكررت كلّم الدعم الفني.';
    out = { ok: false, error: msg };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('مدقق للتصنيع')
    .addItem('تجهيز التطبيق (أول مرة بس)', 'تجهيز_التطبيق')
    .addToUi();
}

/* ===================== أدوات عامة ===================== */

function ss_() { return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SSID')); }

function sheet_(name) {
  var sh = ss_().getSheetByName(name);
  if (!sh) throw new Error('التاب «' + name + '» مش موجود. شغّل «تجهيز التطبيق» الأول.');
  return sh;
}

function rows_(name) {
  var sh = sheet_(name);
  var last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
}

function clean_(s) { return String(s == null ? '' : s).replace(/\s+/g, ' ').trim(); }

function num_(v) {
  if (typeof v === 'number') return v;
  var s = String(v == null ? '' : v).trim()
    .replace(/[٠-٩]/g, function (d) { return '٠١٢٣٤٥٦٧٨٩'.indexOf(d); })
    .replace('٫', '.').replace(/,/g, '');
  var n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}

function now_() { return Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyyy-MM-dd HH:mm:ss'); }

function dateStr_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Africa/Cairo', 'yyyy-MM-dd');
  var s = clean_(v);
  var m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  return s.slice(0, 10);
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('في جهاز تاني بيحفظ دلوقتي. استنى ثواني وجرّب تاني.');
  try { return fn(); } finally { lock.releaseLock(); }
}

function settingsMap_() {
  var m = {};
  rows_(SH.SETTINGS).forEach(function (r) { m[clean_(r[0])] = r[1]; });
  return m;
}

function setSetting_(key, value) {
  var sh = sheet_(SH.SETTINGS);
  var data = rows_(SH.SETTINGS);
  for (var i = 0; i < data.length; i++) {
    if (clean_(data[i][0]) === key) { sh.getRange(i + 2, 2).setValue(value); return; }
  }
  sh.appendRow([key, value]);
}

function checkPin_(pin) {
  var real = clean_(settingsMap_()['الرقم_السري']);
  if (real && clean_(pin) !== real) throw new Error('الرقم السري غلط.');
}

/* ===================== التجهيز ونقل البيانات القديمة ===================== */

function تجهيز_التطبيق() {
  var ss = ss_();
  PropertiesService.getScriptProperties().setProperty('SSID', ss.getId());
  if (ss.getSheetByName(SH.ITEMS)) {
    throw new Error('التطبيق متجهز قبل كده (تاب «' + SH.ITEMS + '» موجود). مش هنعيد النقل علشان البيانات ما تتكررش.');
  }

  function mk(name, head) {
    var sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#1e3a8a').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.setRightToLeft(true);
    return sh;
  }

  var shItems = mk(SH.ITEMS, HEAD.ITEMS);
  var shBom = mk(SH.BOM, HEAD.BOM);
  var shOrders = mk(SH.ORDERS, HEAD.ORDERS);
  var shLines = mk(SH.LINES, HEAD.LINES);
  mk(SH.ISSUE, HEAD.ISSUE);
  var shSet = mk(SH.SETTINGS, HEAD.SETTINGS);

  // الأعمدة اللي فيها أكواد تفضل نص علشان ما تتحولش لأرقام أو تواريخ
  shOrders.getRange('A:A').setNumberFormat('@');
  shOrders.getRange('B:B').setNumberFormat('@');
  shOrders.getRange('F:G').setNumberFormat('@');
  shItems.getRange('F:F').setNumberFormat('@');
  shLines.getRange('A:A').setNumberFormat('@');
  sheet_(SH.ISSUE).getRange('A:A').setNumberFormat('@');

  shSet.getRange(2, 1, 4, 2).setValues([
    ['اسم_المصنع', 'نيش'],
    ['الرقم_السري', ''],
    ['آخر_رقم_أمر', 1000],
    ['اللوجو', '']
  ]);

  var t = now_();
  var report = [];

  // 1) الأصناف
  var nameToCode = {};
  var oldItems = ss.getSheetByName('Items');
  var itemRows = [];
  if (oldItems && oldItems.getLastRow() > 1) {
    oldItems.getRange(2, 1, oldItems.getLastRow() - 1, 5).getValues().forEach(function (r) {
      var code = num_(r[0]);
      var name = clean_(r[1]);
      if (!code || !name) return;
      var type = clean_(r[2]);
      if (ITEM_TYPES.indexOf(type) < 0) type = type.indexOf('وسيط') >= 0 ? 'منتجات وسيطة' : (type.indexOf('نهائي') >= 0 ? 'منتج نهائي' : (type.indexOf('تغليف') >= 0 ? 'مواد تعبئة و تغليف' : 'خامات'));
      var show = clean_(r[4]) === 'يظهر';
      itemRows.push([code, name, type, clean_(r[3]), show, t]);
      nameToCode[name] = code;
    });
  }
  if (itemRows.length) shItems.getRange(2, 1, itemRows.length, HEAD.ITEMS.length).setValues(itemRows);
  report.push('الأصناف: ' + itemRows.length);

  // 2) الريسبي (من أسامي لأكواد)
  var oldBom = ss.getSheetByName('BOM');
  var bomRows = [];
  var unmatched = {};
  if (oldBom && oldBom.getLastRow() > 1) {
    var headerOut = {};
    oldBom.getRange(2, 1, oldBom.getLastRow() - 1, 5).getValues().forEach(function (r) {
      var parent = clean_(r[1]);
      var child = clean_(r[3]);
      if (!parent || !child) return;
      var pCode = nameToCode[parent];
      if (!pCode) { unmatched['(منتج) ' + parent] = 1; return; }
      var out = num_(r[2]) || 1;
      if (!headerOut[pCode]) headerOut[pCode] = out;
      var qty = num_(r[4]) * headerOut[pCode] / out; // توحيد على كمية ناتج واحدة لكل منتج
      var cCode = nameToCode[child];
      if (!cCode) unmatched[child] = 1;
      bomRows.push([pCode, headerOut[pCode], cCode || '', qty, cCode ? '' : child]);
    });
  }
  if (bomRows.length) shBom.getRange(2, 1, bomRows.length, HEAD.BOM.length).setValues(bomRows);
  report.push('سطور الريسبي: ' + bomRows.length);
  var um = Object.keys(unmatched);
  if (um.length) report.push('أسامي مش مربوطة (هتظهر في التطبيق تربطها): ' + um.join(' ، '));

  // 3) أوامر التصنيع القديمة
  var oldOrders = ss.getSheetByName('Production_Orders');
  var oRows = [], lRows = [];
  if (oldOrders && oldOrders.getLastRow() > 1) {
    oldOrders.getRange(2, 1, oldOrders.getLastRow() - 1, 5).getValues().forEach(function (r) {
      var id = clean_(r[0]);
      if (!id) return;
      oRows.push([id, dateStr_(r[1]), 'جديد', 'منقول من التطبيق القديم', 'التطبيق القديم', t, t, '']);
      lRows.push([id, num_(r[2]), num_(r[3]), '']);
    });
  }
  if (oRows.length) {
    shOrders.getRange(2, 1, oRows.length, HEAD.ORDERS.length).setValues(oRows);
    shLines.getRange(2, 1, lRows.length, HEAD.LINES.length).setValues(lRows);
  }
  report.push('أوامر التصنيع: ' + oRows.length);

  var msg = 'تم تجهيز التطبيق ✔\n' + report.join('\n');
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { Logger.log(msg); }
  return msg;
}

/* ===================== تحميل البيانات ===================== */

function api_load(pin) {
  checkPin_(pin);
  var st = settingsMap_();
  var items = rows_(SH.ITEMS).filter(function (r) { return r[0] !== ''; }).map(function (r) {
    return { code: num_(r[0]), name: clean_(r[1]), type: clean_(r[2]), unit: clean_(r[3]), show: r[4] === true || clean_(r[4]) === 'TRUE' };
  });
  var bom = rows_(SH.BOM).filter(function (r) { return r[0] !== ''; }).map(function (r) {
    return { p: num_(r[0]), out: num_(r[1]) || 1, c: r[2] === '' ? null : num_(r[2]), q: num_(r[3]), un: clean_(r[4]) };
  });
  var lines = {};
  rows_(SH.LINES).forEach(function (r) {
    var id = clean_(r[0]);
    if (!id) return;
    (lines[id] = lines[id] || []).push({ code: num_(r[1]), qty: num_(r[2]), made: r[3] === '' ? null : num_(r[3]) });
  });
  var orders = rows_(SH.ORDERS).filter(function (r) { return clean_(r[0]); }).map(function (r) {
    var id = clean_(r[0]);
    return {
      id: id, date: dateStr_(r[1]), status: clean_(r[2]), note: clean_(r[3]),
      by: clean_(r[4]), created: clean_(r[5]), ver: clean_(r[6]), editedBy: clean_(r[7]),
      lines: lines[id] || []
    };
  });
  return {
    factory: clean_(st['اسم_المصنع']) || 'المصنع',
    logo: String(st['اللوجو'] || ''),
    hasPin: !!clean_(st['الرقم_السري']),
    items: items, bom: bom, orders: orders, types: ITEM_TYPES, statuses: STATUSES,
    serverTime: now_()
  };
}

/* ===================== الأصناف ===================== */

function api_saveItem(pin, item, user) {
  checkPin_(pin);
  return withLock_(function () {
    var sh = sheet_(SH.ITEMS);
    var data = rows_(SH.ITEMS);
    var name = clean_(item.name);
    if (!name) throw new Error('اكتب اسم الصنف.');
    if (ITEM_TYPES.indexOf(item.type) < 0) throw new Error('اختار نوع الصنف.');
    if (!clean_(item.unit)) throw new Error('اكتب وحدة القياس.');
    var maxCode = 0, rowIdx = -1;
    for (var i = 0; i < data.length; i++) {
      var c = num_(data[i][0]);
      if (c > maxCode) maxCode = c;
      if (item.code && c === num_(item.code)) rowIdx = i;
      else if (clean_(data[i][1]) === name) throw new Error('في صنف تاني بنفس الاسم (كود ' + c + ').');
    }
    var code = item.code ? num_(item.code) : maxCode + 1;
    var row = [code, name, item.type, clean_(item.unit), !!item.show, now_()];
    if (rowIdx >= 0) sh.getRange(rowIdx + 2, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
    return { code: code, name: name, type: item.type, unit: clean_(item.unit), show: !!item.show };
  });
}

/* ===================== الريسبي ===================== */

function api_saveRecipe(pin, productCode, outQty, rowsIn, user) {
  checkPin_(pin);
  productCode = num_(productCode);
  outQty = num_(outQty);
  if (!productCode) throw new Error('اختار المنتج.');
  if (!(outQty > 0)) throw new Error('كمية الناتج لازم تكون أكبر من صفر.');
  var seen = {};
  var clean = (rowsIn || []).map(function (r) {
    var c = num_(r.c), q = num_(r.q);
    if (!c) throw new Error('في سطر في الريسبي من غير خامة.');
    if (c === productCode) throw new Error('المنتج ما ينفعش يدخل في الريسبي بتاعته.');
    if (!(q > 0)) throw new Error('كل كميات الريسبي لازم تكون أكبر من صفر.');
    if (seen[c]) throw new Error('في خامة متكررة في الريسبي. اجمعها في سطر واحد.');
    seen[c] = 1;
    return [productCode, outQty, c, q, ''];
  });
  return withLock_(function () {
    var sh = sheet_(SH.BOM);
    var data = rows_(SH.BOM);
    var keep = data.filter(function (r) { return num_(r[0]) !== productCode && r[0] !== ''; });
    var all = keep.concat(clean);
    // كشف الدوران (منتج جواه منتج جواه نفس المنتج)
    var g = {};
    all.forEach(function (r) { if (r[2] !== '') (g[num_(r[0])] = g[num_(r[0])] || []).push(num_(r[2])); });
    var state = {};
    function dfs(n) {
      if (state[n] === 1) throw new Error('الريسبي دي هتعمل دايرة (منتج بيدخل في نفسه من خلال منتج تاني). راجع المنتجات الوسيطة.');
      if (state[n] === 2) return;
      state[n] = 1;
      (g[n] || []).forEach(dfs);
      state[n] = 2;
    }
    dfs(productCode);
    sh.getRange(2, 1, Math.max(data.length, 1), HEAD.BOM.length).clearContent();
    if (all.length) sh.getRange(2, 1, all.length, HEAD.BOM.length).setValues(all);
    return true;
  });
}

/** ربط اسم قديم مش مربوط بصنف موجود — في كل الريسبيهات مرة واحدة */
function api_linkUnmatched(pin, name, code) {
  checkPin_(pin);
  code = num_(code);
  if (!code) throw new Error('اختار الصنف.');
  return withLock_(function () {
    var sh = sheet_(SH.BOM);
    var data = rows_(SH.BOM);
    var n = 0;
    for (var i = 0; i < data.length; i++) {
      if (data[i][2] === '' && clean_(data[i][4]) === clean_(name)) {
        sh.getRange(i + 2, 3).setValue(code);
        sh.getRange(i + 2, 5).setValue('');
        n++;
      }
    }
    return n;
  });
}

/* ===================== أوامر التصنيع ===================== */

function findOrder_(id) {
  var data = rows_(SH.ORDERS);
  for (var i = 0; i < data.length; i++) if (clean_(data[i][0]) === id) return { idx: i, row: data[i] };
  return null;
}

function checkVer_(found, ver) {
  if (clean_(found.row[6]) !== clean_(ver)) {
    throw new Error('الأمر ده اتعدل من جهاز تاني' + (clean_(found.row[7]) ? ' (' + clean_(found.row[7]) + ')' : '') + '. اضغط «تحديث» وراجعه تاني.');
  }
}

function replaceLines_(sheetName, id, newRows, width) {
  var sh = sheet_(sheetName);
  var data = rows_(sheetName);
  var keep = data.filter(function (r) { return clean_(r[0]) && clean_(r[0]) !== id; });
  var all = keep.concat(newRows);
  if (data.length) sh.getRange(2, 1, data.length, width).clearContent();
  if (all.length) sh.getRange(2, 1, all.length, width).setValues(all);
}

function api_saveOrder(pin, order, user) {
  checkPin_(pin);
  var lines = (order.lines || []).filter(function (l) { return num_(l.code) && num_(l.qty) > 0; });
  if (!lines.length) throw new Error('ضيف منتج واحد على الأقل بكمية أكبر من صفر.');
  var seen = {};
  lines.forEach(function (l) { if (seen[l.code]) throw new Error('في منتج متكرر في الأمر.'); seen[l.code] = 1; });
  if (!order.date) throw new Error('اختار تاريخ الأمر.');
  return withLock_(function () {
    var sh = sheet_(SH.ORDERS);
    var t = now_();
    var id = clean_(order.id);
    if (id) {
      var f = findOrder_(id);
      if (!f) throw new Error('الأمر ده مش موجود. يمكن اتمسح من جهاز تاني.');
      checkVer_(f, order.ver);
      if (clean_(f.row[2]) !== 'جديد') throw new Error('الأمر ده اتصرف خلاص، مينفعش يتعدل.');
      sh.getRange(f.idx + 2, 1, 1, HEAD.ORDERS.length).setValues([[id, order.date, 'جديد', clean_(order.note), f.row[4], f.row[5], t, clean_(user)]]);
    } else {
      var n = num_(settingsMap_()['آخر_رقم_أمر']) + 1;
      setSetting_('آخر_رقم_أمر', n);
      id = String(n);
      sh.appendRow([id, order.date, 'جديد', clean_(order.note), clean_(user), t, t, clean_(user)]);
    }
    replaceLines_(SH.LINES, id, lines.map(function (l) { return [id, num_(l.code), num_(l.qty), '']; }), HEAD.LINES.length);
    return { id: id, ver: t };
  });
}

/** تأكيد الصرف: بيتحفظ المحسوب وقتها والمصروف فعلًا (لقطة ثابتة حتى لو الريسبي اتغيرت بعدين) */
function api_issueOrder(pin, id, ver, issueRows, user) {
  checkPin_(pin);
  return withLock_(function () {
    var f = findOrder_(id);
    if (!f) throw new Error('الأمر ده مش موجود.');
    checkVer_(f, ver);
    if (clean_(f.row[2]) !== 'جديد') throw new Error('الأمر ده اتصرف قبل كده.');
    var rows = (issueRows || []).map(function (r) {
      return [id, num_(r.code), clean_(r.kind), num_(r.calc), num_(r.actual)];
    });
    if (!rows.length) throw new Error('مفيش خامات تتصرف للأمر ده. راجع الريسبي.');
    replaceLines_(SH.ISSUE, id, rows, HEAD.ISSUE.length);
    var t = now_();
    sheet_(SH.ORDERS).getRange(f.idx + 2, 3).setValue('تم الصرف');
    sheet_(SH.ORDERS).getRange(f.idx + 2, 7, 1, 2).setValues([[t, clean_(user)]]);
    return { ver: t };
  });
}

function api_produceOrder(pin, id, ver, made, user) {
  checkPin_(pin);
  return withLock_(function () {
    var f = findOrder_(id);
    if (!f) throw new Error('الأمر ده مش موجود.');
    checkVer_(f, ver);
    if (clean_(f.row[2]) !== 'تم الصرف') throw new Error('لازم الأمر يتصرف الأول قبل تسجيل الإنتاج.');
    var sh = sheet_(SH.LINES);
    var data = rows_(SH.LINES);
    for (var i = 0; i < data.length; i++) {
      if (clean_(data[i][0]) !== id) continue;
      var code = num_(data[i][1]);
      if (made[code] == null || made[code] === '') throw new Error('اكتب الكمية المنتجة لكل المنتجات.');
      sh.getRange(i + 2, 4).setValue(num_(made[code]));
    }
    var t = now_();
    sheet_(SH.ORDERS).getRange(f.idx + 2, 3).setValue('تم الإنتاج');
    sheet_(SH.ORDERS).getRange(f.idx + 2, 7, 1, 2).setValues([[t, clean_(user)]]);
    return { ver: t };
  });
}

function api_cancelOrder(pin, id, ver, user) {
  checkPin_(pin);
  return withLock_(function () {
    var f = findOrder_(id);
    if (!f) throw new Error('الأمر ده مش موجود.');
    checkVer_(f, ver);
    if (clean_(f.row[2]) === 'تم الإنتاج') throw new Error('الأمر ده اتنتج خلاص، مينفعش يتلغي.');
    var t = now_();
    sheet_(SH.ORDERS).getRange(f.idx + 2, 3).setValue('ملغي');
    sheet_(SH.ORDERS).getRange(f.idx + 2, 7, 1, 2).setValues([[t, clean_(user)]]);
    return { ver: t };
  });
}

/** الصرف المحفوظ — لأمر واحد أو لمجموعة أوامر (للتقارير) */
function api_getIssues(pin, ids) {
  checkPin_(pin);
  var want = {};
  (ids || []).forEach(function (i) { want[clean_(i)] = 1; });
  var out = {};
  rows_(SH.ISSUE).forEach(function (r) {
    var id = clean_(r[0]);
    if (!want[id]) return;
    (out[id] = out[id] || []).push({ code: num_(r[1]), kind: clean_(r[2]), calc: num_(r[3]), actual: num_(r[4]) });
  });
  return out;
}

/* ===================== الإعدادات ===================== */

function api_saveSettings(pin, s) {
  checkPin_(pin);
  return withLock_(function () {
    if (s.factory != null) setSetting_('اسم_المصنع', clean_(s.factory));
    if (s.logo != null) {
      if (String(s.logo).length > 49000) throw new Error('صورة اللوجو كبيرة. اختار صورة أصغر.');
      setSetting_('اللوجو', String(s.logo));
    }
    if (s.newPin != null) setSetting_('الرقم_السري', clean_(s.newPin));
    return true;
  });
}

/* =====================================================================
 * الربط بسيستم نيش مدقق (POS) — خطط الإنتاج ومراحلها
 * الشاشة مش بتكلّم السيستم مباشرة؛ السكربت ده بيكلّمه بالنيابة عنها.
 * ===================================================================== */

var SH_PLANS = 'م_خطط_الإنتاج';
var PLAN_HEAD = ['رقم_الخطة', 'التاريخ', 'الحالة', 'البيانات', 'آخر_تعديل', 'عدله'];
var WH_KEYS = { raw: 'WH_RAW', hall: 'WH_HALL', inter: 'WH_INTER', fin: 'WH_FINAL' };

function props_() { return PropertiesService.getScriptProperties(); }

/** الأدوار: الإدارة (الرقم السري الأساسي) • الشيف • أمين المخزن — كل واحد برقمه */
function roleOf_(pin) {
  var m = settingsMap_(), p = clean_(pin);
  var admin = clean_(m['الرقم_السري']);
  if (!admin) throw new Error('لازم تحط رقم سري للتصنيع الأول من «إعدادات التصنيع».');
  if (p && p === admin) return 'admin';
  if (p && p === clean_(m['رقم_الشيف'])) return 'chef';
  if (p && p === clean_(m['رقم_أمين_المخزن'])) return 'keeper';
  throw new Error('الرقم السري غلط.');
}
function checkRole_(pin, roles) {
  var r = roleOf_(pin);
  if (roles.indexOf(r) < 0) throw new Error('الحساب ده مش مسموح له بالعملية دي.');
  return r;
}
/** أي حاجة فيها ربط بالسيستم أو تعديل في الخطط: للإدارة بس */
function checkMfgPin_(pin) { checkRole_(pin, ['admin']); }

function mfg_whoami(pin) { return roleOf_(pin); }

/** أرقام الشيف وأمين المخزن (الإدارة بس) */
function mfg_staffPins(pin, chef, keeper) {
  checkMfgPin_(pin);
  var m = settingsMap_(), admin = clean_(m['الرقم_السري']);
  chef = clean_(chef); keeper = clean_(keeper);
  [[chef, 'الشيف'], [keeper, 'أمين المخزن']].forEach(function (x) {
    if (x[0] && (x[0].length < 4 || !/^\d+$/.test(x[0]))) throw new Error('رقم ' + x[1] + ' لازم يكون 4 أرقام أو أكتر.');
    if (x[0] && x[0] === admin) throw new Error('رقم ' + x[1] + ' لازم يبقى مختلف عن رقم الإدارة.');
  });
  if (chef && chef === keeper) throw new Error('رقم الشيف ورقم أمين المخزن لازم يبقوا مختلفين.');
  return withLock_(function () {
    if (chef) setSetting_('رقم_الشيف', chef);
    if (keeper) setSetting_('رقم_أمين_المخزن', keeper);
    return true;
  });
}

function posCfg_() {
  var p = props_().getProperties();
  var wh = {};
  Object.keys(WH_KEYS).forEach(function (k) { wh[k] = p[WH_KEYS[k]] || ''; });
  return { url: (p.POS_URL || 'https://niche.mudaqqeq.com').replace(/\/+$/, ''), user: p.POS_USER || '', pass: p.POS_PASS || '', wh: wh };
}

/** رسايل السيستم بالعربي بس: بنشيل أي كلام إنجليزي بين قوسين */
function posMsg_(m) {
  m = String(m || '').replace(/\s*\([A-Za-z0-9_.\-\s]+\)/g, '').trim();
  if (!/[\u0600-\u06FF]/.test(m)) m = 'السيستم رفض العملية.';
  return m;
}

function posToken_(force) {
  var cache = CacheService.getScriptCache();
  if (!force) { var t = cache.get('POS_TOKEN'); if (t) return t; }
  var cfg = posCfg_();
  if (!cfg.user || !cfg.pass) throw new Error('الربط بسيستم نيش مش متظبط. ادخل مستخدم «شاشة المصنع» من إعدادات التصنيع.');
  var r = UrlFetchApp.fetch(cfg.url + '/api/auth/login', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    payload: JSON.stringify({ username: cfg.user, password: cfg.pass })
  });
  var j = {};
  try { j = JSON.parse(r.getContentText()); } catch (e) { throw new Error('سيستم نيش مش بيرد دلوقتي. جرّب تاني بعد شوية.'); }
  if (r.getResponseCode() === 429) throw new Error('محاولات دخول كتير على السيستم. استنى شوية وجرّب تاني.');
  if (!j.success || !j.token) throw new Error('السيستم رفض دخول مستخدم «شاشة المصنع»: ' + posMsg_(j.error));
  cache.put('POS_TOKEN', j.token, 6 * 3600);
  return j.token;
}

function pos_(method, path, body) {
  var cfg = posCfg_();
  for (var attempt = 0; attempt < 2; attempt++) {
    var opt = { method: method, muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + posToken_(attempt > 0) } };
    if (body) { opt.contentType = 'application/json'; opt.payload = JSON.stringify(body); }
    var r = UrlFetchApp.fetch(cfg.url + path, opt);
    var code = r.getResponseCode();
    if (code === 401 && attempt === 0) continue;
    if (code === 429) throw new Error('السيستم مشغول دلوقتي. استنى دقيقة وجرّب تاني.');
    var j;
    try { j = JSON.parse(r.getContentText()); } catch (e) { throw new Error('سيستم نيش مش بيرد صح. جرّب تاني بعد شوية.'); }
    if (!j.success) {
      var msg = posMsg_(j.error);
      if (j.insufficientItems && j.insufficientItems.length) {
        msg += ' — ' + j.insufficientItems.map(function (x) { return (x.itemName || x.name || '') + ' (المتاح ' + (x.available != null ? x.available : x.availableQuantity) + ')'; }).join('، ');
      }
      throw new Error(msg);
    }
    return j;
  }
  throw new Error('السيستم رفض الدخول. راجع بيانات مستخدم «شاشة المصنع».');
}

/* ---------- الإعدادات ---------- */

/** أول رقم سري (أو تغييره بالرقم القديم) */
function mfg_hasPin() { return !!clean_(settingsMap_()['الرقم_السري']); }

function mfg_setPin(pin, newPin) {
  checkPin_(pin);
  newPin = clean_(newPin);
  if (newPin.length < 4) throw new Error('الرقم السري لازم يكون 4 أرقام أو أكتر.');
  return withLock_(function () { setSetting_('الرقم_السري', newPin); return true; });
}

function mfg_config(pin) {
  checkMfgPin_(pin);
  var cfg = posCfg_();
  var sm = settingsMap_();
  var out = { url: cfg.url, user: cfg.user, hasPass: !!cfg.pass, wh: cfg.wh, warehouses: [], error: '', hasChef: !!clean_(sm['رقم_الشيف']), hasKeeper: !!clean_(sm['رقم_أمين_المخزن']) };
  if (cfg.user && cfg.pass) {
    try {
      out.warehouses = (pos_('get', '/api/warehouses').warehouses || []).map(function (w) { return { id: w.id, name: w.name }; });
    } catch (e) { out.error = e.message; }
  }
  return out;
}

function mfg_saveConfig(pin, c) {
  checkMfgPin_(pin);
  var p = props_();
  if (c.user != null) p.setProperty('POS_USER', clean_(c.user));
  if (c.pass) p.setProperty('POS_PASS', String(c.pass));
  if (c.wh) Object.keys(WH_KEYS).forEach(function (k) { if (c.wh[k] != null) p.setProperty(WH_KEYS[k], String(c.wh[k])); });
  CacheService.getScriptCache().remove('POS_TOKEN');
  return mfg_config(pin);
}

function requireWh_() {
  var wh = posCfg_().wh;
  var miss = [['raw', 'مخزن الخامات'], ['hall', 'صالة الإنتاج'], ['inter', 'مخزن المنتجات الوسيطة'], ['fin', 'مخزن المنتجات النهائية']]
    .filter(function (x) { return !wh[x[0]]; }).map(function (x) { return x[1]; });
  if (miss.length) throw new Error('اختار المخازن الأول من إعدادات التصنيع: ' + miss.join('، '));
  return wh;
}

/* ---------- الحالة: التعريفات والأصناف والأرصدة والخطط ---------- */

function mfg_state(pin) {
  checkRole_(pin, ['admin', 'chef', 'keeper']);
  var wh = requireWh_();
  var defsRaw = pos_('get', '/api/manufacturing/definitions').definitions || [];
  var defs = defsRaw.filter(function (d) { return d.active !== false; }).map(function (d) {
    return { id: d.id, p: d.productItemId, y: Number(d.yieldQty) || 1, w: Number(d.wastePercent) || 0,
      c: (d.components || []).map(function (x) { return [x.itemId, Number(x.quantity) || 0]; }) };
  });
  var ids = {};
  defs.forEach(function (d) { ids[d.p] = 1; d.c.forEach(function (x) { ids[x[0]] = 1; }); });
  var items = (pos_('get', '/api/items').items || []).filter(function (i) { return ids[i.id]; })
    .map(function (i) { return { id: i.id, n: clean_(i.name), u: i.unit || '' }; });
  var idList = Object.keys(ids);
  var stock = {};
  idList.forEach(function (id) { stock[id] = { raw: 0, hall: 0, inter: 0, fin: 0 }; });
  // دفعات صغيرة علشان طول الرابط (جوجل بيرفض الروابط الطويلة)
  var chunks = [], cur = [], len = 0;
  idList.forEach(function (id) {
    var l = encodeURIComponent(id).length + 3;
    if (cur.length && len + l > 1200) { chunks.push(cur); cur = []; len = 0; }
    cur.push(id); len += l;
  });
  if (cur.length) chunks.push(cur);
  for (var i = 0; i < chunks.length; i++) {
    var part = chunks[i].join(',');
    var a = pos_('get', '/api/warehouse-transfers/stocks?fromWarehouseId=' + encodeURIComponent(wh.raw) + '&toWarehouseId=' + encodeURIComponent(wh.hall) + '&itemIds=' + encodeURIComponent(part)).stocks || {};
    var b = pos_('get', '/api/warehouse-transfers/stocks?fromWarehouseId=' + encodeURIComponent(wh.inter) + '&toWarehouseId=' + encodeURIComponent(wh.fin) + '&itemIds=' + encodeURIComponent(part)).stocks || {};
    Object.keys(a).forEach(function (id) { if (stock[id]) { stock[id].raw = Number(a[id].fromStock) || 0; stock[id].hall = Number(a[id].toStock) || 0; } });
    Object.keys(b).forEach(function (id) { if (stock[id]) { stock[id].inter = Number(b[id].fromStock) || 0; stock[id].fin = Number(b[id].toStock) || 0; } });
  }
  return { defs: defs, items: items, stock: stock, plans: plansList_(), time: now_() };
}

/* ---------- الخطط ---------- */

function plansSheet_() {
  var ss = ss_();
  var sh = ss.getSheetByName(SH_PLANS);
  if (!sh) {
    sh = ss.insertSheet(SH_PLANS);
    sh.getRange(1, 1, 1, PLAN_HEAD.length).setValues([PLAN_HEAD]).setFontWeight('bold').setBackground('#1e3a8a').setFontColor('#ffffff');
    sh.setFrozenRows(1); sh.setRightToLeft(true);
    sh.getRange('A:B').setNumberFormat('@'); sh.getRange('E:E').setNumberFormat('@');
  }
  return sh;
}

function plansList_() {
  var sh = plansSheet_();
  var last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, PLAN_HEAD.length).getValues()
    .filter(function (r) { return clean_(r[0]); })
    .map(function (r) { var p = JSON.parse(r[3] || '{}'); p.id = clean_(r[0]); p.date = clean_(r[1]); p.status = clean_(r[2]); p.ver = clean_(r[4]); p.editedBy = clean_(r[5]); return p; })
    .sort(function (a, b) { return (b.date + b.id).localeCompare(a.date + a.id); })
    .slice(0, 40);
}

function findPlan_(id) {
  var sh = plansSheet_();
  var last = sh.getLastRow();
  if (last < 2) return null;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (clean_(ids[i][0]) === id) {
    var r = sh.getRange(i + 2, 1, 1, PLAN_HEAD.length).getValues()[0];
    var p = JSON.parse(r[3] || '{}'); p.id = id; p.date = clean_(r[1]); p.status = clean_(r[2]); p.ver = clean_(r[4]);
    return { row: i + 2, plan: p };
  }
  return null;
}

function writePlan_(row, p, user) {
  var t = now_();
  var data = {}; Object.keys(p).forEach(function (k) { if (['id', 'date', 'status', 'ver', 'editedBy'].indexOf(k) < 0) data[k] = p[k]; });
  plansSheet_().getRange(row, 1, 1, PLAN_HEAD.length).setValues([[p.id, p.date, p.status, JSON.stringify(data), t, clean_(user)]]);
  p.ver = t;
  return p;
}

/** حفظ مسودة الخطة أو اعتمادها (الاعتماد بيثبّت الحسبة اللي هنشتغل بيها) */
function mfg_savePlan(pin, plan, approve, user) {
  checkMfgPin_(pin);
  if (!plan.date) throw new Error('اختار تاريخ الخطة.');
  var lines = (plan.lines || []).filter(function (l) { return l.itemId && Number(l.qty) > 0; });
  if (!lines.length) throw new Error('اكتب كمية لمنتج واحد على الأقل.');
  if (approve && !plan.calc) throw new Error('الحسبة ناقصة. حدّث الصفحة وجرّب تاني.');
  return withLock_(function () {
    var sh = plansSheet_();
    var p, row;
    if (plan.id) {
      var f = findPlan_(clean_(plan.id));
      if (!f) throw new Error('الخطة دي مش موجودة.');
      if (f.plan.ver !== clean_(plan.ver)) throw new Error('الخطة اتعدلت من جهاز تاني. اضغط «تحديث» وراجعها.');
      if (f.plan.status !== 'مسودة') throw new Error('الخطة اتعتمدت خلاص، مينفعش تتعدل.');
      p = f.plan; row = f.row;
    } else {
      var n = Number(props_().getProperty('LAST_PLAN') || 0) + 1;
      props_().setProperty('LAST_PLAN', String(n));
      p = { id: 'خ' + n, by: clean_(user), created: now_(), steps: {} };
      sh.appendRow([p.id, '', '', '', '', '']);
      row = sh.getLastRow();
    }
    p.date = plan.date; p.note = clean_(plan.note); p.lines = lines;
    p.status = approve ? 'معتمدة' : 'مسودة';
    if (approve) { p.calc = plan.calc; p.approvedBy = clean_(user); p.approvedAt = now_(); }
    return writePlan_(row, p, user);
  });
}

function mfg_deletePlan(pin, id, user) {
  checkMfgPin_(pin);
  return withLock_(function () {
    var f = findPlan_(clean_(id));
    if (!f) throw new Error('الخطة دي مش موجودة.');
    if (f.plan.status !== 'مسودة') throw new Error('الخطة اتعتمدت، مينفعش تتمسح.');
    plansSheet_().deleteRow(f.row);
    return true;
  });
}

/* ---------- المراحل ---------- */

// خطوة «الشيف استلم» اتلغت (21/12) — الخطط القديمة اللي فيها recv بتكمّل عادي
var STEPS = ['issue1', 'make1', 'issue2', 'make2', 'close'];

function transfer_(wh, from, to, lines, key, note) {
  lines = lines.filter(function (l) { return Number(l.qty) > 0; })
    .map(function (l) { return { itemId: l.itemId, quantity: Math.round(Number(l.qty) * 1e6) / 1e6 }; });
  if (!lines.length) return null;
  var r = pos_('post', '/api/warehouse-transfers', { fromWarehouseId: wh[from], toWarehouseId: wh[to], lines: lines, notes: note, idempotencyKey: key });
  var o = r.order || {};
  return o.dispatchNumber || o.number || o.id || 'تم';
}

/** ملحق الصرف جاي من الشاشة: نتأكد من شكله وأرقامه */
function cleanExtra_(e) {
  e = e || {};
  var L = function (a) {
    return (a || []).filter(function (x) { return x && x.itemId && Number(x.qty) > 0; })
      .map(function (x) { return { itemId: String(x.itemId), qty: Math.round(Number(x.qty) * 1e6) / 1e6 }; });
  };
  var inter = (e.inter || []).filter(function (x) { return x && x.defId && Number(x.runs) > 0; })
    .map(function (x) { return { itemId: String(x.itemId || ''), defId: String(x.defId), runs: Math.round(Number(x.runs) * 1e6) / 1e6, produce: Number(x.produce) || 0 }; });
  return { raw: L(e.raw), fin: L(e.fin), stk: L(e.stk), inter: inter };
}

/* ---------- استلام الشيف ---------- */
var RECV_FROM = { raw: 'مخزن الخامات', inter: 'مخزن المنتجات الوسيطة', fin: 'مخزن المنتجات النهائية' };

/** كل تحويل رايح لصالة الإنتاج بيستنى الشيف يعدّه ويأكد */
function addRecv_(p, key, label, from, lines, no) {
  p.recv = p.recv || {};
  if (p.recv[key] || !no) return;
  var L = (lines || []).filter(function (l) { return Number(l.qty) > 0; })
    .map(function (l) { return { itemId: l.itemId, sent: Math.round(Number(l.qty) * 1e6) / 1e6 }; });
  if (!L.length) return;
  p.recv[key] = { key: key, label: label, from: from, no: no, lines: L, status: 'مستني الشيف', round: 0, at: now_() };
}

/** الشيف بيكتب اللي استلمه فعلًا */
function mfg_recv(pin, id, key, got, user) {
  checkRole_(pin, ['chef', 'admin']);
  got = got || {};
  return withLock_(function () {
    var f = findPlan_(clean_(id));
    if (!f) throw new Error('الخطة دي مش موجودة.');
    var p = f.plan, r = (p.recv || {})[key];
    if (!r) throw new Error('التحويل ده مش موجود.');
    if (r.status !== 'مستني الشيف') throw new Error('الاستلام ده اتسجل قبل كده. اضغط «تحديث».');
    var g = {};
    r.lines.forEach(function (l) {
      var v = got[l.itemId];
      v = v === '' || v == null ? NaN : num_(v);
      if (!(v >= 0)) throw new Error('اكتب الكمية اللي استلمتها لكل الأصناف.');
      g[l.itemId] = Math.round(v * 1e6) / 1e6;
    });
    r.got = g; r.chefBy = clean_(user); r.chefAt = now_();
    var diff = r.lines.some(function (l) { return Math.abs(g[l.itemId] - l.sent) > 1e-6; });
    r.status = diff ? 'مستني أمين المخزن' : 'اتقفل';
    if (!diff) { r.doneAt = r.chefAt; }
    return writePlan_(f.row, p, user);
  });
}

/** أمين المخزن: يوافق على الفرق (يتعمل تحويل بالفرق) أو يرجّعه للشيف يعدّ تاني */
function mfg_recvDecide(pin, id, key, accept, note, user) {
  checkRole_(pin, ['keeper', 'admin']);
  var wh = requireWh_();
  return withLock_(function () {
    var f = findPlan_(clean_(id));
    if (!f) throw new Error('الخطة دي مش موجودة.');
    var p = f.plan, r = (p.recv || {})[key];
    if (!r) throw new Error('التحويل ده مش موجود.');
    if (r.status !== 'مستني أمين المخزن') throw new Error('الاستلام ده مش مستني موافقة. اضغط «تحديث».');
    r.keeperBy = clean_(user); r.keeperAt = now_(); r.keeperNote = clean_(note);
    if (!accept) {
      r.hist = r.hist || [];
      r.hist.push({ got: r.got, chefBy: r.chefBy, chefAt: r.chefAt, note: r.keeperNote, by: r.keeperBy, at: r.keeperAt });
      r.got = null; r.round = (r.round || 0) + 1; r.status = 'مستني الشيف';
      return writePlan_(f.row, p, user);
    }
    var tag = 'فرق استلام الشيف — خطة إنتاج ' + p.id + ' (' + p.date + ') — ' + r.label;
    var less = [], more = [];
    r.lines.forEach(function (l) {
      var d = Math.round((r.got[l.itemId] - l.sent) * 1e6) / 1e6;
      if (d < 0) less.push({ itemId: l.itemId, qty: -d }); else if (d > 0) more.push({ itemId: l.itemId, qty: d });
    });
    var base = p.id + '-recv-' + key + '-' + (r.round || 0);
    try {
      r.outNo = r.outNo || transfer_(wh, 'hall', r.from, less, base + '-out', 'ناقص في الاستلام (رجع للمخزن) — ' + tag);
      writePlan_(f.row, p, user);
      r.inNo = r.inNo || transfer_(wh, r.from, 'hall', more, base + '-in', 'زيادة في الاستلام — ' + tag);
    } catch (e) { writePlan_(f.row, p, user); throw e; }
    r.status = 'اتقفل'; r.doneAt = now_();
    return writePlan_(f.row, p, user);
  });
}

function mfg_step(pin, id, step, data, ver, user) {
  checkMfgPin_(pin);
  data = data || {};
  var wh = requireWh_();
  return withLock_(function () {
    var f = findPlan_(clean_(id));
    if (!f) throw new Error('الخطة دي مش موجودة.');
    var p = f.plan;
    if (p.status === 'مسودة') throw new Error('اعتمد الخطة الأول.');
    if (p.status === 'مقفولة') throw new Error('الخطة دي اتقفلت خلاص.');
    if (p.ver !== clean_(ver)) throw new Error('الخطة اتحدثت من جهاز تاني. اضغط «تحديث» وكمّل.');
    var idx = STEPS.indexOf(step);
    if (idx < 0) throw new Error('مرحلة مش معروفة.');
    p.steps = p.steps || {};
    if (p.steps[step] && p.steps[step].done) throw new Error('المرحلة دي اتعملت قبل كده.');
    for (var i = 0; i < idx; i++) if (!(p.steps[STEPS[i]] && p.steps[STEPS[i]].done)) throw new Error('لازم المراحل اللي قبلها تخلص الأول.');
    var s = p.steps[step] = p.steps[step] || {};
    var c = p.calc;
    var tag = 'خطة إنتاج ' + p.id + ' (' + p.date + ')';
    try {
      if (step === 'issue1') {
        s.rawNo = s.rawNo || transfer_(wh, 'raw', 'hall', c.s1 || [], p.id + '-issue1-raw', 'صرف خامات المنتجات الوسيطة — ' + tag);
        s.interNo = s.interNo || transfer_(wh, 'inter', 'hall', (c.inter || []).map(function (x) { return { itemId: x.itemId, qty: x.fromStock }; }), p.id + '-issue1-inter', 'صرف منتجات وسيطة من الرصيد — ' + tag);
        addRecv_(p, 'issue1-raw', 'صرف خامات المنتجات الوسيطة', 'raw', c.s1 || [], s.rawNo);
        addRecv_(p, 'issue1-inter', 'منتجات وسيطة من الرصيد', 'inter', (c.inter || []).map(function (x) { return { itemId: x.itemId, qty: x.fromStock }; }), s.interNo);
      } else if (step === 'issue2') {
        s.rawNo = s.rawNo || transfer_(wh, 'raw', 'hall', c.s4 || [], p.id + '-issue2-raw', 'صرف خامات المنتج النهائي — ' + tag);
        addRecv_(p, 'issue2-raw', 'صرف خامات المنتج النهائي', 'raw', c.s4 || [], s.rawNo);
      } else if (step === 'make1') {
        s.orders = s.orders || [];
        (c.make || []).forEach(function (m, k) {
          if (s.orders[k]) return; // اتعمل قبل كده (إعادة محاولة)
          var r = pos_('post', '/api/manufacturing/orders', { definitionId: m.defId, runs: m.runs, rawWarehouseId: wh.hall, productWarehouseId: wh.hall, notes: 'منتج وسيط — ' + tag });
          s.orders[k] = (r.order && r.order.orderNumber) || 'تم';
          writePlan_(f.row, p, user); // نحفظ بعد كل أمر علشان لو حصل قطع ما يتكررش
        });
      } else if (step === 'make2') {
        var made = data.made || {};
        s.orders = s.orders || [];
        s.made = s.made || {};
        // ملحق الصرف (لو اللي اتنتج أكتر من المخطط): بيتثبت أول مرة، وإعادة المحاولة بتكمّل نفس الملحق
        if (!s.extra) s.extra = cleanExtra_(data.extra);
        var ex = s.extra;
        s.xRawNo = s.xRawNo || transfer_(wh, 'raw', 'hall', ex.raw, p.id + '-make2-xraw', 'ملحق صرف خامات (فرق الإنتاج) — ' + tag);
        s.xFinNo = s.xFinNo || transfer_(wh, 'fin', 'hall', ex.fin, p.id + '-make2-xfin', 'ملحق صرف منتجات جاهزة (فرق الإنتاج) — ' + tag);
        s.xStkNo = s.xStkNo || transfer_(wh, 'inter', 'hall', ex.stk || [], p.id + '-make2-xstk', 'ملحق صرف منتجات وسيطة من المخزن (فرق الإنتاج) — ' + tag);
        addRecv_(p, 'make2-xraw', 'ملحق صرف خامات', 'raw', ex.raw, s.xRawNo);
        addRecv_(p, 'make2-xfin', 'ملحق صرف منتجات جاهزة', 'fin', ex.fin, s.xFinNo);
        addRecv_(p, 'make2-xstk', 'ملحق صرف منتجات وسيطة من المخزن', 'inter', ex.stk || [], s.xStkNo);
        writePlan_(f.row, p, user);
        s.xOrders = s.xOrders || [];
        ex.inter.forEach(function (m, k) {
          if (s.xOrders[k]) return;
          var r = pos_('post', '/api/manufacturing/orders', { definitionId: m.defId, runs: m.runs, rawWarehouseId: wh.hall, productWarehouseId: wh.hall, notes: 'منتج وسيط زيادة (فرق الإنتاج) — ' + tag });
          s.xOrders[k] = (r.order && r.order.orderNumber) || 'تم';
          writePlan_(f.row, p, user);
        });
        (c.finals || []).forEach(function (m, k) {
          if (s.orders[k]) return;
          var q = made[m.itemId] != null && made[m.itemId] !== '' ? Number(made[m.itemId]) : NaN;
          if (!(q >= 0)) throw new Error('اكتب الكمية اللي اتنتجت فعلًا لكل المنتجات.');
          s.made[m.itemId] = q;
          if (q === 0) { s.orders[k] = 'لم يُنتج'; return; }
          var r = pos_('post', '/api/manufacturing/orders', { definitionId: m.defId, runs: Math.round(q / m.yield * 1e6) / 1e6, rawWarehouseId: wh.hall, productWarehouseId: wh.fin, notes: 'منتج نهائي — ' + tag });
          s.orders[k] = (r.order && r.order.orderNumber) || 'تم';
          writePlan_(f.row, p, user);
        });
      } else if (step === 'close') {
        // اللي فاضل في الصالة: الوسيط يروح مخزن الوسيطة، والخامات اللي اتعدّت ترجع مخزن الخامات
        var back = data.back || [];   // [{itemId, qty, kind:'inter'|'raw', system}]
        s.interNo = s.interNo || transfer_(wh, 'hall', 'inter', back.filter(function (x) { return x.kind === 'inter'; }), p.id + '-close-inter', 'باقي منتجات وسيطة من الصالة — ' + tag);
        s.rawNo = s.rawNo || transfer_(wh, 'hall', 'raw', back.filter(function (x) { return x.kind === 'raw'; }), p.id + '-close-raw', 'مرتجع خامات من الصالة — ' + tag);
        s.back = back;
        s.short = back.filter(function (x) { return Number(x.system) - Number(x.qty) > 1e-9; })
          .map(function (x) { return { itemId: x.itemId, qty: Math.round((Number(x.system) - Number(x.qty)) * 1e6) / 1e6 }; });
        p.status = 'مقفولة';
      }
    } catch (e) {
      writePlan_(f.row, p, user); // نحفظ اللي خلص قبل الغلط
      throw e;
    }
    s.done = true; s.by = clean_(user); s.at = now_();
    if (step !== 'close') p.status = 'شغالة';
    return writePlan_(f.row, p, user);
  });
}
