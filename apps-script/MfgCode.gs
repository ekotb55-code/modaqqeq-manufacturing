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
var API_FNS = ['api_load', 'api_saveItem', 'api_saveRecipe', 'api_linkUnmatched', 'api_saveOrder',
  'api_issueOrder', 'api_produceOrder', 'api_cancelOrder', 'api_getIssues', 'api_saveSettings'];

function doPost(e) {
  var out;
  try {
    var req = JSON.parse(e.postData.contents);
    if (API_FNS.indexOf(req.fn) < 0) throw new Error('طلب مش معروف.');
    out = { ok: true, data: globalThis[req.fn].apply(null, req.args || []) };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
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
