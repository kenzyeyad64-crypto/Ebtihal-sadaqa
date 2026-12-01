/**
 * خدمة الدعوات (التعليقات) لموقع الصدقة الجارية
 * تُخزَّن الدعوات في جدول Google Sheets الخاص بك، ويمكنك حذف أي صف منه مباشرة.
 *
 * قبل النشر: غيّر ADMIN_KEY إلى كلمة سر طويلة لا يعرفها غيرك.
 */
var ADMIN_KEY = 'غيّر-هذه-الكلمة-السرية';   // كلمة سر الإدارة (للحذف والتعديل من الموقع)
var SHEET_NAME = 'Comments';
var MAX_NAME = 40;
var MAX_TEXT = 400;
var MAX_PER_MINUTE = 20;   // أقصى عدد دعوات جديدة في الدقيقة لكل الزوار (حماية من الإزعاج)
var MAX_LIST = 300;
var SETTINGS_SHEET = 'Settings';
var THEMES = ['auto', 'white', 'emerald', 'night', 'rose', 'sand', 'plum'];
var SECTIONS = ['h', 'r', 'd', 'c', 'g', 'q', 't', 'w'];

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['id', 'time', 'name', 'text', 'status', 'pinned']);
    sh.getRange('A:F').setNumberFormat('@');
  }
  return sh;
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function clean_(s, max, keepNewlines) {
  s = String(s == null ? '' : s);
  s = keepNewlines ? s.replace(/[\u0000-\u0009\u000B\u000C\u000E-\u001F\u007F]/g, ' ') : s.replace(/[\u0000-\u001F\u007F]/g, ' ');
  s = s.replace(/[ \t]+/g, ' ').replace(/\n{3,}/g, '\n\n').trim();
  return s.length > max ? s.slice(0, max) : s;
}

function settingsSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SETTINGS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(SETTINGS_SHEET);
    sh.getRange('A1').setNumberFormat('@').setValue('{}');
  }
  return sh;
}

function readSettings_() {
  try { return JSON.parse(String(settingsSheet_().getRange('A1').getValue() || '{}')) || {}; } catch (e) { return {}; }
}

// يقبل رابط https أو اسم ملف نسبي فقط
function safeUrl_(u) {
  u = String(u == null ? '' : u).trim();
  if (!u || u.length > 500) return '';
  if (/^https:\/\/[^\s"'()\\]+$/i.test(u)) return u;
  if (/^[\w\-.\/%]+$/.test(u) && u.indexOf('..') < 0) return u;
  return '';
}

function cleanSettings_(x) {
  x = x || {};
  var out = {};
  out.theme = THEMES.indexOf(x.theme) > -1 ? x.theme : 'auto';
  out.bgUrl = safeUrl_(x.bgUrl);
  out.bgFixed = x.bgFixed !== false;
  var d = parseInt(x.bgDim, 10);
  out.bgDim = isNaN(d) ? 55 : Math.max(0, Math.min(90, d));
  out.banner = clean_(x.banner, 200, false);
  out.note = clean_(x.note, 400, true);
  out.hide = (Array.isArray(x.hide) ? x.hide : []).filter(function (h) { return SECTIONS.indexOf(h) > -1; });
  out.duas = (Array.isArray(x.duas) ? x.duas : []).map(function (d) { return clean_(d, 300, true); }).filter(function (d) { return d; }).slice(0, 20);
  out.photos = (Array.isArray(x.photos) ? x.photos : []).slice(0, 30).map(safeUrl_).filter(function (p) { return p; });
  return out;
}

function isAdmin_(key) {
  return ADMIN_KEY !== 'غيّر-هذه-الكلمة-السرية' && key && String(key) === ADMIN_KEY;
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.action === 'list') {
    var v = sheet_().getDataRange().getValues();
    var list = [];
    for (var i = v.length - 1; i >= 1; i--) {
      var r = v[i];
      if (String(r[4]) === 'ok') {
        list.push({ id: String(r[0]), t: new Date(String(r[1])).getTime(), n: String(r[2]), x: String(r[3]), p: String(r[5]) === '1' ? 1 : 0 });
        if (list.length >= MAX_LIST) break;
      }
    }
    return out_({ ok: true, comments: list });
  }
  if (p.action === 'settings') {
    return out_({ ok: true, settings: readSettings_() });
  }
  return out_({ ok: true, service: 'sadaqa-comments' });
}

function doPost(e) {
  var b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad_request' }); }
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sh = sheet_();

    if (b.action === 'auth') {
      return out_({ ok: isAdmin_(b.key) });
    }

    if (b.action === 'savesettings') {
      if (!isAdmin_(b.key)) return out_({ ok: false, error: 'forbidden' });
      var clean = cleanSettings_(b.settings);
      var json = JSON.stringify(clean);
      if (json.length > 20000) return out_({ ok: false, error: 'too_big' });
      settingsSheet_().getRange('A1').setNumberFormat('@').setValue(json);
      return out_({ ok: true, settings: clean });
    }

    if (b.action === 'pin') {
      if (!isAdmin_(b.key)) return out_({ ok: false, error: 'forbidden' });
      var pv = sh.getDataRange().getValues();
      for (var k = 1; k < pv.length; k++) {
        if (String(pv[k][0]) === String(b.id)) {
          var now = String(pv[k][5]) === '1' ? '' : '1';
          sh.getRange(k + 1, 6).setNumberFormat('@').setValue(now);
          return out_({ ok: true, pinned: now === '1' ? 1 : 0 });
        }
      }
      return out_({ ok: false, error: 'not_found' });
    }

    if (b.action === 'add') {
      var text = clean_(b.text, MAX_TEXT, true);
      var name = clean_(b.name, MAX_NAME, false);
      if (text.length < 2) return out_({ ok: false, error: 'empty' });
      var cache = CacheService.getScriptCache();
      var ck = 'n' + Math.floor(Date.now() / 60000);
      var n = parseInt(cache.get(ck) || '0', 10);
      if (n >= MAX_PER_MINUTE) return out_({ ok: false, error: 'busy' });
      cache.put(ck, String(n + 1), 120);
      // منع تكرار نفس الرسالة مباشرة
      var last = sh.getLastRow();
      if (last > 1) {
        var lr = sh.getRange(last, 1, 1, 5).getValues()[0];
        if (String(lr[3]) === text && String(lr[2]) === name && Date.now() - new Date(String(lr[1])).getTime() < 60000) {
          return out_({ ok: false, error: 'duplicate' });
        }
      }
      var id = Utilities.getUuid();
      var iso = new Date().toISOString();
      var row = last + 1;
      var rg = sh.getRange(row, 1, 1, 5);
      rg.setNumberFormat('@');          // نص عادي: يمنع تنفيذ أي صيغة تبدأ بـ = أو +
      rg.setValues([[id, iso, name, text, 'ok']]);
      return out_({ ok: true, comment: { id: id, t: new Date(iso).getTime(), n: name, x: text, p: 0 } });
    }

    if (b.action === 'delete' || b.action === 'edit') {
      if (!isAdmin_(b.key)) return out_({ ok: false, error: 'forbidden' });
      var v = sh.getDataRange().getValues();
      for (var i = 1; i < v.length; i++) {
        if (String(v[i][0]) === String(b.id)) {
          if (b.action === 'delete') {
            sh.getRange(i + 1, 5).setValue('deleted');   // حذف ناعم: يمكنك استرجاعه من الجدول
            return out_({ ok: true });
          }
          var nt = clean_(b.text, MAX_TEXT, true);
          if (nt.length < 1) return out_({ ok: false, error: 'empty' });
          sh.getRange(i + 1, 4).setValue(nt);
          return out_({ ok: true, text: nt });
        }
      }
      return out_({ ok: false, error: 'not_found' });
    }

    return out_({ ok: false, error: 'unknown_action' });
  } finally {
    lock.releaseLock();
  }
}
