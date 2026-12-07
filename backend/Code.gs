/**
 * WordFix Pro - May chu thong ke (Google Apps Script + Google Sheet)
 * Tac gia: Pham Ba Nhat Minh
 *
 * Cai dat (xem docs/HUONG-DAN-THONG-KE.md):
 *  1. Tao Google Sheet moi > Tien ich mo rong > Apps Script > dan tep nay (Code.gs) va Dashboard.html.
 *  2. Project Settings > Script Properties: them ADMIN_KEY = mot chuoi bi mat dai (chi ban biet).
 *  3. Deploy > New deployment > Web app: Execute as "Me", Who has access "Anyone" > Deploy.
 *  4. Dan URL /exec vao WFU_STATS_URL trong WordFixUpdate.bas.
 *  5. Xem thong ke: <URL /exec>?key=<ADMIN_KEY>
 *
 * Bao mat: khong bao gio commit ADMIN_KEY len GitHub. Du lieu chi luu trong Google Sheet cua ban.
 */

var SHEET_EVENTS = 'Events';
var SHEET_INSTALLS = 'Installs';
var SHEET_USAGE = 'Usage';

var EVENTS_HEADER = ['Thời gian', 'Mã cài đặt', 'Sự kiện', 'Phiên bản', 'Máy tính', 'Đơn vị', 'Word', 'Windows', 'Số lần bấm (JSON)'];
var INSTALLS_HEADER = ['Mã cài đặt', 'Lần đầu', 'Lần cuối', 'Phiên bản', 'Máy tính', 'Đơn vị', 'Word', 'Windows', 'Số ngày hoạt động', 'Tổng lượt bấm'];
var USAGE_HEADER = ['Ngày', 'Mã cài đặt', 'Nút', 'Số lần'];

// Ten hien thi cua cac nut Ribbon
var BUTTON_NAMES = {
  WFP_Safe: 'Sửa phân trang bảng',
  WFP_Deep: 'Sửa chuyên sâu',
  WFP_CleanSpace: 'Xóa khoảng trắng thừa',
  WFP_ND30: 'Chuẩn hóa NĐ30',
  WFP_AISelected: 'Soát lỗi vùng chọn',
  WFP_AIAll: 'Soát lỗi toàn bài',
  WFP_AIConfig: 'Cấu hình Gemini',
  WFP_Templates: 'Mẫu văn bản',
  WFP_UnitInfo: 'Thông tin đơn vị',
  WFP_Info: 'Hướng dẫn',
  WFP_Author: 'Tác giả',
  WFU_CheckUpdate: 'Kiểm tra cập nhật',
  WFU_Privacy: 'Thống kê ẩn danh',
  update_open: 'Mở trang tải bản mới'
};

function doPost(e) {
  var data;
  try {
    data = JSON.parse(e.postData.contents);
  } catch (err) {
    return text_('bad json');
  }
  var id = clean_(data.id, 40);
  if (!/^[0-9a-f]{16,40}$/.test(id)) return text_('bad id');

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var now = new Date();
    var info = {
      ev: clean_(data.ev, 20),
      ver: clean_(data.ver, 20),
      pc: clean_(data.pc, 60),
      org: clean_(data.org, 120),
      word: clean_(data.word, 30),
      os: clean_(data.os, 60)
    };
    var usage = {};
    var total = 0;
    if (data.usage && typeof data.usage === 'object') {
      Object.keys(data.usage).slice(0, 50).forEach(function (k) {
        var n = Math.max(0, Math.min(10000, parseInt(data.usage[k], 10) || 0));
        if (n > 0) { usage[clean_(k, 40)] = n; total += n; }
      });
    }

    sheet_(SHEET_EVENTS, EVENTS_HEADER).appendRow([now, id, info.ev, info.ver, info.pc, info.org, info.word, info.os, JSON.stringify(usage)]);

    var day = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    var us = sheet_(SHEET_USAGE, USAGE_HEADER);
    var rows = Object.keys(usage).map(function (k) { return [day, id, k, usage[k]]; });
    if (rows.length) us.getRange(us.getLastRow() + 1, 1, rows.length, 4).setValues(rows);

    upsertInstall_(id, now, info, total);
  } finally {
    lock.releaseLock();
  }
  return text_('ok');
}

function upsertInstall_(id, now, info, clicks) {
  var sh = sheet_(SHEET_INSTALLS, INSTALLS_HEADER);
  var last = sh.getLastRow();
  var rowIdx = -1;
  if (last > 1) {
    var ids = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) {
      if (ids[i][0] === id) { rowIdx = i + 2; break; }
    }
  }
  if (rowIdx < 0) {
    sh.appendRow([id, now, now, info.ver, info.pc, info.org, info.word, info.os, 1, clicks]);
    return;
  }
  var row = sh.getRange(rowIdx, 1, 1, 10).getValues()[0];
  var tz = Session.getScriptTimeZone();
  var sameDay = row[2] instanceof Date &&
    Utilities.formatDate(row[2], tz, 'yyyy-MM-dd') === Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  sh.getRange(rowIdx, 3, 1, 8).setValues([[
    now, info.ver, info.pc, info.org || row[5], info.word, info.os,
    (Number(row[8]) || 0) + (sameDay ? 0 : 1),
    (Number(row[9]) || 0) + clicks
  ]]);
}

function doGet(e) {
  var key = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
  if (!key || !e || !e.parameter || e.parameter.key !== key) {
    return text_('WordFix Pro stats server: ok');
  }
  var t = HtmlService.createTemplateFromFile('Dashboard');
  t.stats = buildStats_();
  return t.evaluate()
    .setTitle('Thống kê WordFix Pro')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function buildStats_() {
  var tz = Session.getScriptTimeZone();
  var now = new Date();
  var dayMs = 86400000;
  var installs = values_(SHEET_INSTALLS);
  var usage = values_(SHEET_USAGE);

  var s = {
    generated: Utilities.formatDate(now, tz, 'dd/MM/yyyy HH:mm'),
    total: installs.length, active7: 0, active30: 0, new30: 0,
    versions: {}, orgs: {}, buttons: {}, daily: {}, newDaily: {}, list: []
  };
  installs.forEach(function (r) {
    var first = new Date(r[1]), lastSeen = new Date(r[2]);
    var age = (now - lastSeen) / dayMs;
    if (age <= 7) s.active7++;
    if (age <= 30) { s.active30++; inc_(s.versions, r[3] || '?'); }
    if ((now - first) / dayMs <= 30) {
      s.new30++;
      inc_(s.newDaily, Utilities.formatDate(first, tz, 'yyyy-MM-dd'));
    }
    inc_(s.orgs, r[5] || '(chưa nhập)');
    s.list.push({
      id: String(r[0]).slice(0, 8), first: Utilities.formatDate(first, tz, 'dd/MM/yyyy'),
      last: Utilities.formatDate(lastSeen, tz, 'dd/MM/yyyy HH:mm'), ver: r[3], pc: r[4], org: r[5],
      word: r[6], days: r[8], clicks: r[9], lastTs: lastSeen.getTime()
    });
  });
  s.list.sort(function (a, b) { return b.lastTs - a.lastTs; });
  s.list = s.list.slice(0, 300);

  var cutoff = Utilities.formatDate(new Date(now - 30 * dayMs), tz, 'yyyy-MM-dd');
  var dailyIds = {};
  usage.forEach(function (r) {
    var d = r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'yyyy-MM-dd') : String(r[0]);
    var name = BUTTON_NAMES[r[2]] || r[2];
    inc_(s.buttons, name, Number(r[3]) || 0);
    if (d >= cutoff) {
      dailyIds[d] = dailyIds[d] || {};
      dailyIds[d][r[1]] = 1;
    }
  });
  // Ngay hoat dong: co gui du lieu (ke ca khong bam nut) tu sheet Events
  values_(SHEET_EVENTS).forEach(function (r) {
    var d = Utilities.formatDate(new Date(r[0]), tz, 'yyyy-MM-dd');
    if (d >= cutoff) { dailyIds[d] = dailyIds[d] || {}; dailyIds[d][r[1]] = 1; }
  });
  for (var i = 29; i >= 0; i--) {
    var d2 = Utilities.formatDate(new Date(now - i * dayMs), tz, 'yyyy-MM-dd');
    s.daily[d2] = dailyIds[d2] ? Object.keys(dailyIds[d2]).length : 0;
  }
  s.versions = sorted_(s.versions);
  s.orgs = sorted_(s.orgs).slice(0, 20);
  s.buttons = sorted_(s.buttons);
  return s;
}

// ---------- tien ich ----------
function sheet_(name, header) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(header);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, header.length).setFontWeight('bold');
  }
  return sh;
}
function values_(name) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
}
function inc_(o, k, n) { o[k] = (o[k] || 0) + (n === undefined ? 1 : n); }
function sorted_(o) {
  return Object.keys(o).map(function (k) { return [k, o[k]]; })
    .sort(function (a, b) { return b[1] - a[1]; });
}
function clean_(v, max) {
  return String(v === undefined || v === null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max);
}
function text_(s) { return ContentService.createTextOutput(s); }

/** Chay thu 1 lan trong trinh soan thao de tao cac sheet va cap quyen. */
function setup() {
  sheet_(SHEET_EVENTS, EVENTS_HEADER);
  sheet_(SHEET_INSTALLS, INSTALLS_HEADER);
  sheet_(SHEET_USAGE, USAGE_HEADER);
  Logger.log('Đã tạo sheet. ADMIN_KEY: ' + (PropertiesService.getScriptProperties().getProperty('ADMIN_KEY') ? 'đã đặt' : 'CHƯA ĐẶT'));
}
