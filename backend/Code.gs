/**
 * WordFix Pro - May chu thong ke (Google Apps Script + Google Sheet)
 * Tac gia: Pham Ba Nhat Minh
 *
 * Cai dat (xem docs/HUONG-DAN-THONG-KE.md):
 *  1. Tao Google Sheet moi > Tien ich mo rong > Apps Script > xoa het, dan TOAN BO tep nay vao Ma.gs (khong can tep HTML rieng).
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
  // Giao dien nam ngay trong tep nay (DASHBOARD_HTML) nen chi can dan MOT tep Code.gs.
  var t = HtmlService.createTemplate(DASHBOARD_HTML);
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

// ---------- Giao dien trang thong ke (ban sao cua backend/Dashboard.html) ----------
var DASHBOARD_HTML = `<!DOCTYPE html>
<html lang="vi">
<head>
<base target="_top">
<meta charset="utf-8">
<style>
  :root { --bg:#f8fafc; --card:#fff; --ink:#0f172a; --muted:#64748b; --line:#e2e8f0; --accent:#2563eb; }
  * { box-sizing: border-box; }
  body { margin:0; font-family: "Segoe UI", Roboto, Arial, sans-serif; background:var(--bg); color:var(--ink); }
  header { padding:20px 28px; background:linear-gradient(90deg,#1d4ed8,#2563eb); color:#fff; }
  header h1 { margin:0; font-size:22px; } header p { margin:4px 0 0; opacity:.85; font-size:13px; }
  main { padding:20px 28px; max-width:1200px; margin:auto; }
  .tiles { display:grid; grid-template-columns:repeat(auto-fit,minmax(180px,1fr)); gap:14px; }
  .tile, .card { background:var(--card); border:1px solid var(--line); border-radius:10px; padding:16px; }
  .tile .v { font-size:30px; font-weight:700; } .tile .l { color:var(--muted); font-size:13px; }
  .grid { display:grid; grid-template-columns:repeat(auto-fit,minmax(340px,1fr)); gap:14px; margin-top:14px; }
  h2 { font-size:15px; margin:0 0 12px; }
  .bar { display:flex; align-items:center; gap:8px; margin:6px 0; font-size:13px; }
  .bar .n { width:180px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
  .bar .t { flex:1; background:#eff6ff; border-radius:4px; height:14px; }
  .bar .f { background:var(--accent); height:14px; border-radius:4px; }
  .bar .c { width:54px; text-align:right; font-variant-numeric:tabular-nums; }
  .cols { display:flex; align-items:flex-end; gap:3px; height:140px; border-bottom:1px solid var(--line); }
  .cols div { flex:1; background:var(--accent); border-radius:3px 3px 0 0; min-height:1px; }
  .axis { display:flex; justify-content:space-between; color:var(--muted); font-size:11px; margin-top:4px; }
  table { width:100%; border-collapse:collapse; font-size:13px; }
  th, td { text-align:left; padding:6px 8px; border-bottom:1px solid var(--line); }
  th { color:var(--muted); font-weight:600; position:sticky; top:0; background:#fff; }
  td.num { text-align:right; font-variant-numeric:tabular-nums; }
  .scroll { max-height:480px; overflow:auto; }
  input { padding:6px 10px; border:1px solid var(--line); border-radius:6px; width:260px; margin-bottom:8px; }
  .empty { color:var(--muted); font-size:13px; }
</style>
</head>
<body>
<? var s = stats; ?>
<header>
  <h1>Thống kê WordFix Pro</h1>
  <p>Cập nhật lúc <?= s.generated ?> · Tải lại trang để xem số liệu mới nhất</p>
</header>
<main>
  <div class="tiles">
    <div class="tile"><div class="v"><?= s.total ?></div><div class="l">Tổng số máy đã cài</div></div>
    <div class="tile"><div class="v"><?= s.active7 ?></div><div class="l">Máy hoạt động 7 ngày qua</div></div>
    <div class="tile"><div class="v"><?= s.active30 ?></div><div class="l">Máy hoạt động 30 ngày qua</div></div>
    <div class="tile"><div class="v"><?= s.new30 ?></div><div class="l">Cài mới trong 30 ngày</div></div>
  </div>

  <div class="grid">
    <div class="card">
      <h2>Số máy hoạt động mỗi ngày (30 ngày)</h2>
      <? var dk = Object.keys(s.daily); var dmax = 1; dk.forEach(function(k){ if (s.daily[k] > dmax) dmax = s.daily[k]; }); ?>
      <div class="cols">
        <? dk.forEach(function(k){ ?><div title="<?= k ?>: <?= s.daily[k] ?> máy" style="height:<?= Math.round(s.daily[k] / dmax * 100) ?>%"></div><? }); ?>
      </div>
      <div class="axis"><span><?= dk[0] ?></span><span>Cao nhất: <?= dmax ?></span><span><?= dk[dk.length-1] ?></span></div>
    </div>

    <div class="card">
      <h2>Chức năng được dùng nhiều nhất (lượt bấm)</h2>
      <? if (!s.buttons.length) { ?><p class="empty">Chưa có dữ liệu.</p><? } ?>
      <? var bmax = s.buttons.length ? s.buttons[0][1] : 1; s.buttons.forEach(function(b){ ?>
      <div class="bar"><span class="n" title="<?= b[0] ?>"><?= b[0] ?></span><span class="t"><span class="f" style="display:block;width:<?= Math.round(b[1] / bmax * 100) ?>%"></span></span><span class="c"><?= b[1] ?></span></div>
      <? }); ?>
    </div>

    <div class="card">
      <h2>Phiên bản đang dùng (máy hoạt động 30 ngày)</h2>
      <? if (!s.versions.length) { ?><p class="empty">Chưa có dữ liệu.</p><? } ?>
      <? var vmax = s.versions.length ? s.versions[0][1] : 1; s.versions.forEach(function(b){ ?>
      <div class="bar"><span class="n"><?= b[0] ?></span><span class="t"><span class="f" style="display:block;width:<?= Math.round(b[1] / vmax * 100) ?>%"></span></span><span class="c"><?= b[1] ?></span></div>
      <? }); ?>
    </div>

    <div class="card">
      <h2>Đơn vị sử dụng (top 20)</h2>
      <? if (!s.orgs.length) { ?><p class="empty">Chưa có dữ liệu.</p><? } ?>
      <? var omax = s.orgs.length ? s.orgs[0][1] : 1; s.orgs.forEach(function(b){ ?>
      <div class="bar"><span class="n" title="<?= b[0] ?>"><?= b[0] ?></span><span class="t"><span class="f" style="display:block;width:<?= Math.round(b[1] / omax * 100) ?>%"></span></span><span class="c"><?= b[1] ?></span></div>
      <? }); ?>
    </div>
  </div>

  <div class="card" style="margin-top:14px">
    <h2>Danh sách máy đã cài (300 máy hoạt động gần nhất)</h2>
    <input id="q" placeholder="Lọc theo tên máy, đơn vị, phiên bản..." oninput="filterRows()">
    <div class="scroll">
      <table id="tbl">
        <thead><tr><th>Mã</th><th>Máy tính</th><th>Đơn vị</th><th>Phiên bản</th><th>Word</th><th>Cài lần đầu</th><th>Hoạt động gần nhất</th><th class="num">Số ngày dùng</th><th class="num">Lượt bấm</th></tr></thead>
        <tbody>
        <? s.list.forEach(function(r){ ?>
          <tr><td><?= r.id ?></td><td><?= r.pc ?></td><td><?= r.org ?></td><td><?= r.ver ?></td><td><?= r.word ?></td><td><?= r.first ?></td><td><?= r.last ?></td><td class="num"><?= r.days ?></td><td class="num"><?= r.clicks ?></td></tr>
        <? }); ?>
        </tbody>
      </table>
    </div>
  </div>
</main>
<script>
function filterRows() {
  var q = document.getElementById('q').value.toLowerCase();
  document.querySelectorAll('#tbl tbody tr').forEach(function (tr) {
    tr.style.display = tr.textContent.toLowerCase().indexOf(q) >= 0 ? '' : 'none';
  });
}
</script>
</body>
</html>
`;
