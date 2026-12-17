/* ============================================================
 * Dusk 网页版 —— 数据层 / 规则层 / Excel 引擎
 * 纯原生 JS，无任何外部依赖，离线可用
 * 规则与安卓版/鸿蒙版完全一致
 * ============================================================ */

(function (global) {
  'use strict';

  // ---------- 存储键 ----------
  var K_RECORDS = 'dusk_records_v1';      // { 'YYYY-MM-DD': Rec }
  var K_SETTINGS = 'dusk_settings_v1';    // Settings
  var K_OVERRIDES = 'dusk_overrides_v1';  // { 'YYYY-MM-DD': type }
  var K_META = 'dusk_meta_v1';            // { lastExportYear ... }

  function read(key, fallback) {
    try {
      var raw = global.localStorage.getItem(key);
      if (!raw) return fallback;
      return JSON.parse(raw);
    } catch (e) { return fallback; }
  }
  function write(key, val) {
    try { global.localStorage.setItem(key, JSON.stringify(val)); return true; }
    catch (e) { return false; }
  }

  // ---------- Settings ----------
  function defaultSettings() {
    return {
      standardOff: '17:00',       // 工作日标准下班（默认 17:00）
      restDeductMinutes: 60,      // 周末/节假日休息扣除（分钟）
      lockOnClear: true           // 清空全部数据需二次确认
    };
  }
  function getSettings() {
    var s = read(K_SETTINGS, null);
    var d = defaultSettings();
    if (!s || typeof s !== 'object') return d;
    return {
      standardOff: validTime(s.standardOff) ? s.standardOff : d.standardOff,
      restDeductMinutes: (typeof s.restDeductMinutes === 'number' && s.restDeductMinutes >= 0) ? s.restDeductMinutes : d.restDeductMinutes,
      lockOnClear: s.lockOnClear !== false
    };
  }
  function saveSettings(s) { return write(K_SETTINGS, s); }
  // 全局「标准下班」改动后：把当月未手动改过工作日标准下班的记录对齐到新值（只动当月）
  function syncStandardOffToMonth(year, month, oldOff, newOff) {
    var all = getRecords();
    var prefix = monthPrefix(year, month);
    var n = 0;
    Object.keys(all).forEach(function (s) {
      if (s.indexOf(prefix) !== 0) return;
      var r = all[s];
      var type = r.type || getDayType(s);
      if (!isWorkdayType(type)) return;
      var cur = normHHMM(r.standardOff || '');
      var oldN = normHHMM(oldOff || '');
      // 未手动设置过，或与旧全局值一致（含 17:00 / 17:00:00 / 全角冒号等写法）→ 对齐到新值
      if (!r.standardOff || !cur || cur === oldN) {
        if (r.standardOff !== newOff) { r.standardOff = newOff; n++; }
      }
    });
    if (n) write(K_RECORDS, all);
    return n;
  }

  // ---------- 日期工具 ----------
  function pad(n) { return n < 10 ? '0' + n : '' + n; }
  function toDateStr(d) {
    if (d instanceof Date) return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
    return String(d);
  }
  function today() { return toDateStr(new Date()); }
  function weekdayOf(dateStr) {
    var p = toDateStr(dateStr).split('-');
    return new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2])).getDay();
  }
  // 宽松解析时间：兼容 17:00、17:00:00、全角冒号、带空格（旧 Excel / 导入数据常见）
  function normHHMM(t) {
    if (typeof t !== 'string') return '';
    var m = /^\s*(\d{1,2})\s*[:：]\s*(\d{2})(?:\s*[:：]\s*\d{2})?\s*$/.exec(t);
    if (!m) return '';
    var h = Number(m[1]), mi = Number(m[2]);
    if (h < 0 || h > 47 || mi < 0 || mi > 59) return '';
    return pad(h) + ':' + pad(mi);
  }
  function validTime(t) {
    if (!t || typeof t !== 'string') return false;
    var m = /^(\d{1,2}):(\d{2})$/.exec(t);
    if (!m) return false;
    var h = Number(m[1]), mi = Number(m[2]);
    return h >= 0 && h <= 47 && mi >= 0 && mi <= 59;
  }
  function timeToMinutes(t) {
    var n = normHHMM(t);
    if (!n) return null;
    var p = n.split(':');
    return Number(p[0]) * 60 + Number(p[1]);
  }
  function minutesToTime(min) {
    var m = ((min % 1440) + 1440) % 1440;
    return pad(Math.floor(m / 60)) + ':' + pad(m % 60);
  }
  function monthPrefix(year, month) {
    return String(year) + '-' + pad(month);
  }
  function daysInMonth(year, month) {
    return new Date(year, month, 0).getDate();
  }

  // ---------- 节假日（国务院 2026/2027，离线内置，手动标记优先） ----------
  var HOLIDAYS = {
    2026: [
      ['2026-01-01', '2026-01-03'],
      ['2026-02-15', '2026-02-23'],
      ['2026-04-04', '2026-04-06'],
      ['2026-05-01', '2026-05-05'],
      ['2026-06-19', '2026-06-21'],
      ['2026-09-25', '2026-09-27'],
      ['2026-10-01', '2026-10-07']
    ],
    2027: [
      ['2027-01-01', '2027-01-03'],
      ['2027-02-05', '2027-02-13'],
      ['2027-04-03', '2027-04-05'],
      ['2027-05-01', '2027-05-05'],
      ['2027-06-09', '2027-06-09'],
      ['2027-09-15', '2027-09-15'],
      ['2027-10-01', '2027-10-07']
    ]
  };
  var MAKEUP = {
    2026: ['2026-01-04', '2026-02-14', '2026-02-28', '2026-05-09', '2026-09-20', '2026-10-10'],
    2027: ['2027-01-31', '2027-02-14', '2027-05-08', '2027-09-26', '2027-10-09']
  };
  var TYPE_LABEL = {
    workday: '工作日', weekend: '周末', holiday: '法定节假日',
    makeup: '调休上班', leave: '请假'
  };

  function builtinType(dateStr) {
    var s = toDateStr(dateStr);
    var year = Number(s.slice(0, 4));
    var days = HOLIDAYS[year] || [];
    for (var i = 0; i < days.length; i++) {
      if (s >= days[i][0] && s <= days[i][1]) return 'holiday';
    }
    var mk = MAKEUP[year] || [];
    if (mk.indexOf(s) >= 0) return 'makeup';
    return null;
  }
  // 最终类型：手动 > 内置节假日/调休 > 自然周末 > 工作日
  function getDayType(dateStr, overrides) {
    var s = toDateStr(dateStr);
    var ov = overrides || getOverrides();
    if (ov && ov[s]) return ov[s];
    var b = builtinType(s);
    if (b) return b;
    var w = weekdayOf(s);
    if (w === 0 || w === 6) return 'weekend';
    return 'workday';
  }
  function isWorkdayType(type) { return type === 'workday' || type === 'makeup'; }

  // ---------- 日期类型手动覆盖 ----------
  function getOverrides() { return read(K_OVERRIDES, {}); }
  function setDayType(dateStr, type) {
    var ov = getOverrides();
    var s = toDateStr(dateStr);
    var builtin = builtinType(s);
    var w = weekdayOf(s);
    var natural = builtin || (w === 0 || w === 6 ? 'weekend' : 'workday');
    if (type === natural || !type) delete ov[s];
    else ov[s] = type;
    write(K_OVERRIDES, ov);
    // 请假统一清空当日记录
    if (type === 'leave') removeRecord(s);
    else recalcDay(s);
    return getDayType(s, ov);
  }
  function isMarked(dateStr) {
    var s = toDateStr(dateStr);
    var ov = getOverrides();
    return !!(ov && ov[s] && ov[s] !== builtinType(s) &&
              ov[s] !== (weekdayOf(s) === 0 || weekdayOf(s) === 6 ? 'weekend' : 'workday'));
  }

  // ---------- 记录 ----------
  function getRecords() { return read(K_RECORDS, {}); }
  function getRecord(dateStr) { return getRecords()[toDateStr(dateStr)] || null; }
  function saveRecord(dateStr, rec) {
    var all = getRecords();
    all[toDateStr(dateStr)] = rec;
    return write(K_RECORDS, all);
  }
  function removeRecord(dateStr) {
    var all = getRecords();
    delete all[toDateStr(dateStr)];
    return write(K_RECORDS, all);
  }
  function clearAll() {
    write(K_RECORDS, {});
    write(K_OVERRIDES, {});
    write(K_META, {});
  }
  function monthRecords(year, month) {
    var all = getRecords();
    var prefix = monthPrefix(year, month);
    var out = {};
    Object.keys(all).forEach(function (d) { if (d.indexOf(prefix) === 0) out[d] = all[d]; });
    return out;
  }

  // ---------- 加班计算（与 overtime.js 一致） ----------
  var MAX_MINUTES = 16 * 60;
  function normalizeSpan(start, end) {
    if (start === null || end === null) return null;
    var e = end;
    if (e < start) e += 1440; // 下班早于上班 → 视为次日
    return e - start;
  }
  function calcOvertime(record, settings) {
    if (!record) return null;
    if (record.type === 'leave') return 0;
    var cfg = settings || getSettings();
    if (isWorkdayType(record.type)) {
      var off = timeToMinutes(record.standardOff || cfg.standardOff);
      var leave = timeToMinutes(record.leaveTime);
      if (off === null || leave === null) return null;
      var diff = leave - off;
      // 早退保护：离开早于标准下班 → 只有凌晨<08:00且跨天≤16h才按次日，否则记 0
      if (diff < 0) {
        if (leave < 8 * 60 && (diff + 1440) <= MAX_MINUTES) diff += 1440;
        else return 0;
      }
      return Math.max(0, diff);
    }
    var start = timeToMinutes(record.clockIn);
    var end = timeToMinutes(record.clockOut);
    if (start === null || end === null) return null;
    var span = normalizeSpan(start, end);
    if (span === null) return null;
    var deduct = (cfg.restDeductMinutes === undefined ? 60 : cfg.restDeductMinutes) || 0;
    return Math.max(0, span - deduct);
  }
  function isAnomaly(min) { return typeof min === 'number' && min > MAX_MINUTES; }
  function formatDuration(min) {
    if (min === null || min === undefined) return '';
    var h = Math.floor(min / 60), m = min % 60;
    if (h === 0) return m + '分钟';
    if (m === 0) return h + '小时';
    return h + '小时' + m + '分';
  }
  function compactDuration(min) {
    if (min === null || min === undefined || min <= 0) return '';
    var h = Math.floor(min / 60), m = min % 60;
    if (h === 0) return m + 'm';
    if (m === 0) return h + 'h';
    return h + 'h' + m + 'm';
  }
  // 重算某天记录的 overtimeMinutes（类型/标准时间变化后调用）
  function recalcDay(dateStr) {
    var all = getRecords();
    var s = toDateStr(dateStr);
    var r = all[s];
    if (!r) return;
    var type = getDayType(s);
    r.type = type;
    if (type === 'leave') { r.overtimeMinutes = 0; }
    else {
      var m = calcOvertime(r, getSettings());
      r.overtimeMinutes = (m === null ? 0 : m);
    }
    write(K_RECORDS, all);
  }
  // 只重算当前月（老板约定）
  function recalcMonth(year, month) {
    var all = getRecords();
    var prefix = monthPrefix(year, month);
    var cfg = getSettings();
    var changed = 0;
    Object.keys(all).forEach(function (s) {
      if (s.indexOf(prefix) !== 0) return;
      var r = all[s];
      var type = getDayType(s);
      var m = type === 'leave' ? 0 : calcOvertime(r, cfg);
      var newMin = (m === null ? 0 : m);
      if (r.type !== type || r.overtimeMinutes !== newMin) changed++;
      r.type = type;
      r.overtimeMinutes = newMin;
    });
    write(K_RECORDS, all);
    return changed;
  }

  // ---------- 快速打卡：构造/更新一条记录 ----------
  // 工作日只需要 leaveTime；周末/节假日需要 clockIn + clockOut
  function punch(dateStr, kind) {
    var s = toDateStr(dateStr);
    var all = getRecords();
    var r = all[s] || {};
    var type = getDayType(s);
    var cfg = getSettings();
    var now = new Date();
    var nowStr = pad(now.getHours()) + ':' + pad(now.getMinutes());
    r.type = type;
    if (isWorkdayType(type)) {
      r.standardOff = r.standardOff || cfg.standardOff;
      if (kind === 'leave') r.leaveTime = nowStr;
    } else {
      if (kind === 'in') r.clockIn = nowStr;
      else if (kind === 'out') r.clockOut = nowStr;
    }
    var m = calcOvertime(r, cfg);
    r.overtimeMinutes = (m === null ? 0 : m);
    all[s] = r;
    write(K_RECORDS, all);
    return { rec: r, minutes: m, anomaly: isAnomaly(m) };
  }

  // ---------- 月统计 ----------
  function monthSummary(year, month) {
    var recs = monthRecords(year, month);
    var cfg = getSettings();
    var work = 0, rest = 0, leaveDays = 0, otDays = 0;
    Object.keys(recs).forEach(function (d) {
      var r = recs[d];
      var type = r.type || getDayType(d);
      var min = r.overtimeMinutes;
      if (min === null || min === undefined) {
        min = calcOvertime(r, cfg);
        min = (min === null ? 0 : min);
      }
      if (type === 'leave') { leaveDays++; return; }
      if (min > 0) otDays++;
      if (type === 'weekend' || type === 'holiday') rest += min;
      else work += min;
    });
    return { work: work, rest: rest, total: work + rest, leaveDays: leaveDays, otDays: otDays, count: Object.keys(recs).length };
  }

  // ============================================================
  // Excel 引擎：零依赖 ZIP(store) + inlineStr，13 工作表
  // 与 exportExcel.js / Java/Xlsx.java 完全同构
  // ============================================================
  function utf8Encode(str) {
    var out = [];
    for (var i = 0; i < str.length; i++) {
      var c = str.charCodeAt(i);
      if (c < 0x80) out.push(c);
      else if (c < 0x800) out.push(0xc0 | (c >> 6), 0x80 | (c & 0x3f));
      else if (c >= 0xd800 && c <= 0xdbff) {
        var c2 = str.charCodeAt(++i);
        var cp = 0x10000 + ((c - 0xd800) << 10) + (c2 - 0xdc00);
        out.push(0xf0 | (cp >> 18), 0x80 | ((cp >> 12) & 0x3f), 0x80 | ((cp >> 6) & 0x3f), 0x80 | (cp & 0x3f));
      } else out.push(0xe0 | (c >> 12), 0x80 | ((c >> 6) & 0x3f), 0x80 | (c & 0x3f));
    }
    return new Uint8Array(out);
  }
  function escapeXml(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&apos;');
  }
  function unescapeXml(s) {
    return String(s).replace(/&lt;/g, '<').replace(/&gt;/g, '>')
      .replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
  }
  function colName(n) {
    var s = ''; n += 1;
    while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }
  function colIndex(letters) {
    var n = 0;
    for (var i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64);
    return n - 1;
  }
  function round2(n) { return Number((Number(n) || 0).toFixed(2)); }
  function blankIfZero(v) { return v ? v : ''; }

  var CRC_TABLE = (function () {
    var t = new Uint32Array(256);
    for (var n = 0; n < 256; n++) {
      var c = n;
      for (var k = 0; k < 8; k++) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
      t[n] = c >>> 0;
    }
    return t;
  })();
  function crc32(buf) {
    var c = 0xffffffff;
    for (var i = 0; i < buf.length; i++) c = CRC_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
    return (c ^ 0xffffffff) >>> 0;
  }
  function zipStore(files) {
    var out = [];
    function u16(v) { out.push(v & 0xff, (v >>> 8) & 0xff); }
    function u32(v) { out.push(v & 0xff, (v >>> 8) & 0xff, (v >>> 16) & 0xff, (v >>> 24) & 0xff); }
    function bytes(b) { for (var i = 0; i < b.length; i++) out.push(b[i]); }
    var central = [], offset = 0;
    files.forEach(function (f) {
      var name = utf8Encode(f.name), data = f.data, crc = crc32(data);
      u32(0x04034b50); u16(20); u16(0); u16(0); u16(0); u16(0);
      u32(crc); u32(data.length); u32(data.length);
      u16(name.length); u16(0); bytes(name); bytes(data);
      central.push({ name: name, crc: crc, size: data.length, offset: offset });
      offset += 30 + name.length + data.length;
    });
    var cdOffset = offset, cdSize = 0;
    central.forEach(function (c) {
      u32(0x02014b50); u16(20); u16(20); u16(0); u16(0); u16(0); u16(0);
      u32(c.crc); u32(c.size); u32(c.size);
      u16(c.name.length); u16(0); u16(0); u16(0); u16(0); u32(0); u32(c.offset);
      bytes(c.name);
      cdSize += 46 + c.name.length;
    });
    u32(0x06054b50); u16(0); u16(0); u16(central.length); u16(central.length);
    u32(cdSize); u32(cdOffset); u16(0);
    return new Uint8Array(out);
  }

  var XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  var ROOT_RELS = XML_DECL +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
    '</Relationships>';
  var STYLES = XML_DECL +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>' +
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>' +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="0"/></styleSheet>';

  function contentTypesXml(n) {
    var xml = XML_DECL + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>';
    for (var i = 1; i <= n; i++) xml += '<Override PartName="/xl/worksheets/sheet' + i + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>';
    xml += '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>';
    return xml;
  }
  function workbookXml(names) {
    var sheets = '';
    names.forEach(function (name, i) { sheets += '<sheet name="' + escapeXml(name) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>'; });
    return XML_DECL + '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>' + sheets + '</sheets></workbook>';
  }
  function workbookRelsXml(n) {
    var rels = '';
    for (var i = 1; i <= n; i++) rels += '<Relationship Id="rId' + i + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + i + '.xml"/>';
    rels += '<Relationship Id="rId' + (n + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>';
    return XML_DECL + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + rels + '</Relationships>';
  }
  function sheetXml(rows, widths) {
    var cols = '<cols>';
    (widths || []).forEach(function (w, i) { cols += '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>'; });
    cols += '</cols>';
    var sheetData = '<sheetData>';
    rows.forEach(function (row, ri) {
      var excelRow = ri + 1;
      var isHeader = ri === 0;
      var isTotal = ri === rows.length - 1 && /^(合计|全年合计)$/.test(String(row[0]));
      var style = (isHeader || isTotal) ? ' s="1"' : '';
      sheetData += '<row r="' + excelRow + '">';
      row.forEach(function (cell, ci) {
        var ref = colName(ci) + excelRow;
        if (typeof cell === 'number' && isFinite(cell)) sheetData += '<c r="' + ref + '"' + style + '><v>' + cell + '</v></c>';
        else {
          var text = escapeXml(cell == null ? '' : cell);
          if (text === '') sheetData += '<c r="' + ref + '"' + style + '/>';
          else sheetData += '<c r="' + ref + '" t="inlineStr"' + style + '><is><t>' + text + '</t></is></c>';
        }
      });
      sheetData += '</row>';
    });
    sheetData += '</sheetData>';
    return XML_DECL + '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' + cols + sheetData + '</worksheet>';
  }
  function buildXlsx(sheets) {
    var parts = [
      { name: '[Content_Types].xml', data: utf8Encode(contentTypesXml(sheets.length)) },
      { name: '_rels/.rels', data: utf8Encode(ROOT_RELS) },
      { name: 'xl/workbook.xml', data: utf8Encode(workbookXml(sheets.map(function (s) { return s.name; }))) },
      { name: 'xl/_rels/workbook.xml.rels', data: utf8Encode(workbookRelsXml(sheets.length)) },
      { name: 'xl/styles.xml', data: utf8Encode(STYLES) }
    ];
    sheets.forEach(function (sheet, i) {
      parts.push({ name: 'xl/worksheets/sheet' + (i + 1) + '.xml', data: utf8Encode(sheetXml(sheet.rows || [], sheet.widths)) });
    });
    return zipStore(parts);
  }

  // ---------- 业务：记录 -> 表格 ----------
  var WEEK_LABEL = ['日', '一', '二', '三', '四', '五', '六'];
  var HEADERS = ['日期', '星期', '类型', '标准下班', '离开打卡', '上班打卡', '下班打卡', '加班(分钟)', '加班(小时)', '备注'];
  var DETAIL_WIDTHS = [13, 8, 12, 11, 11, 11, 11, 13, 13, 24];
  var SUMMARY_HEADERS = ['月份', '工作日加班(分钟)', '周末节假日(分钟)', '月合计(分钟)', '月合计(小时)', '请假(天)', '加班天数'];
  var SUMMARY_WIDTHS = [12, 18, 20, 16, 16, 12, 12];

  function pick(r, keys) {
    for (var i = 0; i < keys.length; i++) {
      if (r[keys[i]] !== undefined && r[keys[i]] !== null && r[keys[i]] !== '') return r[keys[i]];
    }
    return '';
  }
  function formatTime(v) {
    if (typeof v === 'number') { var d = new Date(v); return pad(d.getHours()) + ':' + pad(d.getMinutes()); }
    return String(v == null ? '' : v).slice(0, 5);
  }
  function typeLabel(t) { return TYPE_LABEL[t] || t || '工作日'; }

  function buildMonthRows(records, year, month) {
    var prefix = monthPrefix(year, month);
    var dates = Object.keys(records || {}).filter(function (d) { return d.indexOf(prefix) === 0; }).sort();
    var rows = [HEADERS.slice()];
    var totalMinutes = 0, leaveDays = 0;
    dates.forEach(function (date) {
      var r = records[date] || {};
      var type = pick(r, ['type', 'dayType']);
      var minutes = Number(pick(r, ['overtimeMinutes', 'minutes'])) || 0;
      var isLeave = type === 'leave';
      var effective = isLeave ? 0 : minutes;
      if (isLeave) leaveDays++; else totalMinutes += effective;
      rows.push([
        date, WEEK_LABEL[weekdayOf(date)], typeLabel(type),
        formatTime(pick(r, ['standardOff', 'standardOffTime'])),
        formatTime(pick(r, ['leaveTime', 'leaveClock', 'leaveAt'])),
        formatTime(pick(r, ['clockIn', 'onTime', 'startAt'])),
        formatTime(pick(r, ['clockOut', 'offTime', 'endAt'])),
        blankIfZero(effective), blankIfZero(round2(effective / 60)),
        String(pick(r, ['note', 'remark']) || '')
      ]);
    });
    if (dates.length > 0) {
      var noteParts = [];
      if (leaveDays > 0) noteParts.push('请假 ' + leaveDays + ' 天');
      rows.push(['合计', '', '', '', '', '', '', blankIfZero(totalMinutes), blankIfZero(round2(totalMinutes / 60)), noteParts.join('，')]);
    }
    return rows;
  }

  function buildYearSheets(records, year) {
    var y = String(year);
    var summaryRows = [SUMMARY_HEADERS.slice()];
    var yearWork = 0, yearRest = 0, yearTotal = 0, yearLeave = 0, yearOtDays = 0;
    for (var m = 1; m <= 12; m++) {
      var prefix = monthPrefix(y, m);
      var workMin = 0, restMin = 0, leaveDays = 0, otDays = 0;
      Object.keys(records || {}).forEach(function (date) {
        if (date.indexOf(prefix) !== 0) return;
        var r = records[date] || {};
        var type = pick(r, ['type', 'dayType']);
        var minutes = Number(pick(r, ['overtimeMinutes', 'minutes'])) || 0;
        if (type === 'leave') leaveDays++;
        else {
          if (minutes > 0) otDays++;
          if (type === 'weekend' || type === 'holiday') restMin += minutes;
          else workMin += minutes;
        }
      });
      var monthTotal = workMin + restMin;
      summaryRows.push([m + '月', blankIfZero(workMin), blankIfZero(restMin), blankIfZero(monthTotal),
        blankIfZero(round2(monthTotal / 60)), blankIfZero(leaveDays), blankIfZero(otDays)]);
      yearWork += workMin; yearRest += restMin; yearTotal += monthTotal; yearLeave += leaveDays; yearOtDays += otDays;
    }
    summaryRows.push(['全年合计', blankIfZero(yearWork), blankIfZero(yearRest), blankIfZero(yearTotal),
      blankIfZero(round2(yearTotal / 60)), blankIfZero(yearLeave), blankIfZero(yearOtDays)]);
    var sheets = [{ name: '年度汇总', rows: summaryRows, widths: SUMMARY_WIDTHS.slice() }];
    for (var mm = 1; mm <= 12; mm++) sheets.push({ name: mm + '月', rows: buildMonthRows(records, y, mm), widths: DETAIL_WIDTHS.slice() });
    return sheets;
  }

  function buildYearXlsx(year) {
    return buildXlsx(buildYearSheets(getRecords(), year));
  }
  function fileNameFor(year) { return '加班统计_' + year + '.xlsx'; }

  // ---------- Excel 导入（从表反读记录，只认自己的表结构） ----------
  function normalizeType(label, date) {
    if (label === '工作日') return 'workday';
    if (label === '周末') return 'weekend';
    if (label === '法定节假日' || label === '节假日') return 'holiday';
    if (label === '调休上班' || label === '调休') return 'makeup';
    if (label === '请假') return 'leave';
    return getDayType(date, {});
  }
  // 极简 ZIP 读取（本程序生成的 xlsx 是 store 模式，无压缩）
  function unzipStore(bytes) {
    var files = {};
    var dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    var i = 0;
    // 扫描 local file header
    while (i + 30 <= bytes.length) {
      if (dv.getUint32(i, true) !== 0x04034b50) { i++; continue; }
      var nameLen = dv.getUint16(i + 26, true);
      var extraLen = dv.getUint16(i + 28, true);
      var compSize = dv.getUint32(i + 18, true);
      var nameBytes = bytes.subarray(i + 30, i + 30 + nameLen);
      var name = '';
      for (var k = 0; k < nameBytes.length; k++) name += String.fromCharCode(nameBytes[k]);
      var dataStart = i + 30 + nameLen + extraLen;
      if (name.indexOf('xl/worksheets/') === 0 && name.slice(-4) === '.xml') {
        files[name] = bytes.subarray(dataStart, dataStart + compSize);
      }
      i = dataStart + compSize;
    }
    return files;
  }
  function parseSheetXML(uint8) {
    var xml = new TextDecoder('utf-8').decode(uint8);
    var out = {};
    var rowRe = /<row[^>]*>([\s\S]*?)<\/row>/g, rm;
    var cellRe = /<c r="([A-Z]+)\d+"[^>]*?(?:\/>|>([\s\S]*?)<\/c>)/g;
    var inlineRe = /<t[^>]*>([\s\S]*?)<\/t>/;
    var numRe = /<v>([^<]*)<\/v>/;
    while ((rm = rowRe.exec(xml)) !== null) {
      var body = rm[1];
      var cells = {};
      var cm;
      cellRe.lastIndex = 0;
      while ((cm = cellRe.exec(body)) !== null) {
        var col = cm[1], inner = cm[2] || '', val = '';
        var im = inlineRe.exec(inner);
        if (im) val = unescapeXml(im[1]);
        else { var nm = numRe.exec(inner); if (nm) val = nm[1]; }
        cells[col] = val.trim();
      }
      var date = cells.A || '';
      if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) continue;
      var rec = {
        type: normalizeType(cells.C || '', date),
        standardOff: cells.D || '',
        leaveTime: cells.E || '',
        clockIn: cells.F || '',
        clockOut: cells.G || ''
      };
      var min = 0;
      if (cells.H) min = Math.round(Number(cells.H) || 0);
      rec.overtimeMinutes = min;
      rec.note = (cells.J === '请假' || (cells.J || '').indexOf('请假 ') === 0) ? '' : (cells.J || '');
      out[date] = rec;
    }
    return out;
  }
  function importXlsx(bytes) {
    var files = unzipStore(bytes);
    var parsed = {};
    Object.keys(files).forEach(function (name) {
      var part = parseSheetXML(files[name]);
      Object.keys(part).forEach(function (d) { parsed[d] = part[d]; });
    });
    return parsed;
  }
  // 合并导入：已存在日期不覆盖本地
  function mergeImport(parsed) {
    var all = getRecords();
    var added = 0, skipped = 0;
    Object.keys(parsed || {}).forEach(function (d) {
      if (all[d]) skipped++;
      else { all[d] = parsed[d]; added++; }
    });
    write(K_RECORDS, all);
    return { added: added, skipped: skipped };
  }

  // ---------- 导出到公开 API ----------
  global.Dusk = {
    // 存储
    getRecords: getRecords, getRecord: getRecord, saveRecord: saveRecord, removeRecord: removeRecord,
    clearAll: clearAll, monthRecords: monthRecords,
    getSettings: getSettings, saveSettings: saveSettings, defaultSettings: defaultSettings,
    getOverrides: getOverrides, setDayType: setDayType, isMarked: isMarked,
    // 规则
    today: today, toDateStr: toDateStr, pad: pad, weekdayOf: weekdayOf, validTime: validTime,
    timeToMinutes: timeToMinutes, minutesToTime: minutesToTime, daysInMonth: daysInMonth,
    getDayType: getDayType, builtinType: builtinType, isWorkdayType: isWorkdayType, isMarked: isMarked,
    TYPE_LABEL: TYPE_LABEL, HOLIDAYS: HOLIDAYS, MAKEUP: MAKEUP,
    calcOvertime: calcOvertime, isAnomaly: isAnomaly, formatDuration: formatDuration, compactDuration: compactDuration,
    recalcDay: recalcDay, recalcMonth: recalcMonth, punch: punch, monthSummary: monthSummary,
    syncStandardOffToMonth: syncStandardOffToMonth,
    // Excel
    buildYearXlsx: buildYearXlsx, fileNameFor: fileNameFor, importXlsx: importXlsx, mergeImport: mergeImport
  };
})(typeof window !== 'undefined' ? window : globalThis);
