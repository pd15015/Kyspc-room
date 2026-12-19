/**
 * KYSPC 소그룹 장소 예약 — Google Sheets + Apps Script 웹앱
 *
 * 시트
 *  - Bookings : id | sundayDate | room | slot | customTime | groupName | phone | pin | note | createdAt
 *  - Settings : key | value   (admin_pin, rooms, slots)
 *
 * API (GET · POST 모두 지원)
 *  - action=list                     → { ok, rooms, slots, roomRules, customSlot, bookings, serverTime }
 *  - action=book                     → 예약 추가 (고정 시간은 1개만, 기타는 여러 개)
 *                                      한 사람/소그룹당 같은 주일에 1개 장소만 예약할 수 있다.
 *                                      (같은 소그룹명 또는 같은 연락처로 이미 예약이 있으면 거절. 취소하면 다시 예약 가능)
 *
 * 장소별 시간 제한
 *  - 회의실·찬양대연습실은 '3부 예배 후' 와 '기타'(직접 적는 시간)만 예약할 수 있다. 아래 ROOM_SLOTS·ROOM_CUSTOM 참고.
 *  - 세번째 방은 1부·2부·3부 예배 후와 기타 시간을 모두 쓸 수 있다.
 *  - action=cancel&id=..&pin=..      → 예약 취소 (관리자 비밀번호도 허용)
 *  - GET 에 callback=함수명 을 주면 JSONP 로 응답
 *
 * 공개 목록에는 pin·phone·admin_pin 을 절대 넣지 않는다.
 */

var BOOKINGS_SHEET = 'Bookings';
var SETTINGS_SHEET = 'Settings';
var BOOKING_HEADERS = ['id', 'sundayDate', 'room', 'slot', 'customTime', 'groupName', 'phone', 'pin', 'note', 'createdAt'];
var SETTINGS_HEADERS = ['key', 'value'];
var DEFAULT_ROOMS = ['회의실', '찬양대연습실', '세번째 방'];
var DEFAULT_SLOTS = ['1부 예배 후', '2부 예배 후', '3부 예배 후'];
var CUSTOM_SLOT = '기타';
/**
 * 장소별로 예약할 수 있는 시간을 제한한다. 여기에 없는 장소는 slots 전체와 '기타'를 모두 쓸 수 있다.
 *  - 회의실: 3부 예배 후
 *  - 찬양대연습실: 3부 예배 후
 */
var ROOM_SLOTS = { '회의실': ['3부 예배 후'], '찬양대연습실': ['3부 예배 후'] };
/** 위 장소에서 '기타'(직접 적는 시간)도 받을지. 여기 없는 장소는 기타 허용. */
var ROOM_CUSTOM = { '회의실': true, '찬양대연습실': true };
var DEFAULT_ADMIN_PIN = 'ADMIN_PIN_HERE';
var DEFAULT_BOOKING_PIN = '0000';

/* ─────────────────────────  웹앱 진입점  ───────────────────────── */

function doGet(e) {
  return respond_(e, true);
}

function doPost(e) {
  return respond_(e, false);
}

function respond_(e, isGet) {
  var params = {};
  var p = (e && e.parameter) ? e.parameter : {};
  for (var k in p) {
    if (p[k] !== '' && p[k] !== null && p[k] !== undefined) params[k] = p[k];
  }
  if (!isGet && e && e.postData && e.postData.contents) {
    var body = null;
    try { body = JSON.parse(e.postData.contents); } catch (err) { body = null; }
    if (body && typeof body === 'object') {
      for (var b in body) params[b] = body[b];
    }
  }

  var out;
  try {
    out = route_(params);
  } catch (err) {
    out = { ok: false, error: '서버 오류: ' + errText_(err) };
  }

  var json = JSON.stringify(out);
  var cb = String(params.callback || '').trim();
  if (cb && /^[A-Za-z_$][A-Za-z0-9_$.]*$/.test(cb)) {
    return ContentService.createTextOutput(cb + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

function route_(params) {
  var action = String(params.action || 'list').trim().toLowerCase();
  if (!action || action === 'list') return list_(params);
  if (action === 'book') return book_(params);
  if (action === 'cancel') return cancel_(params);
  return { ok: false, error: '알 수 없는 요청입니다: ' + action };
}

/* ─────────────────────────  동작  ───────────────────────── */

function list_(params) {
  var conf = readConfig_();
  var sheet = getBookingsSheet_();
  var rows = readBookings_(sheet);
  var bookings = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    bookings.push({
      id: r.id,
      sundayDate: r.sundayDate,
      room: r.room,
      slot: r.slot,
      customTime: r.customTime,
      groupName: r.groupName,
      note: r.note,
      createdAt: r.createdAt
    });
  }
  bookings.sort(function (a, b) {
    if (a.sundayDate !== b.sundayDate) return a.sundayDate < b.sundayDate ? -1 : 1;
    if (a.room !== b.room) return a.room < b.room ? -1 : 1;
    return a.slot < b.slot ? -1 : a.slot > b.slot ? 1 : 0;
  });

  return {
    ok: true,
    rooms: conf.rooms,
    slots: conf.slots,
    customSlot: CUSTOM_SLOT,
    roomRules: buildRoomRules_(conf),
    bookings: bookings,
    serverTime: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm')
  };
}

function book_(params) {
  var sundayDate = normDate_(params.sundayDate);
  if (!sundayDate) return { ok: false, error: '날짜를 선택해 주세요.' };

  var room = String(params.room || '').trim();
  var slot = String(params.slot || '').trim();
  var customTime = String(params.customTime || '').trim();
  var groupName = String(params.groupName || '').trim();
  var phone = String(params.phone || '').trim();
  var note = String(params.note || '').trim();
  var pin = normPin_(params.pin, true);

  var conf = readConfig_();
  if (conf.rooms.indexOf(room) < 0) return { ok: false, error: '장소를 선택해 주세요.' };

  var rule = roomRule_(conf, room);
  var isCustom = (slot === CUSTOM_SLOT);
  if (isCustom) {
    if (!rule.custom) return { ok: false, error: rule.error };
    if (!customTime) return { ok: false, error: '기타 시간을 입력해 주세요.' };
  } else {
    if (conf.slots.indexOf(slot) < 0) return { ok: false, error: '시간을 선택해 주세요.' };
    if (rule.slots.indexOf(slot) < 0) return { ok: false, error: rule.error };
  }
  if (!groupName) return { ok: false, error: '소그룹명(이름)을 입력해 주세요.' };
  if (groupName.length > 60) groupName = groupName.substring(0, 60);
  if (customTime.length > 40) customTime = customTime.substring(0, 40);
  if (phone.length > 30) phone = phone.substring(0, 30);
  if (note.length > 300) note = note.substring(0, 300);
  if (pin === false) return { ok: false, error: '취소용 비밀번호는 숫자 4자리로 입력해 주세요.' };
  if (!pin) pin = DEFAULT_BOOKING_PIN;

  var lock = LockService.getScriptLock();
  try {
    if (!lock.tryLock(10000)) {
      return { ok: false, error: '예약 요청이 몰리고 있습니다. 잠시 후 다시 시도해 주세요.' };
    }
  } catch (err) {
    return { ok: false, error: '잠시 후 다시 시도해 주세요.' };
  }

  try {
    var sheet = getBookingsSheet_();
    var rows = readBookings_(sheet);

    if (!isCustom) {
      for (var i = 0; i < rows.length; i++) {
        if (rows[i].sundayDate === sundayDate && rows[i].room === room && rows[i].slot === slot) {
          return { ok: false, error: '이미 예약된 시간입니다.' };
        }
      }
    }

    // 한 사람/소그룹당 주일 1개 장소만 예약한다. 같은 주일에 같은 소그룹명(공백·대소문자 무시) 또는
    // 같은 연락처(숫자만 비교)로 이미 예약이 있으면 거절한다. 취소하면 행이 지워지므로 다시 예약할 수 있다.
    var dup = findSameSundayBooking_(rows, sundayDate, groupName, phone);
    if (dup) return { ok: false, error: onePerSundayError_(dup) };

    var id = 'bk_' + Date.now().toString(36) + Math.random().toString(36).substring(2, 6);
    var createdAt = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    // appendRow 는 '0000' 을 숫자 0 으로 바꿔 버려서 setValues 로 쓴다(pin 열은 텍스트 서식).
    var nextRow = sheet.getLastRow() + 1;
    sheet.getRange(nextRow, 8).setNumberFormat('@');
    sheet.getRange(nextRow, 1, 1, BOOKING_HEADERS.length)
      .setValues([[id, sundayDate, room, slot, customTime, groupName, phone, pin, note, createdAt]]);

    return {
      ok: true,
      id: id,
      booking: {
        id: id,
        sundayDate: sundayDate,
        room: room,
        slot: slot,
        customTime: customTime,
        groupName: groupName,
        note: note,
        createdAt: createdAt
      }
    };
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

function cancel_(params) {
  var id = String(params.id || '').trim();
  var pin = normPin_(params.pin, false);
  if (!id) return { ok: false, error: '취소할 예약을 찾을 수 없습니다.' };

  var lock = LockService.getScriptLock();
  try {
    if (!lock.tryLock(10000)) {
      return { ok: false, error: '요청이 몰리고 있습니다. 잠시 후 다시 시도해 주세요.' };
    }
  } catch (err) {
    return { ok: false, error: '잠시 후 다시 시도해 주세요.' };
  }

  try {
    var sheet = getBookingsSheet_();
    var rows = readBookings_(sheet);
    var target = null;
    for (var i = 0; i < rows.length; i++) {
      if (rows[i].id === id) { target = rows[i]; break; }
    }
    if (!target) return { ok: false, error: '이미 취소되었거나 없는 예약입니다.' };

    var conf = readConfig_();
    var isAdmin = (pin && pin === conf.adminPin);
    if (!isAdmin && pin !== target.pin) {
      return { ok: false, error: '비밀번호가 맞지 않습니다.' };
    }

    sheet.deleteRow(target.rowIndex);
    return { ok: true, id: id, groupName: target.groupName, admin: isAdmin };
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

/* ─────────────────────────  시트  ───────────────────────── */

function getSs_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('스프레드시트에 연결된 스크립트가 아닙니다.');
  return ss;
}

function getOrCreateSheet_(ss, name, headers, first) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    var all = ss.getSheets();
    // 기본으로 만들어진 빈 Sheet1 은 첫 탭 이름으로 바꿔 쓴다.
    var blank = null;
    for (var i = 0; i < all.length; i++) {
      var s = all[i];
      if (s.getName() === 'Sheet1' && s.getLastRow() === 0 && s.getLastColumn() <= 1) { blank = s; break; }
    }
    if (first && blank) {
      blank.setName(name);
      sheet = blank;
    } else {
      sheet = ss.insertSheet(name);
    }
  }

  if (headers && headers.length) {
    var cur = sheet.getLastRow() === 0
      ? []
      : sheet.getRange(1, 1, 1, headers.length).getValues()[0];
    // 헤더 줄을 읽어서 다른 값으로 채워진 상태(예전 레이아웃)일 때만 덮어쓴다.
    var same = true;
    for (var j = 0; j < headers.length; j++) {
      if (String(cur[j] || '').trim() !== headers[j]) { same = false; break; }
    }
    if (!same && sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    } else if (!same) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    }
    if (sheet.getFrozenRows() < 1) sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  }
  return sheet;
}

function getBookingsSheet_() {
  var ss = getSs_();
  var sheet = getOrCreateSheet_(ss, BOOKINGS_SHEET, BOOKING_HEADERS, true);
  // pin 열은 항상 텍스트(0000 이 0 으로 바뀌지 않게)
  var maxRows = sheet.getMaxRows();
  if (maxRows > 1) {
    sheet.getRange(2, 8, maxRows - 1, 1).setNumberFormat('@');
  }
  sheet.setColumnWidth(1, 110);
  sheet.setColumnWidth(2, 100);
  sheet.setColumnWidth(3, 130);
  sheet.setColumnWidth(4, 120);
  sheet.setColumnWidth(6, 160);
  sheet.setColumnWidth(9, 260);
  sheet.setColumnWidth(10, 140);
  return sheet;
}

function readBookings_(sheet) {
  var out = [];
  var last = sheet.getLastRow();
  if (last < 2) return out;
  var values = sheet.getRange(2, 1, last - 1, BOOKING_HEADERS.length).getValues();
  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var id = String(row[0] || '').trim();
    if (!id) continue;
    out.push({
      rowIndex: i + 2,
      id: id,
      sundayDate: normDate_(row[1]),
      room: String(row[2] || '').trim(),
      slot: String(row[3] || '').trim(),
      customTime: String(row[4] || '').trim(),
      groupName: String(row[5] || '').trim(),
      phone: String(row[6] || '').trim(),
      pin: normPin_(row[7], false) || DEFAULT_BOOKING_PIN,
      note: String(row[8] || '').trim(),
      createdAt: (row[9] instanceof Date)
        ? Utilities.formatDate(row[9], Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm')
        : String(row[9] || '').trim()
    });
  }
  return out;
}

function readConfig_() {
  var ss = getSs_();
  var sheet = getOrCreateSheet_(ss, SETTINGS_SHEET, SETTINGS_HEADERS, false);
  var map = {};
  var last = sheet.getLastRow();
  if (last > 1) {
    var rows = sheet.getRange(2, 1, last - 1, 2).getValues();
    for (var i = 0; i < rows.length; i++) {
      var key = String(rows[i][0] || '').trim();
      if (!key) continue;
      map[key] = rows[i][1];
    }
  }

  var changed = false;

  var rooms = splitList_(map['rooms']);
  if (!rooms.length) { map['rooms'] = DEFAULT_ROOMS.join(','); rooms = DEFAULT_ROOMS.slice(); changed = true; }
  var slots = splitList_(map['slots']);
  if (!slots.length) { map['slots'] = DEFAULT_SLOTS.join(','); slots = DEFAULT_SLOTS.slice(); changed = true; }
  var adminPin = normPin_(map['admin_pin'], false);
  if (!adminPin) { map['admin_pin'] = DEFAULT_ADMIN_PIN; adminPin = DEFAULT_ADMIN_PIN; changed = true; }

  if (changed) {
    var keys = ['rooms', 'slots', 'admin_pin'];
    for (var k = 0; k < keys.length; k++) {
      setSetting_(sheet, keys[k], map[keys[k]]);
    }
  }

  return { rooms: rooms, slots: slots, adminPin: adminPin };
}

/* ─────────────────────────  장소별 시간 제한  ───────────────────────── */

/** 한 장소에서 예약할 수 있는 시간과 '기타' 허용 여부, 제한 안내 문구. */
function roomRule_(conf, room) {
  var key = String(room || '').trim();
  if (!Object.prototype.hasOwnProperty.call(ROOM_SLOTS, key)) {
    return { room: key, slots: conf.slots.slice(), custom: true, restricted: false, error: '' };
  }
  var only = ROOM_SLOTS[key];
  var out = [];
  for (var i = 0; i < only.length; i++) {
    if (conf.slots.indexOf(only[i]) >= 0) out.push(only[i]);
  }
  if (!out.length) out = only.slice();
  var custom = ROOM_CUSTOM[key] !== false;
  return {
    room: key,
    slots: out,
    custom: custom,
    restricted: true,
    error: subject_(key) + ' ' + out.join(', ') + (custom ? ' 또는 기타 시간' : '') + '에만 예약할 수 있습니다.'
  };
}

/** 화면에서 쓰도록 모든 장소의 규칙을 한 번에 돌려준다. */
function buildRoomRules_(conf) {
  var out = {};
  for (var i = 0; i < conf.rooms.length; i++) {
    var r = roomRule_(conf, conf.rooms[i]);
    out[r.room] = { slots: r.slots, custom: r.custom, restricted: r.restricted };
  }
  return out;
}

/** 받침에 따라 '은'/'는' 을 붙인다. (회의실은 / 세번째 방은 / 연습실은) */
function subject_(word) {
  var s = String(word || '').trim();
  if (!s) return s;
  var code = s.charCodeAt(s.length - 1);
  if (code >= 0xAC00 && code <= 0xD7A3) {
    return s + (((code - 0xAC00) % 28) ? '은' : '는');
  }
  return s + '은(는)';
}

function setSetting_(sheet, key, value) {
  var last = sheet.getLastRow();
  if (last > 1) {
    var rows = sheet.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][0] || '').trim() === key) {
        sheet.getRange(i + 2, 2).setValue(value);
        return;
      }
    }
  }
  sheet.appendRow([key, value]);
}

/* ─────────────────────────  값 다듬기  ───────────────────────── */

function splitList_(value) {
  return String(value || '')
    .split(',')
    .map(function (s) { return String(s).trim(); })
    .filter(function (s) { return !!s; });
}

function normDate_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  var s = String(value || '').trim();
  if (!s) return '';
  var m = s.match(/(\d{4})[-./](\d{1,2})[-./](\d{1,2})/);
  if (!m) return '';
  return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
}

/** 이름 비교용 키: 공백을 모두 없애고 소문자로 맞춘다. (예: '사랑 소그룹' = '사랑소그룹') */
function nameKey_(value) {
  var s = String(value || '');
  if (s.normalize) { try { s = s.normalize('NFC'); } catch (e) {} }
  return s.replace(/\s+/g, '').toLowerCase();
}

/** 연락처 비교용 키: 숫자만 남기고, 국가번호 +82(82)로 시작하면 0으로 맞춘다. */
function phoneKey_(value) {
  var d = String(value || '').replace(/\D+/g, '');
  if (d.length >= 11 && d.substring(0, 2) === '82') d = '0' + d.substring(2);
  return d;
}

/** 같은 주일에 이미 예약된 같은 사람/소그룹(소그룹명 또는 연락처 일치)을 찾는다. 없으면 null. */
function findSameSundayBooking_(rows, sundayDate, groupName, phone) {
  var nk = nameKey_(groupName);
  var pk = phoneKey_(phone);
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (r.sundayDate !== sundayDate) continue;
    if (nk && nameKey_(r.groupName) === nk) return r;
    if (pk && phoneKey_(r.phone) === pk) return r;
  }
  return null;
}

/** 주일 1인·1그룹 1장소 제한 오류 문구. */
function onePerSundayError_(dup) {
  var time = (dup.slot === CUSTOM_SLOT) ? (dup.customTime || '기타 시간') : dup.slot;
  return '한 사람/소그룹당 주일 1개 장소만 예약할 수 있습니다. 이 주일에는 이미 \'' + dup.room + ' · ' + time
    + '\'에 \'' + dup.groupName + '\' 이름으로 예약되어 있습니다. 다른 장소로 옮기려면 기존 예약을 취소한 뒤 다시 예약해 주세요.';
}

/** pin 은 항상 4자리 문자열. strict=true 이면 4자리가 아닐 때 false 를 돌려준다. */
function normPin_(value, strict) {
  if (value === null || value === undefined || value === '') return '';
  var s = String(value).trim().replace(/^'/, '');
  if (s === '0') s = '0000';
  if (!/^\d+$/.test(s)) return strict ? false : '';
  if (!strict) {
    if (s.length > 6) return s.substring(0, 6);
    // 0123 이 숫자 123 으로 저장된 경우를 되살린다.
    if (s.length < 4) return ('0000' + s).slice(-4);
    return s;
  }
  if (s.length === 4) return s;
  // 4자리가 아니면 앞을 0 으로 채운다(0000 입력이 0 으로 오는 경우 대비)
  if (s.length < 4) return ('0000' + s).slice(-4);
  return false;
}

function errText_(err) {
  if (!err) return '알 수 없는 오류';
  return String(err.message || err);
}

/* ─────────────────────────  관리용  ───────────────────────── */

/** 에디터에서 직접 실행: 시트·설정을 만들고 요약을 로그에 남긴다. */
function setup() {
  var conf = readConfig_();
  var sheet = getBookingsSheet_();
  var info = {
    spreadsheet: getSs_().getUrl(),
    rooms: conf.rooms,
    slots: conf.slots,
    roomRules: buildRoomRules_(conf),
    bookings: readBookings_(sheet).length
  };
  Logger.log(JSON.stringify(info, null, 2));
  return info;
}

/** 예약 전체를 지운다(테스트 정리용). 관리자만 실행. */
function clearBookings() {
  var sheet = getBookingsSheet_();
  var last = sheet.getLastRow();
  if (last > 1) sheet.deleteRows(2, last - 1);
  return { ok: true };
}
