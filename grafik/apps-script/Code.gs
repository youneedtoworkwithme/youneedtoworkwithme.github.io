/**
 * Мій графік — бекенд сайту.
 * Живе всередині таблиці «Мій графік — налаштування сайту» (Розширення → Apps Script).
 *
 * Що робить:
 *  - рахує вільні слоти з твого Google Календаря за годинами з вкладки «Налаштування»;
 *  - пускає людей за логіном і паролем з вкладки «Користувачі» і показує кожному своє;
 *  - записує одразу в календар або створює заявку у вкладці «Заявки» (за правилами з «Типи записів»);
 *  - дівчині й тобі показує події календаря і справи з Todoist.
 *
 * Перший запуск: вибери функцію setup і натисни «Виконати», дай дозволи.
 * Todoist: у «Налаштуваннях проєкту» → «Властивості скрипта» додай TODOIST_TOKEN
 * (токен береш у Todoist: Налаштування → Інтеграції → Розробник).
 */

var TZ = 'Europe/Kiev';
var SHEET_SETTINGS = 'Налаштування';
var SHEET_TYPES = 'Типи записів';
var SHEET_USERS = 'Користувачі';
var SHEET_REQ = 'Заявки';
var SHEET_NOTES = 'Записки';
var TOKEN_DAYS = 30;

var ROLE_FROM_UA = { 'я': 'me', 'дівчина': 'gf', 'друг': 'friend', 'колега': 'colleague', 'бізнес': 'business', 'гість': 'guest' };
var ROLE_TO_UA = { me: 'я', gf: 'дівчина', friend: 'друг', colleague: 'колега', business: 'бізнес', guest: 'гість' };
var WEEKDAYS = ['Понеділок', 'Вівторок', 'Середа', 'Четвер', "П'ятниця", 'Субота', 'Неділя'];

/* ---------------- вхідні точки ---------------- */

function doGet(e) {
  return json_({ ok: true, service: 'grafik', time: new Date().toISOString() });
}

function doPost(e) {
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    hashPlainPasswords_();
    var me = userFromToken_(body.token);
    var a = body.action;
    if (a === 'init') return json_(apiInit_(me));
    if (a === 'login') return json_(apiLogin_(body));
    if (a === 'slots') return json_(apiSlots_(me, body));
    if (a === 'book') return json_(apiBook_(me, body));
    if (a === 'agenda') return json_(apiAgenda_(me));
    if (a === 'requests') return json_(apiRequests_(me));
    if (a === 'decide') return json_(apiDecide_(me, body));
    if (a === 'note') return json_(apiNote_(me, body));
    return json_({ error: 'Невідома дія' });
  } catch (err) {
    return json_({ error: String(err && err.message ? err.message : err) });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- налаштування ---------------- */

function setup() {
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('SECRET')) {
    props.setProperty('SECRET', Utilities.getUuid() + Utilities.getUuid());
  }
  var req = ss_().getSheetByName(SHEET_REQ);
  req.getRange('B2:B').setNumberFormat('dd.MM.yyyy HH:mm');
  req.getRange('G2:H').setNumberFormat('dd.MM.yyyy HH:mm');
  hashPlainPasswords_();
  CalendarApp.getDefaultCalendar().getName(); // просить дозвіл на календар
  Logger.log('Готово. Тепер: Розгорнути → Нове розгортання → Вебзастосунок.');
}

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function settings_() {
  var rows = ss_().getSheetByName(SHEET_SETTINGS).getDataRange().getValues();
  var m = {};
  rows.forEach(function (r) { if (r[0]) m[String(r[0]).trim()] = r[1]; });
  var num = function (k, d) { var v = Number(m[k]); return isFinite(v) && v > 0 ? v : d; };
  var hours = WEEKDAYS.map(function (d) { return String(m[d] || ''); });
  return {
    name: String(m["Ім'я на сайті"] || 'Мій графік'),
    subtitle: String(m['Підзаголовок'] || ''),
    step: num('Крок слотів, хв', 30),
    days: Math.min(num('Днів наперед', 14), 60),
    minHours: Number(m['Мінімум годин до запису']) >= 0 ? Number(m['Мінімум годин до запису']) : 3,
    buffer: Number(m['Пауза між зустрічами, хв']) >= 0 ? Number(m['Пауза між зустрічами, хв']) : 15,
    hours: hours,
    email: String(m['Сповіщення на пошту'] || 'так').toLowerCase().indexOf('так') === 0,
    hidden: String(m['Приховане слово'] || '#приват').trim(),
    holidayMode: String(m['Свята'] || 'як вихідний').toLowerCase(),
    holidayCal: String(m['Календар свят'] || 'uk.ukrainian#holiday@group.v.calendar.google.com').trim()
  };
}

function rolesList_(cell) {
  var s = String(cell || '').toLowerCase();
  if (s.indexOf('всі') >= 0) return ['*'];
  return s.split(/[,;]+/).map(function (x) { return ROLE_FROM_UA[x.trim()] || ''; }).filter(String);
}

function types_() {
  var rows = ss_().getSheetByName(SHEET_TYPES).getDataRange().getValues().slice(1);
  return rows.filter(function (r) { return r[0] && r[1]; }).map(function (r) {
    return {
      id: String(r[0]).trim(),
      name: String(r[1]).trim(),
      minutes: Number(r[2]) || 60,
      visible: rolesList_(r[3]),
      instant: rolesList_(r[4]),
      desc: String(r[5] || ''),
      hours: String(r[6] || '').trim()
    };
  });
}

function typesFor_(role) {
  return types_().filter(function (t) {
    return role === 'me' || t.visible.indexOf('*') >= 0 || t.visible.indexOf(role) >= 0;
  }).map(function (t) {
    return {
      id: t.id, name: t.name, minutes: t.minutes, desc: t.desc, hours: t.hours,
      instant: role === 'me' || t.instant.indexOf('*') >= 0 || t.instant.indexOf(role) >= 0
    };
  });
}

/* ---------------- користувачі й токени ---------------- */

function users_() {
  var sh = ss_().getSheetByName(SHEET_USERS);
  return sh.getDataRange().getValues().slice(1).map(function (r, i) {
    return {
      row: i + 2,
      login: String(r[0] || '').trim().toLowerCase(),
      pass: String(r[1] || ''),
      role: ROLE_FROM_UA[String(r[2] || '').trim().toLowerCase()] || '',
      name: String(r[3] || r[0] || '').trim(),
      active: String(r[4] || 'так').toLowerCase().indexOf('ні') !== 0,
      greeting: String(r[6] || '').trim()
    };
  }).filter(function (u) { return u.login; });
}

function hex_(bytes) {
  return bytes.map(function (b) { var v = (b < 0 ? b + 256 : b).toString(16); return v.length === 1 ? '0' + v : v; }).join('');
}

function hashPass_(pass, salt) {
  return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pass, Utilities.Charset.UTF_8));
}

function hashPlainPasswords_() {
  var sh = ss_().getSheetByName(SHEET_USERS);
  users_().forEach(function (u) {
    if (u.pass && u.pass.indexOf('sha256$') !== 0) {
      var salt = Utilities.getUuid().slice(0, 8);
      sh.getRange(u.row, 2).setValue('sha256$' + salt + '$' + hashPass_(u.pass, salt));
    }
  });
}

function checkPass_(stored, pass) {
  var p = String(stored).split('$');
  if (p.length !== 3 || p[0] !== 'sha256') return false;
  return hashPass_(pass, p[1]) === p[2];
}

function b64_(s) { return Utilities.base64EncodeWebSafe(s, Utilities.Charset.UTF_8).replace(/=+$/, ''); }
function unb64_(s) {
  while (s.length % 4) s += '=';
  return Utilities.newBlob(Utilities.base64DecodeWebSafe(s)).getDataAsString('UTF-8');
}
function sign_(payload) {
  var secret = PropertiesService.getScriptProperties().getProperty('SECRET');
  if (!secret) throw new Error('Спершу запусти функцію setup у редакторі Apps Script');
  return b64_(hex_(Utilities.computeHmacSha256Signature(payload, secret, Utilities.Charset.UTF_8)));
}

function makeToken_(u) {
  var payload = b64_(JSON.stringify({ l: u.login, exp: Date.now() + TOKEN_DAYS * 86400000 }));
  return payload + '.' + sign_(payload);
}

function userFromToken_(token) {
  var guest = { role: 'guest', name: '', login: '' };
  if (!token || String(token).indexOf('.') < 0) return guest;
  var parts = String(token).split('.');
  if (sign_(parts[0]) !== parts[1]) return guest;
  var data = JSON.parse(unb64_(parts[0]));
  if (!data.exp || data.exp < Date.now()) return guest;
  var u = users_().filter(function (x) { return x.login === data.l; })[0];
  if (!u || !u.active || !u.role) return guest; // вимкнув у таблиці — доступ одразу зникає
  return { role: u.role, name: u.name, login: u.login, greeting: u.greeting };
}

function apiLogin_(b) {
  var login = String(b.login || '').trim().toLowerCase();
  var cache = CacheService.getScriptCache();
  var key = 'fail_' + login;
  var fails = Number(cache.get(key) || 0);
  if (fails >= 8) return { error: 'Забагато спроб. Спробуй через 15 хвилин' };
  var u = users_().filter(function (x) { return x.login === login; })[0];
  if (!u || !u.active || !u.role || !u.pass || !checkPass_(u.pass, String(b.password || ''))) {
    cache.put(key, String(fails + 1), 900);
    return { error: 'Невірний логін або пароль' };
  }
  cache.remove(key);
  return { token: makeToken_(u), role: u.role, roleUa: ROLE_TO_UA[u.role], name: u.name };
}

/* ---------------- головні дані ---------------- */

function apiInit_(me) {
  var s = settings_();
  return {
    name: s.name, subtitle: s.subtitle, days: s.days,
    role: me.role, roleUa: ROLE_TO_UA[me.role], userName: me.name, greeting: me.greeting || '',
    types: typesFor_(me.role)
  };
}

function parseWindows_(text) {
  var out = [];
  String(text || '').split(',').forEach(function (part) {
    var m = part.trim().match(/^(\d{1,2})[:.](\d{2})\s*[-–—]\s*(\d{1,2})[:.](\d{2})$/);
    if (m) out.push([pad_(m[1]) + ':' + m[2], pad_(m[3]) + ':' + m[4]]);
  });
  return out;
}
function pad_(x) { x = String(x); return x.length === 1 ? '0' + x : x; }
function at_(dateStr, hm) {
  if (hm === '24:00') { var d = Utilities.parseDate(dateStr + ' 23:59', TZ, 'yyyy-MM-dd HH:mm'); return new Date(d.getTime() + 60000); }
  return Utilities.parseDate(dateStr + ' ' + hm, TZ, 'yyyy-MM-dd HH:mm');
}

/* Свої години типу: "будні: 07:30-08:30, 18:30-22:00; вихідні: 10:00-21:00; свята: 11:00-15:00".
   Мітки: будні, вихідні, щодня, свята, пн, вт, ср, чт, пт, сб, нд. Порожньо означає загальні години з «Налаштувань». */
var DAY_LABELS = { 'пн': [0], 'вт': [1], 'ср': [2], 'чт': [3], 'пт': [4], 'сб': [5], 'нд': [6],
  'будні': [0, 1, 2, 3, 4], 'вихідні': [5, 6], 'щодня': [0, 1, 2, 3, 4, 5, 6] };

function windowsFor_(type, s, wd, holiday) {
  if (holiday && s.holidayMode.indexOf('без') === 0) return '';
  var useWd = holiday && s.holidayMode.indexOf('як вихідн') === 0 ? 6 : wd;
  if (!type.hours) return s.hours[useWd];
  var byDay = {}, holidayText = null;
  type.hours.split(';').forEach(function (seg) {
    var i = seg.indexOf(':');
    if (i < 0) return;
    var label = seg.slice(0, i).trim().toLowerCase(), win = seg.slice(i + 1).trim();
    if (label === 'свята') { holidayText = win; return; }
    label.split(/[,\s]+/).forEach(function (l) { (DAY_LABELS[l] || []).forEach(function (d) { byDay[d] = win; }); });
  });
  if (holiday && holidayText !== null) return holidayText;
  return byDay[useWd] || '';
}

function holidays_(from, to, s) {
  var out = {};
  if (s.holidayMode.indexOf('не врах') === 0 || !s.holidayCal) return out;
  try {
    var cal = CalendarApp.getCalendarById(s.holidayCal) || CalendarApp.subscribeToCalendar(s.holidayCal, { hidden: true });
    cal.getEvents(from, to).forEach(function (ev) {
      if (/observance|пам.?ятн|пам'ятн/i.test(ev.getDescription() || '')) return;
      var d = ev.getAllDayStartDate ? ev.getAllDayStartDate() : ev.getStartTime();
      var key = Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
      out[key] = ev.getTitle();
    });
  } catch (e) {}
  return out;
}

function busy_(from, to, s) {
  var buf = s.buffer * 60000;
  var list = [];
  CalendarApp.getDefaultCalendar().getEvents(from, to).forEach(function (ev) {
    if (ev.isAllDayEvent()) return;
    try { if (ev.getMyStatus() === CalendarApp.GuestStatus.NO) return; } catch (e) {}
    list.push([ev.getStartTime().getTime() - buf, ev.getEndTime().getTime() + buf]);
  });
  pendingRows_().forEach(function (r) {
    list.push([r.start.getTime() - buf, r.end.getTime() + buf]);
  });
  return list;
}

function pendingRows_() {
  var sh = ss_().getSheetByName(SHEET_REQ);
  return sh.getDataRange().getValues().slice(1).map(function (r, i) {
    return { row: i + 2, id: r[0], created: r[1], name: r[2], contact: r[3], role: r[4], type: r[5], start: r[6], end: r[7], comment: r[8], status: r[9] };
  }).filter(function (r) { return r.status === 'Очікує' && r.start instanceof Date && r.end instanceof Date; });
}

function freeSlots_(type, s) {
  var now = new Date();
  var earliest = now.getTime() + s.minHours * 3600000;
  var todayStr = Utilities.formatDate(now, TZ, 'yyyy-MM-dd');
  var noon = Utilities.parseDate(todayStr + ' 12:00', TZ, 'yyyy-MM-dd HH:mm').getTime();
  var rangeEnd = new Date(noon + (s.days + 1) * 86400000);
  var busy = busy_(now, rangeEnd, s);
  var hol = holidays_(new Date(noon - 86400000), rangeEnd, s);
  var dur = type.minutes * 60000, step = s.step * 60000;
  var days = [];
  for (var d = 0; d < s.days; d++) {
    var dayDate = new Date(noon + d * 86400000);
    var dateStr = Utilities.formatDate(dayDate, TZ, 'yyyy-MM-dd');
    var wd = Number(Utilities.formatDate(dayDate, TZ, 'u')) - 1;
    var slots = [];
    parseWindows_(windowsFor_(type, s, wd, !!hol[dateStr])).forEach(function (w) {
      var ws = at_(dateStr, w[0]).getTime(), we = at_(dateStr, w[1]).getTime();
      for (var t = ws; t + dur <= we; t += step) {
        if (t < earliest) continue;
        var clash = busy.some(function (b) { return t < b[1] && t + dur > b[0]; });
        if (!clash) slots.push({ start: new Date(t).toISOString(), label: Utilities.formatDate(new Date(t), TZ, 'HH:mm') });
      }
    });
    slots.sort(function (a, b) { return a.start < b.start ? -1 : 1; });
    days.push({ date: dateStr, weekday: wd, holiday: hol[dateStr] || '', slots: slots });
  }
  return days;
}

function apiSlots_(me, b) {
  var type = typesFor_(me.role).filter(function (t) { return t.id === b.typeId; })[0];
  if (!type) return { error: 'Такого типу запису немає' };
  return { days: freeSlots_(type, settings_()) };
}

function clean_(v, max) { return String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max); }

function apiBook_(me, b) {
  if (b.website) return { status: 'pending' }; // пастка для ботів
  var type = typesFor_(me.role).filter(function (t) { return t.id === b.typeId; })[0];
  if (!type) return { error: 'Такого типу запису немає' };
  var name = clean_(b.name || me.name, 80);
  var contact = clean_(b.contact, 120);
  var comment = clean_(b.comment, 500);
  if (!name) return { error: "Вкажи ім'я" };
  if (me.role === 'guest' && !contact) return { error: 'Вкажи телефон, Telegram або пошту, щоб я міг звʼязатися' };

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var s = settings_();
    var startMs = new Date(b.start).getTime();
    var ok = freeSlots_(type, s).some(function (d) {
      return d.slots.some(function (x) { return new Date(x.start).getTime() === startMs; });
    });
    if (!ok) return { error: 'Цей час щойно зайняли. Обери інший' };
    if (!type.instant && pendingRows_().length >= 40) return { error: 'Забагато заявок у черзі. Спробуй пізніше' };

    var start = new Date(startMs), end = new Date(startMs + type.minutes * 60000);
    var id = Utilities.getUuid().slice(0, 8);
    var sh = ss_().getSheetByName(SHEET_REQ);
    var roleUa = ROLE_TO_UA[me.role] + (me.login ? ' (' + me.login + ')' : '');
    var status = type.instant ? 'Записано' : 'Очікує';
    var eventId = '';
    if (type.instant) eventId = createEvent_(type.name, name, contact, comment, roleUa, start, end, id);
    sh.appendRow([id, new Date(), name, contact, roleUa, type.name, start, end, comment, status, eventId]);
    notify_(s, status, type.name, name, contact, comment, roleUa, start);
    return { status: type.instant ? 'booked' : 'pending', when: Utilities.formatDate(start, TZ, 'dd.MM HH:mm') };
  } finally {
    lock.releaseLock();
  }
}

function createEvent_(typeName, name, contact, comment, roleUa, start, end, id) {
  var desc = ['Записано через сайт', 'Хто: ' + name + ' (' + roleUa + ')', contact ? 'Контакт: ' + contact : '', comment ? 'Коментар: ' + comment : '', 'Заявка: ' + id]
    .filter(String).join('\n');
  var opts = { description: desc };
  if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(contact)) { opts.guests = contact; opts.sendInvites = true; }
  var ev = CalendarApp.getDefaultCalendar().createEvent(typeName + ' — ' + name, start, end, opts);
  ev.addPopupReminder(30);
  return ev.getId();
}

function notify_(s, status, typeName, name, contact, comment, roleUa, start) {
  if (!s.email) return;
  try {
    var when = Utilities.formatDate(start, TZ, 'dd.MM.yyyy HH:mm');
    var subj = (status === 'Очікує' ? 'Нова заявка: ' : 'Новий запис: ') + typeName + ', ' + when;
    var body = [subj, '', 'Хто: ' + name + ' (' + roleUa + ')', 'Контакт: ' + (contact || '—'), 'Коментар: ' + (comment || '—'), '',
      status === 'Очікує' ? 'Підтверди на сайті (увійди як я) або в таблиці, вкладка «Заявки».' : 'Подія вже в календарі.'].join('\n');
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(), subj, body);
  } catch (e) {}
}

/* ---------------- для дівчини і для тебе ---------------- */

function hasHidden_(text, s) {
  return s.hidden && String(text || '').toLowerCase().indexOf(s.hidden.toLowerCase()) >= 0;
}

function apiAgenda_(me) {
  if (me.role !== 'me' && me.role !== 'gf') return { error: 'Немає доступу' };
  var s = settings_();
  var todayStr = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  var from = Utilities.parseDate(todayStr + ' 00:00', TZ, 'yyyy-MM-dd HH:mm');
  var to = new Date(from.getTime() + (s.days + 1) * 86400000);
  var events = CalendarApp.getDefaultCalendar().getEvents(from, to).filter(function (ev) {
    return me.role === 'me' || !(hasHidden_(ev.getTitle(), s) || hasHidden_(ev.getDescription(), s));
  }).map(function (ev) {
    return {
      title: ev.getTitle(), allDay: ev.isAllDayEvent(),
      start: ev.getStartTime().toISOString(), end: ev.getEndTime().toISOString(),
      location: ev.getLocation() || ''
    };
  });
  var hol = holidays_(from, to, s);
  Object.keys(hol).forEach(function (d) {
    var st = Utilities.parseDate(d + ' 00:00', TZ, 'yyyy-MM-dd HH:mm');
    events.push({ title: 'Свято: ' + hol[d], allDay: true, start: st.toISOString(), end: new Date(st.getTime() + 86400000).toISOString(), location: '' });
  });
  return { events: events, tasks: todoistTasks_(me, s) };
}

function todoistTasks_(me, s) {
  var token = PropertiesService.getScriptProperties().getProperty('TODOIST_TOKEN');
  if (!token) return [];
  var out = [], cursor = null, guard = 0;
  do {
    var url = 'https://api.todoist.com/api/v1/tasks?limit=200' + (cursor ? '&cursor=' + encodeURIComponent(cursor) : '');
    var res = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) break;
    var data = JSON.parse(res.getContentText());
    (data.results || []).forEach(function (t) { out.push(t); });
    cursor = data.next_cursor;
    guard++;
  } while (cursor && guard < 5);
  var hiddenLabel = s.hidden.replace(/^#/, '').toLowerCase();
  return out.filter(function (t) {
    if (me.role === 'me') return true;
    var labels = (t.labels || []).map(function (l) { return String(l).toLowerCase(); });
    return !(hasHidden_(t.content, s) || hasHidden_(t.description, s) || labels.indexOf(hiddenLabel) >= 0);
  }).map(function (t) {
    return {
      content: t.content,
      due: t.due ? (t.due.datetime || t.due.date) : null,
      dueString: t.due ? t.due.string : '',
      priority: t.priority // 4 = найвищий (p1)
    };
  }).sort(function (a, b) {
    if (!a.due && !b.due) return b.priority - a.priority;
    if (!a.due) return 1;
    if (!b.due) return -1;
    return String(a.due).localeCompare(String(b.due));
  });
}

/* ---------------- заявки (тільки для тебе) ---------------- */

function apiRequests_(me) {
  if (me.role !== 'me') return { error: 'Немає доступу' };
  return {
    requests: pendingRows_().map(function (r) {
      return { id: String(r.id), name: r.name, contact: r.contact, role: r.role, type: r.type, comment: r.comment, start: r.start.toISOString(), end: r.end.toISOString() };
    })
  };
}

function apiDecide_(me, b) {
  if (me.role !== 'me') return { error: 'Немає доступу' };
  var r = pendingRows_().filter(function (x) { return String(x.id) === String(b.id); })[0];
  if (!r) return { error: 'Заявку не знайдено або її вже розглянуто' };
  var sh = ss_().getSheetByName(SHEET_REQ);
  if (b.approve) {
    var eventId = createEvent_(r.type, r.name, String(r.contact || ''), String(r.comment || ''), r.role, r.start, r.end, r.id);
    sh.getRange(r.row, 10, 1, 2).setValues([['Записано', eventId]]);
    return { ok: true, status: 'Записано' };
  }
  sh.getRange(r.row, 10).setValue('Відхилено');
  return { ok: true, status: 'Відхилено' };
}

/* ---------------- підтвердження прямо з таблиці ---------------- */
// Якщо в «Заявках» міняєш статус на «Записано» вручну, подія створиться сама.
// Для цього один раз: Тригери (годинник зліва) → Додати тригер → onEditInstalled → Під час редагування.
function onEditInstalled(e) {
  var sh = e.range.getSheet();
  if (sh.getName() !== SHEET_REQ || e.range.getColumn() !== 10 || e.range.getRow() < 2) return;
  if (e.value !== 'Записано') return;
  var row = sh.getRange(e.range.getRow(), 1, 1, 11).getValues()[0];
  if (row[10]) return; // подія вже є
  if (!(row[6] instanceof Date) || !(row[7] instanceof Date)) return;
  var id = createEvent_(row[5], row[2], String(row[3] || ''), String(row[8] || ''), row[4], row[6], row[7], row[0]);
  sh.getRange(e.range.getRow(), 11).setValue(id);
}

/* ---------------- записки від дівчини ---------------- */

function apiNote_(me, b) {
  if (me.role !== 'gf' && me.role !== 'me') return { error: 'Немає доступу' };
  var text = clean_(b.text, 500);
  if (!text) return { error: 'Напиши хоч слово' };
  var cache = CacheService.getScriptCache(), key = 'notes_' + me.login;
  var n = Number(cache.get(key) || 0);
  if (n >= 20) return { error: 'Забагато записок за годину. Я вже читаю!' };
  cache.put(key, String(n + 1), 3600);
  var ss = ss_();
  var sh = ss.getSheetByName(SHEET_NOTES) || ss.insertSheet(SHEET_NOTES);
  if (sh.getLastRow() === 0) sh.appendRow(['Коли', 'Від кого', 'Записка']);
  sh.appendRow([new Date(), me.name, text]);
  try {
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(), '💌 Записка від ' + me.name, text + '\n\n(з сайту «Мій графік»)');
  } catch (e) {}
  return { ok: true };
}
