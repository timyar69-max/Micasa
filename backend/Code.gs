/**
 * Mi Casa — сервер бронирования на Google Таблице (Apps Script).
 * Установка: см. backend/УСТАНОВКА.md
 *   1) Таблица → Расширения → Apps Script → вставить этот файл.
 *   2) Выполнить функцию setup (один раз, разрешить доступ).
 *   3) Развернуть → Новое развертывание → Веб-приложение,
 *      «Запуск от имени: я», «Доступ: все». Ссылку /exec вставить в config.js сайта.
 */

const SH_B = 'Брони', SH_S = 'Настройки';
const COLS = [
  ['id', 'ID'], ['code', 'Код'], ['created', 'Создана'], ['st', 'Статус'],
  ['in', 'Заезд'], ['out', 'Выезд'], ['nights', 'Ночей'], ['name', 'Гость'],
  ['phone', 'Телефон'], ['mail', 'Email'], ['guests', 'Гостей ночью'], ['day', 'Гостей днём'],
  ['sum', 'Сумма'], ['paid', 'Оплачено'], ['src', 'Источник'], ['note', 'Комментарий']
];
const ST = { new: 'Новая', ok: 'Подтверждена', in: 'Проживает', out: 'Выехал', x: 'Отменена' };
const DEF = [
  ['wd', 100000, 'Цена за сутки, пн–чт'],
  ['we', 130000, 'Цена за сутки, пт–вс'],
  ['hol', 150000, 'Цена за сутки, праздники'],
  ['hols', '12-31,01-01,01-02,01-07,03-08,03-21,03-22,03-23,05-01,05-07,05-09,07-06,08-30,10-25,12-16', 'Праздничные даты ММ-ДД через запятую'],
  ['clean', 10000, 'Доплата за уборку, если днём больше 12 гостей'],
  ['long', 0, 'Скидка за 7+ суток, %'],
  ['min', 1, 'Минимум суток'],
  ['code', '', 'Промокод'],
  ['codeV', 0, 'Скидка по промокоду, %']
];

// ---------- установка
function setup() {
  const ss = SpreadsheetApp.getActive();
  let b = ss.getSheetByName(SH_B) || ss.insertSheet(SH_B);
  b.getRange(1, 1, 1, COLS.length).setValues([COLS.map(c => c[1])]).setFontWeight('bold').setBackground('#1b1714').setFontColor('#f2e7d6');
  b.getRange(1, 1, b.getMaxRows(), COLS.length).setNumberFormat('@'); // всё как текст: даты и +7… не портятся
  b.setFrozenRows(1); b.hideColumns(1);
  const stRule = SpreadsheetApp.newDataValidation().requireValueInList(Object.values(ST), true).build();
  b.getRange(2, 4, b.getMaxRows() - 1, 1).setDataValidation(stRule);
  const pdRule = SpreadsheetApp.newDataValidation().requireValueInList(['да', 'нет'], true).build();
  b.getRange(2, 14, b.getMaxRows() - 1, 1).setDataValidation(pdRule);

  let s = ss.getSheetByName(SH_S) || ss.insertSheet(SH_S);
  if (s.getLastRow() < 2) {
    s.getRange(1, 1, 1, 3).setValues([['Ключ', 'Значение', 'Описание']]).setFontWeight('bold');
    s.getRange(2, 1, DEF.length, 3).setNumberFormat('@').setValues(DEF);
    s.autoResizeColumns(1, 3);
  }
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('ADMIN_KEY')) p.setProperty('ADMIN_KEY', 'micasa-' + Math.random().toString(36).slice(2, 8));
  if (!p.getProperty('NOTIFY_EMAIL')) p.setProperty('NOTIFY_EMAIL', Session.getEffectiveUser().getEmail());
  const def = ss.getSheetByName('Лист1') || ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 2 && def.getLastRow() === 0) ss.deleteSheet(def);
  Logger.log('Готово. Пароль кабинета: ' + p.getProperty('ADMIN_KEY') + ' (поменять: Настройки проекта → Свойства скрипта → ADMIN_KEY)');
}

// ---------- данные
function rules_() {
  const v = SpreadsheetApp.getActive().getSheetByName(SH_S).getDataRange().getValues().slice(1), r = {};
  v.forEach(([k, val]) => { if (!k) return; r[k] = (k === 'hols' || k === 'code') ? String(val) : Number(val) || 0; });
  r.min = r.min || 1; r.cur = '₸';
  return r;
}
function setRules_(nr) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SH_S), v = sh.getDataRange().getValues();
  v.forEach((row, i) => { if (i && row[0] in nr) sh.getRange(i + 1, 2).setValue(nr[row[0]]); });
}
function all_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SH_B), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const stK = {}; Object.keys(ST).forEach(k => stK[ST[k]] = k);
  return sh.getRange(2, 1, n, COLS.length).getDisplayValues().map((r, i) => {
    const o = { row: i + 2 }; COLS.forEach((c, j) => o[c[0]] = r[j]);
    o.st = stK[o.st] || 'new'; o.paid = o.paid === 'да'; o.sum = Number(String(o.sum).replace(/\s/g, '')) || 0;
    o.guests = Number(o.guests) || 0; o.day = Number(o.day) || 0;
    if (!o.id) o.id = 'r' + o.row;
    return o;
  }).filter(o => o.in && o.out);
}
function toRow_(o) {
  return COLS.map(([k]) => {
    if (k === 'st') return ST[o.st] || ST.new;
    if (k === 'paid') return o.paid ? 'да' : 'нет';
    if (k === 'nights') return String(nights_(o.in, o.out));
    return o[k] == null ? '' : String(o[k]).slice(0, 500);
  });
}
const D = s => { const [y, m, d] = s.split('-').map(Number); return new Date(Date.UTC(y, m - 1, d)); };
const Y = d => d.toISOString().slice(0, 10);
const nights_ = (a, b) => Math.round((D(b) - D(a)) / 864e5);
const okDate = s => /^\d{4}-\d{2}-\d{2}$/.test(s || '');
function overlap_(list, a, b, ignore) {
  return list.some(x => x.st !== 'x' && x.id !== ignore && a < x.out && b > x.in);
}
function quote_(r, a, b, code, day) {
  let base = 0; const hols = r.hols.split(',').map(s => s.trim());
  for (let d = D(a); Y(d) < b; d.setUTCDate(d.getUTCDate() + 1)) {
    const w = d.getUTCDay(), md = Y(d).slice(5);
    base += hols.includes(md) ? r.hol : (w === 5 || w === 6 || w === 0) ? r.we : r.wd;
  }
  const n = nights_(a, b), long = n >= 7 ? base * r.long / 100 : 0;
  const pc = code && r.code && String(code).trim().toUpperCase() === r.code.toUpperCase() ? (base - long) * r.codeV / 100 : 0;
  return Math.round(base - long - pc + (day > 12 ? r.clean : 0));
}
function nextCode_(list) {
  let m = 2000; list.forEach(x => { const n = parseInt(String(x.code).replace(/\D/g, ''), 10); if (n > m) m = n; });
  return 'MC' + (m + 1);
}

// ---------- HTTP
const out_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

function doGet() {
  // публично отдаём только цены: занятые даты и данные гостей не видны
  return out_({ ok: true, rules: rules_() });
}

function doPost(e) {
  let d; try { d = JSON.parse(e.postData.contents); } catch (er) { return out_({ ok: false, err: 'bad' }); }
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (d.a === 'book') return out_(book_(d.b || {}));
    const p = PropertiesService.getScriptProperties();
    if (!d.key || d.key !== p.getProperty('ADMIN_KEY')) { Utilities.sleep(800); return out_({ ok: false, err: 'auth' }); }
    if (d.a === 'list') return out_({ ok: true, bookings: all_(), rules: rules_() });
    if (d.a === 'save') return out_(save_(d.b || {}));
    if (d.a === 'rules') { setRules_(d.rules || {}); return out_({ ok: true, rules: rules_() }); }
    return out_({ ok: false, err: 'action' });
  } finally { lock.releaseLock(); }
}

function book_(b) {
  if (b.hp) return { ok: true, code: 'MC0000' }; // ловушка для ботов
  if (!okDate(b.in) || !okDate(b.out) || b.out <= b.in || b.in < Y(new Date())) return { ok: false, err: 'dates' };
  if (!b.name || !b.phone) return { ok: false, err: 'contact' };
  const r = rules_(), list = all_();
  if (nights_(b.in, b.out) < r.min || nights_(b.in, b.out) > 60) return { ok: false, err: 'dates' };
  // даты гостям не раскрываем: заявку принимаем, а пересечение помечаем для владельца
  const clash = list.filter(x => x.st !== 'x' && b.in < x.out && b.out > x.in).map(x => x.code);
  const day = Math.min(20, Number(b.day) || 0), guests = Math.min(12, Number(b.guests) || 0);
  const o = {
    id: 'w' + Date.now(), code: nextCode_(list), created: Utilities.formatDate(new Date(), 'Asia/Almaty', 'yyyy-MM-dd HH:mm'),
    st: 'new', in: b.in, out: b.out, name: b.name, phone: b.phone, mail: b.mail || '', guests, day,
    sum: quote_(r, b.in, b.out, b.promo, day), paid: false, src: 'Сайт',
    note: (clash.length ? '⚠ ПЕРЕСЕКАЕТСЯ с ' + clash.join(', ') + '. ' : '') + (b.note || '')
  };
  SpreadsheetApp.getActive().getSheetByName(SH_B).appendRow(toRow_(o));
  notify_(o);
  return { ok: true, code: o.code, sum: o.sum };
}

function save_(b) {
  if (!okDate(b.in) || !okDate(b.out) || b.out <= b.in) return { ok: false, err: 'dates' };
  const sh = SpreadsheetApp.getActive().getSheetByName(SH_B), list = all_();
  if (b.st !== 'x' && overlap_(list, b.in, b.out, b.id)) return { ok: false, err: 'busy' };
  const cur = list.find(x => x.id === b.id);
  if (cur) {
    const o = Object.assign({}, cur, b, { id: cur.id, code: cur.code, created: cur.created });
    sh.getRange(cur.row, 1, 1, COLS.length).setValues([toRow_(o)]);
  } else {
    const o = Object.assign({ created: Utilities.formatDate(new Date(), 'Asia/Almaty', 'yyyy-MM-dd HH:mm') }, b, { id: 'm' + Date.now(), code: nextCode_(list) });
    sh.appendRow(toRow_(o));
  }
  return { ok: true, bookings: all_() };
}

// ---------- уведомления владельцу
function notify_(o) {
  const p = PropertiesService.getScriptProperties();
  const money = v => Number(v).toLocaleString('ru-RU') + ' ₸';
  const txt = `Новая бронь Mi Casa ${o.code}\n${o.in} → ${o.out} (${nights_(o.in, o.out)} сут.)\n${o.name}, ${o.phone}\nНочью ${o.guests}, днём ${o.day}\nСумма: ${money(o.sum)}\n${o.note}`;
  const wa = 'https://wa.me/' + String(o.phone).replace(/\D/g, '');
  try { const m = p.getProperty('NOTIFY_EMAIL'); if (m) MailApp.sendEmail(m, `${/ПЕРЕСЕКАЕТСЯ/.test(o.note) ? '⚠ ' : ''}Бронь ${o.code}: ${o.in} → ${o.out}, ${o.name}`, txt + `\n\nНаписать гостю: ${wa}\nТаблица: ${SpreadsheetApp.getActive().getUrl()}`); } catch (e) { }
  // Telegram (необязательно): свойства TG_TOKEN и TG_CHAT
  try {
    const t = p.getProperty('TG_TOKEN'), c = p.getProperty('TG_CHAT');
    if (t && c) UrlFetchApp.fetch(`https://api.telegram.org/bot${t}/sendMessage`, { method: 'post', payload: { chat_id: c, text: txt + '\n' + wa }, muteHttpExceptions: true });
  } catch (e) { }
  // WhatsApp через CallMeBot (необязательно, бесплатно): свойства CMB_PHONE и CMB_KEY
  try {
    const ph = p.getProperty('CMB_PHONE'), k = p.getProperty('CMB_KEY');
    if (ph && k) UrlFetchApp.fetch(`https://api.callmebot.com/whatsapp.php?phone=${encodeURIComponent(ph)}&apikey=${encodeURIComponent(k)}&text=${encodeURIComponent(txt)}`, { muteHttpExceptions: true });
  } catch (e) { }
}
