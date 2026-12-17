/**
 * БЭКЕНД «СТРЕСС-ТЕСТ» MORE & ZERO — v2 (защищённый)
 *
 * Script Properties:
 *   BOT_TOKEN     — токен @MMGhelpersbot (для проверки подписи и отчётов)
 *   ADMIN_CHAT_ID — куда слать отчёты
 * Фронт шлёт POST (text/plain) { action, initData | session, ... }.
 */

const CONFIG = {
  ACCESS_SHEET_NAME: 'Доступ',
  IGNORED_SHEETS: ['More НЕ ТРОГАЙ', 'Zero НЕ ТРОГАЙ', 'Сводный отчет и аналитика', 'Доступ'],
  CACHE_KEY: 'stress_db_v2',
  INIT_DATA_MAX_AGE_SEC: 24 * 60 * 60,
  ALLOWED_SCORES: [0, 0.25, 0.5, 0.75, 1]
};

const CATEGORIES = [
  'Коктейли Авторские', 'Коктейли Классические', 'Приоритеты',
  'Кухня', 'Крепкий Алкоголь', 'Бренд бара', 'Глоссарий', 'Практика'
];

const MONTHS_RU = [
  'Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь',
  'Июль', 'Август', 'Сентябрь', 'Октябрь', 'Ноябрь', 'Декабрь'
];

function prop(name) {
  return PropertiesService.getScriptProperties().getProperty(name) || '';
}

// ==================== ПРОВЕРКА ПОДПИСИ TELEGRAM ====================

function AuthError(message) {
  this.name = 'AuthError';
  this.message = message;
}
AuthError.prototype = Object.create(Error.prototype);

function verifyInitData(initData) {
  if (!initData) throw new AuthError('Откройте приложение через бота @MMGhelpersbot.');
  const botToken = prop('BOT_TOKEN');
  if (!botToken) throw new Error('На сервере не задан BOT_TOKEN (Script Properties).');

  const params = {};
  String(initData).split('&').forEach(pair => {
    const idx = pair.indexOf('=');
    if (idx === -1) return;
    params[decodeURIComponent(pair.slice(0, idx))] = decodeURIComponent(pair.slice(idx + 1).replace(/\+/g, '%20'));
  });
  if (!params.hash) throw new AuthError('Подпись Telegram отсутствует.');

  const dataCheckString = Object.keys(params).filter(k => k !== 'hash').sort().map(k => k + '=' + params[k]).join('\n');
  const secretKey = Utilities.computeHmacSignature(
    Utilities.MacAlgorithm.HMAC_SHA_256,
    Utilities.newBlob(botToken).getBytes(),
    Utilities.newBlob('WebAppData').getBytes()
  );
  const sig = Utilities.computeHmacSignature(
    Utilities.MacAlgorithm.HMAC_SHA_256,
    Utilities.newBlob(dataCheckString).getBytes(),
    secretKey
  );
  const calcHash = sig.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
  if (calcHash !== params.hash) throw new AuthError('Подпись Telegram не прошла проверку.');

  const authDate = Number(params.auth_date || 0);
  if (!authDate || (Date.now() / 1000 - authDate) > CONFIG.INIT_DATA_MAX_AGE_SEC) {
    throw new AuthError('Сессия устарела. Закройте и заново откройте приложение.');
  }

  const user = params.user ? JSON.parse(params.user) : null;
  if (!user || !user.id) throw new AuthError('Не удалось определить пользователя Telegram.');
  return user;
}

function getAllowedTesters() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.ACCESS_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return {};
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
  const testers = {};
  rows.forEach(row => {
    const id = String(row[0]).trim();
    if (/^\d+$/.test(id)) testers[id] = String(row[1]).trim() || 'Старший бармен';
  });
  return testers;
}

// ==================== ВХОД ВНЕ TELEGRAM (одноразовый код) ====================
// Для iPhone-приложения и сайта в Safari. Человек вписывает имя и фамилию (или Telegram ID),
// бот присылает ему 6 цифр, приложение меняет код на «пропуск» на год (продлевается при каждом заходе).
// Пропуск = «v1.<Telegram ID>.<срок>.<подпись>», подпись — HMAC от ключа, выведенного из BOT_TOKEN,
// поэтому его одинаково проверяют оба скрипта (интеграция и стресс-тест) и новые секреты не нужны.
// Роль по-прежнему берётся только из таблицы: убрали человека из листа — пропуск перестаёт давать доступ.
// Этот блок одинаковый в integration.gs и stress-test.gs.

const SESSION_MAX_AGE_SEC = 365 * 24 * 3600; // год; при каждом входе в приложение срок продлевается
const OTP_TTL_SEC = 600;      // код живёт 10 минут
const OTP_MAX_TRIES = 5;      // попыток ввода на один код
const OTP_RESEND_SEC = 60;    // новый код — не чаще раза в минуту

/** Пользователь запроса: подпись Telegram или пропуск после входа по коду. */
function resolveUser(body) {
  if (body.initData) return verifyInitData(body.initData);
  if (body.session) return verifySession(body.session);
  throw new AuthError('Войдите по коду или откройте приложение через бота @MMGhelpersbot.');
}

function loginBytesHex(bytes) { return bytes.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join(''); }

function signSession(payload) {
  const botToken = PropertiesService.getScriptProperties().getProperty('BOT_TOKEN');
  if (!botToken) throw new Error('На сервере не задан BOT_TOKEN (Script Properties).');
  const key = Utilities.computeHmacSignature(Utilities.MacAlgorithm.HMAC_SHA_256,
    Utilities.newBlob(botToken).getBytes(), Utilities.newBlob('MZAppSession').getBytes());
  return loginBytesHex(Utilities.computeHmacSignature(Utilities.MacAlgorithm.HMAC_SHA_256,
    Utilities.newBlob(payload).getBytes(), key));
}

function issueSession(tgId) {
  const exp = Math.floor(Date.now() / 1000) + SESSION_MAX_AGE_SEC;
  const payload = 'v1.' + tgId + '.' + exp;
  return { session: payload + '.' + signSession(payload), session_expires: exp, session_uid: String(tgId) };
}

function verifySession(token) {
  const p = String(token || '').split('.');
  const expired = 'Вход устарел. Войдите по коду ещё раз.';
  if (p.length !== 4 || p[0] !== 'v1' || !/^\d+$/.test(p[1]) || !/^\d+$/.test(p[2])) throw new AuthError(expired);
  if (signSession(p.slice(0, 3).join('.')) !== p[3]) throw new AuthError(expired);
  if (Number(p[2]) < Date.now() / 1000) throw new AuthError(expired);
  return { id: p[1], via_session: true };
}

/** «Ёлкина  Анна» и «анна елкина» — одно и то же имя. */
function loginNormName(s) {
  return String(s || '').toLowerCase().replace(/ё/g, 'е').replace(/[^a-zа-я0-9]+/g, ' ')
    .split(' ').filter(Boolean).sort().join(' ');
}

/** candidates: [{ id, name }] — кому можно присылать код (берётся из листов этого скрипта). */
function requestLoginCode(candidates, body) {
  const q = String(body.login || '').trim();
  if (q.length < 2) return { success: false, ok: false, error: 'Впишите имя и фамилию, как в таблице у ментора.' };
  const n = loginNormName(q);
  const seen = {};
  const hits = candidates.filter(c => {
    if (!c.id || seen[c.id]) return false;
    const match = /^\d{5,}$/.test(q) ? c.id === q : loginNormName(c.name) === n;
    if (match) seen[c.id] = true;
    return match;
  });
  if (!hits.length) {
    return { success: false, ok: false, not_found: true, error: 'Не нашли вас в списке. Проверьте имя и фамилию или впишите Telegram ID.' };
  }
  if (hits.length > 1) {
    return { success: false, ok: false, error: 'Нашлось несколько человек с таким именем. Впишите ваш Telegram ID (его знает ментор).' };
  }
  const id = hits[0].id;
  const cache = CacheService.getScriptCache();
  if (cache.get('otp_wait_' + id)) return { success: false, ok: false, error: 'Код уже отправлен в Telegram. Новый можно запросить через минуту.' };

  const code = String(Math.floor(100000 + Math.random() * 900000));
  const ticket = Utilities.getUuid();
  cache.put('otp_t_' + ticket, JSON.stringify({ id, code, tries: 0, exp: Date.now() + OTP_TTL_SEC * 1000 }), OTP_TTL_SEC);
  cache.put('otp_wait_' + id, '1', OTP_RESEND_SEC);
  const sent = loginTgSend(id, '🔑 Код для входа в приложение More & Zero: <b>' + code + '</b>\n\n' +
    'Действует 10 минут. Никому его не сообщайте. Если вы не входили — просто проигнорируйте это сообщение.');
  if (!sent) {
    cache.remove('otp_t_' + ticket);
    cache.remove('otp_wait_' + id);
    return { success: false, ok: false, error: 'Бот не смог вам написать. Откройте @MMGhelpersbot в Telegram, нажмите «Старт» и попробуйте снова.' };
  }
  return { success: true, ok: true, ticket };
}

function verifyLoginCode(body) {
  const ticket = String(body.ticket || '');
  const code = String(body.code || '').replace(/\D/g, '');
  const cache = CacheService.getScriptCache();
  const key = 'otp_t_' + ticket;
  const raw = ticket ? cache.get(key) : null;
  if (!raw) return { success: false, ok: false, error: 'Код устарел. Запросите новый.' };
  const st = JSON.parse(raw);
  if (st.code !== code) {
    st.tries++;
    const left = OTP_MAX_TRIES - st.tries;
    if (left <= 0) { cache.remove(key); return { success: false, ok: false, error: 'Слишком много попыток. Запросите новый код.' }; }
    cache.put(key, JSON.stringify(st), Math.max(1, Math.floor((st.exp - Date.now()) / 1000)));
    return { success: false, ok: false, error: 'Неверный код. Осталось попыток: ' + left + '.' };
  }
  cache.remove(key);
  return Object.assign({ success: true, ok: true }, issueSession(st.id));
}

function loginTgSend(chatId, text) {
  const token = PropertiesService.getScriptProperties().getProperty('BOT_TOKEN');
  if (!token || !chatId) return false;
  try {
    const res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/sendMessage', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      payload: JSON.stringify({ chat_id: chatId, text: text, parse_mode: 'HTML' })
    });
    if (res.getResponseCode() === 200) return true;
    console.error('loginTgSend ' + chatId + ': ' + res.getResponseCode() + ' ' + res.getContentText().slice(0, 300));
  } catch (e) {
    console.error('loginTgSend ' + chatId + ': ' + e);
  }
  return false;
}

// ==================== HTTP ====================

function doGet() {
  return json({ ok: true, service: 'more-zero-stress-test', version: 2 });
}

function doPost(e) {
  try {
    let body;
    try { body = JSON.parse(e.postData.contents); } catch (err) { return json({ ok: false, error: 'Некорректный запрос' }); }

    if (body.action === 'request_code') {
      const testers = getAllowedTesters();
      return json(requestLoginCode(Object.keys(testers).map(id => ({ id: id, name: testers[id] })), body));
    }
    if (body.action === 'verify_code') return json(verifyLoginCode(body));

    const user = resolveUser(body);
    const userId = String(user.id);
    const testerName = getAllowedTesters()[userId];
    if (!testerName) {
      return json({ ok: false, forbidden: true, yourId: userId, error: 'Доступ разрешён только старшим барменам.' });
    }

    if (body.action === 'load') {
      ensureCurrentMonthSheets(); // подстраховка, если триггер 1-го числа не настроен
      return json({ ok: true, testerName: testerName, data: buildDatabasePayload() });
    }
    if (body.action === 'submit') {
      return json(submitResult(body, testerName));
    }
    return json({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return json({ ok: false, auth_error: err instanceof AuthError, error: err.message || String(err) });
  }
}

// ==================== ЗАПИСЬ РЕЗУЛЬТАТА ====================

function submitResult(body, testerName) {
  const sheetName = String(body.sheetName || '');
  const employeeName = String(body.employeeName || '').trim();
  const comment = String(body.comment || '').trim().slice(0, 1000);
  const scores = body.scores;

  if (!Array.isArray(scores) || scores.length !== 8 ||
      scores.some(s => CONFIG.ALLOWED_SCORES.indexOf(Number(s)) === -1)) {
    throw new Error('Оценки должны быть заполнены по всем 8 критериям (0 / 0.25 / 0.5 / 0.75 / 1).');
  }
  if (CONFIG.IGNORED_SHEETS.indexOf(sheetName) !== -1) throw new Error('Этот лист нельзя заполнять.');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error('Лист не найден: ' + sheetName);

  const L = sheetLayout(sheet);
  if (L.missing.length) {
    throw new Error('На листе «' + sheetName + '» нет колонок: ' + L.missing.join(', ') + '. Восстанови их в таблице, иначе оценки запишутся не туда.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let totalPct;
  try {
    const lastRow = sheet.getLastRow();
    const names = sheet.getRange(2, 1, Math.max(lastRow - 1, 1), 1).getValues();
    let targetRow = -1;
    for (let i = 0; i < names.length; i++) {
      const val = String(names[i][0]).trim();
      if (!val || val.toLowerCase().includes('балл в категории')) break;
      if (val === employeeName) { targetRow = i + 2; break; }
    }
    if (targetRow === -1) throw new Error('Сотрудник не найден на листе: ' + employeeName);

    const dateStr = Utilities.formatDate(new Date(), 'Europe/Moscow', 'dd.MM');
    // '@' — текстовый формат, чтобы Таблицы не превращали 09.12 в дату
    if (L.date > 0) sheet.getRange(targetRow, L.date).setNumberFormat('@').setValue(dateStr);
    L.cats.forEach((col, idx) => sheet.getRange(targetRow, col).setValue(Number(scores[idx])));

    const noteLines = ['Проверял: ' + testerName + ' (' + dateStr + ')'];
    if (comment) noteLines.push(comment);
    const noteCol = L.total > 0 ? L.total : L.cats[L.cats.length - 1];
    sheet.getRange(targetRow, noteCol).setNote(noteLines.join('\n'));

    SpreadsheetApp.flush();
    const t = L.total > 0 ? sheet.getRange(targetRow, L.total).getValue() : '';
    totalPct = isScore(t)
      ? (Number(t) * 100).toFixed(1)
      : (scores.reduce((a, b) => a + Number(b), 0) / CATEGORIES.length * 100).toFixed(1);
  } finally {
    lock.releaseLock();
  }

  CacheService.getScriptCache().remove(CONFIG.CACHE_KEY);

  let reportSent = true;
  try {
    sendTelegramReport(sheetName, employeeName, scores.map(Number), totalPct, testerName, comment);
  } catch (err) {
    reportSent = false;
  }

  return { ok: true, totalPct: totalPct, reportSent: reportSent };
}

// ==================== ЧТЕНИЕ ====================

function parseSheetOrder(sheetName) {
  const lower = sheetName.toLowerCase();
  let monthIdx = -1;
  for (let i = 0; i < MONTHS_RU.length; i++) {
    if (lower.includes(MONTHS_RU[i].toLowerCase())) { monthIdx = i; break; }
  }
  const yearMatch = sheetName.match(/(\d{2,4})\s*$/);
  const year = yearMatch ? Number(yearMatch[1].slice(-2)) : 26;
  return year * 100 + (monthIdx >= 0 ? monthIdx : 0);
}

function barOf(name) {
  const l = name.toLowerCase();
  if (l.startsWith('more') || l.startsWith('море')) return 'More';
  if (l.startsWith('zero') || l.startsWith('зеро')) return 'Zero';
  return null;
}

function normHeader(v) {
  return String(v || '').toLowerCase().replace(/ё/g, 'е').replace(/\s+/g, ' ').trim();
}

/**
 * Находит колонки по заголовкам строки 1 (а не по номерам),
 * чтобы удалённая или переставленная колонка не сдвигала оценки.
 * Индексы 1-based; -1 — колонки нет.
 */
function sheetLayout(sheet) {
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(normHeader);
  const find = pred => { const i = headers.findIndex(pred); return i === -1 ? -1 : i + 1; };
  const cats = CATEGORIES.map(c => find(h => h === normHeader(c)));
  return {
    lastCol: lastCol,
    date: find(h => h.indexOf('дата') === 0),
    total: find(h => h.indexOf('общий балл') === 0 || h.indexOf('итог') === 0),
    cats: cats,
    missing: CATEGORIES.filter((c, i) => cats[i] === -1)
  };
}

function isScore(v) {
  return v !== '' && v !== null && !isNaN(Number(v));
}

function buildDatabasePayload() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(CONFIG.CACHE_KEY);
  if (cached) return JSON.parse(cached);

  const result = { More: [], Zero: [] };
  SpreadsheetApp.getActiveSpreadsheet().getSheets().forEach(sheet => {
    const name = sheet.getName();
    if (CONFIG.IGNORED_SHEETS.indexOf(name) !== -1) return;
    const bar = barOf(name);
    if (!bar || sheet.getLastRow() < 2) return;

    const L = sheetLayout(sheet);
    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, L.lastCol).getValues();
    const staff = [];
    for (let i = 0; i < data.length; i++) {
      const row = data[i];
      const empName = String(row[0]).trim();
      if (!empName || empName.toLowerCase().includes('балл в категории')) break;

      const scores = L.cats.map(c => (c > 0 && isScore(row[c - 1])) ? Number(row[c - 1]) : null);
      const filled = scores.filter(v => v !== null).length;
      const dateVal = L.date > 0 ? row[L.date - 1] : '';
      const available = L.cats.filter(c => c > 0).length;

      // done — есть дата или заполнены все доступные критерии; partial — начали, но не закончили
      let status = 'none';
      if (dateVal || (available > 0 && filled === available)) status = 'done';
      else if (filled > 0) status = 'partial';

      let total = null;
      if (status === 'done') {
        const t = L.total > 0 ? row[L.total - 1] : '';
        total = isScore(t)
          ? Math.round(Number(t) * 1000) / 10
          : Math.round(scores.reduce((a, b) => a + (b || 0), 0) / CATEGORIES.length * 1000) / 10;
      }

      staff.push({
        row: i + 2,
        name: empName,
        date: dateVal ? formatCellDate(dateVal) : '',
        status: status,
        filled: filled,
        scores: filled ? scores : null,
        total: total
      });
    }
    result[bar].push({ sheetName: name, missing: L.missing, staff: staff });
  });

  const sortDesc = (a, b) => parseSheetOrder(b.sheetName) - parseSheetOrder(a.sheetName);
  result.More.sort(sortDesc);
  result.Zero.sort(sortDesc);

  try { cache.put(CONFIG.CACHE_KEY, JSON.stringify(result), 600); } catch (err) { /* >100KB — без кэша */ }
  return result;
}

// Вызывается триггером 1-го числа месяца и при каждой загрузке приложения
function ensureCurrentMonthSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let created = false;
  const now = new Date();
  const monthName = MONTHS_RU[now.getMonth()];
  const yearShort = String(now.getFullYear()).slice(-2);

  ['More', 'Zero'].forEach(bar => {
    const targetName = bar + ' ' + monthName + ' ' + yearShort;
    if (ss.getSheetByName(targetName)) return;

    const allSheets = ss.getSheets().filter(s => CONFIG.IGNORED_SHEETS.indexOf(s.getName()) === -1 && barOf(s.getName()) === bar);
    allSheets.sort((a, b) => parseSheetOrder(b.getName()) - parseSheetOrder(a.getName()));
    const sourceSheet = allSheets[0] || ss.getSheetByName(bar + ' НЕ ТРОГАЙ');
    if (!sourceSheet) return;

    const newSheet = sourceSheet.copyTo(ss);
    newSheet.setName(targetName);
    created = true;
    if (allSheets[0]) {
      ss.setActiveSheet(newSheet);
      ss.moveActiveSheet(allSheets[0].getIndex() + 1);
    }

    const lastRow = newSheet.getLastRow();
    if (lastRow >= 2) {
      const names = newSheet.getRange(2, 1, lastRow - 1, 1).getValues();
      let staffCount = 0;
      for (let i = 0; i < names.length; i++) {
        const val = String(names[i][0]).trim().toLowerCase();
        if (!val || val.includes('балл в категории')) break;
        staffCount++;
      }
      if (staffCount > 0) {
        const L = sheetLayout(newSheet);
        if (L.date > 0) newSheet.getRange(2, L.date, staffCount, 1).clearContent();
        L.cats.filter(c => c > 0).forEach(c => newSheet.getRange(2, c, staffCount, 1).clearContent());
        if (L.total > 0) newSheet.getRange(2, L.total, staffCount, 1).clearNote();
      }
    }
  });

  if (created) CacheService.getScriptCache().remove(CONFIG.CACHE_KEY);
}

function formatCellDate(val) {
  if (val instanceof Date) return Utilities.formatDate(val, 'Europe/Moscow', 'dd.MM');
  return String(val);
}

// ==================== ОТЧЁТ В TELEGRAM ====================

function escapeHtml(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function sendTelegramReport(sheetName, employeeName, scores, totalPct, testerName, comment) {
  const token = prop('BOT_TOKEN');
  const chatId = prop('ADMIN_CHAT_ID');
  if (!token || !chatId) throw new Error('BOT_TOKEN / ADMIN_CHAT_ID не заданы');

  const weak = [];
  scores.forEach((s, idx) => { if (s <= 0.5) weak.push('• ' + CATEGORIES[idx] + ': <b>' + s + '</b>'); });

  let text = '📋 <b>Стресс-тест сдан</b>\n';
  text += '📍 Лист: <b>' + escapeHtml(sheetName) + '</b>\n';
  text += '👤 Бармен: <b>' + escapeHtml(employeeName) + '</b>\n';
  text += '📊 Итог: <b>' + totalPct + '%</b>\n';
  text += '🛡 Проверял: <b>' + escapeHtml(testerName) + '</b>\n';
  if (weak.length) text += '\n⚠️ <b>Просели блоки (≤ 0.5):</b>\n' + weak.join('\n') + '\n';
  if (comment) text += '\n💬 <i>' + escapeHtml(comment) + '</i>';

  const res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/sendMessage', {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({ chat_id: chatId, text: text, parse_mode: 'HTML' }),
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) throw new Error('Telegram: ' + res.getContentText());
}

function json(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
