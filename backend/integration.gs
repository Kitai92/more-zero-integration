/**
 * БЭКЕНД «ИНТЕГРАЦИЯ» MORE & ZERO — v3 (опросники в приложении)
 *
 * Все запросы с фронта идут через POST (Content-Type: text/plain) с полем initData (Telegram)
 * или session (пропуск после входа по коду, см. «ВХОД ВНЕ TELEGRAM»).
 * Подпись проверяется по токену бота (Script Properties → BOT_TOKEN).
 * Роль и имя пользователя берутся только из таблицы, никогда из запроса.
 */

const SHEETS = {
  STUDENTS: 'Students',
  MENTORS: 'Mentors',
  ASSESSMENTS: 'Assessments',
  PROGRESS: 'Progress_and_Debts',
  QUIZZES: 'Quizzes_Bank',
  QUESTIONS: 'Quiz_Questions',
  ATTEMPTS: 'Quiz_Attempts'
};

const APP_URL = 'https://kitai92.github.io/more-zero-integration/';

// Колонки листа Assessments (1-based)
const A_COL = { ID: 1, WEEK: 2, TITLE: 3, TYPE: 4, COUNT: 5, PASSING: 6, DESC: 7, FORM: 8, RESPONSES: 9, BAR: 10 };
// Quiz_Questions: Assessment_ID | Q_Num | Type (open/choice) | Question | Options (через «|») | Answer | Bar
// Bar пустой — вопрос для всех; More или Zero — только для стажёров этого бара
const Q_HEADERS = ['Assessment_ID', 'Q_Num', 'Type', 'Question', 'Options', 'Answer', 'Bar'];
// Quiz_Attempts
const AT_HEADERS = ['Attempt_ID', 'Record_ID', 'Student_Name', 'Student_TG', 'Assessment_ID', 'Title', 'Status',
  'Prev_Status', 'Issued_By', 'Issued_By_TG', 'Issued_At', 'Submitted_At', 'Answers_JSON', 'Marks_JSON', 'Score',
  'Checked_By', 'Checked_At', 'Feedback'];
const AT = AT_HEADERS.reduce((o, h, i) => { o[h] = i; return o; }, {});
const ACTIVE_ATTEMPT = ['Выдано', 'На проверке'];

// Колонки листа Students (1-based)
// I (Quiz_Access_Until) — колонка устаревшего допуска на 30 минут, приложение её больше не читает
const S_COL = { TG_ID: 1, NAME: 2, MENTOR: 3, MENTOR_ID: 4, START: 5, END: 6, WEEK: 7, STATUS: 8, BAR: 10 };
// Колонки листа Progress_and_Debts (1-based)
const P_COL = { ID: 1, STUDENT: 2, WEEK: 3, TITLE: 4, TYPE: 5, STATUS: 6, ATTEMPTS: 7, TIMESTAMP: 8, EVALUATOR: 9, FEEDBACK: 10 };

const ALLOWED_STATUSES = ['Сдано', 'Хвост', 'Ожидает'];
const PENDING_STATUSES = ['Выдано', 'На проверке'];
const INIT_DATA_MAX_AGE_SEC = 24 * 60 * 60; // подпись действительна сутки
const TZ = 'Europe/Moscow';

// ==================== МЕНЮ И ГЕНЕРАЦИЯ СЕТКИ ====================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Бар Интеграция')
    .addItem('Сгенерировать сетку для всех новых стажеров', 'generateMissingStudentRecords')
    .addItem('Обновить лист «Успеваемость»', 'rebuildMatrixNow')
    .addSeparator()
    .addItem('Включить напоминания и отчёты', 'installRemindersFromMenu')
    .addItem('Проверить, включены ли напоминания', 'remindersStatusFromMenu')
    .addToUi();
}

function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const col = e.range.getColumn();
  // Правка списка тестов или вопросов вручную — сбрасываем кэш, чтобы приложение сразу видело изменения
  if (sheet.getName() === SHEETS.ASSESSMENTS || sheet.getName() === SHEETS.QUESTIONS) {
    clearAssessmentsCache();
  }
  // Ручная правка даты в «Успеваемости» записывается в ведомость
  if (sheet.getName() === MATRIX_SHEET) {
    matrixOnEdit(e);
    return;
  }
  if (sheet.getName() === SHEETS.STUDENTS && (col === S_COL.NAME || col === S_COL.BAR) && e.value) {
    generateMissingStudentRecords();
  }
}

function generateMissingStudentRecords() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sSheet = ss.getSheetByName(SHEETS.STUDENTS);
  const aSheet = ss.getSheetByName(SHEETS.ASSESSMENTS);
  const pSheet = ss.getSheetByName(SHEETS.PROGRESS);
  if (!sSheet || !aSheet || !pSheet) return;

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const studentsData = sSheet.getDataRange().getValues();
    const assessmentsData = aSheet.getDataRange().getValues();
    const progressData = pSheet.getDataRange().getValues();

    const students = [];
    for (let i = 1; i < studentsData.length; i++) {
      const name = String(studentsData[i][S_COL.NAME - 1]).trim();
      if (name) students.push({ name, bar: studentsData[i][S_COL.BAR - 1] });
    }

    const existingSet = new Set();
    let maxRecNum = 0;
    for (let j = 1; j < progressData.length; j++) {
      existingSet.add(String(progressData[j][P_COL.STUDENT - 1]).trim() + '___' + normTitle(progressData[j][P_COL.TITLE - 1]));
      const m = String(progressData[j][P_COL.ID - 1]).match(/(\d+)/);
      if (m) maxRecNum = Math.max(maxRecNum, Number(m[1]));
    }

    const rowsToAdd = [];
    students.forEach(student => {
      const studentName = student.name;
      for (let k = 1; k < assessmentsData.length; k++) {
        const weekId = assessmentsData[k][1];
        const title = String(assessmentsData[k][2]).trim();
        const type = assessmentsData[k][3];
        if (!title) continue;
        // Тест своего бара: колонка Bar в Assessments пустая = общий для всех
        if (!barMatches(student.bar, assessmentsData[k][A_COL.BAR - 1])) continue;

        const key = studentName + '___' + normTitle(title);
        if (!existingSet.has(key)) {
          maxRecNum++;
          rowsToAdd.push(['REC-' + String(maxRecNum).padStart(3, '0'), studentName, weekId, title, type, 'Ожидает', 0, '', '', '']);
          existingSet.add(key);
        }
      }
    });

    if (rowsToAdd.length > 0) {
      pSheet.getRange(pSheet.getLastRow() + 1, 1, rowsToAdd.length, 10).setValues(rowsToAdd);
    }
  } finally {
    lock.releaseLock();
  }
}

/**
 * Бар стажёра и бар теста. Пустой бар теста — тест общий.
 * Бар стажёра: "More", "Zero" или оба через запятую / "оба".
 * Пока бар стажёра не указан, тесты конкретного бара ему не выдаются.
 */
function parseBars(value) {
  const v = String(value || '').toLowerCase();
  if (!v.trim()) return [];
  if (v.indexOf('оба') !== -1 || v.indexOf('все') !== -1) return ['more', 'zero'];
  return v.split(/[,;\/\s]+/).map(x => x.trim()).filter(Boolean);
}

function barMatches(studentBar, assessmentBar) {
  const need = parseBars(assessmentBar);
  if (need.length === 0) return true;
  const have = parseBars(studentBar);
  return need.some(b => have.indexOf(b) !== -1);
}

// ==================== ПРОВЕРКА ПОДПИСИ TELEGRAM ====================

/**
 * Проверяет initData по алгоритму Telegram:
 * secret = HMAC_SHA256(key="WebAppData", msg=BOT_TOKEN)
 * hash   = HMAC_SHA256(key=secret, msg=data_check_string)
 * Возвращает объект user или бросает ошибку.
 */
function verifyInitData(initData) {
  if (!initData) throw new AuthError('Откройте приложение через бота @MMGhelpersbot.');

  const botToken = PropertiesService.getScriptProperties().getProperty('BOT_TOKEN');
  if (!botToken) throw new Error('На сервере не задан BOT_TOKEN (Script Properties).');

  const params = {};
  String(initData).split('&').forEach(pair => {
    const idx = pair.indexOf('=');
    if (idx === -1) return;
    params[decodeURIComponent(pair.slice(0, idx))] = decodeURIComponent(pair.slice(idx + 1).replace(/\+/g, '%20'));
  });

  const receivedHash = params.hash;
  if (!receivedHash) throw new AuthError('Подпись Telegram отсутствует.');

  const dataCheckString = Object.keys(params)
    .filter(k => k !== 'hash')
    .sort()
    .map(k => k + '=' + params[k])
    .join('\n');

  const secretKey = Utilities.computeHmacSignature(
    Utilities.MacAlgorithm.HMAC_SHA_256,
    Utilities.newBlob(botToken).getBytes(),
    Utilities.newBlob('WebAppData').getBytes()
  );
  const signature = Utilities.computeHmacSignature(
    Utilities.MacAlgorithm.HMAC_SHA_256,
    Utilities.newBlob(dataCheckString).getBytes(),
    secretKey
  );
  const calcHash = signature.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');

  if (calcHash !== receivedHash) throw new AuthError('Подпись Telegram не прошла проверку.');

  const authDate = Number(params.auth_date || 0);
  if (!authDate || (Date.now() / 1000 - authDate) > INIT_DATA_MAX_AGE_SEC) {
    throw new AuthError('Сессия устарела. Закройте и заново откройте приложение.');
  }

  const user = params.user ? JSON.parse(params.user) : null;
  if (!user || !user.id) throw new AuthError('Не удалось определить пользователя Telegram.');
  return user;
}

function AuthError(message) {
  this.name = 'AuthError';
  this.message = message;
}
AuthError.prototype = Object.create(Error.prototype);

/** Определяет роль по проверенному Telegram ID. */
function resolveIdentity(ss, user) {
  const tgId = String(user.id);

  const mData = sheetValues(ss, SHEETS.MENTORS);
  {
    for (let i = 1; i < mData.length; i++) {
      if (String(mData[i][0]).trim() === tgId) {
        const status = String(mData[i][4] || '').trim();
        if (status && status !== 'Активен') break; // неактивный ментор → гость
        return { role: 'mentor', tgId, name: String(mData[i][1]).trim(), position: mData[i][2], bars: mData[i][3] };
      }
    }
  }

  {
    const sData = sheetValues(ss, SHEETS.STUDENTS);
    for (let j = 1; j < sData.length; j++) {
      if (String(sData[j][S_COL.TG_ID - 1]).trim() === tgId) {
        return { role: 'trainee', tgId, name: String(sData[j][S_COL.NAME - 1]).trim(), row: j + 1, rowData: sData[j] };
      }
    }
  }

  return { role: 'guest', tgId };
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
  return responseJSON({ success: true, service: 'more-zero-integration', version: 2 });
}

// Момент начала обработки запроса: время работы скрипта уходит в ответ (server_ms) для замера скорости
let REQ_T0 = 0;
let REQ_STEPS = null;  // [название, мс] — разбивка времени запроса для панели замера
let REQ_MEMO = null;   // кэш прочитанных листов в пределах одного запроса (для действий без записи и после записи)
let REQ_RENEW = null;  // продлённый пропуск (вход по коду): уходит в ответ на auth
let REQ_STABLE = null; // Students и Mentors: запросы приложения их не меняют, читаем один раз на любой запрос
const READ_ONLY_ACTIONS = ['auth', 'get_student_live', 'get_mentor_dashboard', 'pending_reviews'];
const STABLE_SHEETS = [SHEETS.STUDENTS, SHEETS.MENTORS];

/** Выполнить fn и записать, сколько она заняла. */
function timed(name, fn) {
  const t = Date.now();
  try { return fn(); } finally { if (REQ_STEPS) REQ_STEPS.push([name, Date.now() - t]); }
}

/** Все значения листа; в запросах без записи лист читается один раз. */
function sheetValues(ss, name) {
  const memo = REQ_STABLE && STABLE_SHEETS.indexOf(name) !== -1 ? REQ_STABLE : REQ_MEMO;
  if (memo && memo[name]) return memo[name];
  const sh = ss.getSheetByName(name);
  const v = sh ? timed('лист ' + name, () => sh.getDataRange().getValues()) : [];
  if (memo) memo[name] = v;
  return v;
}

/** После записи: дальше в этом запросе читаем уже обновлённые листы, каждый по одному разу. */
function freshReads() { REQ_MEMO = {}; }

function doPost(e) {
  REQ_T0 = Date.now();
  REQ_STEPS = [];
  REQ_MEMO = null;
  REQ_STABLE = {};
  REQ_RENEW = null;
  try {
    let body = {};
    try { body = JSON.parse(e.postData.contents); } catch (err) { return responseJSON({ success: false, error: 'Некорректный запрос' }); }

    const action = body.action;
    if (READ_ONLY_ACTIONS.indexOf(action) !== -1) REQ_MEMO = {};
    const ss = timed('открыть таблицу', () => SpreadsheetApp.getActiveSpreadsheet());
    if (action === 'request_code') return responseJSON(requestLoginCode(loginCandidates(ss), body));
    if (action === 'verify_code') return responseJSON(verifyLoginCode(body));
    const user = timed('проверка подписи', () => resolveUser(body));
    const me = resolveIdentity(ss, user);
    if (user.via_session && action === 'auth' && me.role !== 'guest') REQ_RENEW = issueSession(user.id);

    switch (action) {
      case 'auth': return handleAuth(ss, me);
      case 'get_student_live': return handleStudentLive(ss, me, body);
      case 'get_mentor_dashboard': requireMentor(me); return responseJSON({ success: true, students: getFastMentorDashboard(ss) });
      case 'get_practice_questions': requireKnown(me); return handlePractice(ss, body);
      case 'mentor_set_status': requireMentor(me); return handleSetStatus(ss, me, body);
      case 'quiz_issue': requireMentor(me); return handleQuizIssue(ss, me, body);
      case 'quiz_cancel': requireMentor(me); return handleQuizCancel(ss, me, body);
      case 'quiz_get': requireKnown(me); return handleQuizGet(ss, me, body);
      case 'quiz_submit': requireKnown(me); return handleQuizSubmit(ss, me, body);
      case 'quiz_review_get': requireMentor(me); return handleReviewGet(ss, me, body);
      case 'quiz_review_submit': requireMentor(me); return handleReviewSubmit(ss, me, body);
      case 'pending_reviews': requireMentor(me); return responseJSON({ success: true, items: listActiveAttempts(ss) });
      default: return responseJSON({ success: false, error: 'Unknown action' });
    }
  } catch (err) {
    const isAuth = err instanceof AuthError;
    return responseJSON({ success: false, auth_error: isAuth, error: err.message || String(err) });
  }
}

/** Кому можно прислать код входа: активные менторы и стажёры с Telegram ID. */
function loginCandidates(ss) {
  const out = [];
  const m = sheetValues(ss, SHEETS.MENTORS);
  for (let i = 1; i < m.length; i++) {
    const status = String(m[i][4] || '').trim();
    if (status && status !== 'Активен') continue;
    out.push({ id: String(m[i][0]).trim(), name: String(m[i][1]).trim() });
  }
  const st = sheetValues(ss, SHEETS.STUDENTS);
  for (let j = 1; j < st.length; j++) {
    out.push({ id: String(st[j][S_COL.TG_ID - 1]).trim(), name: String(st[j][S_COL.NAME - 1]).trim() });
  }
  return out.filter(c => /^\d+$/.test(c.id) && c.name);
}

function requireMentor(me) {
  if (me.role !== 'mentor') throw new AuthError('Действие доступно только менторам.');
}

function requireKnown(me) {
  if (me.role === 'guest') throw new AuthError('Профиль не активирован.');
}

// ==================== ДЕЙСТВИЯ ====================

function handleAuth(ss, me) {
  if (me.role === 'mentor') {
    // Сразу отдаём ведомость первого стажёра и список проверок — приложению не нужен второй запрос
    const students = getFastMentorDashboard(ss);
    const first = students.length ? students[0].name : '';
    return responseJSON({
      success: true, role: 'mentor', name: me.name, position: me.position, bars: me.bars,
      initial_students: students,
      initial_records_for: first,
      initial_records: first ? getStudentRecords(ss, first) : [],
      initial_pending: listActiveAttempts(ss)
    });
  }

  if (me.role === 'trainee') {
    const d = me.rowData;
    const records = getStudentRecords(ss, me.name);
    return responseJSON({
      success: true,
      role: 'trainee',
      student: {
        telegram_id: d[S_COL.TG_ID - 1],
        name: me.name,
        mentor: d[S_COL.MENTOR - 1],
        start_date: d[S_COL.START - 1],
        current_week: studentWeek(d),
        status: d[S_COL.STATUS - 1],
        bar: String(d[S_COL.BAR - 1] || '').trim()
      },
      passed_count: countStatus(records, ['Сдано']),
      debts_count: countStatus(records, ['Хвост', 'Не сдано']),
      records: records
    });
  }

  return responseJSON({ success: false, role: 'unauthorized', detected_id: me.tgId });
}

function handleStudentLive(ss, me, body) {
  requireKnown(me);
  // Стажёр видит только себя, ментор — любого
  const studentName = me.role === 'trainee' ? me.name : String(body.name || '').trim();
  if (!studentName) return responseJSON({ success: false, error: 'Не указан стажёр' });

  const row = findStudentRow(ss, studentName);
  if (!row) return responseJSON({ success: false, error: 'Стажёр не найден: ' + studentName });

  const records = getStudentRecords(ss, studentName);
  return responseJSON({
    success: true,
    name: studentName,
    passed_count: countStatus(records, ['Сдано']),
    debts_count: countStatus(records, ['Хвост', 'Не сдано']),
    records: records
  });
}

function handleSetStatus(ss, me, body) {
  const studentName = String(body.student_name || '').trim();
  const recordId = String(body.record_id || '').trim();
  const assessmentName = String(body.assessment_name || '').trim();
  const newStatus = String(body.status || '').trim();
  const feedback = String(body.feedback || '').trim().slice(0, 1000);

  if (ALLOWED_STATUSES.indexOf(newStatus) === -1) {
    return responseJSON({ success: false, error: 'Недопустимый статус: ' + newStatus });
  }

  let result;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const pSheet = ss.getSheetByName(SHEETS.PROGRESS);
    const pData = pSheet.getDataRange().getValues();
    let foundRow = -1;

    // Точное совпадение: сначала по Record_ID, затем по названию (без частичных совпадений)
    for (let i = 1; i < pData.length; i++) {
      if (String(pData[i][P_COL.STUDENT - 1]).trim() !== studentName) continue;
      if (recordId && String(pData[i][P_COL.ID - 1]).trim() === recordId) { foundRow = i + 1; break; }
      if (!recordId && String(pData[i][P_COL.TITLE - 1]).trim().toLowerCase() === assessmentName.toLowerCase()) { foundRow = i + 1; break; }
    }

    if (foundRow < 0) return responseJSON({ success: false, error: 'Строка норматива не найдена' });

    const exactTime = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
    const attempts = Number(pData[foundRow - 1][P_COL.ATTEMPTS - 1]) || 0;
    const newAttempts = newStatus === 'Ожидает' ? attempts : attempts + 1;

    pSheet.getRange(foundRow, P_COL.STATUS, 1, 5).setValues([[newStatus, newAttempts, exactTime, me.name, feedback]]);

    // Ручное решение ментора закрывает активную выдачу по этому нормативу
    const recId = String(pData[foundRow - 1][P_COL.ID - 1]).trim();
    readAttempts(ss).forEach(x => {
      if (String(x.r[AT.Record_ID]) === recId && ACTIVE_ATTEMPT.indexOf(x.r[AT.Status]) !== -1) {
        writeAttempt(ss, x, { Status: 'Закрыто вручную', Checked_By: me.name, Checked_At: exactTime });
      }
    });
    result = { success: true, updated_row: foundRow, status: newStatus, timestamp: exactTime, evaluator: me.name };
  } finally {
    lock.releaseLock();
  }
  return responseJSON(Object.assign(result, studentBundle(ss, studentName)));
}

function handlePractice(ss, body) {
  const topic = String(body.topic || '').trim().toLowerCase();
  const count = Math.min(Math.max(parseInt(body.count, 10) || 15, 1), 50);
  const qSheet = ss.getSheetByName(SHEETS.QUIZZES);
  if (!qSheet) return responseJSON({ success: false, error: 'Quizzes_Bank missing' });

  const qData = qSheet.getDataRange().getValues();
  const matchedPool = [];

  for (let i = 1; i < qData.length; i++) {
    const rowAssessmentId = String(qData[i][1] || '').trim().toLowerCase();
    const qText = String(qData[i][3] || '').trim();
    const opts = [4, 5, 6, 7].map(c => String(qData[i][c] || '').trim());
    const rawCorrect = String(qData[i][8] || '').trim();
    const explanation = String(qData[i][9] || '').trim();
    if (!qText || !rawCorrect) continue;

    const letterIdx = ['A', 'B', 'C', 'D'].indexOf(rawCorrect.toUpperCase());
    const correctText = letterIdx >= 0 ? opts[letterIdx] : rawCorrect;
    if (!correctText) continue;

    const qObj = {
      id: qData[i][0],
      topic: qData[i][1],
      question: qText,
      options: shuffle(opts.filter(Boolean)),
      correct_answer: correctText,
      explanation: explanation
    };

    // Категории: SERVICE — сервис и приоритеты; пусто / spirits — микс всего алкоголя (всё, кроме сервиса);
    // gin_vodka — ASM-012 + ASM-013; иначе — точное совпадение Assessment_ID.
    // Чужими темами не добиваем: если в категории вопросов меньше, отдаём сколько есть.
    let isMatch;
    if (!topic || topic === 'spirits') isMatch = rowAssessmentId !== 'service';
    else if (topic === 'gin_vodka') isMatch = rowAssessmentId === 'asm-012' || rowAssessmentId === 'asm-013';
    else isMatch = rowAssessmentId === topic;

    if (isMatch) matchedPool.push(qObj);
  }

  const selected = shuffle(matchedPool).slice(0, count);

  return responseJSON({ success: true, topic, requested_count: count, total_delivered: selected.length, questions: selected });
}

// ==================== ХЕЛПЕРЫ ====================

function getFastMentorDashboard(ss) {
  const sSheet = ss.getSheetByName(SHEETS.STUDENTS);
  const pSheet = ss.getSheetByName(SHEETS.PROGRESS);
  if (!sSheet || !pSheet) return [];

  const sData = sheetValues(ss, SHEETS.STUDENTS);
  const pData = sheetValues(ss, SHEETS.PROGRESS);

  const stats = {};
  for (let j = 1; j < pData.length; j++) {
    const sName = String(pData[j][P_COL.STUDENT - 1]).trim();
    const status = pData[j][P_COL.STATUS - 1] || 'Ожидает';
    if (!stats[sName]) stats[sName] = { passed: 0, debts: 0 };
    if (status === 'Сдано') stats[sName].passed++;
    if (status === 'Хвост' || status === 'Не сдано') stats[sName].debts++;
  }

  const list = [];
  for (let i = 1; i < sData.length; i++) {
    const sName = String(sData[i][S_COL.NAME - 1]).trim();
    if (!sName) continue;
    const st = stats[sName] || { passed: 0, debts: 0 };
    list.push({
      name: sName,
      mentor: sData[i][S_COL.MENTOR - 1],
      current_week: studentWeek(sData[i]),
      bar: String(sData[i][S_COL.BAR - 1] || '').trim(),
      passed_count: st.passed,
      debts_count: st.debts
    });
  }
  return list;
}

function getStudentRecords(ss, studentName) {
  const pData = sheetValues(ss, SHEETS.PROGRESS);
  if (!pData.length) return [];
  const assess = timed('список тестов', () => getAssessmentsIndex(ss));
  const active = activeAttemptsByRecord(ss);
  const records = [];
  for (let j = 1; j < pData.length; j++) {
    if (String(pData[j][P_COL.STUDENT - 1]).trim() !== studentName) continue;
    const a = assess.byTitle[normTitle(pData[j][P_COL.TITLE - 1])] || null;
    const att = active[String(pData[j][P_COL.ID - 1]).trim()] || null;
    records.push({
      assessment_id: a ? a.id : '',
      mode: a ? a.mode : 'offline',
      form_url: a ? a.form : '',
      responses_url: a ? a.responses : '',
      passing: a ? a.passing : 0.8,
      attempt_id: att ? att.id : '',
      attempt_status: att ? att.status : '',
      record_id: pData[j][P_COL.ID - 1],
      student_name: studentName,
      week_id: pData[j][P_COL.WEEK - 1],
      title: pData[j][P_COL.TITLE - 1],
      type: pData[j][P_COL.TYPE - 1],
      status: pData[j][P_COL.STATUS - 1] || 'Ожидает',
      attempts: pData[j][P_COL.ATTEMPTS - 1] || 0,
      timestamp: formatTs(pData[j][P_COL.TIMESTAMP - 1]),
      evaluator: pData[j][P_COL.EVALUATOR - 1] || '',
      feedback: pData[j][P_COL.FEEDBACK - 1] || ''
    });
  }
  return records;
}

function findStudentRow(ss, studentName) {
  const sheet = ss.getSheetByName(SHEETS.STUDENTS);
  if (!sheet) return null;
  const data = sheetValues(ss, SHEETS.STUDENTS);
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][S_COL.NAME - 1]).trim() === studentName) return { sheet, rowIndex: i + 1, data: data[i] };
  }
  return null;
}

function formatTs(val) {
  if (!val) return '';
  if (val instanceof Date) return Utilities.formatDate(val, TZ, 'yyyy-MM-dd HH:mm');
  return String(val);
}

function countStatus(records, statuses) {
  return records.filter(r => statuses.indexOf(r.status) !== -1).length;
}

function shuffle(arr) {
  const a = arr.slice();
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [a[i], a[j]] = [a[j], a[i]];
  }
  return a;
}

function responseJSON(data) {
  if (REQ_T0 && data && typeof data === 'object' && !Array.isArray(data)) {
    data.server_ms = Date.now() - REQ_T0;
    if (REQ_STEPS) data.server_steps = REQ_STEPS;
    if (REQ_RENEW) data.renewed_session = REQ_RENEW;
  }
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}


// ==================== ПОДОГРЕВ ====================
// Триггер раз в 5 минут дёргает скрипт и таблицу, чтобы первый запрос из приложения реже попадал на «холодный старт».
// Установка: один раз выбрать installKeepWarm в списке функций и нажать «Выполнить». Отключение: removeKeepWarm.

function keepWarm() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.getSheetByName(SHEETS.STUDENTS).getLastRow();
  getAssessmentsIndex(ss); // заодно держим кэш списка тестов свежим
  try { rebuildMatrix(false); } catch (err) { console.error('rebuildMatrix: ' + err); }
}

function installKeepWarm() {
  removeKeepWarm();
  ScriptApp.newTrigger('keepWarm').timeBased().everyMinutes(5).create();
  Logger.log('Подогрев включён: keepWarm каждые 5 минут');
}

function removeKeepWarm() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'keepWarm')
    .forEach(t => ScriptApp.deleteTrigger(t));
}

// ==================== УСПЕВАЕМОСТЬ: СВОДКА ПО ДАТАМ ====================
// Лист «Успеваемость» собирается из Progress_and_Debts: строка на стажёра, колонка на норматив, в ячейке дата сдачи.
// Обновляется каждые 5 минут (keepWarm, только если данные изменились), из меню «Бар Интеграция» и после ручной правки.
// Ручная правка ячейки пишется обратно в ведомость: дата (15.08 или 15.08.2026) → «Сдано» с этой датой,
// «хвост» → «Хвост», пустая ячейка → «Ожидает». Под стажёром строка «план недель» — даты недель от даты старта.
// Оранжевый заголовок — веха повышения ЗП (колонка «Веха_ЗП» в Assessments), только цвет, без логики.

const MATRIX_SHEET = 'Успеваемость';
const MATRIX_FIRST_COL = 5;   // A — стажёр, B — ментор, C — бар, D — старт, дальше нормативы
const MATRIX_TITLE_ROW = 5;   // 1 — заголовок, 2 — легенда, 4 — недели, 5 — нормативы
const MATRIX_HEAD = 5;
const MATRIX_PLAN_MARK = '↳ план недель';
const MC = {
  done: '#B7E1A1', debt: '#F4A7B5', issued: '#C9DAF8', late: '#FFF2CC', na: '#EFEFEF',
  week: '#FFE853', title: '#A4C2F4', milestone: '#FF9900', sep: '#434343', plan: '#F7F7F7', white: '#FFFFFF'
};

/** Дата из ячейки: Date, «2026-08-01 …» или «13.07.2026». */
function toDateValue(v) {
  if (!v) return null;
  if (v instanceof Date) return isNaN(v) ? null : v;
  const s = String(v).trim();
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  m = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{2,4})/);
  if (m) return new Date(+m[3] < 100 ? 2000 + +m[3] : +m[3], +m[2] - 1, +m[1]);
  return null;
}

function ddmm(d) { return d ? Utilities.formatDate(d, TZ, 'dd.MM') : ''; }

/** Колонки сводки: нормативы по неделям, между неделями — узкий разделитель. */
function matrixColumns(aData) {
  const byWeek = {};
  for (let i = 1; i < aData.length; i++) {
    const title = String(aData[i][A_COL.TITLE - 1] || '').trim();
    if (!title) continue;
    const w = Number(aData[i][A_COL.WEEK - 1]) || 0;
    const milestone = /^(да|yes|1|true|веха)$/i.test(String(aData[i][10] || '').trim()); // K — Веха_ЗП
    (byWeek[w] = byWeek[w] || []).push({ title: title, bar: aData[i][A_COL.BAR - 1], week: w, milestone: milestone });
  }
  const cols = [];
  Object.keys(byWeek).map(Number).sort((a, b) => a - b).forEach((w, k) => {
    if (k > 0) cols.push({ sep: true });
    byWeek[w].forEach((c, i) => { c.first = i === 0; c.span = byWeek[w].length; cols.push(c); });
  });
  return cols;
}

/** Содержимое «Успеваемости» без обращения к листам: значения, заливки, цвета и начертание. */
function buildMatrixData(aData, sData, pData, today) {
  const cols = matrixColumns(aData);
  const width = MATRIX_FIRST_COL - 1 + cols.length;
  const blank = fill => new Array(width).fill(fill);

  const prog = {};
  for (let j = 1; j < pData.length; j++) {
    prog[String(pData[j][P_COL.STUDENT - 1]).trim() + '___' + normTitle(pData[j][P_COL.TITLE - 1])] = pData[j];
  }

  const values = [], bgs = [], fonts = [], kinds = [];
  const push = (v, b, f, kind) => { values.push(v); bgs.push(b); fonts.push(f); kinds.push(kind); };

  // 1 — заголовок, 2 — легенда, 3 — отступ
  const r1 = blank(''); r1[0] = 'УСПЕВАЕМОСТЬ';
  push(r1, blank(MC.white), blank('#121212'), 'title');
  const legend = [
    ['15.08 — сдано, дата сдачи', MC.done], ['хвост', MC.debt], ['выдано / на проверке', MC.issued],
    ['неделя по плану прошла, не сдано', MC.late], ['— не для бара стажёра', MC.na], ['веха: повышение ЗП', MC.milestone]
  ];
  const r2 = blank(''), b2 = blank(MC.white);
  r2[0] = 'Как читать →';
  const legendCols = [];
  cols.forEach((c, i) => { if (!c.sep && legendCols.length < legend.length) legendCols.push(MATRIX_FIRST_COL - 1 + i); });
  legend.forEach((l, i) => { const c = legendCols[i]; if (c !== undefined) { r2[c] = l[0]; b2[c] = l[1]; } });
  push(r2, b2, blank('#121212'), 'legend');
  push(blank(''), blank(MC.white), blank('#121212'), 'gap');

  // 4 — недели, 5 — нормативы
  const WEEK_NAMES = ['НЕДЕЛЯ 0', 'НЕДЕЛЯ 1', 'НЕДЕЛЯ 2', 'НЕДЕЛЯ 3', 'НЕДЕЛЯ 4', 'НЕДЕЛЯ 5', 'НЕДЕЛЯ 6', 'НЕДЕЛЯ 7', 'НЕДЕЛЯ 8', 'НЕДЕЛЯ 9', 'НЕДЕЛЯ 10 · ХВОСТЫ'];
  const r4 = blank(''), b4 = blank(MC.week), r5 = ['Стажёр', 'Ментор', 'Бар', 'Старт'], b5 = blank(MC.title);
  for (let i = 0; i < MATRIX_FIRST_COL - 1; i++) b4[i] = MC.white;
  cols.forEach((c, i) => {
    const k = MATRIX_FIRST_COL - 1 + i;
    if (c.sep) { b4[k] = b5[k] = MC.sep; r5.push(''); return; }
    if (c.first) r4[k] = WEEK_NAMES[c.week] || 'НЕДЕЛЯ ' + c.week;
    r5.push(c.title);
    if (c.milestone) b5[k] = MC.milestone;
  });
  push(r4, b4, blank('#121212'), 'weeks');
  push(r5, b5, blank('#121212'), 'titles');

  for (let i = 1; i < sData.length; i++) {
    const name = String(sData[i][S_COL.NAME - 1] || '').trim();
    if (!name) continue;
    const bar = String(sData[i][S_COL.BAR - 1] || '').trim();
    const start = toDateValue(sData[i][S_COL.START - 1]);
    const row = [name, String(sData[i][S_COL.MENTOR - 1] || '').trim(), bar, start ? Utilities.formatDate(start, TZ, 'dd.MM.yy') : 'нет даты'];
    const plan = [MATRIX_PLAN_MARK, '', '', ''];
    const rowBg = blank(MC.white), planBg = blank(MC.plan);
    const rowFont = blank('#121212'), planFont = blank('#888888');
    if (!start) rowFont[3] = '#CC0000';
    cols.forEach((c, ci) => {
      const k = MATRIX_FIRST_COL - 1 + ci;
      if (c.sep) { row.push(''); plan.push(''); rowBg[k] = planBg[k] = MC.sep; return; }
      // План: 11 недель по 7 дней, неделя N — с «старт + 7·N» по «старт + 7·N + 6»
      let weekEnd = null;
      if (start) {
        const from = new Date(start.getTime() + c.week * 7 * 864e5);
        weekEnd = new Date(from.getTime() + 6 * 864e5);
        plan.push(c.first ? ddmm(from) + ' – ' + ddmm(weekEnd) : '');
      } else {
        plan.push('');
      }
      const p = prog[name + '___' + normTitle(c.title)];
      if (!p || !barMatches(bar, c.bar)) { row.push('—'); rowBg[k] = MC.na; rowFont[k] = '#999999'; return; }
      const st = String(p[P_COL.STATUS - 1] || 'Ожидает');
      if (st === 'Сдано') {
        row.push(ddmm(toDateValue(p[P_COL.TIMESTAMP - 1])) || '✓'); rowBg[k] = MC.done;
      } else if (st === 'Хвост' || st === 'Не сдано') {
        row.push('хвост'); rowBg[k] = MC.debt;
      } else if (st === 'Выдано' || st === 'На проверке') {
        row.push(st === 'Выдано' ? 'выдано' : 'проверка'); rowBg[k] = MC.issued;
      } else {
        row.push('');
        if (weekEnd && weekEnd.getTime() + 864e5 < today.getTime()) rowBg[k] = MC.late;
      }
    });
    push(row, rowBg, rowFont, 'student');
    push(plan, planBg, planFont, 'plan');
  }
  return { cols, width, values, bgs, fonts, kinds, legendCols };
}

function rebuildMatrixNow() { rebuildMatrix(true); }

/** force = false: лист перерисовывается, только если данные изменились (чтобы не засорять историю версий). */
function rebuildMatrix(force) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(MATRIX_SHEET);
  if (!sh) sh = ss.insertSheet(MATRIX_SHEET, 0);
  const m = buildMatrixData(
    ss.getSheetByName(SHEETS.ASSESSMENTS).getDataRange().getValues(),
    ss.getSheetByName(SHEETS.STUDENTS).getDataRange().getValues(),
    ss.getSheetByName(SHEETS.PROGRESS).getDataRange().getValues(),
    new Date());
  const cols = m.cols, width = m.width, values = m.values, n = values.length;

  const hash = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify([values, m.bgs])));
  const props = PropertiesService.getScriptProperties();
  if (force !== true && sh.getLastRow() > 0 && props.getProperty('MATRIX_HASH') === hash) return;

  values[0][1] = 'обновлено ' + Utilities.formatDate(new Date(), TZ, 'dd.MM HH:mm') + ' · правка ячейки: дата (15.08), «хвост» или пусто — уходит в ведомость; дату старта (колонка «Старт») тоже можно вписать здесь';

  // Одна перерисовка за раз (триггер раз в 5 минут и правка руками могут совпасть)
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return;
  try {
  // Полная перерисовка листа. Закрепление снимаем заранее: объединять ячейки через границу закрепления нельзя.
  sh.setFrozenRows(0);
  sh.setFrozenColumns(0);
  if (sh.getMaxColumns() < width) sh.insertColumnsAfter(sh.getMaxColumns(), width - sh.getMaxColumns());
  if (sh.getMaxRows() < n + 5) sh.insertRowsAfter(sh.getMaxRows(), n + 5 - sh.getMaxRows());
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
  sh.clear();
  sh.setHiddenGridlines(true);

  const all = sh.getRange(1, 1, n, width);
  all.setNumberFormat('@').setValues(values).setBackgrounds(m.bgs).setFontColors(m.fonts)
     .setFontFamily('Inter').setFontSize(10).setVerticalAlignment('middle').setHorizontalAlignment('center').setWrap(false);

  // Заголовок и легенда (без объединений через колонку A — она закреплена)
  sh.getRange(1, 1).setFontSize(16).setFontWeight('bold').setHorizontalAlignment('left');
  sh.getRange(1, 2, 1, Math.min(16, width - 1)).merge().setFontSize(9).setFontColor('#777777').setHorizontalAlignment('left');
  sh.getRange(2, 1).setFontWeight('bold').setHorizontalAlignment('right');
  m.legendCols.forEach(c => sh.getRange(2, c + 1).setFontSize(8).setFontWeight('bold').setWrap(true)
    .setBorder(true, true, true, true, null, null, '#121212', SpreadsheetApp.BorderStyle.SOLID));
  sh.setRowHeight(1, 34); sh.setRowHeight(2, 34); sh.setRowHeight(3, 10);

  // Недели и нормативы
  sh.getRange(4, 1, 2, width).setFontWeight('bold');
  sh.getRange(4, MATRIX_FIRST_COL, 1, width - MATRIX_FIRST_COL + 1).setFontSize(10);
  cols.forEach((c, i) => {
    if (!c.sep && c.first && c.span > 1) sh.getRange(4, MATRIX_FIRST_COL + i, 1, c.span).merge();
  });
  sh.getRange(5, 1, 1, width).setWrap(true).setFontSize(9);
  sh.getRange(5, 1, 1, MATRIX_FIRST_COL - 1).setHorizontalAlignment('left');
  sh.getRange(4, 1, 2, width).setBorder(true, true, true, true, true, true, '#121212', SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeight(4, 26); sh.setRowHeight(5, 78);

  // Стажёры: строка с датами + строка плана, блоки разделены жирной линией
  for (let r = MATRIX_HEAD + 1; r <= n; r += 2) {
    const block = sh.getRange(r, 1, 2, width);
    block.setBorder(true, true, true, true, true, true, '#D0D0D0', SpreadsheetApp.BorderStyle.SOLID);
    block.setBorder(null, null, true, null, null, null, '#121212', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
    sh.getRange(r, 1, 1, 1).setFontWeight('bold').setFontSize(11).setHorizontalAlignment('left');
    sh.getRange(r, 2, 1, 3).setFontSize(9);
    sh.getRange(r, MATRIX_FIRST_COL, 1, width - MATRIX_FIRST_COL + 1).setFontWeight('bold');
    sh.getRange(r + 1, 1, 1, width).setFontSize(8).setFontStyle('italic');
    sh.getRange(r + 1, 1, 1, 1).setHorizontalAlignment('left');
    sh.setRowHeight(r, 30); sh.setRowHeight(r + 1, 18);
  }

  sh.setFrozenRows(MATRIX_HEAD);
  sh.setFrozenColumns(1);
  sh.setColumnWidth(1, 200); sh.setColumnWidth(2, 120); sh.setColumnWidth(3, 50); sh.setColumnWidth(4, 70);
  cols.forEach((c, i) => sh.setColumnWidth(MATRIX_FIRST_COL + i, c.sep ? 8 : 96));
  props.setProperty('MATRIX_HASH', hash); // запоминаем только после успешной перерисовки
  } finally {
    lock.releaseLock();
  }
}

/** Разбор даты, введённой руками: 15.08, 15.08.26 или 15.08.2026. «15.08» без года — ближайшая прошедшая. */
function parseManualDate(raw) {
  const m = String(raw || '').trim().match(/^(\d{1,2})[.\/](\d{1,2})(?:[.\/](\d{2,4}))?$/);
  if (!m) return null;
  const year = m[3] ? (+m[3] < 100 ? 2000 + +m[3] : +m[3]) : new Date().getFullYear();
  let d = new Date(year, +m[2] - 1, +m[1]);
  if (!m[3] && d.getTime() - Date.now() > 31 * 864e5) d = new Date(year - 1, +m[2] - 1, +m[1]);
  return d;
}

/** Дата старта из «Успеваемости» → Students!E (по ней считается план недель). Пусто — очистить. */
function matrixSetStart(ss, student, raw) {
  const sSheet = ss.getSheetByName(SHEETS.STUDENTS);
  const sData = sSheet.getDataRange().getValues();
  const v = String(raw || '').trim();
  for (let i = 1; i < sData.length; i++) {
    if (String(sData[i][S_COL.NAME - 1]).trim() !== student) continue;
    if (!v || v === 'нет даты') { sSheet.getRange(i + 1, S_COL.START).setValue(''); return; }
    const d = parseManualDate(v);
    if (d) sSheet.getRange(i + 1, S_COL.START).setValue(Utilities.formatDate(d, TZ, 'yyyy-MM-dd'));
    return;
  }
}

/** Ручная правка ячейки в «Успеваемости» → запись в Progress_and_Debts. */
function matrixOnEdit(e) {
  const sh = e.range.getSheet();
  const ss = sh.getParent();
  const r0 = e.range.getRow(), c0 = e.range.getColumn();
  if (r0 + e.range.getNumRows() - 1 <= MATRIX_HEAD) return;
  const vals = e.range.getDisplayValues();
  const titles = sh.getRange(MATRIX_TITLE_ROW, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
  const pSheet = ss.getSheetByName(SHEETS.PROGRESS);
  const pData = pSheet.getDataRange().getValues();
  let touched = false;

  for (let dr = 0; dr < vals.length; dr++) {
    const row = r0 + dr;
    if (row <= MATRIX_HEAD) continue;
    const student = String(sh.getRange(row, 1).getDisplayValue()).trim();
    if (!student || student === MATRIX_PLAN_MARK) { touched = true; continue; }
    for (let dc = 0; dc < vals[dr].length; dc++) {
      const col = c0 + dc;
      touched = true;
      if (col === 4) { matrixSetStart(ss, student, vals[dr][dc]); continue; } // «Старт» → Students, колонка E
      if (col < MATRIX_FIRST_COL) continue;
      const title = normTitle(titles[col - 1]);
      if (!title) continue;
      const raw = String(vals[dr][dc] || '').trim().toLowerCase();
      let idx = -1;
      for (let j = 1; j < pData.length; j++) {
        if (String(pData[j][P_COL.STUDENT - 1]).trim() === student && normTitle(pData[j][P_COL.TITLE - 1]) === title) { idx = j; break; }
      }
      if (idx < 0) continue;
      const rowNum = idx + 1, cur = pData[idx];
      if (raw === '') {
        pSheet.getRange(rowNum, P_COL.STATUS).setValue('Ожидает');
        pSheet.getRange(rowNum, P_COL.TIMESTAMP, 1, 2).setValues([['', '']]);
      } else if (raw.indexOf('хвост') === 0) {
        pSheet.getRange(rowNum, P_COL.STATUS).setValue('Хвост');
        pSheet.getRange(rowNum, P_COL.TIMESTAMP, 1, 2).setValues([[nowStr(), 'вручную (Успеваемость)']]);
      } else {
        const m = raw.match(/^(\d{1,2})[.\/](\d{1,2})(?:[.\/](\d{2,4}))?$/);
        if (!m) continue; // непонятное значение — перерисовка вернёт прежнее
        const year = m[3] ? (+m[3] < 100 ? 2000 + +m[3] : +m[3]) : new Date().getFullYear();
        let d = new Date(year, +m[2] - 1, +m[1]);
        // «15.08» без года: если дата больше чем на месяц в будущем — это прошлый год
        if (!m[3] && d.getTime() - Date.now() > 31 * 864e5) d = new Date(year - 1, +m[2] - 1, +m[1]);
        const attempts = Number(cur[P_COL.ATTEMPTS - 1]) || 0;
        pSheet.getRange(rowNum, P_COL.STATUS, 1, 4).setValues([['Сдано', Math.max(attempts, 1),
          Utilities.formatDate(d, TZ, 'yyyy-MM-dd'), cur[P_COL.EVALUATOR - 1] || 'вручную (Успеваемость)']]);
      }
    }
  }
  if (touched) rebuildMatrix(true);
}

// ==================== НАПОМИНАНИЯ ====================
// Стажёрам — каждый день в 13:00 (мск): что по плану на неделе, что просрочено, хвосты, невыполненные выдачи.
// Менторам — в понедельник план по своим стажёрам, в воскресенье отчёт за неделю.
// Сервис-тренеру (роль со словом «тренер» в Mentors) — в понедельник и четверг отчёт «что изменилось» по всем стажёрам.
// Установка: меню таблицы «Бар Интеграция» → «Включить напоминания и отчёты» (или один раз запустить installReminders). Проверка без рассылки: previewReminders — всё уходит только сервис-тренерам.

const REMIND_HOUR_TRAINEE = 13;
const REMIND_HOUR_MONDAY = 12;
const REMIND_HOUR_SUNDAY = 20;
const REMIND_HOUR_TRAINER = 10;
const REMIND_INACTIVE = /завершил|неактив|уволен|отчислен|ушёл|ушел|пауза/i;

function installReminders() {
  removeReminders();
  ScriptApp.newTrigger('sendTraineeReminders').timeBased().everyDays(1).atHour(REMIND_HOUR_TRAINEE).nearMinute(0).inTimezone(TZ).create();
  ScriptApp.newTrigger('sendMentorMondayPlan').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(REMIND_HOUR_MONDAY).nearMinute(0).inTimezone(TZ).create();
  ScriptApp.newTrigger('sendMentorSundayReport').timeBased().onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(REMIND_HOUR_SUNDAY).nearMinute(0).inTimezone(TZ).create();
  [ScriptApp.WeekDay.MONDAY, ScriptApp.WeekDay.THURSDAY].forEach(d =>
    ScriptApp.newTrigger('sendTrainerReport').timeBased().onWeekDay(d).atHour(REMIND_HOUR_TRAINER).nearMinute(0).inTimezone(TZ).create());
  Logger.log('Напоминания включены: стажёрам ежедневно в ' + REMIND_HOUR_TRAINEE + ':00, менторам пн ' + REMIND_HOUR_MONDAY + ':00 и вс ' + REMIND_HOUR_SUNDAY +
    ':00, сервис-тренеру пн и чт в ' + REMIND_HOUR_TRAINER + ':00 (мск)');
}

/** Из меню таблицы: ставит триггеры рассылок и показывает, что включено. */
function installRemindersFromMenu() {
  installReminders();
  remindersStatusFromMenu();
}

/** Из меню таблицы: какие рассылки включены и когда последний раз уходил отчёт сервис-тренеру. */
function remindersStatusFromMenu() {
  const labels = {
    sendTraineeReminders: 'стажёрам ежедневно в ' + REMIND_HOUR_TRAINEE + ':00',
    sendMentorMondayPlan: 'менторам план, пн ' + REMIND_HOUR_MONDAY + ':00',
    sendMentorSundayReport: 'менторам отчёт, вс ' + REMIND_HOUR_SUNDAY + ':00',
    sendTrainerReport: 'сервис-тренеру отчёт, пн и чт ' + REMIND_HOUR_TRAINER + ':00'
  };
  const have = {};
  ScriptApp.getProjectTriggers().forEach(t => { have[t.getHandlerFunction()] = true; });
  const lines = Object.keys(labels).map(k => (have[k] ? '✅ ' : '❌ ') + labels[k]);
  const last = PropertiesService.getScriptProperties().getProperty('TRAINER_REPORT_LAST');
  lines.push('', 'Последний отчёт сервис-тренеру: ' + (last ? Utilities.formatDate(new Date(Number(last)), TZ, 'dd.MM.yyyy HH:mm') : 'ещё не отправлялся'));
  const trainers = activeMentors(SpreadsheetApp.getActiveSpreadsheet()).filter(m => m.trainer);
  lines.push('Получатели отчёта (роль «тренер» в Mentors): ' + (trainers.length ? trainers.map(m => m.name || m.tg).join(', ') : 'нет — отчёт никому не уйдёт'));
  SpreadsheetApp.getUi().alert('Напоминания', lines.join('\n'), SpreadsheetApp.getUi().ButtonSet.OK);
}

function removeReminders() {
  const names = ['sendTraineeReminders', 'sendMentorMondayPlan', 'sendMentorSundayReport', 'sendTrainerReport'];
  ScriptApp.getProjectTriggers().filter(t => names.indexOf(t.getHandlerFunction()) !== -1).forEach(t => ScriptApp.deleteTrigger(t));
}

/** Неделя программы по календарю: 11 недель по 7 дней, с нулевой по десятую. Дни 0–6 от старта — неделя 0. */
function planWeek(start, today) {
  if (!start) return null;
  const days = Math.floor((startOfDay(today) - startOfDay(start)) / 864e5);
  if (days < 0) return 0;
  return Math.min(10, Math.floor(days / 7));
}

/** Текущая неделя стажёра: по календарю от даты старта, если её нет — из колонки Current_Week. */
function studentWeek(row) {
  const w = planWeek(toDateValue(row[S_COL.START - 1]), new Date());
  return w === null ? row[S_COL.WEEK - 1] : w;
}
function startOfDay(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime(); }

/** Состояние всех стажёров: неделя, план, просрочка, хвосты, выдачи, сдачи за последние 7 дней. */
function remindersState(ss, today) {
  const sData = ss.getSheetByName(SHEETS.STUDENTS).getDataRange().getValues();
  const pData = ss.getSheetByName(SHEETS.PROGRESS).getDataRange().getValues();
  const byStudent = {};
  for (let j = 1; j < pData.length; j++) {
    const n = String(pData[j][P_COL.STUDENT - 1]).trim();
    (byStudent[n] = byStudent[n] || []).push({
      week: Number(pData[j][P_COL.WEEK - 1]) || 0,
      title: String(pData[j][P_COL.TITLE - 1]).trim(),
      status: String(pData[j][P_COL.STATUS - 1] || 'Ожидает'),
      date: toDateValue(pData[j][P_COL.TIMESTAMP - 1])
    });
  }
  const weekAgo = startOfDay(today) - 7 * 864e5;
  const list = [];
  for (let i = 1; i < sData.length; i++) {
    const name = String(sData[i][S_COL.NAME - 1] || '').trim();
    if (!name) continue;
    if (REMIND_INACTIVE.test(String(sData[i][S_COL.STATUS - 1] || ''))) continue;
    const start = toDateValue(sData[i][S_COL.START - 1]);
    const week = planWeek(start, today) ?? (Number(sData[i][S_COL.WEEK - 1]) || 0);
    const recs = byStudent[name] || [];
    const isDebtWeek = r => /хвост/i.test(r.title) && r.week === 10;
    const open = r => r.status === 'Ожидает' || r.status === '';
    const st = {
      _recs: recs,
      name, week, start,
      tg: String(sData[i][S_COL.TG_ID - 1] || '').trim(),
      mentorTg: String(sData[i][S_COL.MENTOR_ID - 1] || '').trim(),
      mentor: String(sData[i][S_COL.MENTOR - 1] || '').trim(),
      total: recs.length,
      passed: recs.filter(r => r.status === 'Сдано').length,
      thisWeek: recs.filter(r => open(r) && r.week === week && !isDebtWeek(r)),
      overdue: recs.filter(r => open(r) && r.week < week),
      debts: recs.filter(r => r.status === 'Хвост' || r.status === 'Не сдано'),
      issued: recs.filter(r => r.status === 'Выдано'),
      review: recs.filter(r => r.status === 'На проверке'),
      passedWeek: recs.filter(r => r.status === 'Сдано' && r.date && r.date.getTime() >= weekAgo),
      debtsWeek: recs.filter(r => (r.status === 'Хвост') && r.date && r.date.getTime() >= weekAgo)
    };
    list.push(st);
  }
  return list;
}

function bulletList(items, max) {
  const shown = items.slice(0, max).map(r => '• ' + htmlEsc(r.title));
  if (items.length > max) shown.push('• и ещё ' + (items.length - max));
  return shown.join('\n');
}

function traineeReminderText(st) {
  const parts = [];
  if (st.issued.length) parts.push('📝 <b>Выдано, ждёт твоих ответов:</b>\n' + bulletList(st.issued, 6));
  if (st.thisWeek.length) parts.push('📌 <b>По плану на этой неделе:</b>\n' + bulletList(st.thisWeek, 8));
  if (st.overdue.length) parts.push('⏰ <b>Не сдано с прошлых недель:</b>\n' + bulletList(st.overdue, 8));
  if (st.debts.length) parts.push('🔁 <b>Хвосты:</b>\n' + bulletList(st.debts, 8));
  if (!parts.length) return '';
  return 'Добрый день, ' + htmlEsc(st.name.split(' ')[0]) + '. Неделя интеграции: ' + st.week + ' (программа — 11 недель, с 0-й по 10-ю).\n\n' +
    parts.join('\n\n') +
    '\n\nСдано: ' + st.passed + ' из ' + st.total + '. Договорись с ментором о сдаче.';
}

function sendTraineeReminders() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  remindersState(ss, new Date()).forEach(st => {
    const text = traineeReminderText(st);
    if (text && st.tg) tgSend(st.tg, text, { text: 'Открыть приложение', web_app: { url: APP_URL } });
  });
}

/** Активные менторы из листа Mentors. */
function activeMentors(ss) {
  const mData = ss.getSheetByName(SHEETS.MENTORS).getDataRange().getValues();
  const res = [];
  for (let i = 1; i < mData.length; i++) {
    const tg = String(mData[i][0] || '').trim();
    const status = String(mData[i][4] || '').trim();
    if (!tg || (status && status !== 'Активен')) continue;
    res.push({ tg: tg, name: String(mData[i][1] || '').trim(), trainer: /тренер/i.test(String(mData[i][2] || '')) });
  }
  return res;
}

/** Получатели менторских сводок: каждый ментор — только свои стажёры (по Mentor_Telegram_ID). */
function mentorDigestTargets(ss, list) {
  return activeMentors(ss)
    .map(m => ({ tg: m.tg, name: m.name, all: false, students: list.filter(st => st.mentorTg === m.tg) }))
    .filter(t => t.students.length);
}

// ---------- Отчёт сервис-тренеру: что изменилось с прошлого отчёта ----------

function trainerReportText(ss, list, since) {
  const sinceTs = startOfDay(since);
  const attempts = readAttempts(ss);
  const issuedBy = {};
  attempts.forEach(x => {
    const d = toDateValue(x.r[AT.Issued_At]);
    if (d && d.getTime() >= sinceTs) (issuedBy[String(x.r[AT.Student_Name]).trim()] = issuedBy[String(x.r[AT.Student_Name]).trim()] || []).push(String(x.r[AT.Title]));
  });
  let totalPassed = 0, totalDebts = 0;
  const blocks = list.map(st => {
    const passed = st._recs.filter(r => r.status === 'Сдано' && r.date && r.date.getTime() >= sinceTs);
    const debts = st._recs.filter(r => r.status === 'Хвост' && r.date && r.date.getTime() >= sinceTs);
    const issued = issuedBy[st.name] || [];
    totalPassed += passed.length; totalDebts += debts.length;
    const lines = ['<b>' + htmlEsc(st.name) + '</b>' + (st.mentor ? ' · ' + htmlEsc(st.mentor) : '') + ' — неделя ' + st.week + ', сдано ' + st.passed + ' из ' + st.total];
    if (passed.length) lines.push('✅ Сдано: ' + passed.map(r => htmlEsc(r.title) + ' (' + ddmm(r.date) + ')').join('; '));
    if (debts.length) lines.push('🔁 Новые хвосты: ' + debts.map(r => htmlEsc(r.title)).join('; '));
    if (issued.length) lines.push('📝 Выдано: ' + issued.map(htmlEsc).join('; '));
    if (st.review.length) lines.push('⏳ Ждёт проверки: ' + st.review.length);
    const behind = st.overdue.length;
    if (behind) lines.push('⏰ Отстаёт от плана: ' + behind);
    if (lines.length === 1) lines.push('Без изменений.');
    return lines.join('\n');
  });
  const head = '📈 <b>Интеграция: изменения с ' + ddmm(since) + '</b>\nВсего сдано: ' + totalPassed + ', новых хвостов: ' + totalDebts + '.';
  return clip(head + '\n\n' + blocks.join('\n\n'));
}

function sendTrainerReport() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const props = PropertiesService.getScriptProperties();
  const now = new Date();
  const last = props.getProperty('TRAINER_REPORT_LAST');
  const since = last ? new Date(Number(last)) : new Date(now.getTime() - 4 * 864e5);
  const list = remindersState(ss, now);
  const text = trainerReportText(ss, list, since);
  activeMentors(ss).filter(m => m.trainer).forEach(m => tgSend(m.tg, text, { text: 'Открыть ведомость', web_app: { url: APP_URL } }));
  props.setProperty('TRAINER_REPORT_LAST', String(now.getTime()));
}

function mondayText(t) {
  const blocks = t.students.map(st => {
    const lines = ['<b>' + htmlEsc(st.name) + '</b> — неделя ' + st.week + (t.all && st.mentor ? ' · ментор ' + htmlEsc(st.mentor) : '') + ', сдано ' + st.passed + ' из ' + st.total];
    if (st.thisWeek.length) lines.push('План на неделю:\n' + bulletList(st.thisWeek, 8));
    if (st.overdue.length) lines.push('Отстаёт (' + st.overdue.length + '):\n' + bulletList(st.overdue, 5));
    if (st.debts.length) lines.push('Хвосты:\n' + bulletList(st.debts, 5));
    if (st.issued.length) lines.push('Выдано, ещё не ответил(а):\n' + bulletList(st.issued, 5));
    if (st.review.length) lines.push('Ждут твоей проверки:\n' + bulletList(st.review, 5));
    if (lines.length === 1) lines.push('Всё по плану.');
    return lines.join('\n');
  });
  return clip('📋 <b>План по стажёрам на неделю</b>\n\n' + blocks.join('\n\n'));
}

function sundayText(t) {
  const blocks = t.students.map(st => {
    const lines = ['<b>' + htmlEsc(st.name) + '</b> — неделя ' + st.week + ', сдано ' + st.passed + ' из ' + st.total];
    lines.push(st.passedWeek.length ? 'Сдано за неделю:\n' + st.passedWeek.map(r => '• ' + htmlEsc(r.title) + ' (' + ddmm(r.date) + ')').slice(0, 10).join('\n') : 'За неделю ничего не сдано.');
    if (st.debtsWeek.length) lines.push('Новые хвосты:\n' + bulletList(st.debtsWeek, 5));
    if (st.overdue.length || st.thisWeek.length) lines.push('Не сдано по плану: ' + (st.overdue.length + st.thisWeek.length));
    if (st.review.length) lines.push('Ждут проверки: ' + st.review.length);
    return lines.join('\n');
  });
  return clip('📊 <b>Отчёт по стажёрам за неделю</b>\n\n' + blocks.join('\n\n'));
}

function clip(text) { return text.length > 3900 ? text.slice(0, 3880) + '\n…' : text; }

function sendMentorMondayPlan() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  mentorDigestTargets(ss, remindersState(ss, new Date())).forEach(t =>
    tgSend(t.tg, mondayText(t), { text: 'Открыть ведомость', web_app: { url: APP_URL } }));
}

function sendMentorSundayReport() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  mentorDigestTargets(ss, remindersState(ss, new Date())).forEach(t =>
    tgSend(t.tg, sundayText(t), { text: 'Открыть ведомость', web_app: { url: APP_URL } }));
}

/** Проверка: все виды сообщений уходят только сервис-тренерам, стажёрам и менторам ничего не отправляется. */
function previewReminders() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const now = new Date();
  const list = remindersState(ss, now);
  const trainers = activeMentors(ss).filter(m => m.trainer);
  const mentors = mentorDigestTargets(ss, list);
  trainers.forEach(t => {
    list.forEach(st => {
      const text = traineeReminderText(st);
      tgSend(t.tg, '👁 <i>Пример: так увидит стажёр ' + htmlEsc(st.name) + '</i>\n\n' + (text || '(сегодня напоминание не отправится — всё сдано по плану)'));
    });
    mentors.forEach(m => {
      tgSend(t.tg, '👁 <i>Пример: план на понедельник для ' + htmlEsc(m.name) + '</i>\n\n' + mondayText(m));
      tgSend(t.tg, '👁 <i>Пример: отчёт в воскресенье для ' + htmlEsc(m.name) + '</i>\n\n' + sundayText(m));
    });
    tgSend(t.tg, '👁 <i>Пример твоего отчёта (пн/чт), период — последние 4 дня</i>\n\n' + trainerReportText(ss, list, new Date(now.getTime() - 4 * 864e5)));
  });
  Logger.log('Примеры отправлены: ' + trainers.map(t => t.name).join(', '));
}

// ==================== ОПРОСНИКИ В ПРИЛОЖЕНИИ ====================

function normTitle(t) {
  return String(t || '').toLowerCase().replace(/ё/g, 'е').replace(/\s+/g, ' ').trim();
}

function parsePassing(v) {
  if (v === '' || v === null || v === undefined) return 0.8;
  const n = Number(String(v).replace('%', '').replace(',', '.'));
  if (isNaN(n)) return 0.8;
  return n > 1 ? n / 100 : n;
}

// Список тестов меняется редко, поэтому держим его в кэше скрипта 5 минут вместо чтения двух листов на каждый запрос.
// Ручная правка листов Assessments / Quiz_Questions сбрасывает кэш сразу (onEdit); правки через API — максимум через 5 минут.
const ASSESS_CACHE_KEY = 'assess_idx_v1';
const ASSESS_CACHE_SECONDS = 300;

function clearAssessmentsCache() {
  try { CacheService.getScriptCache().remove(ASSESS_CACHE_KEY); } catch (err) {}
}

/** Нормативы: по ID и по названию + режим сдачи (app / form / offline). */
function getAssessmentsIndex(ss) {
  let cache = null;
  try {
    cache = CacheService.getScriptCache();
    const hit = cache.get(ASSESS_CACHE_KEY);
    if (hit) return JSON.parse(hit);
  } catch (err) { cache = null; }
  const idx = buildAssessmentsIndex(ss);
  try {
    const str = JSON.stringify(idx);
    if (cache && str.length < 95000) cache.put(ASSESS_CACHE_KEY, str, ASSESS_CACHE_SECONDS);
  } catch (err) {}
  return idx;
}

function buildAssessmentsIndex(ss) {
  const sheet = ss.getSheetByName(SHEETS.ASSESSMENTS);
  const data = sheet.getDataRange().getValues();
  const qCount = {};
  const qSheet = ss.getSheetByName(SHEETS.QUESTIONS);
  if (qSheet && qSheet.getLastRow() > 1) {
    qSheet.getRange(2, 1, qSheet.getLastRow() - 1, 1).getValues().forEach(r => {
      const id = String(r[0]).trim();
      if (id) qCount[id] = (qCount[id] || 0) + 1;
    });
  }
  const byId = {}, byTitle = {};
  for (let i = 1; i < data.length; i++) {
    const id = String(data[i][A_COL.ID - 1]).trim();
    if (!id) continue;
    const form = String(data[i][A_COL.FORM - 1] || '').trim();
    const a = {
      id: id,
      week: data[i][A_COL.WEEK - 1],
      title: String(data[i][A_COL.TITLE - 1]).trim(),
      passing: parsePassing(data[i][A_COL.PASSING - 1]),
      form: form,
      responses: String(data[i][A_COL.RESPONSES - 1] || '').trim(),
      mode: qCount[id] ? 'app' : (form ? 'form' : 'offline'),
      questions: qCount[id] || 0
    };
    byId[id] = a;
    byTitle[normTitle(a.title)] = a;
  }
  return { byId, byTitle };
}

function ensureSheet(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function attemptsSheet(ss) { return ensureSheet(ss, SHEETS.ATTEMPTS, AT_HEADERS); }

function readAttempts(ss) {
  if (REQ_MEMO && REQ_MEMO.__attempts) return REQ_MEMO.__attempts;
  const sh = attemptsSheet(ss);
  const res = sh.getLastRow() < 2 ? [] : timed('лист попыток', () =>
    sh.getRange(2, 1, sh.getLastRow() - 1, AT_HEADERS.length).getValues()
      .map((r, i) => ({ row: i + 2, r: r })));
  if (REQ_MEMO) REQ_MEMO.__attempts = res;
  return res;
}

function findAttempt(ss, attemptId) {
  const id = String(attemptId || '').trim();
  return readAttempts(ss).find(x => String(x.r[AT.Attempt_ID]) === id) || null;
}

function activeAttemptsByRecord(ss) {
  const map = {};
  readAttempts(ss).forEach(x => {
    if (ACTIVE_ATTEMPT.indexOf(x.r[AT.Status]) !== -1) {
      map[String(x.r[AT.Record_ID]).trim()] = { id: x.r[AT.Attempt_ID], status: x.r[AT.Status] };
    }
  });
  return map;
}

function listActiveAttempts(ss) {
  return readAttempts(ss)
    .filter(x => ACTIVE_ATTEMPT.indexOf(x.r[AT.Status]) !== -1)
    .map(x => ({
      attempt_id: x.r[AT.Attempt_ID],
      record_id: x.r[AT.Record_ID],
      student_name: x.r[AT.Student_Name],
      title: x.r[AT.Title],
      status: x.r[AT.Status],
      issued_by: x.r[AT.Issued_By],
      submitted_at: formatTs(x.r[AT.Submitted_At])
    }));
}

function getQuestions(ss, assessmentId) {
  const sh = ss.getSheetByName(SHEETS.QUESTIONS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, Q_HEADERS.length).getValues()
    .filter(r => String(r[0]).trim() === assessmentId && String(r[3]).trim())
    .sort((a, b) => Number(a[1]) - Number(b[1]))
    .map(r => ({
      num: Number(r[1]),
      type: String(r[2]).trim() === 'choice' ? 'choice' : 'open',
      question: String(r[3]).trim(),
      options: String(r[4] || '').split('|').map(o => o.trim()).filter(Boolean),
      answer: String(r[5] || '').trim(),
      bar: String(r[6] || '').trim()
    }));
}

/**
 * Вопросы конкретной попытки: общие + вопросы бара стажёра (колонка Bar в Quiz_Questions).
 * Ответы хранятся по порядку, поэтому попытку, сданную до появления пометок (ответов столько же,
 * сколько вопросов во всём тесте), показываем с полным набором — иначе ответы съедут.
 */
function getAttemptQuestions(ss, at) {
  const all = getQuestions(ss, String(at.r[AT.Assessment_ID]));
  const student = findStudentRow(ss, String(at.r[AT.Student_Name]).trim());
  const bar = student ? student.data[S_COL.BAR - 1] : '';
  const own = all.filter(q => barMatches(bar, q.bar));
  if (own.length === all.length) return all;
  let saved = [];
  try { saved = JSON.parse(at.r[AT.Answers_JSON] || '[]'); } catch (err) {}
  return saved.length === all.length ? all : own;
}

/** Ответы под текущий набор вопросов: если тест открыли ещё с полным набором, лишние ответы отбрасываем. */
function alignAnswers(ss, at, qs, answers) {
  if (answers.length === qs.length) return answers;
  const all = getQuestions(ss, String(at.r[AT.Assessment_ID]));
  if (answers.length !== all.length) return answers;
  const keep = qs.map(q => q.num);
  return answers.filter((a, i) => keep.indexOf(all[i].num) !== -1);
}

function findProgressRow(ss, recordId, studentName) {
  const sh = ss.getSheetByName(SHEETS.PROGRESS);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][P_COL.ID - 1]).trim() === recordId &&
        (!studentName || String(data[i][P_COL.STUDENT - 1]).trim() === studentName)) {
      return { sheet: sh, rowIndex: i + 1, data: data[i] };
    }
  }
  return null;
}

function studentTgId(ss, studentName) {
  const row = findStudentRow(ss, studentName);
  return row ? String(row.data[S_COL.TG_ID - 1]).trim() : '';
}

/**
 * Свежая ведомость стажёра и список выдач — кладём прямо в ответ действия ментора,
 * чтобы приложению не нужно было делать ещё два запроса. Ошибка здесь не ломает само действие.
 */
function studentBundle(ss, studentName) {
  try {
    freshReads();
    const records = getStudentRecords(ss, studentName);
    return {
      student_name: studentName,
      records: records,
      passed_count: countStatus(records, ['Сдано']),
      debts_count: countStatus(records, ['Хвост', 'Не сдано']),
      pending: listActiveAttempts(ss)
    };
  } catch (err) {
    return {};
  }
}

/** Записать строку попытки целиком одной операцией. */
function writeAttempt(ss, at, changes) {
  const row = at.r.slice();
  Object.keys(changes).forEach(k => { row[AT[k]] = changes[k]; });
  attemptsSheet(ss).getRange(at.row, 1, 1, AT_HEADERS.length).setValues([row]);
  at.r = row;
}

function nowStr() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }

/** Сообщение от бота; ошибки отправки не ломают основное действие. */
function tgSend(chatId, text, button) {
  const token = PropertiesService.getScriptProperties().getProperty('BOT_TOKEN');
  if (!token || !chatId) return false;
  const payload = { chat_id: chatId, text: text, parse_mode: 'HTML' };
  if (button) payload.reply_markup = { inline_keyboard: [[button]] };
  try {
    const res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/sendMessage', {
      method: 'post', contentType: 'application/json', payload: JSON.stringify(payload), muteHttpExceptions: true
    });
    if (res.getResponseCode() === 200) return true;
    console.error('tgSend ' + chatId + ': ' + res.getResponseCode() + ' ' + res.getContentText().slice(0, 300));
    return false;
  } catch (e) {
    console.error('tgSend ' + chatId + ': ' + e);
    return false;
  }
}

function htmlEsc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }

// ---------- Ментор выдаёт норматив ----------
function handleQuizIssue(ss, me, body) {
  const studentName = String(body.student_name || '').trim();
  const recordId = String(body.record_id || '').trim();
  let result, notify = null;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const p = findProgressRow(ss, recordId, studentName);
    if (!p) return responseJSON({ success: false, error: 'Норматив не найден' });
    const title = String(p.data[P_COL.TITLE - 1]).trim();
    const a = getAssessmentsIndex(ss).byTitle[normTitle(title)];
    if (!a || a.mode === 'offline') return responseJSON({ success: false, error: 'Этот норматив сдаётся очно — выдавать нечего' });

    const existing = readAttempts(ss).find(x => String(x.r[AT.Record_ID]) === recordId && ACTIVE_ATTEMPT.indexOf(x.r[AT.Status]) !== -1);
    if (existing) return responseJSON({ success: true, attempt_id: existing.r[AT.Attempt_ID], status: existing.r[AT.Status], already: true });

    const attemptId = 'AT-' + Utilities.getUuid().slice(0, 8);
    const tg = studentTgId(ss, studentName);
    const row = new Array(AT_HEADERS.length).fill('');
    row[AT.Attempt_ID] = attemptId;
    row[AT.Record_ID] = recordId;
    row[AT.Student_Name] = studentName;
    row[AT.Student_TG] = tg;
    row[AT.Assessment_ID] = a.id;
    row[AT.Title] = title;
    row[AT.Status] = 'Выдано';
    row[AT.Prev_Status] = p.data[P_COL.STATUS - 1] || 'Ожидает';
    row[AT.Issued_By] = me.name;
    row[AT.Issued_By_TG] = me.tgId;
    row[AT.Issued_At] = nowStr();
    attemptsSheet(ss).appendRow(row);
    p.sheet.getRange(p.rowIndex, P_COL.STATUS).setValue('Выдано');

    result = { success: true, attempt_id: attemptId, status: 'Выдано', mode: a.mode };
    notify = [tg,
      '📝 <b>' + htmlEsc(me.name) + '</b> выдал(а) тебе норматив <b>«' + htmlEsc(title) + '»</b>.\n' +
      (a.mode === 'app' ? 'Отвечай своими словами, ментор проверит.' : 'Заполни форму и скажи ментору, когда отправишь.'),
      a.mode === 'app'
        ? { text: '📝 Начать тест', web_app: { url: APP_URL + '?quiz=' + attemptId } }
        : { text: '📝 Открыть форму', url: a.form }];
  } finally {
    lock.releaseLock();
  }
  // Сообщение в Telegram — уже без блокировки, чтобы другие действия не ждали ответа Telegram
  result.notified = tgSend(notify[0], notify[1], notify[2]);
  return responseJSON(Object.assign(result, studentBundle(ss, studentName)));
}

// ---------- Ментор отменяет выдачу ----------
function handleQuizCancel(ss, me, body) {
  let studentName;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const at = findAttempt(ss, body.attempt_id);
    if (!at || ACTIVE_ATTEMPT.indexOf(at.r[AT.Status]) === -1) return responseJSON({ success: false, error: 'Активная выдача не найдена' });
    studentName = String(at.r[AT.Student_Name]);
    writeAttempt(ss, at, { Status: 'Отменено' });
    const p = findProgressRow(ss, String(at.r[AT.Record_ID]), studentName);
    if (p) p.sheet.getRange(p.rowIndex, P_COL.STATUS).setValue(at.r[AT.Prev_Status] || 'Ожидает');
  } finally {
    lock.releaseLock();
  }
  return responseJSON(Object.assign({ success: true }, studentBundle(ss, studentName)));
}

// ---------- Стажёр открывает тест ----------
function handleQuizGet(ss, me, body) {
  const at = findAttempt(ss, body.attempt_id);
  if (!at) return responseJSON({ success: false, error: 'Тест не найден' });
  if (me.role === 'trainee' && String(at.r[AT.Student_Name]) !== me.name) throw new AuthError('Это не твой тест.');
  const qs = getAttemptQuestions(ss, at);
  return responseJSON({
    success: true,
    attempt_id: at.r[AT.Attempt_ID],
    title: at.r[AT.Title],
    status: at.r[AT.Status],
    student_name: at.r[AT.Student_Name],
    issued_by: at.r[AT.Issued_By],
    questions: qs.map(q => ({ num: q.num, type: q.type, question: q.question, options: q.options }))
  });
}

// ---------- Стажёр отправляет ответы ----------
function handleQuizSubmit(ss, me, body) {
  let notify = null;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const at = findAttempt(ss, body.attempt_id);
    if (!at) return responseJSON({ success: false, error: 'Тест не найден' });
    if (String(at.r[AT.Student_Name]) !== me.name) throw new AuthError('Это не твой тест.');
    if (at.r[AT.Status] !== 'Выдано') return responseJSON({ success: false, error: 'Тест уже отправлен или отменён' });

    const qs = getAttemptQuestions(ss, at);
    const answers = alignAnswers(ss, at, qs, Array.isArray(body.answers) ? body.answers : []);
    const clean = qs.map((q, i) => String(answers[i] == null ? '' : answers[i]).slice(0, 3000));
    // Вопросы с вариантами проверяются автоматически
    const marks = qs.map((q, i) => q.type === 'choice' ? (normTitle(clean[i]) === normTitle(q.answer) ? 1 : 0) : null);

    writeAttempt(ss, at, {
      Status: 'На проверке',
      Submitted_At: nowStr(),
      Answers_JSON: JSON.stringify(clean),
      Marks_JSON: JSON.stringify(marks)
    });
    const p = findProgressRow(ss, String(at.r[AT.Record_ID]), me.name);
    if (p) p.sheet.getRange(p.rowIndex, P_COL.STATUS).setValue('На проверке');

    const mentorTg = String(at.r[AT.Issued_By_TG] || '').trim() ||
      String((findStudentRow(ss, me.name) || { data: [] }).data[S_COL.MENTOR_ID - 1] || '').trim();
    notify = [mentorTg,
      '✅ <b>' + htmlEsc(me.name) + '</b> сдал(а) <b>«' + htmlEsc(at.r[AT.Title]) + '»</b> — пора проверить.',
      { text: '🔎 Проверить', web_app: { url: APP_URL + '?review=' + at.r[AT.Attempt_ID] } }];
  } finally {
    lock.releaseLock();
  }
  tgSend(notify[0], notify[1], notify[2]);
  return responseJSON({ success: true, status: 'На проверке' });
}

// ---------- Ментор открывает проверку ----------
function handleReviewGet(ss, me, body) {
  const at = findAttempt(ss, body.attempt_id);
  if (!at) return responseJSON({ success: false, error: 'Попытка не найдена' });
  const qs = getAttemptQuestions(ss, at);
  const answers = JSON.parse(at.r[AT.Answers_JSON] || '[]');
  const marks = JSON.parse(at.r[AT.Marks_JSON] || '[]');
  const a = getAssessmentsIndex(ss).byId[String(at.r[AT.Assessment_ID])];
  return responseJSON({
    success: true,
    attempt_id: at.r[AT.Attempt_ID],
    record_id: at.r[AT.Record_ID],
    student_name: at.r[AT.Student_Name],
    title: at.r[AT.Title],
    status: at.r[AT.Status],
    passing: a ? a.passing : 0.8,
    submitted_at: formatTs(at.r[AT.Submitted_At]),
    feedback: at.r[AT.Feedback] || '',
    items: qs.map((q, i) => ({
      num: q.num, type: q.type, question: q.question, options: q.options,
      reference: q.answer, answer: answers[i] || '', mark: marks[i] === undefined ? null : marks[i]
    }))
  });
}

// ---------- Ментор выставляет результат ----------
function handleReviewSubmit(ss, me, body) {
  const decision = String(body.decision || '').trim();
  if (['Сдано', 'Хвост'].indexOf(decision) === -1) return responseJSON({ success: false, error: 'Решение: Сдано или Хвост' });
  const feedback = String(body.feedback || '').trim().slice(0, 1000);

  let score, studentName, notify = null;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const at = findAttempt(ss, body.attempt_id);
    if (!at) return responseJSON({ success: false, error: 'Попытка не найдена' });
    if (at.r[AT.Status] !== 'На проверке') return responseJSON({ success: false, error: 'Эта попытка уже проверена или ещё не отправлена' });

    const qs = getAttemptQuestions(ss, at);
    const marks = (Array.isArray(body.marks) ? body.marks : []).slice(0, qs.length).map(m => m === 1 || m === true ? 1 : 0);
    while (marks.length < qs.length) marks.push(0);
    score = qs.length ? Math.round(marks.reduce((x, y) => x + y, 0) / qs.length * 1000) / 10 : 0;
    const time = nowStr();
    studentName = String(at.r[AT.Student_Name]);

    writeAttempt(ss, at, {
      Status: decision,
      Marks_JSON: JSON.stringify(marks),
      Score: score / 100,
      Checked_By: me.name,
      Checked_At: time,
      Feedback: feedback
    });

    const p = findProgressRow(ss, String(at.r[AT.Record_ID]), studentName);
    if (p) {
      const attempts = (Number(p.data[P_COL.ATTEMPTS - 1]) || 0) + 1;
      const fb = score + '%' + (feedback ? ' — ' + feedback : '');
      p.sheet.getRange(p.rowIndex, P_COL.STATUS, 1, 5).setValues([[decision, attempts, time, me.name, fb]]);
    }

    notify = [String(at.r[AT.Student_TG] || '').trim(),
      (decision === 'Сдано' ? '🎉' : '🔁') + ' «' + htmlEsc(at.r[AT.Title]) + '»: <b>' + decision + '</b> (' + score + '%).' +
      (feedback ? '\n💬 ' + htmlEsc(feedback) : '') + '\nПроверил(а): ' + htmlEsc(me.name),
      { text: 'Открыть приложение', web_app: { url: APP_URL } }];
  } finally {
    lock.releaseLock();
  }
  tgSend(notify[0], notify[1], notify[2]);
  return responseJSON(Object.assign({ success: true, status: decision, score: score }, studentBundle(ss, studentName)));
}
