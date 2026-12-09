/**
 * БЭКЕНД «ИНТЕГРАЦИЯ» MORE & ZERO — v2 (защищённый)
 *
 * Все запросы с фронта идут через POST (Content-Type: text/plain) с полем initData.
 * Подпись initData проверяется по токену бота (Script Properties → BOT_TOKEN).
 * Роль и имя пользователя берутся только из таблицы, никогда из запроса.
 */

const SHEETS = {
  STUDENTS: 'Students',
  MENTORS: 'Mentors',
  ASSESSMENTS: 'Assessments',
  PROGRESS: 'Progress_and_Debts',
  QUIZZES: 'Quizzes_Bank'
};

// Колонки листа Students (1-based)
const S_COL = { TG_ID: 1, NAME: 2, MENTOR: 3, MENTOR_ID: 4, START: 5, END: 6, WEEK: 7, STATUS: 8, QUIZ_ACCESS_UNTIL: 9 };
// Колонки листа Progress_and_Debts (1-based)
const P_COL = { ID: 1, STUDENT: 2, WEEK: 3, TITLE: 4, TYPE: 5, STATUS: 6, ATTEMPTS: 7, TIMESTAMP: 8, EVALUATOR: 9, FEEDBACK: 10 };

const ALLOWED_STATUSES = ['Сдано', 'Хвост', 'Ожидает'];
const INIT_DATA_MAX_AGE_SEC = 24 * 60 * 60; // подпись действительна сутки
const QUIZ_ACCESS_MINUTES = 30;
const TZ = 'Europe/Moscow';

// ==================== МЕНЮ И ГЕНЕРАЦИЯ СЕТКИ ====================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Бар Интеграция')
    .addItem('Сгенерировать сетку для всех новых стажеров', 'generateMissingStudentRecords')
    .addToUi();
}

function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  if (sheet.getName() === SHEETS.STUDENTS && e.range.getColumn() === S_COL.NAME && e.value) {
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
      if (name) students.push(name);
    }

    const existingSet = new Set();
    let maxRecNum = 0;
    for (let j = 1; j < progressData.length; j++) {
      existingSet.add(String(progressData[j][P_COL.STUDENT - 1]).trim() + '___' + String(progressData[j][P_COL.TITLE - 1]).trim());
      const m = String(progressData[j][P_COL.ID - 1]).match(/(\d+)/);
      if (m) maxRecNum = Math.max(maxRecNum, Number(m[1]));
    }

    const rowsToAdd = [];
    students.forEach(studentName => {
      for (let k = 1; k < assessmentsData.length; k++) {
        const weekId = assessmentsData[k][1];
        const title = String(assessmentsData[k][2]).trim();
        const type = assessmentsData[k][3];
        if (!title) continue;

        const key = studentName + '___' + title;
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

  const mSheet = ss.getSheetByName(SHEETS.MENTORS);
  if (mSheet) {
    const mData = mSheet.getDataRange().getValues();
    for (let i = 1; i < mData.length; i++) {
      if (String(mData[i][0]).trim() === tgId) {
        const status = String(mData[i][4] || '').trim();
        if (status && status !== 'Активен') break; // неактивный ментор → гость
        return { role: 'mentor', tgId, name: String(mData[i][1]).trim(), position: mData[i][2], bars: mData[i][3] };
      }
    }
  }

  const sSheet = ss.getSheetByName(SHEETS.STUDENTS);
  if (sSheet) {
    const sData = sSheet.getDataRange().getValues();
    for (let j = 1; j < sData.length; j++) {
      if (String(sData[j][S_COL.TG_ID - 1]).trim() === tgId) {
        return { role: 'trainee', tgId, name: String(sData[j][S_COL.NAME - 1]).trim(), row: j + 1, rowData: sData[j] };
      }
    }
  }

  return { role: 'guest', tgId };
}

// ==================== HTTP ====================

function doGet() {
  return responseJSON({ success: true, service: 'more-zero-integration', version: 2 });
}

function doPost(e) {
  try {
    let body = {};
    try { body = JSON.parse(e.postData.contents); } catch (err) { return responseJSON({ success: false, error: 'Некорректный запрос' }); }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const user = verifyInitData(body.initData);
    const me = resolveIdentity(ss, user);
    const action = body.action;

    switch (action) {
      case 'auth': return handleAuth(ss, me);
      case 'get_student_live': return handleStudentLive(ss, me, body);
      case 'get_mentor_dashboard': requireMentor(me); return responseJSON({ success: true, students: getFastMentorDashboard(ss) });
      case 'get_practice_questions': requireKnown(me); return handlePractice(ss, body);
      case 'toggle_quiz_access': requireMentor(me); return handleToggleAccess(ss, me, body);
      case 'mentor_set_status': requireMentor(me); return handleSetStatus(ss, me, body);
      default: return responseJSON({ success: false, error: 'Unknown action' });
    }
  } catch (err) {
    const isAuth = err instanceof AuthError;
    return responseJSON({ success: false, auth_error: isAuth, error: err.message || String(err) });
  }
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
    return responseJSON({
      success: true, role: 'mentor', name: me.name, position: me.position, bars: me.bars,
      initial_students: getFastMentorDashboard(ss)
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
        current_week: d[S_COL.WEEK - 1],
        status: d[S_COL.STATUS - 1],
        quiz_access_until: parseAccess(d[S_COL.QUIZ_ACCESS_UNTIL - 1])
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
    quiz_access_until: parseAccess(row.data[S_COL.QUIZ_ACCESS_UNTIL - 1]),
    records: records
  });
}

function handleToggleAccess(ss, me, body) {
  const studentName = String(body.student_name || '').trim();
  const enable = body.enable === true || body.enable === 'true';

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const row = findStudentRow(ss, studentName);
    if (!row) return responseJSON({ success: false, error: 'Стажёр не найден: ' + studentName });

    let expireTimestamp = 0;
    let expireStr = '';
    if (enable) {
      const expire = new Date(Date.now() + QUIZ_ACCESS_MINUTES * 60 * 1000);
      expireTimestamp = expire.getTime();
      expireStr = Utilities.formatDate(expire, TZ, 'yyyy-MM-dd HH:mm:ss');
    }
    row.sheet.getRange(row.rowIndex, S_COL.QUIZ_ACCESS_UNTIL).setValue(expireStr);

    return responseJSON({ success: true, student_name: studentName, access_enabled: enable, quiz_access_until: expireTimestamp, by: me.name });
  } finally {
    lock.releaseLock();
  }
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

    return responseJSON({ success: true, updated_row: foundRow, status: newStatus, timestamp: exactTime, evaluator: me.name });
  } finally {
    lock.releaseLock();
  }
}

function handlePractice(ss, body) {
  const topic = String(body.topic || '').trim().toLowerCase();
  const count = Math.min(Math.max(parseInt(body.count, 10) || 15, 1), 50);
  const qSheet = ss.getSheetByName(SHEETS.QUIZZES);
  if (!qSheet) return responseJSON({ success: false, error: 'Quizzes_Bank missing' });

  const qData = qSheet.getDataRange().getValues();
  let matchedPool = [];
  let backupPool = [];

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

    let isMatch;
    if (!topic) isMatch = true;
    else if (topic === 'gin_vodka') isMatch = rowAssessmentId === 'asm-012' || rowAssessmentId === 'asm-013';
    else isMatch = rowAssessmentId === topic;

    (isMatch ? matchedPool : backupPool).push(qObj);
  }

  matchedPool = shuffle(matchedPool);
  if (matchedPool.length < count && backupPool.length > 0) {
    matchedPool = matchedPool.concat(shuffle(backupPool).slice(0, count - matchedPool.length));
  }
  const selected = matchedPool.slice(0, count);

  return responseJSON({ success: true, topic, requested_count: count, total_delivered: selected.length, questions: selected });
}

// ==================== ХЕЛПЕРЫ ====================

function getFastMentorDashboard(ss) {
  const sSheet = ss.getSheetByName(SHEETS.STUDENTS);
  const pSheet = ss.getSheetByName(SHEETS.PROGRESS);
  if (!sSheet || !pSheet) return [];

  const sData = sSheet.getDataRange().getValues();
  const pData = pSheet.getDataRange().getValues();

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
      current_week: sData[i][S_COL.WEEK - 1],
      passed_count: st.passed,
      debts_count: st.debts,
      quiz_access_until: parseAccess(sData[i][S_COL.QUIZ_ACCESS_UNTIL - 1])
    });
  }
  return list;
}

function getStudentRecords(ss, studentName) {
  const pSheet = ss.getSheetByName(SHEETS.PROGRESS);
  if (!pSheet) return [];
  const pData = pSheet.getDataRange().getValues();
  const records = [];
  for (let j = 1; j < pData.length; j++) {
    if (String(pData[j][P_COL.STUDENT - 1]).trim() !== studentName) continue;
    records.push({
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
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][S_COL.NAME - 1]).trim() === studentName) return { sheet, rowIndex: i + 1, data: data[i] };
  }
  return null;
}

/** Строка 'yyyy-MM-dd HH:mm:ss' записана по Москве — разбираем явно, не полагаясь на часовой пояс скрипта. */
function parseAccess(val) {
  if (!val) return 0;
  if (val instanceof Date) return val.getTime();
  const m = String(val).match(/^(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2}):(\d{2})/);
  if (!m) return 0;
  return Date.UTC(+m[1], +m[2] - 1, +m[3], +m[4] - 3, +m[5], +m[6]); // МСК = UTC+3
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
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
