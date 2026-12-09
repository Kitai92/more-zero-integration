
// ===== ВРЕМЕННО: миграция на тесты по брендам в приложении (удалить после запуска) =====
function tmpMigrateBrandQuizzes() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const log = [];

  // 1. Служебные листы
  const qSheet = ensureSheet(ss, SHEETS.QUESTIONS, Q_HEADERS);
  attemptsSheet(ss);

  // 2. Нормативы
  const aSheet = ss.getSheetByName(SHEETS.ASSESSMENTS);
  const APP = 'Тест в приложении';
  const desc = t => 'Открытые вопросы по уанпейджерам брендов: ' + t + '. Проверка ментором по эталонным ответам.';
  const findRow = id => {
    const ids = aSheet.getRange(2, 1, aSheet.getLastRow() - 1, 1).getValues().map(r => String(r[0]).trim());
    const i = ids.indexOf(id);
    return i === -1 ? -1 : i + 2;
  };
  const setRow = (row, id, week, title, count, d) =>
    aSheet.getRange(row, 1, 1, 9).setValues([[id, week, title, APP, count, '80%', d, '', '']]);
  const upsertAfter = (afterId, id, week, title, count, d) => {
    if (findRow(id) !== -1) { setRow(findRow(id), id, week, title, count, d); return; }
    const after = findRow(afterId);
    aSheet.insertRowAfter(after);
    setRow(after + 1, id, week, title, count, d);
    log.push('+ норматив ' + title);
  };
  const replaceRow = (oldId, id, week, title, count, d) => {
    const row = findRow(oldId) !== -1 ? findRow(oldId) : findRow(id);
    if (row === -1) throw new Error('Не найден норматив ' + oldId);
    setRow(row, id, week, title, count, d);
    log.push('~ норматив ' + oldId + ' → ' + title);
  };

  replaceRow('W4_WHISKEY_1P', 'W4_WHISKEY_1P', 4, 'Уанпейджеры виски', 15, desc('виски'));
  replaceRow('W5_GIN_VODKA_1P', 'W5_VODKA_1P', 5, 'Уанпейджеры водка', 15, desc('водка'));
  replaceRow('W6_TEQUILA_RUM_1P', 'W6_TEQUILA_1P', 6, 'Уанпейджеры текила', 15, desc('текила'));
  upsertAfter('W6_TEQUILA_1P', 'W6_RUM_1P', 6, 'Уанпейджеры ром', 15, desc('ром'));
  replaceRow('W7_AMARO_1P', 'W7_VERMOUTH_1P', 7, 'Уанпейджеры вермуты', 14, desc('вермуты'));
  upsertAfter('W7_VERMOUTH_1P', 'W7_LIQUEUR_1P', 7, 'Уанпейджеры ликёры', 15, desc('ликёры'));
  replaceRow('W8_BRANDY_1P', 'W8_BRANDY_1P', 8, 'Уанпейджеры Бренди', 14, desc('бренди'));
  upsertAfter('W9_FORTIFIED', 'W9_FORTIFIED_1P', 9, 'Уанпейджеры креплёные вина', 15, desc('креплёные вина'));
  upsertAfter('W9_ASIAN', 'W9_ASIAN_1P', 9, 'Уанпейджеры азиатский алкоголь', 11, desc('азиатский алкоголь'));
  upsertAfter('W9_ASIAN_1P', 'W9_WINE_1P', 9, 'Уанпейджеры вина', 12, desc('вина'));

  // 3. Записи стажёров: переименования и дубли
  const pSheet = ss.getSheetByName(SHEETS.PROGRESS);
  const rename = {
    'уанпейджеры джин, женевер, водка': 'Уанпейджеры водка',
    'уанпейджеры текила и ром': 'Уанпейджеры текила',
    'уанпейджеры амаро, вермуты, ликеры, анисовые': 'Уанпейджеры вермуты'
  };
  let pData = pSheet.getDataRange().getValues();
  for (let i = 1; i < pData.length; i++) {
    const t = normTitle(pData[i][P_COL.TITLE - 1]);
    if (rename[t]) {
      pSheet.getRange(i + 1, P_COL.TITLE).setValue(rename[t]);
      log.push('~ ' + pData[i][P_COL.ID - 1] + ' ' + pData[i][P_COL.STUDENT - 1] + ': ' + rename[t]);
    }
  }
  // Дубли «студент + норматив»: оставляем запись с лучшим статусом
  pData = pSheet.getDataRange().getValues();
  const rank = s => ({ 'Сдано': 3, 'Хвост': 2 }[s] || 1);
  const best = {}, toDelete = [];
  for (let i = 1; i < pData.length; i++) {
    const key = String(pData[i][P_COL.STUDENT - 1]).trim() + '___' + normTitle(pData[i][P_COL.TITLE - 1]);
    if (!best[key]) { best[key] = i; continue; }
    const keepNew = rank(pData[i][P_COL.STATUS - 1]) > rank(pData[best[key]][P_COL.STATUS - 1]);
    toDelete.push(keepNew ? best[key] : i);
    if (keepNew) best[key] = i;
  }
  toDelete.sort((a, b) => b - a).forEach(i => {
    log.push('- дубль ' + pData[i][P_COL.ID - 1] + ' ' + pData[i][P_COL.STUDENT - 1] + ' «' + pData[i][P_COL.TITLE - 1] + '» (' + pData[i][P_COL.STATUS - 1] + ')');
    pSheet.deleteRow(i + 1);
  });

  // 4. Сетка для новых нормативов
  generateMissingStudentRecords();

  // 5. Вопросы и эталоны из таблиц «Правильные ответы …»
  const SOURCES = {
    W9_ASIAN_1P: '1UzSWsrWNLYL9jssQeUpxNoeL-HV4umn-iOLW-rQpPsg',
    W8_BRANDY_1P: '1Mij8P8vYG-F7-ANMelHVLOE7jM8nCxVQwAXYAkleaAQ',
    W7_VERMOUTH_1P: '1eFbSnt_OzCopDaq7uFEwfcA0w7k5rE1ilatP0EtN0dM',
    W9_WINE_1P: '1kZDSAiWEZUINERKJWc184ZojyGrCGz9owzEm-ok_UKs',
    W4_WHISKEY_1P: '1cPBvQAKgcGzfY25773X7iMTy4AnTDBajAMtSSSUvIdU',
    W5_VODKA_1P: '12KAnOjbE1zeH27UfK1OYtGqHEUTsJuT8hO1x3tYITcM',
    W9_FORTIFIED_1P: '1j49Wf1DxJtz3PwZer3_E5uBM_uSMQhY9UN7F9PpgiLg',
    W7_LIQUEUR_1P: '1yIkX3lJRC3H2WLHCes3ZWr2WtJWSuEvwCg7B4Naid6U',
    W6_RUM_1P: '1zEL9btoQ0rU0bax9o2cnNh9MPQJJCiiGbBKgNTVgn6E',
    W6_TEQUILA_1P: '1FrhLEZTjeZ-XMydreIs_uxUT_NcVQR1oOgB8wIsExbk'
  };
  const existing = {};
  if (qSheet.getLastRow() > 1) qSheet.getRange(2, 1, qSheet.getLastRow() - 1, 1).getValues().forEach(r => existing[String(r[0]).trim()] = true);
  Object.keys(SOURCES).forEach(id => {
    if (existing[id]) { log.push('= вопросы ' + id + ' уже есть'); return; }
    const vals = SpreadsheetApp.openById(SOURCES[id]).getSheets()[0].getDataRange().getValues().slice(1)
      .filter(r => String(r[1]).trim());
    const rows = vals.map((r, i) => [id, i + 1, 'open', String(r[1]).trim(), '', String(r[2]).trim()]);
    if (rows.length) qSheet.getRange(qSheet.getLastRow() + 1, 1, rows.length, Q_HEADERS.length).setValues(rows);
    log.push('+ вопросы ' + id + ': ' + rows.length);
  });
  qSheet.autoResizeColumns(1, 3);

  Logger.log(log.join('\n'));
}
