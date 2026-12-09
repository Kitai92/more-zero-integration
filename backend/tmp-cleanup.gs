
// ===== ВРЕМЕННО: чистка записей со старыми названиями и дублей (удалить после запуска) =====
function tmpCleanupProgress() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const pSheet = ss.getSheetByName(SHEETS.PROGRESS);
  const assess = getAssessmentsIndex(ss);
  const ALIASES = {
    'карта коммуникации': 'Карта коммуникаций',
    'меню кухни': 'Меню кухни с составами/описанием/временем отдачи',
    'техники и технологии': 'Техники и технологии точного оборудования'
  };
  const rank = s => ({ 'Сдано': 4, 'Хвост': 3, 'На проверке': 2, 'Выдано': 2 }[s] || 1);
  const log = [];
  const data = pSheet.getDataRange().getValues();

  // Группы «стажёр + норматив» с учётом старых названий
  const groups = {};
  for (let i = 1; i < data.length; i++) {
    const student = String(data[i][P_COL.STUDENT - 1]).trim();
    let t = normTitle(data[i][P_COL.TITLE - 1]);
    if (ALIASES[t]) t = normTitle(ALIASES[t]);
    if (!assess.byTitle[t]) { log.push('? неизвестный норматив, не трогаю: ' + data[i][P_COL.ID - 1] + ' ' + data[i][P_COL.TITLE - 1]); continue; }
    const key = student + '___' + t;
    (groups[key] = groups[key] || []).push(i);
  }

  const toDelete = [];
  Object.keys(groups).forEach(key => {
    const idxs = groups[key];
    const t = key.split('___')[1];
    const canonical = assess.byTitle[t].title;
    // Строка, которая остаётся: с правильным названием, если есть; данные — от записи с лучшим статусом
    const keep = idxs.find(i => String(data[i][P_COL.TITLE - 1]).trim() === canonical);
    const keepIdx = keep !== undefined ? keep : idxs[0];
    const best = idxs.reduce((b, i) => rank(data[i][P_COL.STATUS - 1]) > rank(data[b][P_COL.STATUS - 1]) ? i : b, keepIdx);

    if (String(data[keepIdx][P_COL.TITLE - 1]).trim() !== canonical) {
      pSheet.getRange(keepIdx + 1, P_COL.TITLE).setValue(canonical);
      log.push('~ ' + data[keepIdx][P_COL.ID - 1] + ' ' + data[keepIdx][P_COL.STUDENT - 1] + ': название → ' + canonical);
    }
    if (best !== keepIdx) {
      pSheet.getRange(keepIdx + 1, P_COL.STATUS, 1, 5).setValues([data[best].slice(P_COL.STATUS - 1, P_COL.STATUS + 4)]);
      log.push('→ ' + data[keepIdx][P_COL.ID - 1] + ' ' + data[keepIdx][P_COL.STUDENT - 1] + ' «' + canonical + '»: статус «' + data[best][P_COL.STATUS - 1] + '» перенесён из ' + data[best][P_COL.ID - 1]);
    }
    idxs.filter(i => i !== keepIdx).forEach(i => {
      toDelete.push(i);
      log.push('- ' + data[i][P_COL.ID - 1] + ' ' + data[i][P_COL.STUDENT - 1] + ' «' + data[i][P_COL.TITLE - 1] + '» (' + data[i][P_COL.STATUS - 1] + ')');
    });
  });

  toDelete.sort((a, b) => b - a).forEach(i => pSheet.deleteRow(i + 1));
  Logger.log(log.join('\n') || 'Нечего чистить');
}
