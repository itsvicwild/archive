/**
 * ============================================================================
 *  База достижений — серверная часть Google Apps Script (Code.gs)
 *  Привяжите скрипт к таблице «Достижения» (Расширения → Apps Script).
 * ============================================================================
 */

const SPREADSHEET_ID = '1pdLTzMNUt_Qmzx7Tvn7TK1ta6hftiOx8yIqDMqU5AB4';

function getSpreadsheet_() {
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(SPREADSHEET_ID);
}

const SHEET_CONFIG = {
  articles: {
    sheetName: 'Статьи',
    folderName: 'Статьи',
    prefix: 'art',
    // Поддерживает текущие заголовки таблицы (включая опечатки) и исправленные
    columns: {
      status: ['статус'],
      year: ['год'],
      level: ['уровень'],
      indexing: ['индексация'],
      originalCitation: ['выходныеи данные', 'выходные данные'],
      document: ['документ'],
      articleText: ['текст статьи'],
      url: ['ссылка на публикацию', 'ссылка'],
      id: ['id']
    }
  },
  talks: {
    sheetName: 'Доклады',
    folderName: 'Доклады',
    prefix: 'talk',
    columns: {
      year: ['год'],
      level: ['уровень'],
      title: ['название доклада'],
      conference: ['название конферецнии', 'название конференции'],
      document: ['документ'],
      program: ['программа'],
      text: ['текст'],
      id: ['id']
    }
  },
  achievements: {
    sheetName: 'Достижения',
    folderName: 'Достижения',
    prefix: 'ach',
    columns: {
      period: ['год', 'период'],
      category: ['категория'],
      level: ['уровень'],
      title: ['название'],
      organizer: ['организатор'],
      result: ['результат'],
      proof: ['подвтерждение', 'подтверждение'],
      extra: ['доп'],
      id: ['id']
    }
  },
  education: {
    sheetName: 'Образование и проекты',
    folderName: 'Образование и проекты',
    prefix: 'edu',
    columns: {
      period: ['период', 'год'],
      format: ['формат'],
      title: ['название'],
      organizer: ['организатор'],
      volume: ['объем', 'объём'],
      proof: ['подвтерждение', 'подтверждение'],
      extra: ['доп'],
      id: ['id']
    }
  },
  work: {
    sheetName: 'Работа',
    folderName: 'Работа',
    prefix: 'work',
    columns: {
      period: ['период', 'год'],
      format: ['формат'],
      role: ['должность'],
      organizer: ['организатор'],
      tasks: ['задачи'],
      proof: ['подвтерждение', 'подтверждение'],
      extra: ['доп'],
      id: ['id']
    }
  }
};

const ROOT_DRIVE_FOLDER_NAME = 'Достижения';
const DEFAULT_GEMINI_MODEL = 'gemini-2.5-flash-lite';

/**
 * GET health-check для API (данные не возвращаются без токена в POST).
 */
function doGet() {
  return jsonOut_({ ok: true, service: 'Wild Archive API', status: 'running' });
}

/**
 * CORS-безопасный POST JSON API.
 * Фронтенд отправляет Content-Type: text/plain;charset=utf-8, чтобы избежать OPTIONS preflight.
 * Все запросы строго проверяются по APP_TOKEN из Свойств скрипта.
 */
function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? String(e.postData.contents) : '{}';
    const payload = JSON.parse(raw);
    const props = PropertiesService.getScriptProperties();
    const expectedToken = String(props.getProperty('APP_TOKEN') || '').trim();
    const providedToken = String(payload.token || '').trim();

    if (!expectedToken) {
      return jsonOut_({
        ok: false,
        code: 500,
        error: 'APP_TOKEN не задан в Свойствах скрипта'
      });
    }

    if (!safeEqual_(providedToken, expectedToken)) {
      return jsonOut_({
        ok: false,
        code: 401,
        error: 'Неверный токен доступа'
      });
    }

    const action = String(payload.action || '').trim();
    if (action === 'getAllData') {
      const data = getAllData();
      return jsonOut_(Object.assign({ ok: true }, data));
    }
    if (action === 'saveRecord') {
      return jsonOut_(saveRecord(payload.sheetKey, payload.record || {}));
    }
    if (action === 'deleteRecord') {
      return jsonOut_(deleteRecord(payload.sheetKey, payload.id));
    }
    if (action === 'uploadFileToDrive') {
      return jsonOut_(uploadFileToDrive(
        payload.base64Data,
        payload.fileName,
        payload.mimeType,
        payload.sheetKey,
        payload.year,
        payload.title
      ));
    }
    if (action === 'analyzeWithGemini') {
      return jsonOut_(analyzeWithGemini(
        payload.base64Data,
        payload.fileName,
        payload.mimeType,
        payload.rawText
      ));
    }
    if (action === 'buildArchiveZip') {
      return jsonOut_(buildArchiveZip(
        payload.title,
        payload.items || [],
        payload.summaryText || ''
      ));
    }
    if (action === 'matchContestRequirements') {
      return jsonOut_(matchContestRequirements(
        payload.requirementsText || '',
        payload.base64Data || '',
        payload.fileName || '',
        payload.mimeType || '',
        payload.records || []
      ));
    }

    return jsonOut_({ ok: false, code: 400, error: 'Неизвестное действие: ' + action });
  } catch (err) {
    return jsonOut_({ ok: false, code: 500, error: err && err.message ? err.message : String(err) });
  }
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Сравнение токенов за постоянное время (защита от timing-атак).
 */
function safeEqual_(a, b) {
  const sa = String(a || '');
  const sb = String(b || '');
  if (!sa || !sb) return false;
  const maxLen = Math.max(sa.length, sb.length);
  let diff = sa.length ^ sb.length;
  for (let i = 0; i < maxLen; i++) {
    const ca = i < sa.length ? sa.charCodeAt(i) : 0;
    const cb = i < sb.length ? sb.charCodeAt(i) : 0;
    diff |= (ca ^ cb);
  }
  return diff === 0;
}


/**
 * Диагностическая функция: запустите её один раз из редактора Apps Script
 * (Выбрать testGemini → Выполнить), чтобы:
 * 1) выдать разрешение script.external_request для UrlFetchApp.fetch,
 * 2) проверить ключ GEMINI_API_KEY и доступность модели в Журнале выполнения.
 */
function testGemini() {
  const props = PropertiesService.getScriptProperties();
  const key = String(props.getProperty('GEMINI_API_KEY') || '').trim();
  if (!key) {
    Logger.log('ОШИБКА: Свойство GEMINI_API_KEY не найдено или пустое.');
    return { ok: false, reason: 'GEMINI_API_KEY пустой' };
  }
  Logger.log('Ключ найден (длина: ' + key.length + ', начало: ' + key.slice(0, 6) + '...)');
  const res = analyzeWithGemini('', 'test.txt', 'text/plain', 'Диплом победителя Всероссийской олимпиады, 2026');
  Logger.log('Результат analyzeWithGemini: ' + JSON.stringify(res));
  return res;
}

/**
 * Одноразовая безопасная функция инициализации колонки ID.
 * Добавляет колонку "ID" в самый правый пустой столбец каждого листа
 * (не сдвигая существующие диапазоны, формулы и гиперссылки).
 * Запустите её один раз из редактора Apps Script → Выбрать initializeIds → Выполнить.
 */
function initializeIds() {
  const ss = getSpreadsheet_();
  const report = [];

  Object.keys(SHEET_CONFIG).forEach(function (key) {
    const cfg = SHEET_CONFIG[key];
    const sheet = ss.getSheetByName(cfg.sheetName);
    if (!sheet) {
      report.push(cfg.sheetName + ': лист не найден');
      return;
    }

    const lastRow = sheet.getLastRow();
    const lastCol = Math.max(sheet.getLastColumn(), 1);
    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];

    let idCol = -1;
    let lastHeaderCol = 0;
    for (let c = 0; c < headers.length; c++) {
      const h = String(headers[c] || '').trim();
      if (h !== '') {
        lastHeaderCol = c + 1;
        if (h.toLowerCase() === 'id') {
          idCol = c + 1;
        }
      }
    }

    if (idCol === -1) {
      idCol = lastHeaderCol + 1;
      sheet.getRange(1, idCol).setValue('ID');
    }

    if (lastRow < 2) {
      report.push(cfg.sheetName + ': колонка ID в столбце ' + colToLetter_(idCol) + ' (строк нет)');
      return;
    }

    const existingIds = sheet.getRange(2, idCol, lastRow - 1, 1).getValues();
    let maxNum = 0;
    existingIds.forEach(function (row) {
      const m = String(row[0] || '').match(new RegExp('^' + cfg.prefix + '-(\\d+)$'));
      if (m) maxNum = Math.max(maxNum, parseInt(m[1], 10));
    });

    const dataBlock = sheet.getRange(2, 1, lastRow - 1, lastHeaderCol).getValues();
    let added = 0;
    const out = existingIds.map(function (row, idx) {
      const cur = String(row[0] || '').trim();
      if (cur) return [cur];
      const hasContent = dataBlock[idx].some(function (v) { return String(v || '').trim() !== ''; });
      if (!hasContent) return [''];
      maxNum++;
      added++;
      return [cfg.prefix + '-' + pad3_(maxNum)];
    });

    sheet.getRange(2, idCol, out.length, 1).setValues(out);
    report.push(cfg.sheetName + ': колонка ' + colToLetter_(idCol) + ', добавлено ID: ' + added);
  });

  Logger.log(report.join('\n'));
  return report;
}

/**
 * Загружает данные со всех 5 листов с сохранением гиперссылок (RichText и HYPERLINK).
 */
function getAllData() {
  const ss = getSpreadsheet_();
  const result = {
    articles: [],
    talks: [],
    achievements: [],
    education: [],
    work: [],
    syncedAt: new Date().toISOString()
  };

  Object.keys(SHEET_CONFIG).forEach(function (key) {
    const cfg = SHEET_CONFIG[key];
    const sheet = ss.getSheetByName(cfg.sheetName);
    if (!sheet) return;

    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow < 2 || lastCol < 1) return;

    const headerRow = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const colMap = buildColMap_(headerRow, cfg.columns);

    const range = sheet.getRange(2, 1, lastRow - 1, lastCol);
    const values = range.getValues();
    const richValues = range.getRichTextValues();
    const formulas = range.getFormulas();

    for (let r = 0; r < values.length; r++) {
      const rowVals = values[r];
      const nonEmpty = rowVals.some(function (v) { return String(v || '').trim() !== ''; });
      if (!nonEmpty) continue;

      const rec = {};
      Object.keys(cfg.columns).forEach(function (field) {
        const cIdx = colMap[field];
        if (cIdx === undefined) {
          rec[field] = '';
          return;
        }
        const raw = rowVals[cIdx];
        const text = formatCellText_(raw);
        const link = extractLink_(richValues[r][cIdx], formulas[r][cIdx], text);
        rec[field] = text;

        if (field === 'document' && link) rec.documentUrl = link;
        if (field === 'articleText' && link) rec.articleTextUrl = link;
        if (field === 'program' && link) rec.programUrl = link;
        if (field === 'text' && link) rec.textUrl = link;
        if (field === 'proof' && link) rec.proofUrl = link;
        if (field === 'extra' && link) rec.extraUrl = link;
        if (field === 'url' && link) rec.url = link;
      });

      // Fallback ID, если initializeIds() ещё не запускали
      if (!rec.id) {
        rec.id = cfg.prefix + '-row-' + (r + 2);
      }

      if (key === 'articles') {
        const yNum = parseInt(String(rec.year || '').replace(/\D+/g, ''), 10);
        if (!isNaN(yNum)) rec.year = yNum;
        rec.level = normalizeLevel_(rec.level);
        const parsed = parseCitationBasic_(rec.originalCitation || '');
        rec.authors = parsed.authors || 'Вильд В.Е.';
        rec.title = parsed.title || rec.originalCitation || '';
        rec.venue = parsed.venue || '';
        rec.city = parsed.city || '';
        rec.issue = parsed.issue || '';
        rec.pages = parsed.pages || '';
        rec.citationYear = parsed.citationYear || rec.year || '';
        rec.documentUrl = rec.documentUrl || '';
        rec.articleTextUrl = rec.articleTextUrl || (isHttpUrl_(rec.articleText) ? rec.articleText : '');
      } else if (key === 'talks') {
        const yNum = parseInt(String(rec.year || '').replace(/\D+/g, ''), 10);
        if (!isNaN(yNum)) rec.year = yNum;
        rec.level = normalizeLevel_(rec.level);
        rec.documentUrl = rec.documentUrl || '';
        rec.programUrl = rec.programUrl || '';
        rec.textUrl = rec.textUrl || '';
      } else if (key === 'achievements') {
        rec.level = normalizeLevel_(rec.level);
        rec.sortYear = extractMaxYear_(rec.period);
        rec.proofUrl = rec.proofUrl || '';
      } else if (key === 'education') {
        rec.sortYear = extractMaxYear_(rec.period);
        rec.proofUrl = rec.proofUrl || '';
      } else if (key === 'work') {
        rec.sortYear = extractMaxYear_(rec.period);
        rec.proofUrl = rec.proofUrl || '';
      }

      result[key].push(rec);
    }
  });

  return result;
}

/**
 * Создаёт новую запись или обновляет существующую по ID.
 */
function saveRecord(sheetKey, record) {
  try {
    const cfg = SHEET_CONFIG[sheetKey];
    if (!cfg) return { ok: false, error: 'Неизвестный раздел: ' + sheetKey };

    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(cfg.sheetName);
    if (!sheet) return { ok: false, error: 'Лист не найден: ' + cfg.sheetName };

    let lastCol = Math.max(sheet.getLastColumn(), 1);
    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    let colMap = buildColMap_(headers, cfg.columns);

    // Если колонки ID ещё нет — добавляем её справа
    if (colMap.id === undefined) {
      let lastHeaderCol = 0;
      for (let c = 0; c < headers.length; c++) {
        if (String(headers[c] || '').trim() !== '') lastHeaderCol = c + 1;
      }
      const newIdCol = lastHeaderCol + 1;
      sheet.getRange(1, newIdCol).setValue('ID');
      colMap.id = newIdCol - 1;
      lastCol = Math.max(lastCol, newIdCol);
    }

    const lastRow = sheet.getLastRow();
    let targetRow = -1;
    let recId = String(record.id || '').trim();

    if (recId && lastRow >= 2) {
      const idVals = sheet.getRange(2, colMap.id + 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < idVals.length; i++) {
        if (String(idVals[i][0] || '').trim() === recId) {
          targetRow = i + 2;
          break;
        }
      }
    }

    if (targetRow === -1) {
      // Генерируем новый стабильный ID
      let maxNum = 0;
      if (lastRow >= 2) {
        const idVals = sheet.getRange(2, colMap.id + 1, lastRow - 1, 1).getValues();
        const rx = new RegExp('^' + cfg.prefix + '-(\\d+)$');
        idVals.forEach(function (v) {
          const m = String(v[0] || '').match(rx);
          if (m) maxNum = Math.max(maxNum, parseInt(m[1], 10));
        });
      }
      recId = cfg.prefix + '-' + pad3_(maxNum + 1);
      targetRow = lastRow + 1;
    }

    const prepared = Object.assign({}, record, { id: recId });
    if (sheetKey === 'articles' && !prepared.originalCitation) {
      prepared.originalCitation = buildGostLine_(prepared);
    }

    // Записываем только известные поля, не затирая остальные ячейки
    Object.keys(cfg.columns).forEach(function (field) {
      const cIdx = colMap[field];
      if (cIdx === undefined) return;
      const cell = sheet.getRange(targetRow, cIdx + 1);
      const val = prepared[field] === undefined || prepared[field] === null ? '' : String(prepared[field]);

      // Если для поля передана ссылка Google Drive / URL — записываем RichText с гиперссылкой
      const linkFieldMap = {
        document: 'documentUrl',
        articleText: 'articleTextUrl',
        program: 'programUrl',
        text: 'textUrl',
        proof: 'proofUrl',
        extra: 'extraUrl'
      };
      const urlKey = linkFieldMap[field];
      const urlVal = urlKey ? String(prepared[urlKey] || '').trim() : '';

      if (urlVal && isHttpUrl_(urlVal) && val) {
        const rt = SpreadsheetApp.newRichTextValue().setText(val).setLinkUrl(urlVal).build();
        cell.setRichTextValue(rt);
      } else {
        cell.setValue(val);
      }
    });

    return { ok: true, id: recId, row: targetRow, syncedAt: new Date().toISOString() };
  } catch (err) {
    return { ok: false, error: err.message || String(err) };
  }
}

/**
 * Удаляет строку по стабильному ID.
 */
function deleteRecord(sheetKey, id) {
  try {
    const cfg = SHEET_CONFIG[sheetKey];
    if (!cfg) return { ok: false, error: 'Неизвестный раздел: ' + sheetKey };

    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(cfg.sheetName);
    if (!sheet) return { ok: false, error: 'Лист не найден: ' + cfg.sheetName };

    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow < 2) return { ok: false, error: 'Нет строк для удаления' };

    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const colMap = buildColMap_(headers, cfg.columns);
    if (colMap.id === undefined) return { ok: false, error: 'Колонка ID не найдена. Запустите initializeIds().' };

    const idVals = sheet.getRange(2, colMap.id + 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < idVals.length; i++) {
      if (String(idVals[i][0] || '').trim() === String(id).trim()) {
        sheet.deleteRow(i + 2);
        return { ok: true, deletedId: id };
      }
    }
    return { ok: false, error: 'Запись с ID «' + id + '» не найдена' };
  } catch (err) {
    return { ok: false, error: err.message || String(err) };
  }
}

/**
 * Загружает файл в папку Google Диска «Достижения/<Категория>/»
 * с аккуратным именем вида YYYY_КраткоеНазвание.ext.
 */
function uploadFileToDrive(base64Data, fileName, mimeType, sheetKey, year, title) {
  try {
    const cfg = SHEET_CONFIG[sheetKey];
    const subFolderName = cfg ? cfg.folderName : 'Разное';
    const root = getOrCreateFolder_(DriveApp.getRootFolder(), ROOT_DRIVE_FOLDER_NAME);
    const target = getOrCreateFolder_(root, subFolderName);

    const extMatch = String(fileName || '').match(/(\.[a-zA-Z0-9]{2,5})$/);
    const ext = extMatch ? extMatch[1].toLowerCase() : '';
    const safeYear = String(year || new Date().getFullYear()).match(/\d{4}/);
    const yPrefix = safeYear ? safeYear[0] : String(new Date().getFullYear());
    const cleanTitle = String(title || fileName || 'document')
      .replace(/\.[^.]+$/, '')
      .replace(/[^\p{L}\p{N}\s\-]/gu, '')
      .trim()
      .replace(/\s+/g, '_')
      .slice(0, 48);
    const finalName = yPrefix + '_' + (cleanTitle || 'file') + ext;

    const bytes = Utilities.base64Decode(base64Data);
    const blob = Utilities.newBlob(bytes, mimeType || 'application/octet-stream', finalName);
    const file = target.createFile(blob);

    return {
      ok: true,
      id: file.getId(),
      name: file.getName(),
      url: file.getUrl(),
      folder: ROOT_DRIVE_FOLDER_NAME + '/' + subFolderName
    };
  } catch (err) {
    return { ok: false, error: err.message || String(err) };
  }
}

/**
 * Анализирует файл (PDF/изображение) или текст через Gemini API.
 * Ключ берётся из Свойств скрипта: GEMINI_API_KEY.
 * Возвращает реальную причину ошибки в поле reason, если нужен локальный разбор.
 */
function analyzeWithGemini(base64Data, fileName, mimeType, rawText) {
  try {
    const props = PropertiesService.getScriptProperties();
    const apiKey = String(props.getProperty('GEMINI_API_KEY') || '').trim();
    if (!apiKey) {
      return {
        ok: false,
        fallback: true,
        reason: 'GEMINI_API_KEY не задан в Свойствах скрипта'
      };
    }

    if (base64Data && base64Data.length > 13500000) {
      return {
        ok: false,
        fallback: true,
        reason: 'Файл больше ~10 МБ (превышен лимит передачи в Apps Script)'
      };
    }

    const customModel = String(props.getProperty('GEMINI_MODEL') || '').trim();
    const candidates = [customModel, 'gemini-2.5-flash-lite', 'gemini-3.5-flash-lite', 'gemini-3.1-flash-lite', 'gemini-2.5-flash']
      .filter(function (m, i, arr) { return m && arr.indexOf(m) === i; });

    const prompt = [
      'Проанализируй прикреплённый документ или текст и определи, к какому из 5 разделов портфолио он относится:',
      '1) articles — научные статьи, тезисы, библиография ГОСТ',
      '2) talks — доклады, выступления, программы конференций',
      '3) achievements — дипломы, грамоты, благодарности, стипендии, конкурсы, олимпиады, премии',
      '4) education — удостоверения о повышении квалификации, курсы, сертификаты (с часами/номером), проекты',
      '5) work — стажировки, практика, договоры, вожатство, волонтёрство, общественные должности',
      '',
      'Верни СТРОГО валидный JSON без markdown-обёртки:',
      '{',
      '  "section": "articles|talks|achievements|education|work",',
      '  "confidence": 0-100,',
      '  "fields": {',
      '    "year": "YYYY",',
      '    "period": "период или год",',
      '    "level": "Международный|Всероссийский с международным участием|Всероссийский|Региональный|Городской|Внутришкольный",',
      '    "indexing": "РИНЦ|ВАК|Scopus|Web of Science|",',
      '    "authors": "Фамилия И.О.",',
      '    "title": "название",',
      '    "venue": "издание/журнал/сборник",',
      '    "conference": "название конференции",',
      '    "organizer": "организатор",',
      '    "category": "категория",',
      '    "format": "формат",',
      '    "result": "результат",',
      '    "volume": "часы или № сертификата",',
      '    "role": "должность или роль",',
      '    "tasks": "задачи",',
      '    "pages": "страницы"',
      '  }',
      '}',
      '',
      'Имя файла: ' + (fileName || 'не указано'),
      rawText ? ('Текст: ' + rawText) : ''
    ].join('\n');

    const parts = [{ text: prompt }];
    if (base64Data && mimeType && (mimeType === 'application/pdf' || mimeType.indexOf('image/') === 0)) {
      parts.push({ inline_data: { mime_type: mimeType, data: base64Data } });
    }

    let lastErr = '';
    for (let i = 0; i < candidates.length; i++) {
      const model = candidates[i];
      const endpoint = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent?key=' + encodeURIComponent(apiKey);
      const resp = UrlFetchApp.fetch(endpoint, {
        method: 'post',
        contentType: 'application/json',
        muteHttpExceptions: true,
        payload: JSON.stringify({
          contents: [{ parts: parts }],
          generationConfig: { temperature: 0.1, responseMimeType: 'application/json' }
        })
      });

      const status = resp.getResponseCode();
      const body = resp.getContentText() || '';

      if (status === 200) {
        const json = JSON.parse(body);
        const textOut = (((json.candidates || [])[0] || {}).content || {}).parts;
        const rawJson = textOut && textOut[0] ? String(textOut[0].text || '') : '';
        const cleaned = rawJson.replace(/^```json\s*/i, '').replace(/```\s*$/, '').trim();
        if (!cleaned) {
          lastErr = 'Пустой ответ от модели ' + model;
          continue;
        }
        const parsed = JSON.parse(cleaned);
        return { ok: true, model: model, result: parsed };
      }

      let apiMsg = '';
      try {
        const errJson = JSON.parse(body);
        apiMsg = (errJson.error && errJson.error.message) ? errJson.error.message : '';
      } catch (ignore) {}

      lastErr = 'HTTP ' + status + ' (' + model + ')' + (apiMsg ? ': ' + apiMsg.slice(0, 120) : '');

      // Пробуем следующую модель только при 404/429/503
      if (status !== 404 && status !== 429 && status !== 503) {
        return { ok: false, fallback: true, status: status, model: model, reason: lastErr };
      }
    }

    return { ok: false, fallback: true, reason: lastErr || 'Не удалось получить ответ Gemini API' };
  } catch (err) {
    const msg = err && err.message ? String(err.message) : String(err);
    const isPerm = /UrlFetchApp|permission|разрешени|external_request/i.test(msg);
    return {
      ok: false,
      fallback: true,
      reason: isPerm
        ? 'Нет прав UrlFetchApp — запустите testGemini() в редакторе Apps Script'
        : ('Ошибка: ' + msg.slice(0, 160))
    };
  }
}

/**
 * Собирает ZIP-архив из текстовой сводки и прикреплённых файлов Google Диска.
 * Если итоговый ZIP <= 15 МБ — возвращает base64 для мгновенного скачивания.
 * Если больше — сохраняет в «Достижения/_Экспорт/» и возвращает ссылку на Диск.
 */
function buildArchiveZip(packageTitle, items, summaryText) {
  try {
    const safeTitle = String(packageTitle || 'Пакет_достижений')
      .replace(/[^\p{L}\p{N}\s\-_]/gu, '')
      .trim()
      .replace(/\s+/g, '_')
      .slice(0, 50) || 'Пакет_достижений';

    const blobs = [];
    blobs.push(Utilities.newBlob(String(summaryText || ''), 'text/plain;charset=utf-8', '00_Сводка_' + safeTitle + '.txt'));

    const missingNotes = [];
    const usedNames = { };

    function uniqueName(rawName) {
      let n = String(rawName || 'file').replace(/[\\/:*?"<>|]/g, '_');
      if (!usedNames[n]) { usedNames[n] = 1; return n; }
      usedNames[n]++;
      const dot = n.lastIndexOf('.');
      return dot > 0 ? n.slice(0, dot) + '_' + usedNames[n] + n.slice(dot) : n + '_' + usedNames[n];
    }

    (items || []).forEach(function (item) {
      const secFolder = (SHEET_CONFIG[item.section] && SHEET_CONFIG[item.section].folderName) || 'Разное';
      const urls = item.urls || [];
      urls.forEach(function (uObj) {
        const url = String(uObj.url || '').trim();
        const label = String(uObj.label || 'Файл');
        if (!url) return;
        const fileId = extractDriveFileId_(url);
        if (!fileId) {
          missingNotes.push('[' + secFolder + '] ' + (item.title || item.id) + ' — ' + label + ' (внешняя ссылка): ' + url);
          return;
        }
        try {
          const f = DriveApp.getFileById(fileId);
          const blob = f.getBlob().copyBlob();
          blob.setName(secFolder + '/' + uniqueName(f.getName()));
          blobs.push(blob);
        } catch (fe) {
          missingNotes.push('[' + secFolder + '] ' + (item.title || item.id) + ' — ' + label + ' (нет доступа к файлу): ' + url);
        }
      });
    });

    if (missingNotes.length) {
      blobs.push(Utilities.newBlob(
        'Внешние или недоступные для упаковки ссылки:\n\n' + missingNotes.join('\n'),
        'text/plain;charset=utf-8',
        'README_ссылки.txt'
      ));
    }

    const zipName = safeTitle + '_' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd') + '.zip';
    const zipBlob = Utilities.zip(blobs, zipName);
    const sizeBytes = zipBlob.getBytes().length;

    if (sizeBytes <= 15 * 1024 * 1024) {
      return {
        ok: true,
        mode: 'base64',
        fileName: zipName,
        sizeBytes: sizeBytes,
        fileCount: blobs.length,
        missingCount: missingNotes.length,
        base64: Utilities.base64Encode(zipBlob.getBytes())
      };
    }

    const root = getOrCreateFolder_(DriveApp.getRootFolder(), ROOT_DRIVE_FOLDER_NAME);
    const expFolder = getOrCreateFolder_(root, '_Экспорт');
    const savedFile = expFolder.createFile(zipBlob);
    return {
      ok: true,
      mode: 'drive',
      fileName: zipName,
      sizeBytes: sizeBytes,
      fileCount: blobs.length,
      missingCount: missingNotes.length,
      url: savedFile.getUrl()
    };
  } catch (err) {
    return { ok: false, error: err && err.message ? err.message : String(err) };
  }
}

function extractDriveFileId_(url) {
  const s = String(url || '');
  let m = s.match(/\/d\/([a-zA-Z0-9_-]{15,})/);
  if (m) return m[1];
  m = s.match(/[?&]id=([a-zA-Z0-9_-]{15,})/);
  if (m) return m[1];
  return '';
}

/**
 * ИИ-подбор достижений под требования конкурса / стипендии через Gemini API.
 */
function matchContestRequirements(requirementsText, base64Data, fileName, mimeType, records) {
  try {
    const props = PropertiesService.getScriptProperties();
    const apiKey = String(props.getProperty('GEMINI_API_KEY') || '').trim();
    if (!apiKey) {
      return { ok: false, error: 'GEMINI_API_KEY не задан в Свойствах скрипта' };
    }

    const customModel = String(props.getProperty('GEMINI_MODEL') || '').trim();
    const candidates = [customModel, 'gemini-2.5-flash-lite', 'gemini-3.5-flash-lite', 'gemini-3.1-flash-lite', 'gemini-2.5-flash']
      .filter(function (m, i, arr) { return m && arr.indexOf(m) === i; });

    const compact = (records || []).map(function (r) {
      return {
        id: r.id,
        section: r.section,
        year: r.year || r.period || '',
        title: String(r.title || '').slice(0, 140),
        level: r.level || '',
        indexing: r.indexing || '',
        organizer: String(r.organizer || '').slice(0, 80),
        result: String(r.result || '').slice(0, 80)
      };
    });

    const prompt = [
      'Ты — эксперт по составлению портфолио для конкурсов, грантов и стипендий.',
      'Изучи требования конкурса (из текста или прикреплённого файла) и выбери из списка ТОЛЬКО реально подходящие записи.',
      'Верни СТРОГО валидный JSON без markdown:',
      '{',
      '  "selectedIds": ["id1", "id2"],',
      '  "reasons": { "id1": "кратко 1 фразой, почему подходит" },',
      '  "missing": ["чего не хватает в портфолио под требования"],',
      '  "summary": "короткий общий вывод (1–2 предложения)"',
      '}',
      '',
      requirementsText ? ('ТРЕБОВАНИЯ КОНКУРСА:\n' + requirementsText) : ('Файл требований: ' + (fileName || 'прикреплён')),
      '',
      'ЗАПИСИ ПОРТФОЛИО (JSON):',
      JSON.stringify(compact)
    ].join('\n');

    const parts = [{ text: prompt }];
    if (base64Data && mimeType && (mimeType === 'application/pdf' || mimeType.indexOf('image/') === 0)) {
      parts.push({ inline_data: { mime_type: mimeType, data: base64Data } });
    }

    let lastErr = '';
    for (let i = 0; i < candidates.length; i++) {
      const model = candidates[i];
      const endpoint = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent?key=' + encodeURIComponent(apiKey);
      const resp = UrlFetchApp.fetch(endpoint, {
        method: 'post',
        contentType: 'application/json',
        muteHttpExceptions: true,
        payload: JSON.stringify({
          contents: [{ parts: parts }],
          generationConfig: { temperature: 0.15, responseMimeType: 'application/json' }
        })
      });
      const status = resp.getResponseCode();
      const body = resp.getContentText() || '';
      if (status === 200) {
        const json = JSON.parse(body);
        const textOut = (((json.candidates || [])[0] || {}).content || {}).parts;
        const rawJson = textOut && textOut[0] ? String(textOut[0].text || '') : '';
        const cleaned = rawJson.replace(/^```json\s*/i, '').replace(/```\s*$/, '').trim();
        if (!cleaned) { lastErr = 'Пустой ответ от ' + model; continue; }
        return { ok: true, model: model, result: JSON.parse(cleaned) };
      }
      lastErr = 'HTTP ' + status + ' (' + model + ')';
      if (status !== 404 && status !== 429 && status !== 503) {
        return { ok: false, error: lastErr };
      }
    }
    return { ok: false, error: lastErr || 'Не удалось получить ответ Gemini' };
  } catch (err) {
    return { ok: false, error: err && err.message ? err.message : String(err) };
  }
}

/* ==================== Вспомогательные функции ==================== */

function getOrCreateFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  if (it.hasNext()) return it.next();
  return parent.createFolder(name);
}

function buildColMap_(headerRow, aliasDict) {
  const map = {};
  const normalizedHeaders = headerRow.map(function (h) {
    return String(h || '').trim().toLowerCase();
  });
  Object.keys(aliasDict).forEach(function (field) {
    const aliases = aliasDict[field];
    for (let i = 0; i < normalizedHeaders.length; i++) {
      if (aliases.indexOf(normalizedHeaders[i]) !== -1) {
        map[field] = i;
        break;
      }
    }
  });
  return map;
}

function extractLink_(richText, formula, cellText) {
  if (richText) {
    const direct = richText.getLinkUrl();
    if (direct) return direct;
    const runs = richText.getRuns();
    for (let i = 0; i < runs.length; i++) {
      const u = runs[i].getLinkUrl();
      if (u) return u;
    }
  }
  if (formula) {
    const m = String(formula).match(/HYPERLINK\(\s*"([^"]+)"/i);
    if (m) return m[1];
  }
  if (isHttpUrl_(cellText)) return cellText;
  return '';
}

function formatCellText_(val) {
  if (val === null || val === undefined) return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'dd.MM.yyyy');
  }
  const s = String(val).trim();
  if (s === '-' || s === '—' || s === '–') return '';
  if (/^(?:19|20)\d{2}\.0$/.test(s)) return s.slice(0, -2);
  return s;
}

function normalizeLevel_(raw) {
  const s = String(raw || '').trim();
  if (!s) return '';
  const lo = s.toLowerCase();
  if (lo.indexOf('всерос') !== -1 && lo.indexOf('междунар') !== -1) return 'Всероссийский с международным участием';
  if (lo.indexOf('всеррос') !== -1 || lo.indexOf('всерос') !== -1) return 'Всероссийский';
  if (lo.indexOf('междунар') !== -1) return 'Международный';
  if (lo.indexOf('регион') !== -1) return 'Региональный';
  if (lo.indexOf('город') !== -1) return 'Городской';
  if (lo.indexOf('школ') !== -1) return 'Внутришкольный';
  return s.charAt(0).toUpperCase() + s.slice(1);
}

function parseCitationBasic_(raw) {
  const text = String(raw || '').replace(/\s+/g, ' ').trim();
  const out = { authors: '', title: '', venue: '', city: '', issue: '', pages: '', citationYear: '' };
  if (!text) return out;
  const parts = text.split(/\s*\/\/\s*/);
  const before = parts[0] || '';
  const after = parts.slice(1).join(' // ') || '';
  const am = before.match(/^((?:[А-ЯЁA-Z][а-яёa-z\-]+\s+[А-ЯЁA-Z]\.\s*(?:[А-ЯЁA-Z]\.)?(?:,\s*)?)+)\s+(.+)$/);
  if (am) {
    out.authors = am[1].trim().replace(/,$/, '');
    out.title = am[2].trim().replace(/\.$/, '');
  } else {
    out.title = before.trim().replace(/\.$/, '');
  }
  if (after) {
    const pm = after.match(/(?:–|-|—|\()\s*(?:С\.|с\.|стр\.?)\s*([\d]+(?:\s*[–\-—]\s*[\d]+)?)\s*\)?/i);
    if (pm) out.pages = pm[1].replace(/\s+/g, '').replace('-', '–');
    const im = after.match(/(№\s*\d+|Часть\s*\d+|Ч\.\s*\d+|Том\s*\d+|Т\.\s*\d+)/i);
    if (im) out.issue = im[1].trim();
    const ym = after.match(/\b((?:19|20)\d{2})\b(?!.*\b(?:19|20)\d{2}\b)/);
    if (ym) out.citationYear = parseInt(ym[1], 10);
    out.venue = after
      .replace(/\s*[–—\-]\s*(?:[А-ЯЁA-Z][А-ЯЁа-яёA-Za-z.\-\s]{1,25}?)(?:\s*:\s*[^,]+)?,\s*(?:19|20)\d{2}.*$/, '')
      .replace(/\s*[–—\-]\s*(?:19|20)\d{2}\..*$/, '')
      .trim().replace(/\.$/, '');
  }
  return out;
}

function buildGostLine_(r) {
  const parts = [];
  if (r.authors || r.title) {
    let head = ((r.authors ? r.authors + ' ' : '') + (r.title || '')).trim();
    if (r.venue) head += ' // ' + r.venue;
    if (!head.endsWith('.')) head += '.';
    parts.push(head);
  }
  if (r.city || r.year) parts.push((r.city ? r.city + ', ' : '') + (r.year || '') + '.');
  if (r.pages) parts.push('С. ' + String(r.pages).replace(/^(С\.|с\.|стр\.?)\s*/i, '') + '.');
  return parts.join(' – ');
}

function extractMaxYear_(str) {
  const m = String(str || '').match(/\b(?:19|20)\d{2}\b/g);
  return m ? Math.max.apply(null, m.map(Number)) : 0;
}

function isHttpUrl_(v) {
  return /^https?:\/\//i.test(String(v || '').trim());
}

function pad3_(n) {
  return String(n).padStart(3, '0');
}

function colToLetter_(col) {
  let letter = '';
  let num = col;
  while (num > 0) {
    const temp = (num - 1) % 26;
    letter = String.fromCharCode(temp + 65) + letter;
    num = (num - temp - 1) / 26;
  }
  return letter;
}
