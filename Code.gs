const SHEET_ID = '1wSNj31N1eERhHROXrDH2XLdWnk0wmPCTAgtQ5hhsKvk';
const EVENT_FIELDS = {
  ID: 'id',
  'Название': 'title',
  'Дата': 'date',
  'Время начала': 'time',
  'Время окончания': 'timeEnd',
  'Категория': 'category',
  'Место': 'place',
  'Автор': 'author',
  'Описание': 'desc',
  'Дата окончания': 'dateEnd'
};
const CATEGORY_FIELDS = { 'Ключ': 'key', 'Название': 'name', 'Цвет': 'color' };

// Запустите один раз из редактора Apps Script.
function setupCalendar() {
  const book = SpreadsheetApp.openById(SHEET_ID);
  [
    ['События', Object.keys(EVENT_FIELDS)],
    ['Категории', Object.keys(CATEGORY_FIELDS)]
  ].forEach(([name, headers]) => {
    const sheet = book.getSheetByName(name) || book.insertSheet(name);
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(headers);
      sheet.setFrozenRows(1);
    }
    readTable_(book, name, headers);
  });
}

function doGet(e) {
  const params = e.parameter;
  const callback = params.callback || '';
  if (callback && !/^[A-Za-z_$][\w$]*$/.test(callback)) {
    return response_({ error: 'Некорректное имя callback' }, '');
  }
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const book = SpreadsheetApp.openById(SHEET_ID);
    const events = readTable_(book, 'События', Object.keys(EVENT_FIELDS));
    const categories = readTable_(book, 'Категории', Object.keys(CATEGORY_FIELDS));
    switch (params.action) {
      case 'get':
        return response_({ success: true, events: events.rows, categories: categories.rows }, callback);
      case 'update':
        if (!params.id || !params.title || !params.title.trim()) throw new Error('Укажите ID и название');
        if (params.dateEnd && (!params.date || params.dateEnd < params.date)) throw new Error('Некорректная дата окончания');
        writeRow_(events, 'ID', EVENT_FIELDS, { ...params, author: params.author || 'Я' });
        break;
      case 'delete': {
        if (!params.id) throw new Error('Укажите ID');
        const index = events.rows.findIndex(row => row.ID === params.id);
        if (index >= 0) events.sheet.deleteRow(index + 2);
        break;
      }
      case 'updateCategoryColor':
        if (!params.key || !params.name || !params.name.trim()) throw new Error('Укажите ключ и название категории');
        if (!/^#[a-f\d]{6}$/i.test(params.color || '')) throw new Error('Укажите цвет в формате #RRGGBB');
        const color = params.color.toLowerCase();
        writeRow_(categories, 'Ключ', CATEGORY_FIELDS, { ...params, color });
        SpreadsheetApp.flush();
        return response_({ success: true, color }, callback);
      case 'addCategory':
        if (!params.key || !params.name || !params.name.trim()) throw new Error('Укажите ключ и название категории');
        writeRow_(categories, 'Ключ', CATEGORY_FIELDS, { ...params, color: params.color || '#999999' });
        break;
      default:
        throw new Error('Неизвестная команда');
    }
    SpreadsheetApp.flush();
    return response_({ success: true }, callback);
  } catch (error) {
    console.error(error);
    return response_({ error: 'Не удалось выполнить операцию. Проверьте настройки таблицы и журнал выполнения.' }, callback);
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function readTable_(book, name, requiredHeaders) {
  const sheet = book.getSheetByName(name);
  if (!sheet || !sheet.getLastRow()) throw new Error('Запустите setupCalendar. Лист: ' + name);
  const [headers, ...data] = sheet.getDataRange().getValues();
  const timeZone = book.getSpreadsheetTimeZone();
  if (name === 'События' && !headers.includes('Описание') && headers.includes('Заметки')) {
    headers[headers.indexOf('Заметки')] = 'Описание';
  }
  if (name === 'События' && !headers.includes('Дата окончания')) {
    const col = headers.length + 1;
    if (col > sheet.getMaxColumns()) sheet.insertColumnAfter(sheet.getMaxColumns());
    sheet.getRange(1, col).setValue('Дата окончания');
    headers.push('Дата окончания');
  }
  if (requiredHeaders.some(header => !headers.includes(header))) {
    throw new Error('Проверьте заголовки листа «' + name + '»');
  }
  const rows = data.map(cells => Object.fromEntries(requiredHeaders.map(header => {
    const value = cells[headers.indexOf(header)];
    const format = (header === 'Дата' || header === 'Дата окончания') ? 'yyyy-MM-dd' : 'HH:mm';
    return [header, value instanceof Date ? Utilities.formatDate(value, timeZone, format) : String(value ?? '')];
  })));
  return { sheet, headers, rows };
}

function writeRow_(table, key, fields, params) {
  const { sheet, headers, rows } = table;
  const matchesKey = row => row[key] === params[fields[key]];
  let index = rows.findIndex(matchesKey);
  if (key === 'Ключ') {
    // Older deployments could append several rows for one category.
    for (let i = rows.length - 1; i > index; i--) {
      if (matchesKey(rows[i])) {
        index = i;
        break;
      }
    }
  }
  const row = index < 0 ? sheet.getLastRow() + 1 : index + 2;
  if (row > sheet.getMaxRows()) sheet.insertRowAfter(sheet.getMaxRows());
  Object.entries(fields).forEach(([header, field]) => {
    if (field === 'dateEnd' && params[field] === undefined && index >= 0) return;
    const value = params[field] || '';
    const cell = sheet.getRange(row, headers.indexOf(header) + 1);
    cell.setNumberFormat('@');
    cell.setValue(value.startsWith('=') ? "'" + value : value);
  });
}

function response_(data, callback) {
  const json = JSON.stringify(data);
  return ContentService.createTextOutput(callback ? callback + '(' + json + ');' : json)
    .setMimeType(callback ? ContentService.MimeType.JAVASCRIPT : ContentService.MimeType.JSON);
}
