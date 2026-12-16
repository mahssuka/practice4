const HABITS_SHEET = 'Habits';
const CHECKS_SHEET = 'Checks';
const CATEGORIES = ['Здоровье', 'Учёба', 'Работа', 'Творчество'];
const RECENT_UPDATES_KEY = 'TELEGRAM_RECENT_UPDATES';

function setupProject() {
  const ss = requireEditor_();
  PropertiesService
    .getScriptProperties()
    .setProperty('SPREADSHEET_ID', ss.getId());
  let habits = ss.getSheetByName(HABITS_SHEET);
  if (!habits) {
    habits = ss.insertSheet(HABITS_SHEET);
  }
  if (habits.getLastRow() === 0) {
    habits.appendRow([
      'id',
      'name',
      'active',
      'created_at',
      'category'
    ]);
  }
  // Старая таблица получает только новый заголовок.
  if (!habits.getRange('E1').getValue()) {
    habits.getRange('E1').setValue('category');
  }

  let checks = ss.getSheetByName(CHECKS_SHEET);
  if (!checks) {
    checks = ss.insertSheet(CHECKS_SHEET);
  }
  if (checks.getLastRow() === 0) {
    checks.appendRow([
      'habit_id',
      'date',
      'done'
    ]);
  }
  return 'Готово';
}

function getDB_() {
  const id = PropertiesService
    .getScriptProperties()
    .getProperty('SPREADSHEET_ID');
  if (!id) throw new Error('Сначала запустите setupProject в редакторе Apps Script.');
  return SpreadsheetApp.openById(id);
}

function today_(db = getDB_()) {
  return Utilities.formatDate(
    new Date(),
    db.getSpreadsheetTimeZone(),
    'yyyy-MM-dd'
  );
}

function requireEditor_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Запустите функцию из редактора Apps Script, привязанного к таблице.');
  return ss;
}

function withTrackerLock_(action) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    return action();
  } finally {
    lock.releaseLock();
  }
}

function inputError_(message) {
  const error = new Error(message);
  error.name = 'TrackerInputError';
  return error;
}

function addHabit(name, category) {
  return withTrackerLock_(() => {
    appendHabit_(name, category);
    SpreadsheetApp.flush();
    return getHabits();
  });
}

function appendHabit_(name, category) {
  name = String(name || '').trim();
  category = String(category || '').trim();
  if (!name) throw inputError_('Введите название привычки.');
  if (category && !CATEGORIES.includes(category)) {
    throw inputError_('Доступные категории: ' + CATEGORIES.join(', ') + '.');
  }

  const sheet = getDB_().getSheetByName(HABITS_SHEET);
  const id = 'H' + Utilities.getUuid();
  // Кавычка сохраняет название, начинающееся с «=», как обычный текст.
  const cellName = /^[=']/.test(name) ? "'" + name : name;
  sheet.appendRow([id, cellName, true, new Date(), category]);
  return name;
}

function getHabits() {
  const db = getDB_();
  const timezone = db.getSpreadsheetTimeZone();
  const habitsSheet =
    db.getSheetByName(HABITS_SHEET);
  const checksSheet =
    db.getSheetByName(CHECKS_SHEET);
  const habitRows =
    habitsSheet.getDataRange().getValues();
  const checkRows =
    checksSheet.getDataRange().getValues();
  const date = today_(db);
  const completed = new Set();
  for (let i = 1; i < checkRows.length; i++) {
    if (
      normalizeDate_(checkRows[i][1], timezone) === date &&
      checkRows[i][2] === true
    ) {
      completed.add(String(checkRows[i][0]));
    }
  }
  const result = [];
  for (let i = 1; i < habitRows.length; i++) {
    if (!habitRows[i][0] || habitRows[i][2] !== true) continue;
    result.push({
      id: String(habitRows[i][0]),
      name: String(habitRows[i][1]),
      category: String(habitRows[i][4] || ''),
      done: completed.has(String(habitRows[i][0]))
    });
  }
  return result;
}

function normalizeDate_(value, timezone) {
  if (value instanceof Date) {
    return Utilities.formatDate(
      value,
      timezone,
      'yyyy-MM-dd'
    );
  }
  return String(value).trim();
}

function clearTodayChecks_(sheet, rows, id, date, timezone) {
  for (let i = rows.length - 1; i >= 1; i--) {
    if (
      String(rows[i][0]) === String(id) &&
      normalizeDate_(rows[i][1], timezone) === date &&
      rows[i][2] === true
    ) {
      sheet.deleteRow(i + 1);
    }
  }
}

function toggleHabit(id) {
  return withTrackerLock_(() => {
    if (!getHabits().some(habit => habit.id === String(id))) {
      throw inputError_('Активная привычка не найдена.');
    }
    toggleHabit_(id);
    SpreadsheetApp.flush();
    return getHabits();
  });
}

function toggleHabit_(id) {
  const db = getDB_();
  const timezone = db.getSpreadsheetTimeZone();
  const sheet =
    db.getSheetByName(CHECKS_SHEET);
  const rows =
    sheet.getDataRange().getValues();
  const date = today_(db);
  for (let i = 1; i < rows.length; i++) {
    if (
      String(rows[i][0]) === String(id) &&
      normalizeDate_(rows[i][1], timezone) === date &&
      rows[i][2] === true
    ) {
      clearTodayChecks_(sheet, rows, id, date, timezone);
      return;
    }
  }
  sheet.appendRow([
    id,
    date,
    true
  ]);
}

function doGet() {
  return HtmlService
    .createHtmlOutputFromFile('Index')
    .setTitle('Фокус — трекер привычек')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function telegramToken_() {
  const token = PropertiesService.getScriptProperties().getProperty('TELEGRAM_TOKEN');
  if (!token) throw new Error('Задайте TELEGRAM_TOKEN в свойствах скрипта.');
  return token.trim();
}

function telegramRequest_(method, payload) {
  const url = 'https://api.telegram.org/bot' + telegramToken_() + '/' + method;
  let response;
  try {
    response = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(payload || {}),
      muteHttpExceptions: true
    });
  } catch (error) {
    // Исключение UrlFetchApp может содержать URL с токеном.
    throw new Error('Не удалось связаться с Telegram Bot API (' + method + ').');
  }

  const status = response.getResponseCode();
  let body;
  try {
    body = JSON.parse(response.getContentText());
  } catch (error) {
    throw new Error('Telegram вернул некорректный ответ (' + method + ', HTTP ' + status + ').');
  }
  if (status !== 200 || !body || body.ok !== true) {
    throw new Error('Ошибка Telegram Bot API (' + method + ', HTTP ' + status + ').');
  }
  return body.result;
}

function sendTelegram_(chatId, text) {
  // Длинный список или экспорт отправляется несколькими сообщениями.
  while (text.length > 4096) {
    let end = text.lastIndexOf('\n', 4095) + 1;
    if (end < 2048) {
      end = /[\uD800-\uDBFF]/.test(text[4095]) ? 4095 : 4096;
    }
    telegramRequest_('sendMessage', { chat_id: chatId, text: text.slice(0, end) });
    text = text.slice(end);
  }
  if (text.trim()) telegramRequest_('sendMessage', { chat_id: chatId, text: text });
}

function hasSeenTelegramUpdate_(updateId, recentUpdates) {
  return recentUpdates.includes(updateId);
}

function doPost(e) {
  const ok = HtmlService.createHtmlOutput('ok');
  let update;
  try {
    update = JSON.parse(e && e.postData && e.postData.contents);
  } catch (error) {
    return ok;
  }

  const message = update && update.message;
  if (!message || !message.chat || !Number.isSafeInteger(message.chat.id) ||
      typeof message.text !== 'string' || !Number.isSafeInteger(update.update_id)) {
    return ok;
  }

  const chatId = message.chat.id;
  let reply;
  try {
    reply = withTrackerLock_(() => {
      const properties = PropertiesService.getScriptProperties();
      const recentUpdates = JSON.parse(properties.getProperty(RECENT_UPDATES_KEY) || '[]');
      if (hasSeenTelegramUpdate_(update.update_id, recentUpdates)) return null;

      let text;
      try {
        text = handleTelegramCommand_(message.text);
        SpreadsheetApp.flush();
      } catch (error) {
        if (error.name !== 'TrackerInputError') throw error;
        text = error.message;
      }

      // Сохраняем ID после записи в Sheets и до отправки ответа бота.
      recentUpdates.push(update.update_id);
      properties.setProperty(RECENT_UPDATES_KEY, JSON.stringify(recentUpdates.slice(-256)));
      return text;
    });
  } catch (error) {
    console.error('Ошибка обработки команды Telegram. update_id=' + update.update_id);
    reply = 'Не удалось обработать команду. Проверьте /list перед повтором.';
  }

  if (reply) {
    try {
      sendTelegram_(chatId, reply);
    } catch (error) {
      console.error(error.message);
    }
  }
  return ok;
}

function handleTelegramCommand_(text) {
  const match = text.trim().match(/^(\/\w+)(?:@\w+)?(?:\s+([\s\S]*))?$/);
  const command = match ? match[1].toLowerCase() : '';
  const argument = match && match[2] ? match[2].trim() : '';

  switch (command) {
    case '/start':
      return 'Фокус · трекер привычек\n\n' +
        '/list — список\n' +
        '/add текст — добавить\n' +
        '/add Категория | текст — добавить с категорией\n' +
        'Категории: ' + CATEGORIES.join(', ') + '\n' +
        '/done номер — отметить или снять отметку\n' +
        '/ai — экспорт для AI\n' +
        '/stats — статистика за 7 дней\n' +
        '/find слово — найти привычку по названию';
    case '/list':
      return sendHabitList_();
    case '/add': {
      if (!argument) throw inputError_('Напишите /add текст или /add Категория | текст.');
      const separator = argument.indexOf('|');
      const category = separator < 0 ? '' : argument.slice(0, separator).trim();
      const name = separator < 0 ? argument : argument.slice(separator + 1);
      return '✅ Добавлено:\n' + appendHabit_(name, category);
    }
    case '/done':
      return sendHabitList_(toggleHabitByNumber_(argument));
    case '/ai':
      return exportForAI();
    case '/stats':
      return '📊 Последние 7 дней\n\n' +
        (getWeeklyStats().map(item => item.line).join('\n') || 'Список пока пуст.');
    case '/find':
      if (!argument) throw inputError_('Напишите /find и часть названия, например /find вода.');
      return sendHabitList_(getHabits(), argument);
    default:
      return 'Не понимаю команду.\nИспользуйте /start';
  }
}

function sendHabitList_(habits = getHabits(), search = '') {
  const query = search.toLowerCase();
  const lines = [];
  habits.forEach((habit, index) => {
    if (!habit.name.toLowerCase().includes(query)) return;
    // Номер берётся из полного списка и подходит для команды /done.
    const category = habit.category ? ' [' + habit.category + ']' : '';
    lines.push((habit.done ? '✅' : '⬜') + ' ' + (index + 1) + '. ' + habit.name + category);
  });
  if (!lines.length) return query ? 'Ничего не найдено.' : 'Список пока пуст.';
  const title = query ? 'Найденные привычки' : 'Фокус · сегодня';
  return title + '\n\n' + lines.join('\n') + '\n\n/done номер';
}

function habitByNumber_(argument, command) {
  const number = Number(argument);
  if (!/^[1-9]\d*$/.test(argument) || !Number.isSafeInteger(number)) {
    throw inputError_('Укажите целый положительный номер: ' + command + ' 1.');
  }

  const habit = getHabits()[number - 1];
  if (!habit) throw inputError_('Нет такой привычки. Проверьте номер через /list.');
  return habit;
}

function toggleHabitByNumber_(number) {
  const habit = habitByNumber_(number, '/done');
  toggleHabit_(habit.id);
  SpreadsheetApp.flush();
  return getHabits();
}

function checkTelegramWebhook() {
  requireEditor_();
  const info = telegramRequest_('getWebhookInfo');
  console.log(JSON.stringify({
    url: info.url,
    pending_update_count: info.pending_update_count,
    last_error_date: info.last_error_date || null,
    last_error_message: info.last_error_message || null
  }, null, 2));
}

function setTelegramWebhook() {
  requireEditor_();
  const properties = PropertiesService.getScriptProperties();
  const webAppUrl = String(properties.getProperty('WEB_APP_URL') || '').trim();
  if (!/^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(webAppUrl)) {
    throw new Error('Задайте в WEB_APP_URL опубликованный адрес Web App, заканчивающийся на /exec.');
  }
  telegramRequest_('setWebhook', {
    url: webAppUrl,
    max_connections: 1,
    allowed_updates: ['message']
  });
  console.log('Webhook установлен.');
}

function getWeeklyStats() {
  const db = getDB_();
  const habits = db.getSheetByName(HABITS_SHEET).getDataRange().getValues();
  const checks = db.getSheetByName(CHECKS_SHEET).getDataRange().getValues();
  const timezone = db.getSpreadsheetTimeZone();

  // UTC здесь нужен только для арифметики над календарными датами таблицы.
  const today = new Date(today_(db) + 'T00:00:00Z');
  const week = new Set();
  for (let i = 0; i < 7; i++) {
    week.add(today.toISOString().slice(0, 10));
    today.setUTCDate(today.getUTCDate() - 1);
  }

  const counts = new Map();
  for (const [id, name, active] of habits.slice(1)) {
    if (id && active === true) counts.set(String(id), { name: String(name), dates: new Set() });
  }
  for (const [id, value, done] of checks.slice(1)) {
    const item = counts.get(String(id));
    if (!item || done !== true) continue;
    const date = normalizeDate_(value, timezone);
    if (week.has(date)) item.dates.add(date);
  }

  return Array.from(counts.values(), item => {
    const count = item.dates.size;
    const filled = Math.round(count * 10 / 7);
    const bar = '█'.repeat(filled) + '░'.repeat(10 - filled);
    return { name: item.name, count, line: item.name + ' ' + count + '/7 ' + bar };
  });
}

function exportForAI() {
  let text = 'Проанализируй мои привычки за последние 7 дней.\n\n';
  getWeeklyStats().forEach(item => {
    text += item.name + ': ' + item.count + '/7\n';
  });
  return text + '\nОтветь кратко:\n' +
    '1. Что получается лучше всего?\n' +
    '2. Где есть проблемы?\n' +
    '3. Какой один небольшой шаг стоит попробовать на следующей неделе?';
}
