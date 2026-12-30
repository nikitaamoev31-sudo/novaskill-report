/**
 * Telegram-бот: сохраняет присланные email на лист «Задача 2» Google Таблицы.
 *
 * Свойства скрипта (Настройки проекта → Свойства скрипта):
 *   TOKEN       токен от @BotFather
 *   WEBAPP_URL  адрес веб-приложения, заканчивается на /exec
 *   SHEET_ID    id таблицы; не нужен, если скрипт создан из самой таблицы
 */
const SHEET_NAME = 'Задача 2';
const EMAIL_RE = /[\p{L}\p{N}][\p{L}\p{N}._%+\-]*@(?:[\p{L}\p{N}](?:[\p{L}\p{N}\-]*[\p{L}\p{N}])?\.)+[\p{L}]{2,}/gu;

/** Запустить один раз вручную после развёртывания. */
function setup() {
  const props = PropertiesService.getScriptProperties();
  const url = props.getProperty('WEBAPP_URL');
  if (!props.getProperty('TOKEN') || !/\/exec$/.test(url || '')) {
    throw new Error('Заполните свойства TOKEN и WEBAPP_URL (адрес должен заканчиваться на /exec)');
  }
  const secret = Utilities.getUuid();
  const sheetId = props.getProperty('SHEET_ID') || SpreadsheetApp.getActiveSpreadsheet().getId();
  props.setProperties({ SECRET: secret, SHEET_ID: sheetId });
  getSheet_();
  const res = telegram_('setWebhook', {
    url: url + '?key=' + secret,
    allowed_updates: ['message'],
    drop_pending_updates: true,
  });
  console.log(res.description);
}

/** Сюда Telegram присылает сообщения. */
function doPost(e) {
  const props = PropertiesService.getScriptProperties();
  const ok = HtmlService.createHtmlOutput('ok'); // ContentService вернул бы 302, и Telegram слал бы повторы
  if (!e || !e.parameter || e.parameter.key !== props.getProperty('SECRET')) return ok;

  const update = JSON.parse(e.postData.contents);
  const msg = update.message;
  if (!msg || isRepeat_(update.update_id)) return ok;

  const emails = extractEmails_(msg.text || msg.caption || '');
  let answer = 'Пришлите email, например name@example.com, и я запишу его в таблицу.';
  if (emails.length) {
    try {
      saveEmails_(emails);
      answer = 'Записал: ' + emails.join(', ');
    } catch (err) {
      console.error(err);
      answer = 'Не получилось записать. Попробуйте ещё раз через минуту.';
    }
  }
  telegram_('sendMessage', { chat_id: msg.chat.id, text: answer });
  return ok;
}

function extractEmails_(text) {
  return [...new Set((text.match(EMAIL_RE) || []).map((s) => s.toLowerCase()))];
}

function saveEmails_(emails) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000); // два сообщения одновременно не затрут друг друга
  try {
    const sheet = getSheet_();
    const now = new Date();
    sheet.getRange(sheet.getLastRow() + 1, 1, emails.length, 2).setValues(emails.map((m) => [now, m]));
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

function getSheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  const book = SpreadsheetApp.openById(id);
  let sheet = book.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = book.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Дата', 'Email']);
    sheet.setFrozenRows(1);
    sheet.getRange('A2:A').setNumberFormat('dd.mm.yyyy hh:mm');
    sheet.setColumnWidth(1, 150).setColumnWidth(2, 280);
  }
  return sheet;
}

function isRepeat_(updateId) {
  const cache = CacheService.getScriptCache();
  const key = 'u' + updateId;
  if (cache.get(key)) return true;
  cache.put(key, '1', 21600);
  return false;
}

function telegram_(method, payload) {
  const token = PropertiesService.getScriptProperties().getProperty('TOKEN');
  const res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/' + method, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  });
  const body = JSON.parse(res.getContentText());
  if (!body.ok) console.error(method, body.description);
  return body;
}
