/**
 * Telegram-бот для сбора e-mail в Google Таблицу (лист «Задача 2»).
 * Платформа: Google Apps Script (Web App + Webhook).
 *
 * Перед запуском задайте свойство скрипта:
 *   Настройки проекта → Свойства скрипта → BOT_TOKEN
 *
 * Необязательные свойства скрипта:
 *   SPREADSHEET_ID — ID таблицы (если скрипт не привязан к таблице напрямую)
 *   WEBHOOK_SECRET — секретный параметр ?secret=... для дополнительной проверки webhook
 */

const SHEET_NAME = 'Задача 2';
const HEADER_ROW = [
  'Дата и время',
  'Email',
  'Telegram Username',
  'Telegram User ID',
  'Исходный текст',
];
const EMAIL_PATTERN = /[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/gi;
const COMMAND_PATTERN = /^\/(start|help)(?:@\w+)?(?:\s.*)?$/i;
const UPDATE_CACHE_TTL_SECONDS = 600;
const LOCK_TIMEOUT_MS = 10000;
const DEFAULT_TIMEZONE = 'Europe/Moscow';

/**
 * Healthcheck-обработчик для GET-запросов.
 * @param {GoogleAppsScript.Events.DoGet} e
 * @returns {GoogleAppsScript.HTML.HtmlOutput}
 */
function doGet(e) {
  return createOkResponse_();
}

/**
 * Основной обработчик Telegram Webhook (POST).
 * Всегда возвращает прямой HTTP 200 OK через HtmlService, чтобы избежать 302-редиректа ContentService.
 * @param {GoogleAppsScript.Events.DoPost} e
 * @returns {GoogleAppsScript.HTML.HtmlOutput}
 */
function doPost(e) {
  try {
    const props = PropertiesService.getScriptProperties();

    const expectedSecret = props.getProperty('WEBHOOK_SECRET');
    if (expectedSecret) {
      const providedSecret = e && e.parameter ? e.parameter.secret : '';
      if (providedSecret !== expectedSecret) {
        return createOkResponse_();
      }
    }

    if (!e || !e.postData || !e.postData.contents) {
      return createOkResponse_();
    }

    const update = JSON.parse(e.postData.contents);
    if (!update || !update.message || typeof update.message.text !== 'string') {
      return createOkResponse_();
    }

    const botToken = (props.getProperty('BOT_TOKEN') || '').trim();
    if (!botToken) {
      console.error('BOT_TOKEN is not set in Script Properties');
      return createOkResponse_();
    }

    const message = update.message;
    const chatId = message.chat && message.chat.id !== undefined ? message.chat.id : null;
    if (chatId === null) {
      return createOkResponse_();
    }

    const hasUpdateId = update.update_id !== undefined && update.update_id !== null;
    const cacheKey = hasUpdateId ? 'tg_upd_' + String(update.update_id) : null;
    const cache = CacheService.getScriptCache();

    // Быстрая проверка дубля до захвата блокировки.
    if (cacheKey && cache.get(cacheKey)) {
      return createOkResponse_();
    }

    const lock = LockService.getScriptLock();
    const hasLock = lock.tryLock(LOCK_TIMEOUT_MS);
    if (!hasLock) {
      console.error('Could not acquire script lock for update_id=' + String(update.update_id));
      return createOkResponse_();
    }

    let replyHtml = '';
    try {
      // Повторная проверка дубля под блокировкой (защита от параллельных повторов Telegram).
      if (cacheKey) {
        if (cache.get(cacheKey)) {
          return createOkResponse_();
        }
        cache.put(cacheKey, '1', UPDATE_CACHE_TTL_SECONDS);
      }

      const rawText = message.text;
      const trimmedText = rawText.trim();

      if (COMMAND_PATTERN.test(trimmedText)) {
        replyHtml =
          'Привет! Отправь мне любой e-mail, и я сохраню его в Google Таблицу (лист «Задача 2»).';
      } else {
        const emails = extractEmails_(rawText);
        if (emails.length === 0) {
          replyHtml =
            'Не нашёл e-mail в этом сообщении. Пожалуйста, отправь корректный адрес, например: <code>name@example.com</code>';
        } else {
          const ss = getSpreadsheet_();
          const sheet = getOrInitSheet_(ss);
          const timestamp = formatTimestamp_(ss);
          const sender = message.from || {};
          const username = sender.username ? '@' + sender.username : '—';
          const userId = sender.id !== undefined ? sender.id : chatId;
          const safeText = escapeFormula_(rawText);

          for (let i = 0; i < emails.length; i++) {
            sheet.appendRow([timestamp, emails[i], username, userId, safeText]);
          }

          replyHtml = buildSavedReplyHtml_(emails);
        }
      }
    } finally {
      lock.releaseLock();
    }

    if (replyHtml) {
      sendTelegramMessage_(botToken, chatId, replyHtml);
    }
  } catch (err) {
    console.error('doPost error:', err && err.stack ? err.stack : err);
  }

  return createOkResponse_();
}

/**
 * Ручная инициализация листа «Задача 2» и шапки из редактора Apps Script.
 * Помогает заранее создать шапку и пройти OAuth-авторизацию Google до публикации Web App.
 */
function setupSheet() {
  const ss = getSpreadsheet_();
  const sheet = getOrInitSheet_(ss);
  if (typeof sheet.autoResizeColumns === 'function') {
    sheet.autoResizeColumns(1, HEADER_ROW.length);
  }
  return sheet.getName();
}

/**
 * Возвращает прямой HTTP 200 OK для Telegram Webhook (без 302-редиректа ContentService).
 * @returns {GoogleAppsScript.HTML.HtmlOutput}
 */
function createOkResponse_() {
  return HtmlService.createHtmlOutput('OK');
}

/**
 * Возвращает активную Google Таблицу или таблицу по Script Property SPREADSHEET_ID.
 * @returns {GoogleAppsScript.Spreadsheet.Spreadsheet}
 */
function getSpreadsheet_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) {
    return active;
  }

  const spreadsheetId = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (spreadsheetId) {
    return SpreadsheetApp.openById(spreadsheetId);
  }

  throw new Error('Spreadsheet not found. Bind script to a spreadsheet or set SPREADSHEET_ID.');
}

/**
 * Находит лист «Задача 2» (или создаёт его) и добавляет закреплённую шапку, если лист пуст.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @returns {GoogleAppsScript.Spreadsheet.Sheet}
 */
function getOrInitSheet_(ss) {
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADER_ROW);
    sheet.getRange(1, 1, 1, HEADER_ROW.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }

  return sheet;
}

/**
 * Извлекает уникальные e-mail адреса из текста в нижнем регистре с сохранением порядка.
 * @param {string} text
 * @returns {string[]}
 */
function extractEmails_(text) {
  const regex = new RegExp(EMAIL_PATTERN.source, EMAIL_PATTERN.flags);
  const matches = String(text).match(regex);
  if (!matches) {
    return [];
  }

  const seen = Object.create(null);
  const result = [];
  for (let i = 0; i < matches.length; i++) {
    const email = matches[i].toLowerCase();
    if (!seen[email]) {
      seen[email] = true;
      result.push(email);
    }
  }
  return result;
}

/**
 * Форматирует текущие дату и время в часовом поясе таблицы (или Europe/Moscow).
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @returns {string}
 */
function formatTimestamp_(ss) {
  const tz = (ss && typeof ss.getSpreadsheetTimeZone === 'function' && ss.getSpreadsheetTimeZone()) || DEFAULT_TIMEZONE;
  return Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
}

/**
 * Защищает ячейку Google Sheets от интерпретации пользовательского текста как формулы.
 * @param {string} value
 * @returns {string}
 */
function escapeFormula_(value) {
  const str = String(value);
  return /^[=+\-]/.test(str) ? "'" + str : str;
}

/**
 * Экранирует спецсимволы для Telegram HTML parse_mode.
 * @param {string} value
 * @returns {string}
 */
function escapeHtml_(value) {
  return String(value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

/**
 * Формирует HTML-ответ подтверждения для одного или нескольких сохранённых e-mail.
 * @param {string[]} emails
 * @returns {string}
 */
function buildSavedReplyHtml_(emails) {
  if (emails.length === 1) {
    return (
      '✅ Готово! Сохранил <code>' +
      escapeHtml_(emails[0]) +
      '</code> в таблицу (лист «Задача 2»).'
    );
  }

  const lines = emails.map(function (email) {
    return '• <code>' + escapeHtml_(email) + '</code>';
  });
  return (
    '✅ Готово! Сохранил ' +
    emails.length +
    ' e-mail в таблицу (лист «Задача 2»):\n' +
    lines.join('\n')
  );
}

/**
 * Отправляет сообщение пользователю через Telegram Bot API.
 * Не логирует URL с токеном при ошибках.
 * @param {string} token
 * @param {number|string} chatId
 * @param {string} htmlText
 */
function sendTelegramMessage_(token, chatId, htmlText) {
  const response = UrlFetchApp.fetch(
    'https://api.telegram.org/bot' + token + '/sendMessage',
    {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({
        chat_id: chatId,
        text: htmlText,
        parse_mode: 'HTML',
        disable_web_page_preview: true,
      }),
      muteHttpExceptions: true,
    }
  );

  const statusCode = response.getResponseCode();
  const body = response.getContentText();
  if (statusCode < 200 || statusCode >= 300) {
    console.error('Telegram sendMessage failed with status ' + statusCode + ': ' + body);
    return;
  }

  try {
    const parsed = JSON.parse(body);
    if (!parsed.ok) {
      console.error('Telegram sendMessage returned ok=false: ' + body);
    }
  } catch (err) {
    console.error('Failed to parse Telegram sendMessage response: ' + body);
  }
}
