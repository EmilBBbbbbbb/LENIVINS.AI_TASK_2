import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import vm from 'node:vm';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const CODE_GS_PATH = path.resolve(__dirname, '..', 'Code.gs');
const CODE_GS_SOURCE = fs.readFileSync(CODE_GS_PATH, 'utf8');

const EXPECTED_HEADER = [
  'Дата и время',
  'Email',
  'Telegram Username',
  'Telegram User ID',
  'Исходный текст',
];

function createGasHarness({
  initialSheets = { 'Задача 2': [] },
  scriptProperties = { BOT_TOKEN: 'TEST_TOKEN' },
  timezone = 'Europe/Moscow',
  standalone = false,
} = {}) {
  const sheets = new Map();
  const cache = new Map();
  const cacheTtls = new Map();
  const sentRequests = [];
  const errors = [];

  function makeSheet(name, initialRows = []) {
    const rows = initialRows.map((row) => [...row]);
    let frozenRows = 0;
    const boldRanges = [];
    let autoResized = false;

    return {
      getName: () => name,
      getLastRow: () => rows.length,
      appendRow: (row) => {
        rows.push([...row]);
      },
      getRange: (row, col, numRows, numCols) => ({
        setFontWeight: (weight) => {
          boldRanges.push({ row, col, numRows, numCols, weight });
        },
      }),
      setFrozenRows: (n) => {
        frozenRows = n;
      },
      autoResizeColumns: () => {
        autoResized = true;
      },
      _inspect: () => ({
        name,
        rows,
        frozenRows,
        boldRanges,
        autoResized,
      }),
    };
  }

  for (const [name, rows] of Object.entries(initialSheets)) {
    sheets.set(name, makeSheet(name, rows));
  }

  const spreadsheet = {
    getSpreadsheetTimeZone: () => timezone,
    getSheetByName: (name) => sheets.get(name) ?? null,
    insertSheet: (name) => {
      const sheet = makeSheet(name, []);
      sheets.set(name, sheet);
      return sheet;
    },
  };

  const context = {
    console: {
      error: (...args) => errors.push(args.join(' ')),
      log: () => {},
    },
    SpreadsheetApp: {
      getActiveSpreadsheet: () => (standalone ? null : spreadsheet),
      openById: (id) => {
        if (id === scriptProperties.SPREADSHEET_ID) {
          return spreadsheet;
        }
        throw new Error(`Unexpected spreadsheet id: ${id}`);
      },
    },
    UrlFetchApp: {
      fetch: (url, options) => {
        sentRequests.push({
          url,
          options,
          payload: JSON.parse(options.payload),
        });
        return {
          getResponseCode: () => 200,
          getContentText: () => JSON.stringify({ ok: true }),
        };
      },
    },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: (key) => scriptProperties[key] ?? null,
      }),
    },
    CacheService: {
      getScriptCache: () => ({
        get: (key) => cache.get(key) ?? null,
        put: (key, value, ttl) => {
          cache.set(key, value);
          cacheTtls.set(key, ttl);
        },
      }),
    },
    LockService: {
      getScriptLock: () => ({
        tryLock: () => true,
        releaseLock: () => {},
      }),
    },
    ContentService: {
      MimeType: { TEXT: 'TEXT' },
      createTextOutput: (text) => {
        let mimeType = null;
        return {
          setMimeType(mt) {
            mimeType = mt;
            return this;
          },
          getContent: () => text,
          getMimeType: () => mimeType,
        };
      },
    },
    Utilities: {
      formatDate: (date, tz, format) => {
        assert.equal(format, 'yyyy-MM-dd HH:mm:ss');
        assert.ok(tz);
        const pad = (n) => String(n).padStart(2, '0');
        return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())} ${pad(date.getHours())}:${pad(date.getMinutes())}:${pad(date.getSeconds())}`;
      },
    },
  };

  vm.createContext(context);
  vm.runInContext(CODE_GS_SOURCE, context, { filename: 'Code.gs' });

  function postUpdate(update, parameter = {}) {
    return context.doPost({
      parameter,
      postData: { contents: JSON.stringify(update) },
    });
  }

  function makeMessageUpdate({
    updateId = 1,
    text = '',
    chatId = 12345,
    from = { id: 12345, username: 'alice' },
  } = {}) {
    return {
      update_id: updateId,
      message: {
        message_id: updateId,
        chat: { id: chatId },
        from,
        text,
      },
    };
  }

  return {
    context,
    sheets,
    cache,
    cacheTtls,
    sentRequests,
    errors,
    postUpdate,
    makeMessageUpdate,
    getSheetState: (name = 'Задача 2') => sheets.get(name)?._inspect() ?? null,
  };
}

test('doGet returns OK text response', () => {
  const harness = createGasHarness();
  const res = harness.context.doGet({});
  assert.equal(res.getContent(), 'OK');
  assert.equal(res.getMimeType(), 'TEXT');
});

test('/start, /start@iloyou0bot, and /help send greeting without writing to sheet', () => {
  const harness = createGasHarness();
  const commands = ['/start', '/start@iloyou0bot', '/help', '/start ref123'];

  commands.forEach((cmd, idx) => {
    const res = harness.postUpdate(harness.makeMessageUpdate({ updateId: idx + 1, text: cmd }));
    assert.equal(res.getContent(), 'OK');
  });

  assert.equal(harness.sentRequests.length, commands.length);
  for (const req of harness.sentRequests) {
    assert.equal(req.payload.parse_mode, 'HTML');
    assert.match(req.payload.text, /Привет! Отправь мне любой e-mail/i);
    assert.match(req.payload.text, /Задача 2/);
  }
  assert.equal(harness.getSheetState().rows.length, 0);
  assert.equal(harness.errors.length, 0);
});

test('plain text without email sends polite hint and does not modify sheet', () => {
  const harness = createGasHarness();
  const res = harness.postUpdate(harness.makeMessageUpdate({ updateId: 10, text: 'привет' }));

  assert.equal(res.getContent(), 'OK');
  assert.equal(harness.getSheetState().rows.length, 0);
  assert.equal(harness.sentRequests.length, 1);
  assert.match(harness.sentRequests[0].payload.text, /Не нашёл e-mail/);
  assert.match(harness.sentRequests[0].payload.text, /<code>name@example\.com<\/code>/);
});

test('single valid email initializes header on existing empty sheet and appends row', () => {
  const harness = createGasHarness({ initialSheets: { 'Задача 2': [] } });
  const res = harness.postUpdate(
    harness.makeMessageUpdate({
      updateId: 20,
      text: 'test@example.com',
      chatId: 555,
      from: { id: 555, username: 'alice' },
    })
  );

  assert.equal(res.getContent(), 'OK');
  const state = harness.getSheetState();
  assert.equal(state.rows.length, 2);
  assert.deepEqual(state.rows[0], EXPECTED_HEADER);
  assert.equal(state.frozenRows, 1);
  assert.equal(state.boldRanges[0].weight, 'bold');

  const dataRow = state.rows[1];
  assert.match(dataRow[0], /^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$/);
  assert.equal(dataRow[1], 'test@example.com');
  assert.equal(dataRow[2], '@alice');
  assert.equal(dataRow[3], 555);
  assert.equal(dataRow[4], 'test@example.com');

  assert.equal(harness.sentRequests.length, 1);
  assert.match(
    harness.sentRequests[0].payload.text,
    /Готово! Сохранил <code>test@example\.com<\/code> в таблицу/
  );
});

test('missing Задача 2 sheet is auto-created with header and data row', () => {
  const harness = createGasHarness({ initialSheets: { 'Задача 1': [['foo']] } });
  const res = harness.postUpdate(
    harness.makeMessageUpdate({ updateId: 21, text: 'hello@domain.org' })
  );

  assert.equal(res.getContent(), 'OK');
  const state = harness.getSheetState('Задача 2');
  assert.ok(state);
  assert.deepEqual(state.rows[0], EXPECTED_HEADER);
  assert.equal(state.rows[1][1], 'hello@domain.org');
  assert.equal(state.frozenRows, 1);
});

test('email inside sentence with uppercase and underscore is extracted cleanly in HTML mode', () => {
  const harness = createGasHarness();
  const text = 'Пиши на User_Name+1@Mail.ru!';
  harness.postUpdate(harness.makeMessageUpdate({ updateId: 30, text }));

  const state = harness.getSheetState();
  assert.equal(state.rows[1][1], 'user_name+1@mail.ru');
  assert.equal(state.rows[1][4], text);
  assert.equal(harness.sentRequests[0].payload.parse_mode, 'HTML');
  assert.match(
    harness.sentRequests[0].payload.text,
    /<code>user_name\+1@mail\.ru<\/code>/
  );
});

test('multiple emails with case-insensitive duplicates write only unique rows', () => {
  const harness = createGasHarness();
  const text = 'a@b.co, A@B.CO и c@d.org';
  harness.postUpdate(harness.makeMessageUpdate({ updateId: 40, text }));

  const state = harness.getSheetState();
  assert.equal(state.rows.length, 3);
  assert.equal(state.rows[1][1], 'a@b.co');
  assert.equal(state.rows[2][1], 'c@d.org');

  const reply = harness.sentRequests[0].payload.text;
  assert.match(reply, /Сохранил 2 e-mail/);
  assert.match(reply, /<code>a@b\.co<\/code>/);
  assert.match(reply, /<code>c@d\.org<\/code>/);
});

test('duplicate update_id is ignored via CacheService with 600s TTL', () => {
  const harness = createGasHarness();
  const update = harness.makeMessageUpdate({ updateId: 777, text: 'once@example.com' });

  const first = harness.postUpdate(update);
  const second = harness.postUpdate(update);

  assert.equal(first.getContent(), 'OK');
  assert.equal(second.getContent(), 'OK');
  assert.equal(harness.cacheTtls.get('tg_upd_777'), 600);
  assert.equal(harness.getSheetState().rows.length, 2);
  assert.equal(harness.sentRequests.length, 1);
});

test('empty, malformed, and service updates return OK without errors or writes', () => {
  const harness = createGasHarness();

  assert.equal(harness.context.doPost(null).getContent(), 'OK');
  assert.equal(harness.context.doPost({}).getContent(), 'OK');
  assert.equal(harness.context.doPost({ postData: { contents: '{bad json' } }).getContent(), 'OK');
  assert.equal(harness.postUpdate({ update_id: 100 }).getContent(), 'OK');
  assert.equal(
    harness.postUpdate({ update_id: 101, message: { chat: { id: 1 }, sticker: {} } }).getContent(),
    'OK'
  );

  assert.equal(harness.getSheetState().rows.length, 0);
  assert.equal(harness.sentRequests.length, 0);
});

test('sender without username stores em-dash in column C', () => {
  const harness = createGasHarness();
  harness.postUpdate(
    harness.makeMessageUpdate({
      updateId: 50,
      text: 'nouser@example.com',
      chatId: 999,
      from: { id: 999 },
    })
  );

  const row = harness.getSheetState().rows[1];
  assert.equal(row[2], '—');
  assert.equal(row[3], 999);
});

test('formula-leading text is escaped in column E while email is still extracted', () => {
  const harness = createGasHarness();
  harness.postUpdate(
    harness.makeMessageUpdate({ updateId: 60, text: '=test@example.com' })
  );

  const row = harness.getSheetState().rows[1];
  assert.equal(row[1], 'test@example.com');
  assert.equal(row[4], "'=test@example.com");
});

test('setupSheet creates header, bold formatting, and freezes row 1 on empty sheet', () => {
  const harness = createGasHarness({ initialSheets: { 'Задача 2': [] } });
  const name = harness.context.setupSheet();

  assert.equal(name, 'Задача 2');
  const state = harness.getSheetState();
  assert.deepEqual(state.rows[0], EXPECTED_HEADER);
  assert.equal(state.frozenRows, 1);
  assert.equal(state.boldRanges[0].weight, 'bold');
  assert.equal(state.autoResized, true);
});
