// Run with: node line-expense-bot/test.js   (Google and LINE are replaced by small fakes)
const assert = require('assert'), fs = require('fs'), path = require('path'), vm = require('vm');
const store = {}, cache = {}, replies = [];
let rows = [], ocr = '', removed = 0;
const props = {
  getProperty: k => k in store ? store[k] : null,
  setProperty: (k, v) => { store[k] = v; }, deleteProperty: k => { delete store[k]; },
};
const cell = v => typeof v === 'string' && v[0] === "'" ? v.slice(1) : v;
const range = (r, c, h = 1, w = 1) => ({
  setValues(v) { v.forEach((row, i) => row.forEach((x, j) => { (rows[r - 1 + i] = rows[r - 1 + i] || [])[c - 1 + j] = cell(x); })); return this; },
  setValue(v) { return this.setValues([[v]]); },
  getValues: () => rows.slice(r - 1, r - 1 + h).map(x => x.slice(c - 1, c - 1 + w)),
  getDisplayValues() { return this.getValues().map(x => x.map(String)); },
  getValue() { return this.getValues()[0][0]; },
  setNumberFormat() { return this; }, setFontWeight() { return this; }, offset() { return this; },
});
const sheet = {
  setName() { return sheet; }, setFrozenRows() {}, getLastRow: () => rows.length,
  getRange: (r, ...a) => typeof r === 'string' ? range(1, 1) : range(r, ...a), deleteRow: r => rows.splice(r - 1, 1),
};
const ss = { getSheets: () => [sheet], getSheetByName: () => sheet, getId: () => 'S', getUrl: () => 'url' };
const ctx = {
  console: { log() {}, error: e => { ctx.lastError = e; } },
  PropertiesService: { getScriptProperties: () => props },
  CacheService: { getScriptCache: () => ({ get: k => cache[k], put: (k, v) => { cache[k] = v; } }) },
  LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
  SpreadsheetApp: { create: () => ss, openById: () => ss, flush() {} },
  HtmlService: { createHtmlOutput: x => x },
  Utilities: {
    getUuid: () => require('crypto').randomUUID(),
    formatDate: (d, tz, f) => f === 'HH:mm' ? '12:30' : '2026-12-25',
  },
  UrlFetchApp: { fetch: (url, o) => {
    if (o.payload) replies.push(JSON.parse(o.payload).messages[0].text);
    return { getResponseCode: () => 200, getBlob: () => 'blob', getContentText: () => '' };
  } },
  Drive: { Files: { create: () => ({ id: 'd' }), remove: () => { removed++; } } },
  DocumentApp: { openById: () => ({ getBody: () => ({ getText: () => ocr }) }) },
};
vm.createContext(ctx);
vm.runInContext(fs.readFileSync(path.join(__dirname, 'Code.gs'), 'utf8'), ctx);
const plain = x => JSON.parse(JSON.stringify(x));
const entries = t => plain(ctx.parseEntries(t)).entries.map(e => [e.description, e.amount, e.type, e.category]);

// Typed entries
assert.deepStrictEqual(entries('lunch 80, taxi 120'), [['lunch', 80, 'expense', 'Food'], ['taxi', 120, 'expense', 'Transport']]);
assert.deepStrictEqual(entries('lunch 80,taxi 120').length, 2);
assert.deepStrictEqual(entries('rent 12,500, coffee 65.50'), [['rent', 12500, 'expense', 'Bills'], ['coffee', 65.5, 'expense', 'Food']]);
assert.deepStrictEqual(entries('+5000 salary'), [['salary', 5000, 'income', 'Income']]);
assert.deepStrictEqual(entries('7-eleven 45'), [['7-eleven', 45, 'expense', 'Groceries']]);
assert.deepStrictEqual(entries('80 baht lunch'), [['lunch', 80, 'expense', 'Food']]);
assert.deepStrictEqual(entries('ข้าว80บาท'), [['ข้าว', 80, 'expense', 'Food']]);
assert.deepStrictEqual(entries('ထမင်း ၈၀'), [['ထမင်း', 80, 'expense', 'Food']]);
assert.deepStrictEqual(entries('business cards 300')[0][3], 'Other');
assert.deepStrictEqual(plain(ctx.parseEntries('hello, tea 20')).skipped, ['hello']);
assert.deepStrictEqual(entries('7-eleven'), []);

// Bank text (made-up samples)
const bank = t => plain(ctx.parseBankText(t));
let b = bank('โอนเงินสำเร็จ\n25 ธ.ค. 2569 - 09:15\nจาก x-1234\nจำนวนเงิน\n1,250.00\nค่าธรรมเนียม\n0.00');
assert.deepStrictEqual([b.amounts, b.direction, b.date, b.time], [[1250], 'out', '2026-12-25', '09:15']);
b = bank('จ่ายเงิน 80.00 บาท\n24/12/69 18:05\nยอดเงินที่ใช้ได้ 9,120.55 บาท');
assert.deepStrictEqual([b.amounts, b.direction, b.date, b.time], [[80], 'out', '2026-12-24', '18:05']);
b = bank('เงินเข้า 500.00 บาท 24/12/2026');
assert.deepStrictEqual([b.amounts, b.direction, b.date], [[500], 'in', '2026-12-24']);
b = bank('จำนวนเงิน\nค่าธรรมเนียม\n80.00\n0.00');
assert.deepStrictEqual(b.amounts, [80]);
assert.deepStrictEqual(bank('จ่ายเงิน 80.00 บาท\nจ่ายเงิน 120.00 บาท').amounts, [80, 120]);
assert.strictEqual(bank('จ่ายเงิน 80.00 บาท\nจ่ายเงิน 80.00 บาท').repeated, true);
assert.deepStrictEqual(bank('Ref 202612251234567 account 123-4-56789-0').amounts, []);
assert.strictEqual(ctx.periodStart('week', '2026-12-27'), '2026-12-21');
assert.strictEqual(ctx.addDays('2026-12-01', -1), '2026-11-30');
assert.strictEqual(ctx.money(1234567.5), '฿1,234,567.50');

// Whole flow
ctx.setup();
let n = 0;
const send = (message, user = 'me', key = store.WEBHOOK_KEY, eventId = 'e' + ++n) => {
  const before = replies.length;
  ctx.doPost({ parameter: { key }, postData: { contents: JSON.stringify({ events: [{
    type: 'message', webhookEventId: eventId, replyToken: 'r', source: { type: 'user', userId: user },
    message: Object.assign({ id: String(1000 + n) }, message),
  }] }) } });
  return replies.length > before ? replies[replies.length - 1] : null;
};
const say = (text, ...a) => send({ type: 'text', text }, ...a);
assert.strictEqual(say('lunch 80'), null, 'ignored before pairing');
assert.strictEqual(say(store.PAIR_CODE, 'me', 'wrong'), null, 'wrong key ignored');
assert.match(say(store.PAIR_CODE), /Paired/);
assert.strictEqual(say('lunch 80', 'stranger'), null);
assert.strictEqual(say(store.PAIR_CODE, 'stranger'), null, 'cannot take over');
assert.match(say('lunch 80, taxi 120'), /Spent today: ฿200/);
assert.match(say('yesterday dinner 300'), /Spent today: ฿200/);
assert.match(say('week'), /This week: ฿500 spent/);
assert.match(say('tea 20', 'me', store.WEBHOOK_KEY, 'dup'), /฿220/);
assert.strictEqual(say('tea 20', 'me', store.WEBHOOK_KEY, 'dup'), null, 'redelivery ignored');
assert.match(say('undo'), /Removed 1 entry/);
assert.match(say('undo'), /Nothing to undo/);
ocr = 'จ่ายเงิน 65.00 บาท\n25/12/2569 10:00\nยอดเงินที่ใช้ได้ 900.00 บาท';
assert.match(send({ type: 'image' }), /฿65 Bank transaction/);
assert.strictEqual(removed, 1, 'temporary copy deleted');
assert.match(say('note coffee'), /coffee \(Food\)/);
assert.match(say('today'), /Today: ฿265 spent\n- Food: ฿145\n- Transport: ฿120/);
ocr = 'จ่ายเงิน 65.00 บาท จ่ายเงิน 70.00 บาท';
const count = rows.length;
assert.match(send({ type: 'image' }), /more than one amount/);
assert.strictEqual(rows.length, count);
assert.match(send({ type: 'sticker' }), /can't read/);
assert.strictEqual(ctx.safeCell('=IMPORTXML("x")')[0], "'");
assert.strictEqual(ctx.lastError, undefined);
console.log('All tests passed');
