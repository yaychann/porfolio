/**
 * Private LINE expense bot: LINE Messaging API -> Google Apps Script -> Google Sheet.
 * Setup steps are in README.md. Never put tokens in this file: they belong in
 * Project Settings > Script properties.
 */
const TIME_ZONE = 'Asia/Bangkok';
const CURRENCY = '฿';
const SHEET_NAME = 'Expenses';
const HEADERS = ['Date', 'Time', 'Type', 'Amount', 'Description', 'Category', 'Source', 'Status', 'Batch'];

const CATEGORIES = [
  ['Food', ['food', 'lunch', 'dinner', 'breakfast', 'coffee', 'tea', 'snack', 'rice', 'noodle', 'noodles', 'restaurant', 'cafe', 'grabfood', 'foodpanda', 'ข้าว', 'อาหาร', 'กาแฟ', 'ก๋วยเตี๋ยว', 'ชา', 'ထမင်း', 'ကော်ဖီ', 'လက်ဖက်ရည်', 'မုန့်']],
  ['Transport', ['taxi', 'grab', 'bolt', 'bus', 'bts', 'mrt', 'train', 'fuel', 'petrol', 'gas', 'parking', 'flight', 'แท็กซี่', 'รถ', 'น้ำมัน', 'ကားခ', 'တက္ကစီ', 'ဆီဖိုး']],
  ['Groceries', ['grocery', 'groceries', 'market', 'supermarket', '7-eleven', '7-11', 'seven', 'lotus', "lotus's", 'makro', 'tops', 'ตลาด', 'เซเว่น', 'စျေး', 'ဈေး']],
  ['Bills', ['rent', 'electric', 'electricity', 'water', 'internet', 'wifi', 'phone', 'topup', 'bill', 'insurance', 'subscription', 'ค่าเช่า', 'ค่าไฟ', 'ค่าน้ำ', 'ค่าเน็ต', 'အိမ်လခ', 'မီတာခ', 'ဖုန်းဘေ']],
  ['Health', ['doctor', 'hospital', 'clinic', 'medicine', 'pharmacy', 'dentist', 'gym', 'หมอ', 'ยา', 'โรงพยาบาล', 'ဆေး']],
  ['Shopping', ['shopping', 'shopee', 'lazada', 'clothes', 'shoes', 'shirt', 'เสื้อ', 'รองเท้า', 'အဝတ်']],
  ['Fun', ['movie', 'cinema', 'netflix', 'spotify', 'game', 'beer', 'bar', 'party', 'หนัง', 'เบียร์', 'ရုပ်ရှင်']],
];

const HELP = [
  'Type spending: lunch 80, taxi 120',
  'Money in: +5000 salary',
  'For yesterday: yesterday dinner 200',
  'Or send a screenshot of one bank alert or slip.',
  '',
  'today / week / month: totals',
  'note coffee: rename the last entry',
  'undo: remove the last message\'s entries',
].join('\n');

/* ---------- One-time setup: run this from the Apps Script editor ---------- */

function setup() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('WEBHOOK_KEY')) props.setProperty('WEBHOOK_KEY', Utilities.getUuid().replace(/-/g, ''));
  if (!props.getProperty('PAIR_CODE')) props.setProperty('PAIR_CODE', Utilities.getUuid().slice(0, 8));
  if (!props.getProperty('SHEET_ID')) {
    const ss = SpreadsheetApp.create('Daily expenses');
    const sheet = ss.getSheets()[0].setName(SHEET_NAME);
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.getRange('A:B').setNumberFormat('@');
    sheet.getRange('D:D').setNumberFormat('#,##0.00');
    props.setProperty('SHEET_ID', ss.getId());
  }
  console.log('Sheet: ' + SpreadsheetApp.openById(props.getProperty('SHEET_ID')).getUrl());
  console.log('Add this to the end of your web app URL: ?key=' + props.getProperty('WEBHOOK_KEY'));
  console.log('Pairing code to send to your bot: ' + props.getProperty('PAIR_CODE'));
  console.log(props.getProperty('LINE_TOKEN') ? 'LINE_TOKEN is set.' : 'LINE_TOKEN is MISSING: add it in Project Settings > Script properties.');
}

/* ---------- Webhook ---------- */

function doPost(e) {
  const props = PropertiesService.getScriptProperties();
  const key = props.getProperty('WEBHOOK_KEY');
  // Apps Script can't read LINE's signature header, so a secret in the URL stands in for it.
  if (key && e && e.parameter && e.parameter.key === key) {
    let events = [];
    try { events = JSON.parse(e.postData.contents).events || []; } catch (err) { console.error('Bad request body'); }
    events.forEach(event => {
      try {
        handleEvent(event, props);
      } catch (err) {
        console.error(err && err.stack || err);
        try { reply(event, 'Something went wrong. Type "today" to see whether it was saved.', props); } catch (e2) { console.error(e2); }
      }
    });
  }
  return HtmlService.createHtmlOutput('ok');
}

function handleEvent(event, props) {
  if (event.type !== 'message' || !event.source || event.source.type !== 'user') return;

  const owner = props.getProperty('OWNER_ID');
  const text = event.message.type === 'text' ? event.message.text.trim() : '';
  if (!owner) {
    if (text && text === props.getProperty('PAIR_CODE')) {
      props.setProperty('OWNER_ID', event.source.userId);
      reply(event, 'Paired. Only you can use this bot now.\n\n' + HELP, props);
    }
    return;
  }
  if (event.source.userId !== owner) return;

  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  let answer;
  try {
    const cache = CacheService.getScriptCache();
    if (event.webhookEventId) {
      if (cache.get(event.webhookEventId)) return;
      cache.put(event.webhookEventId, '1', 21600);
    }
    if (event.message.type === 'text') answer = handleText(text, event, props);
    else if (event.message.type === 'image') answer = handleBankText(readImage(event.message.id, props), 'screenshot', event, props);
    else answer = 'I can\'t read that kind of message. Send a screenshot of it, or type it, like: lunch 80';
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  reply(event, answer, props);
}

function handleText(text, event, props) {
  const command = text.toLowerCase();
  if (command === 'help' || command === '?') return HELP;
  if (command === 'today' || command === 'week' || command === 'month') return summary(command, props);
  if (command === 'undo') return undo(props);
  const note = text.match(/^note\s+([\s\S]+)$/i);
  if (note) return renameLast(note[1].trim(), props);
  if (isBankText(text)) return handleBankText(text, 'bank text', event, props);

  const parsed = parseEntries(text);
  if (!parsed.entries.length) return 'I didn\'t find an amount, so nothing was saved.\n\n' + HELP;
  const now = nowParts();
  const saved = parsed.entries.map(entry => Object.assign({
    date: entry.yesterday ? addDays(now.date, -1) : now.date,
    time: entry.yesterday ? '' : now.time,
    source: 'typed', status: 'ok',
  }, entry));
  addRows(saved, event.message.id, props);
  let answer = 'Saved:\n' + saved.map(describe).join('\n');
  if (parsed.skipped.length) answer += '\n\nNot saved (no amount found):\n' + parsed.skipped.join('\n');
  return answer + '\n\n' + spentToday(props);
}

function handleBankText(text, source, event, props) {
  const found = parseBankText(text);
  if (!found.amounts.length) return 'I couldn\'t find an amount, so nothing was saved. Type it instead, like: lunch 80';
  if (found.amounts.length > 1) {
    return 'I found more than one amount (' + found.amounts.map(money).join(', ') + '), so nothing was saved. '
      + 'Send one alert or slip per screenshot, or type them, like: lunch 80, taxi 120';
  }
  const now = nowParts();
  const useDate = found.date && found.date <= now.date;
  const entry = {
    date: useDate ? found.date : now.date,
    time: useDate ? found.time : now.time,
    type: found.direction === 'in' ? 'income' : 'expense',
    amount: found.amounts[0],
    description: 'Bank transaction',
    category: found.direction === 'in' ? 'Income' : 'Other',
    source: source,
    status: 'check',
  };
  addRows([entry], event.message.id, props);
  let answer = 'Saved:\n' + describe(entry) + '\nDate: ' + entry.date;
  if (!useDate) answer += ' (I couldn\'t read the date, so I used today)';
  if (!found.direction) answer += '\nI couldn\'t tell if this was money in or out, so I counted it as spending.';
  if (found.repeated) answer += '\nThis amount appeared more than once. If that was two payments, type the other one.';
  return answer + '\n\nWhat was it for? Reply: note coffee\nWrong? Reply: undo';
}

/* ---------- Parsing (no Google services used here) ---------- */

function normalizeDigits(text) {
  return text
    .replace(/[๐-๙]/g, c => String(c.charCodeAt(0) - 0x0E50))
    .replace(/[၀-၉]/g, c => String(c.charCodeAt(0) - 0x1040))
    .replace(/\u00a0/g, ' ');
}

function toAmount(text) {
  return Math.round(Number(text.replace(/,/g, '')) * 100) / 100;
}

function parseEntries(raw) {
  const NUM = '(\\+?)\\s*[฿$]?\\s*(\\d{1,3}(?:,\\d{3})+(?:\\.\\d{1,2})?|\\d+(?:\\.\\d{1,2})?)';
  const UNIT = '\\s*(?:baht|thb|บาท|ဘတ်|฿|-)?';
  const amountLast = new RegExp('^(.+?)\\s+' + NUM + UNIT + '$', 'i');
  const amountFirst = new RegExp('^' + NUM + UNIT + '\\s+(.+)$', 'i');
  const joined = new RegExp('^([^\\d+]+?)' + NUM + UNIT + '$', 'i');
  const entries = [];
  const skipped = [];
  // A comma separates entries unless it is a thousands separator, as in 1,200.
  normalizeDigits(raw).split(/[\n;၊]+|,(?!\d{3}(?!\d))/).map(s => s.trim()).filter(Boolean).forEach(part => {
    let rest = part;
    const yesterday = /^(yesterday|เมื่อวาน|မနေ့က)\s*/i;
    const isYesterday = yesterday.test(rest);
    if (isYesterday) rest = rest.replace(yesterday, '');
    let match, plus, amount, description;
    if ((match = rest.match(amountLast)) || (match = rest.match(joined))) [, description, plus, amount] = match;
    else if ((match = rest.match(amountFirst))) [, plus, amount, description] = match;
    if (!match || !(toAmount(amount) > 0)) { skipped.push(part); return; }
    description = description.trim();
    const entry = {
      type: plus ? 'income' : 'expense',
      amount: toAmount(amount),
      description: description,
      category: plus ? 'Income' : categorize(description),
    };
    if (isYesterday) entry.yesterday = true;
    entries.push(entry);
  });
  return { entries: entries, skipped: skipped };
}

function categorize(description) {
  const text = description.toLowerCase();
  const words = text.split(/[\s,./()]+/);
  const hit = CATEGORIES.find(([, keys]) => keys.some(k => /^[\x00-\x7f]+$/.test(k) ? words.includes(k) : text.includes(k)));
  return hit ? hit[0] : 'Other';
}

function isBankText(text) {
  return /จำนวนเงิน|ยอดเงิน|เงินเข้า|เงินออก|เลขที่บัญชี|available balance|account\s*(no|number)|\b[x*]{1,}-?\d{4}\b/i.test(text);
}

function parseBankText(raw) {
  const text = normalizeDigits(raw);
  const IGNORE = /คงเหลือ|ใช้ได้|balance|ค่าธรรมเนียม|\bfee\b/i;
  const AMOUNT = /จำนวนเงิน|จำนวน|amount/i;
  const number = /(\d{1,3}(?:,\d{3})+|\d+)(\.\d{2})?(?![\d.,:/-]*\d)(\s*(?:บาท|baht|thb|฿))?/gi;
  const all = [];
  let match, previousEnd = 0;
  while ((match = number.exec(text))) {
    const before = text.slice(Math.max(previousEnd, match.index - 60), match.index);
    const isMoney = match[2] || match[3] || /(฿|thb)\s*$/i.test(before);
    if (!isMoney) continue;
    previousEnd = match.index + match[0].length;
    if (IGNORE.test(before) && !AMOUNT.test(before)) continue;
    const value = toAmount(match[1] + (match[2] || ''));
    if (value > 0) all.push(value);
  }
  const amounts = all.filter((value, i) => all.indexOf(value) === i);

  const isIn = /เงินเข้า|รับโอน|รับเงิน|ฝากเงิน|received|deposit/i.test(text);
  const isOut = /เงินออก|โอนเงิน|โอนไป|จ่าย|ชำระ|ถอน|paid|payment|withdraw|transfer(?:red)? to|successful transfer/i.test(text);
  const when = parseDate(text);
  return {
    amounts: amounts,
    repeated: all.length > amounts.length,
    direction: isIn === isOut ? '' : (isIn ? 'in' : 'out'),
    date: when.date,
    time: when.time,
  };
}

function parseDate(text) {
  const MONTHS = [
    ['ม.ค', 'มกราคม', 'jan'], ['ก.พ', 'กุมภาพันธ์', 'feb'], ['มี.ค', 'มีนาคม', 'mar'], ['เม.ย', 'เมษายน', 'apr'],
    ['พ.ค', 'พฤษภาคม', 'may'], ['มิ.ย', 'มิถุนายน', 'jun'], ['ก.ค', 'กรกฎาคม', 'jul'], ['ส.ค', 'สิงหาคม', 'aug'],
    ['ก.ย', 'กันยายน', 'sep'], ['ต.ค', 'ตุลาคม', 'oct'], ['พ.ย', 'พฤศจิกายน', 'nov'], ['ธ.ค', 'ธันวาคม', 'dec'],
  ];
  const none = { date: '', time: '' };
  let day, month, year;
  let match = text.match(/\b(\d{1,2})[/-](\d{1,2})[/-](\d{4}|\d{2})\b/);
  if (match) {
    [day, month, year] = [Number(match[1]), Number(match[2]), Number(match[3])];
  } else {
    match = text.match(/(\d{1,2})\s*([ก-๙.]{3,12}|[A-Za-z]{3,9}\.?)\s*(\d{4}|\d{2})(?!\d)/);
    if (!match) return none;
    const name = match[2].toLowerCase();
    month = MONTHS.findIndex(names => names.some(n => name.startsWith(n))) + 1;
    [day, year] = [Number(match[1]), Number(match[3])];
  }
  // Thai slips often use the Buddhist year: 2569 or 69 means 2026.
  if (year < 100) year += year >= 60 ? 2500 : 2000;
  if (year > 2400) year -= 543;
  const check = new Date(Date.UTC(year, month - 1, day));
  if (month < 1 || check.getUTCMonth() !== month - 1 || check.getUTCDate() !== day) return none;
  const clock = text.match(/\b([01]?\d|2[0-3])[:.]([0-5]\d)(?=\s*(?:น|:|$|\s))/m);
  const time = text.match(/\b([01]?\d|2[0-3]):([0-5]\d)\b/) || (clock && /น/.test(text.slice(clock.index, clock.index + 8)) ? clock : null);
  return { date: check.toISOString().slice(0, 10), time: time ? time[1].padStart(2, '0') + ':' + time[2] : '' };
}

function addDays(date, days) {
  const d = new Date(date + 'T00:00:00Z');
  d.setUTCDate(d.getUTCDate() + days);
  return d.toISOString().slice(0, 10);
}

function periodStart(period, today) {
  if (period === 'today') return today;
  if (period === 'month') return today.slice(0, 8) + '01';
  const weekday = new Date(today + 'T00:00:00Z').getUTCDay();
  return addDays(today, -((weekday + 6) % 7)); // weeks start on Monday
}

function money(amount) {
  return CURRENCY + amount.toFixed(2).replace(/\.00$/, '').replace(/\B(?=(\d{3})+(?!\d))/g, ',');
}

function describe(entry) {
  return (entry.type === 'income' ? '+' : '') + money(entry.amount) + ' ' + entry.description + ' (' + entry.category + ')';
}

/* ---------- Sheet ---------- */

function getSheet(props) {
  return SpreadsheetApp.openById(props.getProperty('SHEET_ID')).getSheetByName(SHEET_NAME);
}

// Text that starts with one of these would otherwise run as a formula in the sheet.
function safeCell(text) {
  return /^[=+\-@']/.test(text) ? "'" + text : text;
}

function addRows(entries, batch, props) {
  const sheet = getSheet(props);
  const rows = entries.map(e => [e.date, e.time, e.type, e.amount, safeCell(e.description), e.category, e.source, e.status, 'm' + batch]);
  const range = sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, HEADERS.length);
  range.offset(0, 0, rows.length, 2).setNumberFormat('@');
  range.setValues(rows);
  props.setProperty('LAST_BATCH', 'm' + batch);
}

function lastBatchRows(sheet, props) {
  const batch = props.getProperty('LAST_BATCH');
  if (!batch || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, HEADERS.length, sheet.getLastRow() - 1, 1).getDisplayValues()
    .map((row, i) => row[0] === batch ? i + 2 : 0).filter(Boolean);
}

function undo(props) {
  const sheet = getSheet(props);
  const rows = lastBatchRows(sheet, props);
  if (!rows.length) return 'Nothing to undo.';
  rows.reverse().forEach(row => sheet.deleteRow(row));
  props.deleteProperty('LAST_BATCH');
  return 'Removed ' + rows.length + (rows.length === 1 ? ' entry.' : ' entries.') + '\n' + spentToday(props);
}

function renameLast(description, props) {
  const sheet = getSheet(props);
  const row = lastBatchRows(sheet, props).pop();
  if (!row) return 'There is no recent entry to rename.';
  const category = sheet.getRange(row, 3).getValue() === 'income' ? 'Income' : categorize(description);
  sheet.getRange(row, 5, 1, 2).setValues([[safeCell(description), category]]);
  sheet.getRange(row, 8).setValue('ok');
  return 'Updated: ' + description + ' (' + category + ')';
}

function totals(period, props) {
  const today = nowParts().date;
  const start = periodStart(period, today);
  const result = { spent: 0, income: 0, count: 0, categories: {} };
  const sheet = getSheet(props);
  if (sheet.getLastRow() < 2) return result;
  const range = sheet.getRange(2, 1, sheet.getLastRow() - 1, HEADERS.length);
  const shown = range.getDisplayValues();
  range.getValues().forEach((row, i) => {
    const date = shown[i][0];
    const amount = Number(row[3]);
    if (date < start || date > today || !amount) return;
    result.count++;
    if (row[2] === 'income') { result.income += amount; return; }
    result.spent += amount;
    result.categories[row[5]] = (result.categories[row[5]] || 0) + amount;
  });
  return result;
}

function spentToday(props) {
  return 'Spent today: ' + money(totals('today', props).spent);
}

function summary(period, props) {
  const t = totals(period, props);
  const name = { today: 'Today', week: 'This week', month: 'This month' }[period];
  if (!t.count) return name + ': nothing recorded yet.';
  const lines = [name + ': ' + money(t.spent) + ' spent'];
  Object.keys(t.categories).sort((a, b) => t.categories[b] - t.categories[a])
    .forEach(c => lines.push('- ' + c + ': ' + money(t.categories[c])));
  if (t.income) lines.push('Money in: ' + money(t.income));
  return lines.join('\n');
}

/* ---------- Google and LINE services ---------- */

function nowParts() {
  const now = new Date();
  return { date: Utilities.formatDate(now, TIME_ZONE, 'yyyy-MM-dd'), time: Utilities.formatDate(now, TIME_ZONE, 'HH:mm') };
}

// Google Drive turns the picture into text. The temporary copy is deleted straight away.
function readImage(messageId, props) {
  const response = UrlFetchApp.fetch('https://api-data.line.me/v2/bot/message/' + encodeURIComponent(messageId) + '/content', {
    headers: { Authorization: 'Bearer ' + props.getProperty('LINE_TOKEN') }, muteHttpExceptions: true,
  });
  if (response.getResponseCode() !== 200) throw new Error('LINE image download failed: ' + response.getResponseCode());
  const file = Drive.Files.create(
    { name: 'expense-bot-temp', mimeType: 'application/vnd.google-apps.document' }, response.getBlob(), { ocrLanguage: 'th' });
  try {
    return DocumentApp.openById(file.id).getBody().getText();
  } finally {
    Drive.Files.remove(file.id);
  }
}

function reply(event, text, props) {
  if (!text || !event.replyToken) return;
  const response = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/reply', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + props.getProperty('LINE_TOKEN') },
    payload: JSON.stringify({ replyToken: event.replyToken, messages: [{ type: 'text', text: text.slice(0, 4900) }] }),
  });
  if (response.getResponseCode() !== 200) console.error('LINE reply failed: ' + response.getResponseCode() + ' ' + response.getContentText());
}
