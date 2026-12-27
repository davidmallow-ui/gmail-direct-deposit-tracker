/**
 * Gmail Direct Deposit Tracker (Google Apps Script, bound to a Google Sheet)
 *
 * No personal values live in this file. Run "Deposit Tracker > Set up" from the
 * Sheet menu; your answers are saved in this script's private Script Properties.
 */

const DEFAULTS = {
  PAY_SCHEDULE_TAB: 'Pay Schedule',
  REIMBURSEMENTS_TAB: 'Reimbursements',
  PROCESSED_LABEL: 'Processed-DD',
  INTERNET_REIMB_AMOUNT: '0',
  BONUS_MONTHS: '',
  BONUS_DAY: '15',
};

const QUESTIONS = [
  ['GMAIL_QUERY', 'Gmail search that finds your bank\'s deposit alerts.\nExample: from:alerts@yourbank.com "direct deposit"'],
  ['NOTIFY_EMAIL', 'Email address that should receive the summaries.'],
  ['PAY_SCHEDULE_TAB', 'Name of your pay schedule tab.'],
  ['REIMBURSEMENTS_TAB', 'Name of your reimbursements tab.'],
  ['PROCESSED_LABEL', 'Gmail label to put on processed alerts.'],
  ['ANCHOR_PAYCHECK_DATE', 'Any one of your biweekly paydays, as YYYY-MM-DD.'],
  ['BONUS_MONTHS', 'Bonus month numbers, comma separated (example: 3,9). Enter "none" if you get no bonus.'],
  ['BONUS_DAY', 'Day of the month bonuses are paid.'],
  ['INTERNET_REIMB_AMOUNT', 'Fixed internet reimbursement amount. Enter 0 if you have none.'],
];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Deposit Tracker')
    .addItem('Set up', 'setup')
    .addItem('Check for deposits now', 'checkDeposits')
    .addToUi();
}

/** The configuration conversation: asks one question at a time. */
function setup() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties();
  for (const [key, question] of QUESTIONS) {
    const current = props.getProperty(key) || DEFAULTS[key] || '';
    for (;;) {
      const hint = current ? '\n\nLeave blank to keep: ' + current : '';
      const res = ui.prompt('Deposit Tracker setup', question + hint, ui.ButtonSet.OK_CANCEL);
      if (res.getSelectedButton() !== ui.Button.OK) return;
      let value = res.getResponseText().trim() || current;
      if (key === 'BONUS_MONTHS' && value.toLowerCase() === 'none') value = '';
      if (isValid_(key, value)) {
        props.setProperty(key, value);
        break;
      }
      ui.alert('That answer does not look right. Please try again.');
    }
  }
  props.setProperty('SHEET_ID', SpreadsheetApp.getActiveSpreadsheet().getId());

  if (ui.alert('Check for deposits automatically every hour?', ui.ButtonSet.YES_NO) === ui.Button.YES) {
    ScriptApp.getProjectTriggers()
      .filter(t => t.getHandlerFunction() === 'checkDeposits')
      .forEach(t => ScriptApp.deleteTrigger(t));
    ScriptApp.newTrigger('checkDeposits').timeBased().everyHours(1).create();
  }
  ui.alert('Setup complete.');
}

function isValid_(key, value) {
  if (key === 'BONUS_MONTHS') {
    return value === '' || value.split(',').every(m => +m >= 1 && +m <= 12 && Number.isInteger(+m));
  }
  if (!value) return false;
  if (key === 'ANCHOR_PAYCHECK_DATE') return /^\d{4}-\d{2}-\d{2}$/.test(value) && !isNaN(Date.parse(value));
  if (key === 'BONUS_DAY') return Number.isInteger(+value) && +value >= 1 && +value <= 28;
  if (key === 'INTERNET_REIMB_AMOUNT') return !isNaN(+value) && +value >= 0;
  return true;
}

function config_() {
  const stored = PropertiesService.getScriptProperties().getProperties();
  const c = Object.assign({}, DEFAULTS, stored);
  if (!c.SHEET_ID || !c.GMAIL_QUERY || !c.NOTIFY_EMAIL) {
    throw new Error('Not configured. Open the Sheet and run Deposit Tracker > Set up.');
  }
  return c;
}

function checkDeposits() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return;
  try {
    const c = config_();
    const ss = SpreadsheetApp.openById(c.SHEET_ID);
    const props = PropertiesService.getScriptProperties();
    const label = GmailApp.getUserLabelByName(c.PROCESSED_LABEL) || GmailApp.createLabel(c.PROCESSED_LABEL);
    // Track message IDs, not labels: banks' alerts often share one Gmail thread.
    const done = JSON.parse(props.getProperty('DONE_IDS') || '[]');
    const cutoff = Date.now() - 30 * 24 * 60 * 60 * 1000;

    const messages = [];
    GmailApp.search(c.GMAIL_QUERY + ' newer_than:30d').forEach(thread => {
      thread.getMessages().forEach(message => {
        if (message.getDate().getTime() >= cutoff && !done.includes(message.getId())) {
          messages.push({ thread, message });
        }
      });
    });
    messages.sort((a, b) => a.message.getDate() - b.message.getDate());

    for (const { thread, message } of messages) {
      const amount = parseAmount_(message.getSubject() + '\n' + message.getPlainBody());
      const date = message.getDate();
      const result = amount === null
        ? 'Needs review: no dollar amount found. Nothing was written.'
        : logDeposit_(ss, c, amount, date);
      sendSummary_(c, amount, date, result, ss.getUrl());
      done.push(message.getId());
      props.setProperty('DONE_IDS', JSON.stringify(done.slice(-200)));
      thread.addLabel(label);
    }
  } finally {
    lock.releaseLock();
  }
}

/** Returns the first dollar amount that follows "deposit", else the first one. */
function parseAmount_(text) {
  const match = text.match(/deposit[\s\S]{0,120}?\$\s?([\d,]+\.\d{2})/i) || text.match(/\$\s?([\d,]+\.\d{2})/);
  return match ? Number(match[1].replace(/,/g, '')) : null;
}

/** Writes only into empty, formula-free cells. Returns a plain-English result. */
function logDeposit_(ss, c, amount, date) {
  const tz = ss.getSpreadsheetTimeZone();
  const internet = Number(c.INTERNET_REIMB_AMOUNT);
  if (internet > 0 && Math.abs(amount - internet) < 0.005) {
    return addReimbursement_(ss, c, amount, date, 'Internet');
  }

  const sheet = ss.getSheetByName(c.PAY_SCHEDULE_TAB);
  if (!sheet) return 'Needs review: tab "' + c.PAY_SCHEDULE_TAB + '" was not found.';
  const values = sheet.getDataRange().getValues();
  const formulas = sheet.getDataRange().getFormulas();
  const col = columns_(values[0], ['Pay date', 'Type', 'Amount', 'Deposit date']);
  if (!col) return 'Needs review: the pay schedule headers do not match the README.';

  const open = [];
  for (let r = 1; r < values.length; r++) {
    const payDate = values[r][col['Pay date']];
    if (!(payDate instanceof Date)) continue;
    const gap = Math.abs(dayNumber_(payDate, tz) - dayNumber_(date, tz));
    const free = ['Amount', 'Deposit date'].every(h => values[r][col[h]] === '' && !formulas[r][col[h]]);
    if (gap <= 1 && free) open.push({ row: r + 1, gap, type: values[r][col['Type']] });
  }
  const exact = open.filter(o => o.gap === 0);
  const best = exact.length ? exact : open;

  if (best.length === 0) return addReimbursement_(ss, c, amount, date, 'Other deposit');
  if (best.length > 1) {
    return 'Needs review: more than one scheduled payment matches this date. Nothing was written.';
  }
  sheet.getRange(best[0].row, col['Amount'] + 1).setValue(amount);
  sheet.getRange(best[0].row, col['Deposit date'] + 1).setValue(date);
  return 'Logged as ' + best[0].type + ' on row ' + best[0].row + ' of ' + c.PAY_SCHEDULE_TAB + '.';
}

function addReimbursement_(ss, c, amount, date, type) {
  const sheet = ss.getSheetByName(c.REIMBURSEMENTS_TAB);
  if (!sheet) return 'Needs review: tab "' + c.REIMBURSEMENTS_TAB + '" was not found.';
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const col = columns_(headers, ['Date received', 'Type', 'Description', 'Amount']);
  if (!col) return 'Needs review: the reimbursements headers do not match the README.';

  const targets = Object.values(col);
  let row = 2;
  while (targets.some(i => {
    const cell = sheet.getRange(row, i + 1);
    return cell.getValue() !== '' || cell.getFormula() !== '';
  })) row++;

  const entry = { 'Date received': date, 'Type': type, 'Description': 'Added from a bank email alert', 'Amount': amount };
  Object.keys(entry).forEach(h => sheet.getRange(row, col[h] + 1).setValue(entry[h]));
  return 'Logged as ' + type + ' on row ' + row + ' of ' + c.REIMBURSEMENTS_TAB + '.';
}

function columns_(headerRow, names) {
  const found = {};
  for (const name of names) {
    const i = headerRow.findIndex(h => String(h).trim().toLowerCase() === name.toLowerCase());
    if (i < 0) return null;
    found[name] = i;
  }
  return found;
}

/** Calendar day as a whole number, in the spreadsheet's time zone. */
function dayNumber_(date, tz) {
  return Date.parse(Utilities.formatDate(date, tz, 'yyyy-MM-dd')) / 86400000;
}

function nextPayday_(anchor, from) {
  const day = 86400000;
  const start = Date.parse(anchor) / day;
  const today = Math.floor(from.getTime() / day);
  const next = start + Math.ceil((today + 1 - start) / 14) * 14;
  return new Date(next * day).toISOString().slice(0, 10);
}

function nextBonus_(c, from) {
  if (!c.BONUS_MONTHS) return null;
  const months = c.BONUS_MONTHS.split(',').map(Number);
  const today = from.toISOString().slice(0, 10);
  const dates = [from.getUTCFullYear(), from.getUTCFullYear() + 1].flatMap(y =>
    months.map(m => [y, m, Number(c.BONUS_DAY)].map(n => String(n).padStart(2, '0')).join('-')));
  return dates.sort().find(d => d > today);
}

function sendSummary_(c, amount, date, result, url) {
  const shown = amount === null ? 'unknown amount' : '$' + amount.toFixed(2);
  const lines = [
    'Deposit alert: ' + shown,
    'Received: ' + date.toDateString(),
    result,
    '',
    'Next scheduled payday: ' + nextPayday_(c.ANCHOR_PAYCHECK_DATE, date),
  ];
  const bonus = nextBonus_(c, date);
  if (bonus) lines.push('Next bonus date: ' + bonus);
  lines.push('', 'Sheet: ' + url);
  MailApp.sendEmail(c.NOTIFY_EMAIL, 'Deposit tracker: ' + shown, lines.join('\n'));
}
