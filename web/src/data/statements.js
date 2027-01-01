// Reads bank statements. Ported from the current app (import.html and Code.js).
// Each reader gives rows: {date: 'YYYY-MM-DD', direction: 'in' | 'out', amountPaise, description, bankRef, kind}
// kind marks what the statement itself shows: 'payment' (money between your own accounts),
// 'cashback' or 'refund'. review.js decides the type and category.

/** What can be imported, by account. */
export const SOURCES = [
  { accountId: 'hdfc-bank', files: ['pdf', 'sheet'] },
  { accountId: 'sbi', files: ['pdf', 'sheet'] },
  { accountId: 'union-bank', files: ['pdf', 'bhim'] },
  { accountId: 'upi-lite', files: ['bhim'] },
  { accountId: 'millennia-hdfc', files: ['pdf'] },
  { accountId: 'sapphiro-icici', files: ['pdf', 'sheet'] },
  { accountId: 'amazon-icici', files: ['pdf'] },
  { accountId: 'amazon-pay', files: ['pdf'] },
];
export const FILE_NAMES = { pdf: 'PDF', sheet: 'Excel or CSV', bhim: 'BHIM page (HTML)' };

const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
const pad = (n) => String(n).padStart(2, '0');

/** Indian statements write the day first. Returns null when it is not a date. */
export function parseDate(value) {
  if (typeof value === 'number') {
    // a spreadsheet day number
    if (value < 20000 || value > 80000) return null;
    return new Date(Math.round((value - 25569) * 86400000)).toISOString().slice(0, 10);
  }
  const s = String(value ?? '').trim();
  let y, m, d, hit;
  if ((hit = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) [, y, m, d] = hit;
  else if ((hit = s.match(/^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4}|\d{2})(?!\d)/))) [, d, m, y] = hit;
  else if ((hit = s.match(/^(\d{1,2})[ -]([A-Za-z]{3})[A-Za-z]*[ ,-]+(\d{4}|\d{2})(?!\d)/))) {
    [, d, m, y] = hit;
    m = MONTHS.indexOf(m.toLowerCase()) + 1;
  } else return null;
  y = Number(y) < 100 ? 2000 + Number(y) : Number(y);
  const date = new Date(Date.UTC(y, Number(m) - 1, Number(d)));
  if (date.getUTCMonth() !== Number(m) - 1 || date.getUTCDate() !== Number(d)) return null;
  return `${y}-${pad(m)}-${pad(d)}`;
}

const paise = (value) => Math.round((Math.abs(typeof value === 'number' ? value : parseFloat(String(value ?? '').replace(/[^0-9.]/g, ''))) || 0) * 100);

// a reference made only of zeros is no reference
const reference = (value) => {
  const ref = String(value ?? '').trim();
  return ref && !/^[0\s-]*$/.test(ref) ? ref : null;
};

function row(date, direction, amount, description, extra = {}) {
  return { date, direction, amountPaise: amount, description: String(description).replace(/\s+/g, ' ').trim(), bankRef: null, kind: null, ...extra };
}
const keep = (rows) => rows.filter((r) => r.date && r.amountPaise > 0 && r.description);

const CASHBACK = /cash ?back|reward/i;
const REFUND = /refund|reversal|reversed/i;
const CARD_PAYMENT = /bbps|payment received|autopay|neft|imps|thank ?you|cc payment|billpay|net ?banking/i;

/** Money coming into a card is a bill payment, cashback or a refund; never income. */
function cardCredit(description, otherwise) {
  if (CASHBACK.test(description)) return 'cashback';
  if (REFUND.test(description)) return 'refund';
  if (CARD_PAYMENT.test(description)) return 'payment';
  return otherwise;
}

/** Splits text at every match of a pattern: [{match, block}] where block runs to the next match. */
function blocks(text, pattern) {
  const found = [...text.matchAll(pattern)];
  return found.map((match, i) => ({ match, block: text.slice(match.index + match[0].length, found[i + 1]?.index ?? text.length).trim() }));
}
const flat = (text) => text.replace(/\r/g, '').replace(/[ \t]+/g, ' ');

// ── PDF ────────────────────────────────────────────────────────────────────

function unionBankPdf(text) {
  return blocks(flat(text), /\b(\d{2}[-/]\d{2}[-/]\d{4})\b/g).map(({ match, block }) => {
    if (!/^[A-Z]\d{6,}/.test(block)) return null;
    const txId = block.split(/\s/)[0];
    const amount = block.match(/([\d,]+\.\d+)\s*\((Dr|Cr)\)/i);
    if (!amount) return null;
    const description = block.slice(txId.length, amount.index).replace(/\s+/g, ' ').trim() || txId;
    let friendly = description;
    const upi = description.match(/\/(?:DR|CR)\/(.+?)(?:\/[A-Z]{4,}|$)/i);
    const parts = description.split('/');
    if (upi) friendly = upi[1].replace(/\//g, ' ');
    else if (/^NACH\//i.test(description)) friendly = parts.at(-1).trim() || parts.at(-2);
    else if (/^NEFT:/i.test(description)) friendly = description.replace(/^NEFT:/i, '').replace(/[A-Z]{4}\d{10,}.*$/, '');
    else if (/^IMPS/i.test(description)) friendly = parts.at(-1).trim() || description;
    const direction = amount[2].toUpperCase() === 'CR' ? 'in' : 'out';
    // money back from the broker is not income
    const kind = direction === 'in' && /zerodha/i.test(description) ? 'refund' : null;
    return row(parseDate(match[1]), direction, paise(amount[1]), friendly, { bankRef: txId, kind, fullText: description });
  }).filter(Boolean);
}

// Each line reads: date, narration, reference, value date, amount, (amount,) closing balance.
function hdfcBankPdf(text) {
  const all = flat(text).replace(/\n/g, ' ');
  const line = /\b(\d{2}\/\d{2}\/\d{2}) (.+?) (\d{2}\/\d{2}\/\d{2}) ((?:[\d,]+\.\d{2} ?){2,3})/g;
  const found = [...all.matchAll(line)];
  const opening = all.match(/opening balance\D*?([\d,]+\.\d{2})/i);
  let balance = opening ? paise(opening[1]) : null;
  return found.map((match, i) => {
    const [, date, narration, , numbers] = match;
    const amounts = numbers.trim().split(' ').map(paise);
    const now = amounts.at(-1);
    let amount, direction;
    if (amounts.length === 3) {
      direction = amounts[0] ? 'out' : 'in';
      amount = amounts[0] || amounts[1];
    } else {
      amount = amounts[0];
      // the balance says which way the money went
      if (balance !== null && Math.abs(balance + amount - now) < 2) direction = 'in';
      else if (balance !== null && Math.abs(balance - amount - now) < 2) direction = 'out';
      else direction = /salary|interest|credit|\bcr\b/i.test(narration) ? 'in' : 'out';
    }
    balance = now;
    let words = narration.trim();
    const ref = words.match(/\s([A-Z0-9]{10,})$/);
    if (ref) words = words.slice(0, ref.index);
    // a long name runs on to the next line, after the amounts
    const rest = all.slice(match.index + match[0].length, found[i + 1]?.index ?? match.index + match[0].length).trim();
    if (rest && rest.length <= 60 && !/page|statement|balance|narration|hdfc bank/i.test(rest)) words += ` ${rest}`;
    return row(parseDate(date), direction, amount, words, { bankRef: ref ? reference(ref[1]) : null });
  });
}

function sbiBankPdf(text) {
  // rows start with the value date and the post date
  return blocks(flat(text), /\b(\d{2}\/\d{2}\/\d{4})\s+\d{2}\/\d{2}\/\d{4}\b/g).map(({ match, block }) => {
    // the end is always: debit credit balance, where one of the first two is "-"
    const tail = block.match(/(-|[\d,]+\.\d{2})\s+(-|[\d,]+\.\d{2})\s+([\d,]+\.\d{2})\s*$/);
    if (!tail) return null;
    const debit = tail[1] === '-' ? 0 : paise(tail[1]);
    const credit = tail[2] === '-' ? 0 : paise(tail[2]);
    const description = block.slice(0, tail.index).replace(/\s+/g, ' ').replace(/\s+-\s*$/, '').trim();
    if (description.length < 3) return null;
    if (/statement of account|value date|post date|opening bal|closing bal/i.test(description) && description.length < 40) return null;
    return row(parseDate(match[1]), credit ? 'in' : 'out', debit || credit, description);
  }).filter(Boolean);
}

function hdfcCardPdf(text) {
  return blocks(flat(text), /\b(\d{2}\/\d{2}\/\d{4})\s*\|\s*\d{2}:\d{2}\b/g).map(({ match, block }) => {
    // "DESCRIPTION [+] C 3,848.00 l": C is how the rupee sign comes out
    const amount = `${block} `.match(/(\+)?\s*C\s*([\d,]+\.\d{2})\s*[lL]?\s/);
    if (!amount) return null;
    const description = block.slice(0, amount.index).replace(/\s+/g, ' ').replace(/\s+[lL]\s*$/, '').trim();
    if (description.length < 3 || /reward points|bonus points|programs|sr no\.|page \d/i.test(description)) return null;
    const direction = amount[1] || CASHBACK.test(description) ? 'in' : 'out';
    const kind = direction === 'in' ? cardCredit(description, 'payment') : null;
    return row(parseDate(match[1]), direction, paise(amount[2]), description, { kind });
  }).filter(Boolean);
}

// ICICI cards come in two layouts.
function iciciCardPdf(text) {
  const all = flat(text);
  // A: DD/MM/YYYY  serial  description  amount [CR]
  const a = blocks(all, /\b(\d{2}\/\d{2}\/\d{4})\b/g).map(({ match, block }) => {
    const serial = block.match(/^(\d{10,})\s+/);
    if (!serial) return null;
    const after = block.slice(serial[0].length).trim();
    const amount = after.match(/(-?[\d,]+\.\d{2})(\s*CR\b)?\s*$/i) || after.match(/(-?[\d,]+\.\d{2})(\s*CR\b)?/i);
    if (!amount) return null;
    const credit = amount[1].startsWith('-') || Boolean(amount[2]);
    const description = after.slice(0, amount.index).trim()
      .replace(/\s+\d{1,4}\s*$/, '').replace(/\s+\d+\s+[A-Z]{3}\s*$/, '');
    const direction = credit || CASHBACK.test(description) ? 'in' : 'out';
    const kind = direction === 'in' ? cardCredit(description, 'payment') : null;
    return row(parseDate(match[1]), direction, paise(amount[1]), description, { bankRef: serial[1], kind });
  }).filter(Boolean);
  if (a.length) return a;
  // B: DD-MMM-YY  serial  description  foreign-amount  rupee-amount
  const line = /(\d{2}-(?:JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)-\d{2})\s+(\S+)\s+(.+?)\s+([\d,]+\.\d{2})\s+(-?[\d,]+\.\d{2})/gi;
  return [...all.matchAll(line)].map(([, date, serial, description, , amount]) => {
    const direction = amount.startsWith('-') || CASHBACK.test(description) ? 'in' : 'out';
    const kind = direction === 'in' ? cardCredit(description, 'refund') : /bbps|payment received/i.test(description) ? 'payment' : null;
    return row(parseDate(date), direction, paise(amount), description, { bankRef: serial, kind });
  });
}

// The Amazon Pay page printed to PDF: "<what> Amazon Pay Balance <date>, <time> +/- ₹amount"
function amazonPayPdf(text) {
  const line = /(.+?)\s+Amazon Pay Balance\s+(\d{1,2}\s+(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s+\d{4}),\s*[\d:]+\s*[AP]M\s+([+-])?\s*₹\s*([\d,]+(?:\.\d+)?)/g;
  return [...text.replace(/\s+/g, ' ').matchAll(line)].map(([, before, date, sign, amount]) => {
    // the page's side menu is caught before the first description
    const description = before.replace(/^.*?(?=(?:Paid on|FASTag|Added Money|Cashback|Refund from|Released from|On-hold for|Amazon Pay ICICI|Showing only))/i, '').trim();
    // held and released money was never spent
    if (/^released from|^on-hold for/i.test(description)) return null;
    let direction = sign === '+' ? 'in' : 'out';
    let kind = null;
    if (/^cashback|rewards earned/i.test(description)) [direction, kind] = ['in', 'cashback'];
    else if (/^refund from/i.test(description)) [direction, kind] = ['in', 'refund'];
    else if (/^added money/i.test(description)) [direction, kind] = ['in', 'payment'];
    else if (/fastag|toll deduction/i.test(description)) direction = 'out';
    else if (!sign) return null; // no sign: cancelled
    return row(parseDate(date), direction, paise(amount), description, { kind });
  }).filter(Boolean);
}

const PDF_READERS = {
  'union-bank': unionBankPdf,
  'hdfc-bank': hdfcBankPdf,
  sbi: sbiBankPdf,
  'millennia-hdfc': hdfcCardPdf,
  'sapphiro-icici': iciciCardPdf,
  'amazon-icici': iciciCardPdf,
  'amazon-pay': amazonPayPdf,
};

export function readPdfText(accountId, text) {
  return keep(PDF_READERS[accountId](text));
}

// ── SPREADSHEETS ───────────────────────────────────────────────────────────

// Columns are found by their headings; the current app's fixed places are used if there are none.
const LAYOUTS = {
  'hdfc-bank': { date: 0, what: 1, ref: 2, debit: 4, credit: 5 },
  sbi: { date: 0, what: 1, ref: 2, debit: 3, credit: 4 },
  'sapphiro-icici': { date: 1, what: 5, amount: 9, ref: 13 },
};
const HEADINGS = {
  date: /^(txn |transaction |value )?date/, what: /narration|description|details|particulars|remarks/,
  ref: /ref|chq|cheque/, debit: /debit|withdrawal/, credit: /credit|deposit/, amount: /^amount|amount ?\(/,
};

function columns(rows, accountId) {
  const fallback = LAYOUTS[accountId];
  const needed = fallback.amount === undefined ? ['date', 'what', 'debit', 'credit'] : ['date', 'what', 'amount'];
  for (const cells of rows) {
    const found = {};
    cells.forEach((cell, i) => {
      const text = String(cell ?? '').trim().toLowerCase();
      if (!text || text.length > 40) return;
      Object.entries(HEADINGS).forEach(([name, pattern]) => { if (found[name] === undefined && pattern.test(text)) found[name] = i; });
    });
    if (needed.every((name) => found[name] !== undefined)) return found;
  }
  return fallback;
}

export function readSheetRows(accountId, rows) {
  const at = columns(rows, accountId);
  return keep(rows.map((cells) => {
    const date = parseDate(cells[at.date]);
    if (!date) return null;
    const description = String(cells[at.what] ?? '');
    const bankRef = at.ref === undefined ? null : reference(cells[at.ref]);
    if (at.amount !== undefined) {
      const raw = String(cells[at.amount] ?? '').trim();
      const credit = /cr/i.test(raw) || raw.startsWith('-') || CASHBACK.test(description);
      return row(date, credit ? 'in' : 'out', paise(raw), description, { bankRef, kind: credit ? cardCredit(description, 'cashback') : null });
    }
    const debit = paise(cells[at.debit]);
    const credit = paise(cells[at.credit]);
    return row(date, debit ? 'out' : 'in', debit || credit, description, { bankRef });
  }).filter(Boolean));
}

// ── BHIM ───────────────────────────────────────────────────────────────────

/** rows: the text of each cell of the statement's table. */
export function readBhimRows(rows) {
  const seen = new Set();
  return keep(rows.map((cells) => {
    if (cells.length < 10) return null;
    const [date, , , , , receiver, ref, , amount, direction, status] = cells.map((c) => c.trim());
    if (status?.toUpperCase() === 'FAILED') return null;
    if (ref && seen.has(ref)) return null;
    seen.add(ref);
    const name = receiver.match(/\(([^)]+)\)\s*$/);
    return row(parseDate(date), direction.toUpperCase() === 'CR' ? 'in' : 'out', paise(amount), name ? name[1] : receiver, { bankRef: reference(ref) });
  }).filter(Boolean));
}
