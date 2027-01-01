// The Apps Script that reads bank alert emails and adds them to River. See email/README.md.
// It runs as the owner of the Firebase project, so there are no keys or passwords here.
/* global Gmail, ScriptApp, UrlFetchApp, Utilities, PropertiesService */
import { SENDERS, entriesFromAlerts } from '../src/data/alerts.js';

const PROJECT = 'finance-tracker-494218';
const BASE = `https://firestore.googleapis.com/v1/projects/${PROJECT}/databases/(default)/documents`;

function call(url, body) {
  const response = UrlFetchApp.fetch(url, {
    method: body ? 'post' : 'get', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: `Bearer ${ScriptApp.getOAuthToken()}`, 'X-Goog-User-Project': PROJECT },
    ...(body && { payload: JSON.stringify(body) }),
  });
  const code = response.getResponseCode();
  if (code === 409) return null; // the entry is already there
  if (code >= 300) throw new Error(`Firestore said ${code}: ${response.getContentText().slice(0, 500)}`);
  return JSON.parse(response.getContentText());
}

// Firestore wraps every value in its type
const encode = (v) => {
  if (v === null || v === undefined) return { nullValue: null };
  if (typeof v === 'boolean') return { booleanValue: v };
  if (typeof v === 'number') return Number.isInteger(v) ? { integerValue: String(v) } : { doubleValue: v };
  if (Array.isArray(v)) return { arrayValue: { values: v.map(encode) } };
  if (typeof v === 'object') return { mapValue: { fields: fields(v) } };
  return { stringValue: String(v) };
};
const fields = (object) => Object.fromEntries(Object.entries(object).map(([k, v]) => [k, encode(v)]));
const decode = (v) => {
  if ('integerValue' in v) return Number(v.integerValue);
  if ('arrayValue' in v) return (v.arrayValue.values || []).map(decode);
  if ('mapValue' in v) return plain(v.mapValue.fields || {});
  return 'nullValue' in v ? null : Object.values(v)[0];
};
const plain = (f) => Object.fromEntries(Object.entries(f).map(([k, v]) => [k, decode(v)]));

function user() {
  const uid = PropertiesService.getScriptProperties().getProperty('UID');
  if (!uid) throw new Error('Add a script property named UID first (Project Settings → Script properties).');
  return `${BASE}/users/${uid}`;
}

function listAll(name) {
  const found = [];
  let page = '';
  do {
    const reply = call(`${user()}/${name}?pageSize=300${page && `&pageToken=${page}`}`);
    (reply.documents || []).forEach((d) => found.push(plain(d.fields)));
    page = reply.nextPageToken || '';
  } while (page);
  return found;
}

function recentEntries(days) {
  const from = Utilities.formatDate(new Date(Date.now() - days * 86400000), 'Asia/Kolkata', 'yyyy-MM-dd');
  const reply = call(`${user()}:runQuery`, { structuredQuery: {
    from: [{ collectionId: 'transactions' }],
    where: { fieldFilter: { field: { fieldPath: 'date' }, op: 'GREATER_THAN_OR_EQUAL', value: { stringValue: from } } },
  } });
  return reply.filter((r) => r.document).map((r) => plain(r.document.fields));
}

// the HTML or text part of a message, however deeply it is nested
function body(part) {
  if (part.body && part.body.data && /^text\/(html|plain)/.test(part.mimeType)) {
    const data = part.body.data;
    return Utilities.newBlob(typeof data === 'string' ? Utilities.base64DecodeWebSafe(data) : data).getDataAsString();
  }
  return (part.parts || []).map(body).find(Boolean) || '';
}

function alertEmails() {
  const q = `from:(${Object.keys(SENDERS).join(' OR ')}) newer_than:3d`;
  const ids = [];
  let pageToken;
  do {
    const reply = Gmail.Users.Messages.list('me', { q, maxResults: 100, pageToken });
    (reply.messages || []).forEach((m) => ids.push(m.id));
    pageToken = reply.nextPageToken;
  } while (pageToken);
  return ids.reverse().map((id) => {
    const message = Gmail.Users.Messages.get('me', id, { format: 'full' });
    const from = message.payload.headers.find((h) => h.name.toLowerCase() === 'from');
    return { id, from: from ? from.value : '', text: body(message.payload) };
  });
}

function read() {
  const messages = alertEmails();
  if (!messages.length) return { entries: [], unknown: [] };
  return entriesFromAlerts(messages, { accounts: listAll('accounts'), categories: listAll('categories'), transactions: recentEntries(10) });
}

const describe = (e) => `${e.date} ${e.type} ₹${e.amountPaise / 100} ${e.accountId} ${e.description}`;
const report = ({ unknown }) => [...new Set(unknown.map((u) => `${u.bank} card ending ${u.last4}`))]
  .forEach((card) => console.log(`Skipped: add the last four digits of your ${card} in River → Credit cards.`));

/** Shows what would be added, and adds nothing. */
export function preview() {
  const result = read();
  result.entries.forEach((e) => console.log(describe(e)));
  console.log(`${result.entries.length} entries would be checked against River. Nothing was saved.`);
  report(result);
}

export function checkBankEmails() {
  const result = read();
  const added = result.entries.filter((e) => call(`${user()}/transactions?documentId=${encodeURIComponent(e.id)}`, { fields: fields(e) }));
  added.forEach((e) => console.log(`Added: ${describe(e)}`));
  report(result);
}

export function stop() {
  ScriptApp.getProjectTriggers().forEach((t) => ScriptApp.deleteTrigger(t));
}

/** Run once: starts the check every 10 minutes. */
export function start() {
  checkBankEmails(); // fails here, with the reason, if something is not set up
  stop();
  ScriptApp.newTrigger('checkBankEmails').timeBased().everyMinutes(10).create();
}
