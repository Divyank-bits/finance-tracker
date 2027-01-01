// Turns a chosen file into statement rows. The file is read on this device and never uploaded.
// The PDF and Excel libraries are only loaded when a file is chosen.
import { decryptOffice } from './officeDecrypt.js';
import { readBhimRows, readPdfText, readSheetRows } from './statements.js';

const problem = (message, extra) => Object.assign(new Error(message), extra);
const needsPassword = (wrong) => problem(wrong ? 'Wrong password.' : 'This file has a password.', { needsPassword: true });

export function fileKind(name) {
  if (/\.pdf$/i.test(name)) return 'pdf';
  if (/\.(xlsx?|csv|tsv)$/i.test(name)) return 'sheet';
  if (/\.html?$/i.test(name)) return 'bhim';
  return null;
}

async function pdfText(buffer, password) {
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const worker = await import('pdfjs-dist/legacy/build/pdf.worker.min.mjs?url');
  pdfjs.GlobalWorkerOptions.workerSrc = worker.default;
  const task = pdfjs.getDocument({ data: new Uint8Array(buffer), password: password || undefined, isEvalSupported: false });
  try {
    const pdf = await task.promise;
    let text = '';
    for (let i = 1; i <= pdf.numPages; i += 1) {
      const content = await (await pdf.getPage(i)).getTextContent();
      text += `${content.items.map((item) => item.str).join(' ')}\n`;
    }
    return text;
  } catch (error) {
    if (error.name === 'PasswordException') throw needsPassword(Boolean(password));
    throw problem('This PDF could not be opened.');
  } finally {
    task.destroy();
  }
}

async function sheetRows(buffer, name, password) {
  const XLSX = await import('xlsx');
  let data = new Uint8Array(buffer);
  // a locked .xlsx is an old-style container holding the real file, scrambled
  const locked = data[0] === 0xd0 && data[1] === 0xcf;
  if (locked) {
    const box = XLSX.CFB.read(data, { type: 'array' });
    const info = XLSX.CFB.find(box, '/EncryptionInfo');
    const pack = XLSX.CFB.find(box, '/EncryptedPackage');
    if (info && pack) {
      if (!password) throw needsPassword(false);
      try {
        data = await decryptOffice(new Uint8Array(info.content), new Uint8Array(pack.content), password);
      } catch (error) {
        if (error.wrongPassword) throw needsPassword(true);
        throw problem('This kind of password lock cannot be opened here. Save a copy without a password and choose that.');
      }
    }
  }
  let book;
  try {
    // raw: text stays text, so 01/04 is not read as January
    book = /\.(csv|tsv)$/i.test(name)
      ? XLSX.read(new TextDecoder().decode(data), { type: 'string', raw: true })
      : XLSX.read(data, { type: 'array', raw: true, password: password || undefined });
  } catch (error) {
    if (/password|encrypt/i.test(error.message)) throw problem('This kind of password lock cannot be opened here. Save a copy without a password and choose that.');
    throw problem('This file could not be opened.');
  }
  return XLSX.utils.sheet_to_json(book.Sheets[book.SheetNames[0]], { header: 1, raw: true, defval: '' });
}

// the page is only read for its table; nothing in it is run
function htmlCells(text) {
  const page = new DOMParser().parseFromString(text, 'text/html');
  return [...page.querySelectorAll('tbody tr')].map((tr) => [...tr.querySelectorAll('td')].map((td) => td.textContent));
}

export async function readStatement(file, accountId, password) {
  const kind = fileKind(file.name);
  if (!kind) throw problem('Choose a PDF, Excel, CSV or HTML file.');
  if (file.size > 20 * 1024 * 1024) throw problem('That file is too big for a statement (over 20 MB).');
  let rows;
  if (kind === 'pdf') rows = readPdfText(accountId, await pdfText(await file.arrayBuffer(), password));
  else if (kind === 'sheet') rows = readSheetRows(accountId, await sheetRows(await file.arrayBuffer(), file.name, password));
  else rows = readBhimRows(htmlCells(await file.text()));
  if (!rows.length) throw problem('No entries were found. Check that the account matches the file.');
  return rows;
}
