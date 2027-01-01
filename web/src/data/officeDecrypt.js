// Opens a password-protected Excel file (.xlsx, "agile" encryption, MS-OFFCRYPTO 2.3.4).
// The spreadsheet library cannot do this itself. Everything happens on this device.

const HASHES = { SHA1: 'SHA-1', SHA256: 'SHA-256', SHA384: 'SHA-384', SHA512: 'SHA-512' };
const BLOCK = {
  input: [0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79],
  value: [0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e],
  key: [0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6],
};

const join = (...parts) => {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let at = 0;
  parts.forEach((p) => { out.set(p, at); at += p.length; });
  return out;
};
const le32 = (n) => new Uint8Array([n & 255, (n >>> 8) & 255, (n >>> 16) & 255, (n >>> 24) & 255]);
const bytes = (base64) => Uint8Array.from(atob(base64), (c) => c.charCodeAt(0));
const digest = async (name, data) => new Uint8Array(await crypto.subtle.digest(name, data));
// keys and starting values are cut, or padded with 0x36, to the size asked for
const fit = (data, size) => (data.length >= size ? data.slice(0, size) : join(data, new Uint8Array(size - data.length).fill(0x36)));

/** AES-CBC without padding, which the browser does not offer directly. */
async function decrypt(key, iv, data) {
  const aes = await crypto.subtle.importKey('raw', key, 'AES-CBC', false, ['encrypt', 'decrypt']);
  // add a block that reads as valid padding, so the browser accepts the data
  const extra = new Uint8Array(await crypto.subtle.encrypt({ name: 'AES-CBC', iv: data.slice(-16) }, aes, new Uint8Array(0)));
  return new Uint8Array(await crypto.subtle.decrypt({ name: 'AES-CBC', iv: iv.slice(0, 16) }, aes, join(data, extra)));
}

const attributes = (xml, tag) => {
  const found = xml.match(new RegExp(`<(?:\\w+:)?${tag}\\s([^>]*)>`));
  return found ? Object.fromEntries([...found[1].matchAll(/(\w+)="([^"]*)"/g)].map((m) => [m[1], m[2]])) : null;
};

/**
 * info: the EncryptionInfo stream, pack: the EncryptedPackage stream (both bytes).
 * Returns the plain .xlsx bytes. Throws {wrongPassword: true} or {unsupported: true}.
 */
export async function decryptOffice(info, pack, password) {
  const version = info[0] | (info[1] << 8);
  const xml = new TextDecoder().decode(info.slice(8));
  const data = attributes(xml, 'keyData');
  const lock = attributes(xml, 'encryptedKey');
  if (version !== 4 || !data || !lock || !HASHES[lock.hashAlgorithm] || !HASHES[data.hashAlgorithm]) throw Object.assign(new Error('unsupported'), { unsupported: true });

  const hash = HASHES[lock.hashAlgorithm];
  const salt = bytes(lock.saltValue);
  const word = new Uint8Array(password.length * 2);
  for (let i = 0; i < password.length; i += 1) {
    word[i * 2] = password.charCodeAt(i) & 255;
    word[i * 2 + 1] = password.charCodeAt(i) >> 8;
  }
  let h = await digest(hash, join(salt, word));
  const spins = Number(lock.spinCount);
  if (!(spins >= 0 && spins <= 1000000)) throw Object.assign(new Error('unsupported'), { unsupported: true });
  for (let i = 0; i < spins; i += 1) h = await digest(hash, join(le32(i), h));
  const keyFor = async (block) => fit(await digest(hash, join(h, new Uint8Array(block))), Number(lock.keyBits) / 8);
  const open = async (block, field) => decrypt(await keyFor(block), salt, bytes(lock[field]));

  const input = (await open(BLOCK.input, 'encryptedVerifierHashInput')).slice(0, salt.length);
  const expected = await open(BLOCK.value, 'encryptedVerifierHashValue');
  const actual = await digest(hash, input);
  if (!actual.every((b, i) => b === expected[i])) throw Object.assign(new Error('wrong password'), { wrongPassword: true });

  const key = (await open(BLOCK.key, 'encryptedKeyValue')).slice(0, Number(data.keyBits) / 8);
  const dataSalt = bytes(data.saltValue);
  const size = pack[0] + pack[1] * 256 + pack[2] * 65536 + pack[3] * 16777216;
  const body = pack.slice(8);
  const parts = [];
  // the file is locked in pieces of 4096 bytes, each with its own starting value
  for (let at = 0, i = 0; at < body.length; at += 4096, i += 1) {
    const iv = fit(await digest(HASHES[data.hashAlgorithm], join(dataSalt, le32(i))), Number(data.blockSize));
    parts.push(await decrypt(key, iv, body.slice(at, at + 4096)));
  }
  return join(...parts).slice(0, size);
}
