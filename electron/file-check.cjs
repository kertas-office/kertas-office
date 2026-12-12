'use strict';
// A quick look at a document before an editor opens it, so a damaged or unsupported file gets a
// clear message instead of opening as an empty page under its own name (where Save would then
// overwrite it). Reads only the start of the file and the zip's table of contents.
const fs = require('fs');

// what a real file of each type holds
const PARTS = {
  docx: 'word/document.xml', docm: 'word/document.xml', dotx: 'word/document.xml', dotm: 'word/document.xml',
  xlsx: 'xl/workbook.xml', xlsm: 'xl/workbook.xml', xltx: 'xl/workbook.xml', xltm: 'xl/workbook.xml',
  pptx: 'ppt/presentation.xml', pptm: 'ppt/presentation.xml', potx: 'ppt/presentation.xml', ppsx: 'ppt/presentation.xml',
  odt: 'content.xml', ott: 'content.xml', ods: 'content.xml', ots: 'content.xml', odp: 'content.xml', otp: 'content.xml',
};

/** The names in a zip's central directory, or null when it has none (not a zip, or cut short) */
function zipNames(fd, size) {
  const tail = Math.min(size, 65557);
  const buf = Buffer.alloc(tail);
  fs.readSync(fd, buf, 0, tail, size - tail);
  let eocd = -1;
  for (let i = tail - 22; i >= 0; i--) if (buf.readUInt32LE(i) === 0x06054b50) { eocd = i; break; }
  if (eocd < 0) return null;
  let count = buf.readUInt16LE(eocd + 10);
  let dirSize = buf.readUInt32LE(eocd + 12);
  let dirAt = buf.readUInt32LE(eocd + 16);
  // zip64: the real figures are in its own end record
  if (dirAt === 0xffffffff || count === 0xffff) {
    const loc = eocd - 20;
    if (loc < 0 || buf.readUInt32LE(loc) !== 0x07064b50) return null;
    const at = Number(buf.readBigUInt64LE(loc + 8));
    const rec = Buffer.alloc(56);
    fs.readSync(fd, rec, 0, 56, at);
    if (rec.readUInt32LE(0) !== 0x06064b50) return null;
    count = Number(rec.readBigUInt64LE(32));
    dirSize = Number(rec.readBigUInt64LE(40));
    dirAt = Number(rec.readBigUInt64LE(48));
  }
  if (dirAt + dirSize > size || dirSize > 64 * 1024 * 1024) return null;
  const dir = Buffer.alloc(dirSize);
  fs.readSync(fd, dir, 0, dirSize, dirAt);
  const names = new Set();
  for (let p = 0, n = 0; n < count && p + 46 <= dir.length; n++) {
    if (dir.readUInt32LE(p) !== 0x02014b50) return null;
    const len = dir.readUInt16LE(p + 28);
    const extra = dir.readUInt16LE(p + 30);
    const comment = dir.readUInt16LE(p + 32);
    names.add(dir.toString('utf8', p + 46, p + 46 + len).replace(/\\/g, '/'));
    p += 46 + len + extra + comment;
  }
  return names;
}

/** An encrypted Office file is an OLE compound file holding an EncryptionInfo stream */
function isEncryptedOle(fd, size) {
  const head = Buffer.alloc(8);
  fs.readSync(fd, head, 0, 8, 0);
  if (head.toString('hex') !== 'd0cf11e0a1b11ae1') return null;
  // the stream names are UTF-16 in the directory sectors; a search of the first part is enough
  const n = Math.min(size, 4 * 1024 * 1024);
  const buf = Buffer.alloc(n);
  fs.readSync(fd, buf, 0, n, 0);
  return buf.includes(Buffer.from('EncryptionInfo', 'utf16le'));
}

/**
 * null when the file looks like what its name says; otherwise
 * { problem: 'damaged' | 'locked' | 'older', ext }
 * 'older' is an older binary file (.doc, .xls, .ppt) with a new-style name.
 */
function checkFile(filePath) {
  const ext = String(filePath).toLowerCase().split('.').pop();
  const part = PARTS[ext];
  if (!part) return null;
  let fd;
  try {
    fd = fs.openSync(filePath, 'r');
    const { size } = fs.fstatSync(fd);
    if (size === 0) return null; // an empty file starts a new document
    const ole = size >= 512 ? isEncryptedOle(fd, size) : null;
    if (ole === true) return { problem: 'locked', ext };
    if (ole === false) return { problem: 'older', ext };
    const names = size >= 22 ? zipNames(fd, size) : null;
    if (!names || !names.has(part)) return { problem: 'damaged', ext };
    return null;
  } catch {
    return { problem: 'damaged', ext };
  } finally {
    if (fd !== undefined) try { fs.closeSync(fd); } catch { /* closed */ }
  }
}

module.exports = { checkFile };
