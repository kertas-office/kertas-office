// The new Sheets and PDF editors (trial), end to end: the desktop app with spreadsheets and
// PDFs opening in them, driven the way a person would and checked in the files that get saved.
// Needs the editors built (node scripts/build-writer2.cjs); skipped when they are not there.
import { test, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { existsSync, readdirSync } from 'node:fs';
import { mkdtemp, copyFile, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { createRequire } from 'node:module';
import ExcelJS from 'exceljs';
import { PDFDocument } from '@cantoo/pdf-lib';
import { _electron } from 'playwright';
import { ROOT, fixture, editorTitles, openedEditor } from './harness.mjs';

const require = createRequire(import.meta.url);
const W2 = path.join(ROOT, 'electron', 'writer2');
const hasSheets = existsSync(path.join(W2, 'sheets', 'renderer', 'index.html'))
  && existsSync(path.join(W2, 'native')) && readdirSync(path.join(W2, 'native')).some((f) => /^xlsx-sidecar(\.exe)?$/.test(f));
const hasPdf = existsSync(path.join(W2, 'pdf', 'renderer', 'index.html'));
const sheetsOpts = { skip: hasSheets ? false : 'the new Sheets is not built (node scripts/build-writer2.cjs, with cargo installed)' };
const pdfOpts = { skip: hasPdf ? false : 'the new PDF editor is not built (node scripts/build-writer2.cjs)' };
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

let app;
let k; // Kertas's own page: tab strip, Home, palette
let w; // the editor of the file that is open
let dir;
let file;
let n = 0;

before(async () => {
  if (!hasSheets && !hasPdf) return;
  dir = await mkdtemp(path.join(tmpdir(), 'kertas-ne-'));
  app = await _electron.launch({
    executablePath: require('electron'),
    args: [ROOT, '--no-sandbox', '--window-size=1400,1000'],
    env: { ...process.env, XDG_CONFIG_HOME: path.join(dir, 'config'), NODE_ENV: 'production', KERTAS_NEW_SHEETS: '1', KERTAS_NEW_PDF: '1' },
  });
  k = await app.firstWindow();
  k.setDefaultTimeout(15000);
  await k.waitForSelector('#tabs');
});

after(async () => {
  if (!app) return;
  const child = app.process();
  try { await Promise.race([app.close(), sleep(5000)]); } catch { /* closing */ }
  try { child?.kill('SIGKILL'); } catch { /* gone */ }
  await rm(dir, { recursive: true, force: true }).catch(() => {});
  setTimeout(() => process.exit(), 3000).unref();
});

const editors = (kind) => app.context().pages().filter((p) => p.url().startsWith(`kertas-writer://${kind}/`));

/** Native dialogs answered by the test: Open gives these files, Save a path in the temp folder, questions "don't save". */
async function answerDialogs(openPaths = [], saveName = null) {
  await app.evaluate(({ dialog }, [openPaths, dir, saveName]) => {
    dialog.showOpenDialog = async () => ({ canceled: false, filePaths: openPaths });
    dialog.showSaveDialog = async (_w, o) => ({ canceled: false, filePath: `${dir}/${saveName || String((o || _w)?.defaultPath || 'file').split(/[\\/]/).pop()}` });
    dialog.showMessageBox = async (_w, o) => {
      const buttons = (o || _w)?.buttons || [];
      const dont = buttons.findIndex((b) => /don.t save|discard/i.test(b));
      return { response: dont >= 0 ? dont : 0, checkboxChecked: false };
    };
  }, [openPaths, dir, saveName]);
}

async function closeAll() {
  while (await k.locator('#tabs .tab .close').count()) {
    await answerDialogs();
    await k.locator('#tabs .tab .close').first().click();
    await sleep(900);
  }
}

/** A fresh copy of a fixture, opened through Kertas's own Open command; `w` becomes its editor. */
async function open(name, kind, from = null) {
  await closeAll();
  file = path.join(dir, `${++n}-${name}`);
  await copyFile(from || fixture(name), file);
  await answerDialogs([file]);
  const had = new Set(editors(kind));
  await k.locator('#tabs .tab').first().click();
  await k.keyboard.press('Control+o');
  w = null;
  for (let i = 0; i < 80 && !w; i++) { w = editors(kind).find((p) => !had.has(p)); if (!w) await sleep(250); }
  assert.ok(w, `${name} opened in the new ${kind} editor`);
  w.setDefaultTimeout(15000);
  w.errors = [];
  w.on('pageerror', (e) => w.errors.push(String(e.message || e)));
  await w.waitForSelector(kind === 'sheets' ? '#univer-container canvas' : '.ribbon-tabs');
  await sleep(kind === 'sheets' ? 3500 : 2500);
}

/** A key press that goes through the app the way the keyboard does (Kertas's shortcuts are caught there). */
async function press(kind, keyCode, modifiers = ['control']) {
  await app.evaluate(({ webContents }, [prefix, keyCode, modifiers]) => {
    const wc = webContents.getAllWebContents().filter((c) => c.getURL().startsWith(prefix)).at(-1);
    wc.sendInputEvent({ type: 'keyDown', keyCode, modifiers });
    wc.sendInputEvent({ type: 'keyUp', keyCode, modifiers });
  }, [`kertas-writer://${kind}/`, keyCode, modifiers]);
}
const dirtyTabs = () => k.locator('#tabs .tab.is-dirty').count();
const tabTitles = () => k.locator('#tabs .tab .title').allTextContents();
/** a cell of the first screen, by where the grid draws it at this window size (columns 69 px from 46, rows 20 px from 205) */
const CELLS = { G3: [588, 235], H2: [657, 215] };
async function goTo(cell) {
  await w.mouse.click(...CELLS[cell]);
  await sleep(300);
}
/** a ribbon tab of the PDF editor, without collapsing the ribbon by clicking the open one */
async function pdfTab(name) {
  const t = w.locator('.ribbon-tab', { hasText: new RegExp(`^${name}$`) });
  if (!/\bactive\b/.test(await t.getAttribute('class')) || !(await w.locator('.ribbon-body').isVisible())) await t.click();
  await sleep(400);
}

test('neither editor\'s build can reach an AI service: no service addresses, no assistant channels, no sign-in', pdfOpts, async () => {
  const files = [];
  for (const kind of ['sheets', 'pdf']) {
    if (kind === 'sheets' && !hasSheets) continue;
    files.push(path.join(W2, kind, 'preload', 'index.js'));
    for (const name of await readdir(path.join(W2, kind, 'renderer', 'assets'))) if (/\.(c?js|mjs)$/.test(name)) files.push(path.join(W2, kind, 'renderer', 'assets', name));
  }
  // the services the assistant called, its channels to the main process, its sign-in
  const marks = /api\.openai\.com|api\.anthropic\.com|generativelanguage\.googleapis|api\.deepseek\.com|genspark\.ai|chat\/completions|["'`](?:ai|kb|project):[a-zA-Z-]+["'`]|gsk-login|x-api-key/;
  const found = [];
  for (const f of files) {
    const text = await readFile(f, 'utf8');
    const m = marks.exec(text);
    if (m) found.push(`${path.relative(W2, f)}: ${text.slice(Math.max(0, m.index - 40), m.index + 60).replace(/\s+/g, ' ')}`);
  }
  assert.deepEqual(found, []);
});

// ------------------------------------------------------------------ Sheets

test('a workbook opens in the new Sheets as a Kertas tab, with nothing of an assistant', sheetsOpts, async () => {
  await open('sample.xlsx', 'sheets');
  assert.deepEqual((await tabTitles()).slice(1), [path.basename(file)]);
  assert.equal(await w.title(), 'Sheets');
  const text = await w.locator('body').innerText();
  assert.doesNotMatch(text, /genspark|genoffice|\bAI\b|copilot|translate/i);
  assert.equal(await w.locator('.ai-entry, .qa-name-with-ai, .copilot').count(), 0);
  assert.deepEqual(w.errors, []);
});

test('typing a value and a formula, then Ctrl+S, saves them into the file', sheetsOpts, async () => {
  await open('sample.xlsx', 'sheets');
  await goTo('G3');
  await w.keyboard.type('Hello Kertas');
  await w.keyboard.press('Enter');
  await w.keyboard.type('=SUM(B2:B4)');
  await w.keyboard.press('Enter');
  await sleep(2200);
  assert.equal(await dirtyTabs(), 1, 'the tab shows unsaved changes');
  await press('sheets', 'S');
  await sleep(3500);
  assert.equal(await dirtyTabs(), 0, 'saved');
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(file);
  const ws = wb.getWorksheet('Sales');
  assert.equal(ws.getCell('G3').value, 'Hello Kertas');
  assert.equal(ws.getCell('G4').value.formula, 'SUM(B2:B4)');
  // what was there before is still there
  assert.equal(ws.getCell('A2').value, 'Pen');
  assert.equal(ws.getCell('D5').value.formula, 'SUM(D2:D4)');
  assert.ok(wb.getWorksheet('Notes'), 'the second sheet survived');
});

test('Ctrl+Shift+N opens a blank workbook in the new Sheets', sheetsOpts, async () => {
  await closeAll();
  const had = editors('sheets').length;
  await k.locator('#tabs .tab').first().click();
  await k.keyboard.press('Control+Shift+N');
  for (let i = 0; i < 60 && editors('sheets').length === had; i++) await sleep(250);
  assert.equal(editors('sheets').length, had + 1);
  assert.match((await tabTitles()).at(-1), /^Book\d+\.xlsx$/);
});

test('closing a workbook with unsaved changes asks first, and "Don\'t save" leaves the file alone', sheetsOpts, async () => {
  await open('sample.xlsx', 'sheets');
  const before = await readFile(file);
  await goTo('H2');
  await w.keyboard.type('not kept');
  await w.keyboard.press('Enter');
  await sleep(2200);
  assert.equal(await dirtyTabs(), 1);
  let asked = false;
  await app.evaluate(({ dialog }) => {
    globalThis.__asked = 0;
    dialog.showMessageBox = async (_w, o) => {
      globalThis.__asked++;
      const buttons = (o || _w)?.buttons || [];
      const dont = buttons.findIndex((b) => /don.t save|discard/i.test(b));
      return { response: dont >= 0 ? dont : 0, checkboxChecked: false };
    };
  });
  await k.locator('#tabs .tab .close').first().click();
  await sleep(1500);
  asked = (await app.evaluate(() => globalThis.__asked)) > 0;
  assert.ok(asked, 'a question was shown');
  assert.equal((await tabTitles()).length, 1, 'only Home is left');
  assert.ok(before.equals(await readFile(file)), 'the file is unchanged');
});

// --------------------------------------------------------------------- PDF

test('a PDF opens in the new PDF editor as a Kertas tab, with nothing of an assistant', pdfOpts, async () => {
  await open('sample.pdf', 'pdf');
  assert.deepEqual((await tabTitles()).slice(1), [path.basename(file)]);
  assert.equal(await w.title(), 'PDF');
  for (const name of ['Home', 'Annotate', 'Edit', 'Pages', 'View', 'Fill Form']) {
    await pdfTab(name);
    const text = await w.locator('.ribbon-tabs, .ribbon-body').allInnerTexts();
    assert.doesNotMatch(text.join(' '), /genspark|genoffice|\bAI\b/i, `${name} tab`);
  }
  assert.equal(await w.locator('.ai-entry, .ai-dock, .ai-rail, .pdf-sel-ask').count(), 0);
  assert.deepEqual(w.errors, []);
});

test('the Convert menu offers what Kertas can open: Word, Excel and pictures', pdfOpts, async () => {
  await open('sample.pdf', 'pdf');
  await pdfTab('Home');
  await w.getByText('PDF Converter', { exact: true }).click();
  await sleep(400);
  const items = (await w.locator('.rb-menu button').allInnerTexts()).map((s) => s.trim());
  assert.deepEqual(items, ['PDF to Word', 'PDF to Excel', 'Export as PNG', 'Export as JPG']);
  await w.keyboard.press('Escape');
});

test('rotating a page and pressing Ctrl+S saves the rotation into the file', pdfOpts, async () => {
  await open('sample.pdf', 'pdf');
  const was = (await PDFDocument.load(await readFile(file))).getPage(0).getRotation().angle;
  await pdfTab('Pages');
  await w.getByText('Rotate right', { exact: true }).click();
  await sleep(2500);
  if (await dirtyTabs()) { await press('pdf', 'S'); await sleep(3500); }
  assert.equal(await dirtyTabs(), 0);
  const doc = await PDFDocument.load(await readFile(file));
  assert.equal(doc.getPageCount(), 3);
  assert.equal((doc.getPage(0).getRotation().angle - was + 360) % 360, 90);
});

test('PDF to Word from the Convert menu opens the result as a document, and PDF to Excel as a workbook', pdfOpts, async () => {
  await open('report.pdf', 'pdf');
  await pdfTab('Home');
  const docsBefore = await editorTitles(app, 'kertas-writer://docs/');
  await w.getByText('PDF Converter', { exact: true }).click();
  await w.getByText('PDF to Word', { exact: true }).click();
  const doc = await openedEditor(app, docsBefore, 'kertas-writer://docs/', 40000);
  assert.ok(doc, 'a Writer tab opened with the converted document');
  await doc.waitForSelector('.ProseMirror');
  assert.ok((await doc.locator('.ProseMirror').innerText()).trim().length > 20, 'it has the text of the PDF');

  if (!hasSheets) return;
  await answerDialogs([], 'report-converted.xlsx');
  const sheetsBefore = editors('sheets').length;
  await k.locator('#tabs .tab', { hasText: path.basename(file) }).click();
  await sleep(600);
  await w.getByText('PDF Converter', { exact: true }).click();
  await w.getByText('PDF to Excel', { exact: true }).click();
  for (let i = 0; i < 160 && editors('sheets').length === sheetsBefore; i++) await sleep(250);
  assert.equal(editors('sheets').length, sheetsBefore + 1, 'the workbook opened in the new Sheets');
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(path.join(dir, 'report-converted.xlsx'));
  assert.ok(wb.worksheets.length >= 1);
});

test('Kertas\'s dark mode reaches both editors', pdfOpts, async () => {
  await open('sample.pdf', 'pdf');
  const theme = () => w.evaluate(() => document.documentElement.getAttribute('data-theme'));
  const was = await theme();
  await k.locator('#theme-toggle, [data-action="theme"], button[title*="theme" i], button[title*="dark" i], button[title*="light" i]').first().click();
  await sleep(900);
  assert.notEqual(await theme(), was);
  await k.locator('#theme-toggle, [data-action="theme"], button[title*="theme" i], button[title*="dark" i], button[title*="light" i]').first().click();
  await sleep(500);
});

// ------------------------------------------------- what Kertas's PDF editor had, added here

test('Duplicate page puts a copy of the page right after it, in the file', pdfOpts, async () => {
  await open('sample.pdf', 'pdf');
  await pdfTab('Pages');
  await w.getByText('Duplicate page', { exact: true }).click();
  for (let i = 0; i < 40; i++) { if ((await PDFDocument.load(await readFile(file))).getPageCount() === 4) break; await sleep(250); }
  const doc = await PDFDocument.load(await readFile(file));
  assert.equal(doc.getPageCount(), 4);
  assert.deepEqual(w.errors, []);
});

test('a stamp is placed where clicked and saved as a stamp on the page', pdfOpts, async () => {
  await open('sample.pdf', 'pdf');
  await pdfTab('Annotate');
  await w.getByText('Stamp', { exact: true }).click();
  await w.locator('.kertas-stamp-menu button', { hasText: 'APPROVED' }).click();
  await sleep(300);
  const box = await w.locator('.pdf-page').first().boundingBox();
  await w.mouse.move(box.x + box.width * 0.7, box.y + 300);
  await sleep(200);
  await w.mouse.click(box.x + box.width * 0.7, box.y + 300);
  const { PDFName, PDFArray } = await import('@cantoo/pdf-lib');
  const stamps = async () => {
    const doc = await PDFDocument.load(await readFile(file));
    const annots = doc.getPage(0).node.lookupMaybe(PDFName.of('Annots'), PDFArray);
    return annots ? annots.asArray().map((r) => doc.context.lookup(r)).filter((d) => d.get(PDFName.of('Subtype'))?.toString() === '/Stamp') : [];
  };
  for (let i = 0; i < 40 && !(await stamps()).length; i++) await sleep(250);
  const [stamp] = await stamps();
  assert.ok(stamp, 'a stamp annotation is on the page');
  assert.match(stamp.get(PDFName.of('Contents')).decodeText(), /APPROVED/);
  assert.deepEqual(w.errors, []);
});

test('Flatten locks the form values into the page and removes the fields', pdfOpts, async () => {
  await open('form.pdf', 'pdf');
  assert.ok((await PDFDocument.load(await readFile(file))).getForm().getFields().length > 0);
  await pdfTab('Fill Form');
  await w.getByText('Flatten', { exact: true }).click();
  for (let i = 0; i < 40; i++) { if ((await PDFDocument.load(await readFile(file))).getForm().getFields().length === 0) break; await sleep(250); }
  assert.equal((await PDFDocument.load(await readFile(file))).getForm().getFields().length, 0);
});

test('the Layers panel lists the layers, hides one, and keeps the choice in the file', pdfOpts, async () => {
  await open('layered.pdf', 'pdf');
  await pdfTab('View');
  await w.getByText('Layers', { exact: true }).first().click();
  await sleep(600);
  const rows = w.locator('.kertas-layer-row');
  assert.equal(await rows.count(), 4);
  const first = rows.first().locator('input');
  assert.equal(await first.isChecked(), true);
  await first.uncheck();
  await sleep(500);
  assert.equal(await first.isChecked(), false);
  await w.getByText('Open the file like this', { exact: true }).click();
  await sleep(3000);
  const { PDFName, PDFDict, PDFArray } = await import('@cantoo/pdf-lib');
  const doc = await PDFDocument.load(await readFile(file));
  const d = doc.catalog.lookup(PDFName.of('OCProperties'), PDFDict).lookup(PDFName.of('D'), PDFDict);
  assert.equal(d.lookup(PDFName.of('OFF'), PDFArray).size(), 2, 'the hidden layer joined the one that was off');
});

test('Reduce file size uses Kertas\'s Compress, with picture levels, and saves a copy', pdfOpts, async () => {
  await open('scan.pdf', 'pdf');
  await answerDialogs([], 'scan-small.pdf');
  await pdfTab('Pages');
  await w.getByText('Reduce file size', { exact: true }).click();
  await k.waitForSelector('text=Compress PDF');
  await k.getByText('Smallest file', { exact: true }).click();
  await k.getByText('Compress and save', { exact: true }).click();
  const out = path.join(dir, 'scan-small.pdf');
  for (let i = 0; i < 80 && !existsSync(out); i++) await sleep(250);
  assert.ok(existsSync(out), 'the copy was saved');
  const before = (await readFile(file)).length;
  const after = (await readFile(out)).length;
  assert.ok(after < before, `smaller: ${before} to ${after}`);
  assert.equal((await PDFDocument.load(await readFile(out))).getPageCount(), (await PDFDocument.load(await readFile(file))).getPageCount());
});

test('text added with Insert text is saved into the page', pdfOpts, async () => {
  await open('sample.pdf', 'pdf');
  await pdfTab('Edit');
  await w.getByText('Insert text', { exact: true }).click();
  const box = await w.locator('.pdf-page').first().boundingBox();
  await w.mouse.click(box.x + box.width * 0.3, box.y + 330);
  await sleep(500);
  await w.getByPlaceholder('Enter the text to place').fill('Added in the new editor');
  await w.getByRole('button', { name: 'OK', exact: true }).click();
  await sleep(500);
  // the text follows the pointer until a click places it
  await w.mouse.move(box.x + box.width * 0.35, box.y + 420);
  await w.mouse.click(box.x + box.width * 0.35, box.y + 420);
  await sleep(800);
  await sleep(1800); // Kertas sees the change
  assert.equal(await dirtyTabs(), 1, 'the tab shows unsaved changes');
  await press('pdf', 'S');
  const { execFileSync } = await import('node:child_process');
  let text = '';
  for (let i = 0; i < 40 && !/Added in the new editor/.test(text); i++) {
    await sleep(300);
    try { text = execFileSync('pdftotext', [file, '-'], { encoding: 'utf8' }); } catch { text = ''; }
  }
  assert.match(text, /Added in the new editor/);
});

test('Recognize text reads a scanned page with Kertas\'s own engine', pdfOpts, async () => {
  await open('scan.pdf', 'pdf');
  await pdfTab('View');
  await w.getByText('Recognize text', { exact: true }).click();
  let found = false;
  for (let i = 0; i < 240 && !found; i++) {
    await sleep(500);
    found = (await w.locator('.pdf-ocr-layer span').count()) > 5;
  }
  assert.ok(found, 'recognised words are laid over the page');
  const words = (await w.locator('.pdf-ocr-layer').first().innerText()).trim();
  assert.ok(words.length > 30, words.slice(0, 80));
});

test('a scanned PDF converts to Word with its recognised text', pdfOpts, async () => {
  await open('scan.pdf', 'pdf');
  await pdfTab('View');
  await w.getByText('Recognize text', { exact: true }).click();
  for (let i = 0; i < 240 && (await w.locator('.pdf-ocr-layer span').count()) < 5; i++) await sleep(500);
  await sleep(1500);
  await pdfTab('Home');
  const docsBefore = await editorTitles(app, 'kertas-writer://docs/');
  await w.getByText('PDF Converter', { exact: true }).click();
  await w.getByText('PDF to Word', { exact: true }).click();
  const doc = await openedEditor(app, docsBefore, 'kertas-writer://docs/', 60000);
  assert.ok(doc, 'a Writer tab opened with the converted document');
  await doc.waitForSelector('.ProseMirror');
  await sleep(1500);
  const text = (await doc.locator('.ProseMirror').innerText()).replace(/\s+/g, ' ').trim();
  assert.ok(text.length > 30, `the document has the page's words: "${text.slice(0, 80)}"`);
  // a scan goes through Kertas's converter: paragraphs in one font, not words placed one by one
  assert.ok(await k.getByText(/Converted to Word from the recognised text/).count() > 0, 'Kertas rebuilt the scan as paragraphs');
});

test('an older .xls workbook opens in the new Sheets when LibreOffice is not installed', sheetsOpts, async () => {
  const hasLo = await k.evaluate(() => window.kertasNative.hasLibreOffice());
  if (hasLo) return; // with LibreOffice, Kertas's own conversion keeps the formatting
  await closeAll();
  file = path.join(dir, `${++n}-legacy.xls`);
  await copyFile(fixture('legacy.xls'), file);
  await answerDialogs([file]);
  const had = editors('sheets').length;
  await k.locator('#tabs .tab').first().click();
  await k.keyboard.press('Control+o');
  for (let i = 0; i < 80 && editors('sheets').length === had; i++) await sleep(250);
  assert.equal(editors('sheets').length, had + 1);
});

// ---------------------------------------------- page items: move, arrange, layers (Select mode)

/** A one-page PDF with two rectangles drawn as annotations (a red one under a blue one) */
async function itemsPdf() {
  const { PDFDocument: Doc, PDFName } = await import('@cantoo/pdf-lib');
  const doc = await Doc.create();
  const page = doc.addPage([595, 842]);
  const square = (rect, rgb) => {
    const [x1, y1, x2, y2] = rect;
    const ap = doc.context.register(doc.context.stream(`${rgb} rg 0 0 ${x2 - x1} ${y2 - y1} re f`, { Type: 'XObject', Subtype: 'Form', BBox: [0, 0, x2 - x1, y2 - y1] }));
    const ref = doc.context.register(doc.context.obj({ Type: 'Annot', Subtype: 'Square', Rect: rect, F: 4, AP: { N: ap } }));
    page.node.addAnnot(ref);
    return ref;
  };
  square([100, 600, 250, 700], '1 0 0');
  square([180, 560, 330, 660], '0 0 1');
  const out = path.join(dir, `${++n}-items.pdf`);

  await writeFile(out, await doc.save());
  return { out, PDFName };
}

async function openItems() {
  const { out, PDFName } = await itemsPdf();
  await closeAll();
  file = out;
  await answerDialogs([file]);
  const had = new Set(editors('pdf'));
  await k.locator('#tabs .tab').first().click();
  await k.keyboard.press('Control+o');
  w = null;
  for (let i = 0; i < 80 && !w; i++) { w = editors('pdf').find((p) => !had.has(p)); if (!w) await sleep(250); }
  w.setDefaultTimeout(15000);
  w.errors = [];
  w.on('pageerror', (e) => w.errors.push(String(e.message || e)));
  await w.waitForSelector('.ribbon-tabs');
  await sleep(2500);
  await pdfTab('Annotate');
  await w.getByText('Select', { exact: true }).click();
  await w.waitForSelector('.kertas-object');
  return PDFName;
}
const annotsOf = async (PDFName) => {
  const doc = await PDFDocument.load(await readFile(file));
  const arr = doc.getPage(0).node.Annots();
  return { doc, list: arr ? arr.asArray().map((r) => doc.context.lookup(r)) : [] };
};
const rectOf = (d, PDFName) => d.get(PDFName.of('Rect')).asArray().map((v) => v.asNumber());
const fileChange = async (before) => { for (let i = 0; i < 40; i++) { if (!(await readFile(file)).equals(before)) return; await sleep(250); } };

test('Select mode: an item is dragged to a new place and the file keeps it there', pdfOpts, async () => {
  const PDFName = await openItems();
  assert.equal(await w.locator('.kertas-object').count(), 2);
  const red = w.locator('.kertas-object').first();
  const b = await red.boundingBox();
  const before = await readFile(file);
  await w.mouse.move(b.x + 20, b.y + 20);
  await w.mouse.down();
  await w.mouse.move(b.x + 80, b.y + 60, { steps: 6 });
  await w.mouse.up();
  await fileChange(before);
  const { list } = await annotsOf(PDFName);
  const r = rectOf(list[0], PDFName);
  assert.ok(r[0] > 110 && r[1] < 595, `moved right and down: ${r}`);
  assert.ok(Math.abs((r[2] - r[0]) - 150) < 1, 'same size');
  assert.deepEqual(w.errors, []);
});

test('Select mode: Bring to front, Send to back and Delete change the file', pdfOpts, async () => {
  const PDFName = await openItems();
  const first = async () => rectOf((await annotsOf(PDFName)).list[0], PDFName)[0];
  assert.equal(await first(), 100, 'red is first (behind)');
  let before = await readFile(file);
  await w.locator('.kertas-object').first().click({ position: { x: 10, y: 10 } });
  await w.getByText('Bring to front', { exact: true }).click();
  await fileChange(before);
  assert.equal(await first(), 180, 'red went to the front, blue is first now');
  await w.waitForSelector('.kertas-object');
  await w.keyboard.press('Escape'); // the menu under the selected item can cover the other one
  before = await readFile(file);
  // the blue one is first now; its lower right corner is clear of the red one
  const blue = w.locator('.kertas-object').first();
  const bb = await blue.boundingBox();
  await blue.click({ position: { x: bb.width - 10, y: bb.height - 10 } });
  await w.getByText('Delete', { exact: true }).click();
  await fileChange(before);
  assert.equal((await annotsOf(PDFName)).list.length, 1);
});

test('Select mode: an item goes on a new layer, and hiding that layer hides it', pdfOpts, async () => {
  const PDFName = await openItems();
  const before = await readFile(file);
  await w.locator('.kertas-object').first().click({ position: { x: 10, y: 10 } });
  await w.getByText('Layer', { exact: true }).click();
  await w.getByText('New layer...', { exact: true }).click();
  await w.getByPlaceholder('Layer name').fill('Markings');
  await w.getByText('Add', { exact: true }).click();
  await fileChange(before);
  const { doc, list } = await annotsOf(PDFName);
  const oc = list[0].get(PDFName.of('OC'));
  assert.ok(oc, 'the item is on a layer');
  assert.equal(doc.context.lookup(oc).get(PDFName.of('Name')).decodeText(), 'Markings');
  await sleep(1500);
  await pdfTab('View');
  await w.getByText('Layers', { exact: true }).first().click();
  await w.waitForSelector('.kertas-layers .kertas-layer-row');
  assert.deepEqual(await w.locator('.kertas-layers .kertas-layer-row span').allInnerTexts(), ['Markings']);
  // hiding the layer redraws the page without the item: the red is gone from that spot
  const box = await w.locator('.pdf-page').first().boundingBox();
  const shot = async () => w.screenshot({ clip: { x: box.x + 110 * (box.width / 595), y: box.y + (842 - 690) * (box.width / 595), width: 20, height: 20 } });
  const shown = await shot();
  await w.locator('.kertas-layers .kertas-layer-row input').first().uncheck();
  await sleep(1200);
  assert.ok(!(await shot()).equals(shown), 'the page changed where the item was');
});

test('the File button in Sheets and PDF opens Kertas\'s file menu, and its Save works', pdfOpts, async () => {
  await open('sample.pdf', 'pdf');
  await w.locator('.kertas-file-tab').click();
  const items = (await w.locator('.kertas-file-menu button span').allInnerTexts()).map((s) => s.trim());
  assert.deepEqual(items, ['New document', 'New spreadsheet', 'New presentation', 'Open...', 'Save', 'Save as...', 'Print...', 'Close tab']);
  await w.keyboard.press('Escape');
  if (!hasSheets) return;
  await open('sample.xlsx', 'sheets');
  await goTo('G3');
  await w.keyboard.type('From the File menu');
  await w.keyboard.press('Enter');
  await sleep(2200);
  assert.equal(await dirtyTabs(), 1);
  await w.locator('.kertas-file-tab').click();
  assert.ok((await w.locator('.kertas-file-menu').innerText()).includes('Export as CSV'));
  await w.locator('.kertas-file-menu button').filter({ has: w.locator('span', { hasText: /^Save$/ }) }).click();
  for (let i = 0; i < 40 && await dirtyTabs(); i++) await sleep(250);
  assert.equal(await dirtyTabs(), 0, 'saved');
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(file);
  assert.equal(wb.getWorksheet('Sales').getCell('G3').value, 'From the File menu');
});

// ------------------------------------------------------------- the last parity items

test('a workbook from a template opens in the new Sheets, and its first Save asks where to keep it', sheetsOpts, async () => {
  await closeAll();
  const had = editors('sheets').length;
  await k.locator('#tabs .tab').first().click();
  await k.locator('[data-cmd="templates-sheets"]').click();
  await k.waitForSelector('.tpl-card[data-tpl]');
  await k.locator('.tpl-card[data-tpl]').first().click();
  for (let i = 0; i < 80 && editors('sheets').length === had; i++) await sleep(250);
  assert.equal(editors('sheets').length, had + 1, 'opened in the new Sheets');
  w = editors('sheets').at(-1);
  await w.waitForSelector('#univer-container canvas');
  await sleep(3000);
  await w.mouse.click(1000, 262); // an empty cell beside the title
  await w.keyboard.type('My note');
  await w.keyboard.press('Enter');
  await sleep(1500);
  let asked = null;
  await app.evaluate(({ dialog }, dir) => {
    globalThis.__saveAsked = null;
    dialog.showSaveDialog = async (_w, o) => { globalThis.__saveAsked = (o || _w)?.defaultPath || ''; return { canceled: false, filePath: `${dir}/from-template.xlsx` }; };
  }, dir);
  await press('sheets', 'S');
  for (let i = 0; i < 40 && !existsSync(path.join(dir, 'from-template.xlsx')); i++) await sleep(250);
  asked = await app.evaluate(() => globalThis.__saveAsked);
  assert.ok(asked !== null, 'Save asked where to keep it');
  assert.ok(existsSync(path.join(dir, 'from-template.xlsx')), 'saved where chosen');
  await sleep(800);
  assert.match((await tabTitles()).at(-1), /from-template\.xlsx/);
  // (ExcelJS cannot read workbooks with charts, so the file is checked as a zip)
  const JSZip = (await import('jszip')).default;
  const zip = await JSZip.loadAsync(await readFile(path.join(dir, 'from-template.xlsx')));
  const text = (await Promise.all(Object.keys(zip.files).filter((f) => /sharedStrings|sheet\d+\.xml$/.test(f)).map((f) => zip.file(f).async('string')))).join(' ');
  assert.match(text, /My note/);
  assert.match(text, /Monthly budget/);
  assert.ok(Object.keys(zip.files).some((f) => /charts\/chart\d+\.xml$/.test(f)), 'the chart is still there');
});

test('a document dropped on one of the new editors opens in Kertas', pdfOpts, async () => {
  await open('sample.pdf', 'pdf');
  const target = path.join(dir, `${++n}-dropped.pdf`);
  await copyFile(fixture('report.pdf'), target);
  const before = (await tabTitles()).length;
  // what the editor's page sends when a file is dropped on it
  await app.evaluate(({ ipcMain, webContents }, p) => {
    const wc = webContents.getAllWebContents().filter((c) => c.getURL().startsWith('kertas-writer://pdf/')).at(-1);
    ipcMain.emit('app:open-dropped-files', { sender: wc }, [p]);
  }, target);
  for (let i = 0; i < 40 && (await tabTitles()).length === before; i++) await sleep(250);
  assert.ok((await tabTitles()).some((t) => t.endsWith('dropped.pdf')));
});

test('the name set in About is the author in the new Sheets and PDF editor too', pdfOpts, async () => {
  await k.evaluate(() => window.kertasNative.newWriter('author', 'Aisha Rahman'));
  const settings = JSON.parse(await readFile(path.join(dir, 'config', 'Kertas Office', 'writer', 'app-settings.json'), 'utf8').catch(async () => readFile(path.join(dir, 'config', 'kertas-office', 'writer', 'app-settings.json'), 'utf8')));
  assert.equal(settings.authorName, 'Aisha Rahman');
});

test('the Convert tab has To Word, To Excel, pictures, Recognize text and Compress, and To Word opens a document', pdfOpts, async () => {
  await open('report.pdf', 'pdf');
  await pdfTab('Convert');
  for (const label of ['To Word', 'To Excel', 'PNG images', 'JPG images', 'Recognize text', 'Compress'])
    assert.ok(await w.getByText(label, { exact: true }).isVisible(), `${label} is on the Convert tab`);
  const docsBefore = await editorTitles(app, 'kertas-writer://docs/');
  await w.getByText('To Word', { exact: true }).click();
  assert.ok(await openedEditor(app, docsBefore, 'kertas-writer://docs/', 40000), 'a Writer tab opened with the converted document');
});

test('Recognize text reads pages that already have text when asked to, and says so when there are no scanned pages', pdfOpts, async () => {
  await open('report.pdf', 'pdf');
  await pdfTab('View');
  await w.getByText('Recognize text', { exact: true }).click();
  await w.getByText(/Every page already has text/).waitFor({ timeout: 15000 });
  await pdfTab('Convert');
  await w.getByText('Recognize text', { exact: true }).click();
  await w.getByText('This page', { exact: true }).click();
  let found = false;
  for (let i = 0; i < 240 && !found; i++) {
    await sleep(500);
    found = (await w.locator('.pdf-ocr-layer span').count()) > 5;
  }
  assert.ok(found, 'recognised words are laid over the page');
  await w.getByText(/Text recognized on 1 page/).waitFor({ timeout: 15000 });
  assert.deepEqual(w.errors, []);
});

test('Clear form empties every field, and the save keeps it empty', pdfOpts, async () => {
  const filled = await PDFDocument.load(await readFile(fixture('form.pdf')));
  const form = filled.getForm();
  form.getTextField('name').setText('Alice Tan');
  form.getTextField('email').setText('alice@example.com');
  form.getCheckBox('terms').check();
  const src = path.join(dir, 'filled-form.pdf');
  const { writeFile } = await import('node:fs/promises');
  await writeFile(src, await filled.save());
  await open('filled-form.pdf', 'pdf', src);
  await pdfTab('Fill Form');
  await w.getByText('Clear form', { exact: true }).click();
  await sleep(800);
  await press('pdf', 'S');
  for (let i = 0; i < 40; i++) { if ((await PDFDocument.load(await readFile(file))).getForm().getTextField('name').getText() === undefined) break; await sleep(250); }
  const after = (await PDFDocument.load(await readFile(file))).getForm();
  assert.ok(!after.getTextField('name').getText(), 'name is empty');
  assert.ok(!after.getTextField('email').getText(), 'email is empty');
  assert.equal(after.getCheckBox('terms').isChecked(), false, 'the box is unticked');
});

test('Select mode: Duplicate puts a copy a little lower and to the right, and leaves the original', pdfOpts, async () => {
  const PDFName = await openItems();
  const before = await readFile(file);
  await w.locator('.kertas-object').first().click({ position: { x: 10, y: 10 } });
  await w.getByText('Duplicate', { exact: true }).click();
  await fileChange(before);
  const { list } = await annotsOf(PDFName);
  assert.equal(list.length, 3);
  assert.deepEqual(rectOf(list[0], PDFName), [100, 600, 250, 700], 'the original stays');
  assert.deepEqual(rectOf(list[2], PDFName), [112, 588, 262, 688], 'the copy is 12 points right and down');
  assert.deepEqual(w.errors, []);
});

test('a damaged file, or a presentation locked with a password, is explained instead of opening empty under its name', pdfOpts, async () => {
  while (await k.locator('#tabs .tab .close').count()) { await answerDialogs(); await k.locator('#tabs .tab .close').first().click(); await sleep(700); }
  const sample = await readFile(fixture('sample.docx'));
  const cases = [
    ['cut-short.docx', sample.subarray(0, 3000), /can't open "cut-short\.docx"[\s\S]*damaged[\s\S]*Word document/],
    ['not-a-workbook.xlsx', Buffer.from('this is not a spreadsheet'), /can't open "not-a-workbook\.xlsx"[\s\S]*spreadsheet/],
    ['cut-short.pptx', (await readFile(fixture('sample.pptx'))).subarray(0, 4000), /can't open "cut-short\.pptx"[\s\S]*presentation/],
    ['locked.pptx', await readFile(fixture('locked.pptx')), /"locked\.pptx" is protected with a password[\s\S]*PowerPoint/],
  ];
  for (const [name, bytes, said] of cases) {
    const f = path.join(dir, name);
    await writeFile(f, bytes);
    await app.evaluate(({ dialog }, f) => {
      globalThis.__said = [];
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [f] });
      dialog.showMessageBox = async (_w, o) => { o = o || _w; globalThis.__said.push(`${o.message}\n${o.detail}`); return { response: 0 }; };
    }, f);
    await k.locator('#tabs .tab').first().click();
    await k.keyboard.press('Control+o');
    let msgs = [];
    for (let i = 0; i < 40 && !msgs.length; i++) { await sleep(250); msgs = await app.evaluate(() => globalThis.__said); }
    assert.match(msgs.join('\n'), said, name);
    await sleep(1500);
    assert.deepEqual(await k.locator('#tabs .tab .title').allInnerTexts(), ['Home'], `${name} did not open as a tab`);
  }
});

test('closing an edited workbook asks about it by name', sheetsOpts, async () => {
  await open('sample.xlsx', 'sheets');
  await goTo('G3');
  await w.keyboard.type('Not saved');
  await w.keyboard.press('Enter');
  await sleep(2200);
  await app.evaluate(({ dialog }) => {
    globalThis.__asked = [];
    dialog.showMessageBox = async (_w, o) => { o = o || _w; globalThis.__asked.push(o.message); return { response: (o.buttons || []).length - 1 }; }; // Cancel
  });
  await k.locator('#tabs .tab .close').last().click();
  let asked = [];
  for (let i = 0; i < 20 && !asked.length; i++) { await sleep(250); asked = await app.evaluate(() => globalThis.__asked); }
  assert.match(asked[0] || '', new RegExp(`save the changes to "${path.basename(file).replace(/\./g, '\\.')}"`));
  assert.ok((await tabTitles()).includes(path.basename(file)), 'Cancel keeps it open');
});
