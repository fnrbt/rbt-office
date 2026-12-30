#!/usr/bin/env node
// The record grid (src/GridCore/RecordGrid.fs) in a headless browser: real mouse, keyboard and clipboard.
// What matters most: a change reaches the record it was made on, however the rows have moved since.
//
//   node tools/grid-browser/record-grid.mjs --dist DIST    (environment: PLAYWRIGHT, as tools/xlsx-browser/run.mjs)
import http from 'node:http';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const at = process.argv.indexOf('--dist');
const dist = path.resolve(at > 0 ? process.argv[at + 1] : path.join(path.dirname(fileURLToPath(import.meta.url)), '../../dist'));
const playwright = await import(process.env.PLAYWRIGHT ? pathToFileURL(process.env.PLAYWRIGHT).href : 'playwright');

const page = `<!doctype html><meta charset="utf-8"><body style="margin:0"><div id="host" style="width:700px;height:400px"></div><textarea id="outside"></textarea><script type="module">
import { createRecordGrid } from '/grid-core/RecordGrid.js';
const columns = [{ id: 'name', width: 160, kind: 'text' }, { id: 'stage', width: 120, kind: 'custom' }, { id: 'value', width: 100, kind: 'text' }, { id: 'won', width: 60, kind: 'toggle' }, { id: 'made', width: 120, kind: 'none' }, { id: 'extra', width: 300, kind: 'text' }];
const records = new Map(); let order = []; const log = []; let selection = null; const opened = []; let drawn = 0; const steps = []; const undone = [];
const reset = (count) => { records.clear(); order = []; for (let i = 0; i < count; i++) { const id = 'r' + i; records.set(id, { name: 'Name ' + i, stage: ['Lead', 'Won'][i % 2], value: i * 10, won: false, made: 'day ' + i, extra: { ref: i } }); order.push(id); } };
reset(50);
let grid;
const put = (id, column, value) => { records.set(id, { ...records.get(id), [column]: value }); };
const source = {
  rowCount: () => order.length, rowId: (r) => order[r]?.band ? null : order[r] ?? null, rowIndex: (id) => order.indexOf(id), isBand: (r) => !!order[r]?.band,
  drawBand: (el, r) => { el.textContent = order[r].band; }, columnCount: () => columns.length, columnId: (c) => columns[c].id, columnWidth: (c) => columns[c].width, frozenColumns: () => 1,
  cellVersion: (r, c) => records.get(order[r])?.[columns[c].id], drawCell: (el, r, c) => { drawn++; const v = records.get(order[r])[columns[c].id]; el.textContent = typeof v === 'object' && v ? 'ref ' + v.ref : String(v ?? ''); },
  drawColumnHeader: (el, c) => { el.textContent = columns[c].id; }, drawRowHeader: (el, r) => { el.textContent = r + 1; }, drawCorner: () => {}, drawTail: (el) => { const b = document.createElement('button'); b.id = 'add'; b.dataset.gridAction = ''; b.textContent = '+'; b.onclick = () => log.push({ kind: 'add' }); el.append(b); },
  editorKind: (id, c) => columns.find((x) => x.id === c).kind, editText: (id, c) => String(records.get(id)[c] ?? ''),
  openEditor: (el, id, c, seed, finish) => { const s = document.createElement('select'); for (const o of ['Lead', 'Won', 'Lost']) s.add(new Option(o, o, false, o === records.get(id)[c])); s.id = 'stage-editor'; el.append(s); s.focus(); s.onkeydown = (e) => { if (e.key === 'Enter') { e.preventDefault(); e.stopPropagation(); finish(s.value, 'Enter'); } }; return { commit: () => finish(s.value, ''), cancel: () => finish(undefined, '') }; },
  toggle: (id, c) => { put(id, c, !records.get(id)[c]); grid.Refresh(); }, value: (id, c) => records.get(id)[c], copyText: (id, c) => { const v = records.get(id)[c]; return typeof v === 'object' && v ? 'ref ' + v.ref : String(v ?? ''); },
  change: (changes, kind) => { log.push({ kind, changes }); steps.push(changes.filter((x) => x.rowId).map((x) => [x.rowId, x.columnId, records.get(x.rowId)[x.columnId]])); for (const x of changes) if (x.rowId) put(x.rowId, x.columnId, 'value' in x ? x.value : x.text); grid.Refresh(); },
  undo: () => { for (const [id, c, v] of steps.pop() ?? []) put(id, c, v); grid.Refresh(); }, redo: () => undone.push(1), openRow: (id) => opened.push(id), selectionChanged: (s) => { selection = s; }, columnResized: (id, w) => { columns.find((x) => x.id === id).width = w; log.push({ kind: 'resize', id, w }); },
  contextMenu: (row, column) => { log.push({ kind: 'menu', row, column }); return true; }, rowsShown: (first, last) => { window.shown = [first, last]; } };
grid = createRecordGrid(document.getElementById('host'), source, 36, 36, 60);
Object.assign(window, { grid, records, log, opened, reset: (n) => { reset(n); log.length = 0; steps.length = 0; grid.Refresh(); }, order: () => order, setOrder: (f) => { order = f(order); grid.Refresh(); }, put, sel: () => selection, drawn: () => drawn, val: (id, c) => records.get(id)?.[c] });
window.ready = true;
</script>`;
const types = { '.js': 'text/javascript', '.mjs': 'text/javascript' };
const server = http.createServer((request, response) => {
  const name = decodeURIComponent(new URL(request.url, 'http://x').pathname);
  if (name === '/') { response.setHeader('content-type', 'text/html'); return response.end(page); }
  const file = path.join(dist, path.normalize(name));
  if (!file.startsWith(dist) || !fs.existsSync(file)) { response.statusCode = 404; return response.end(); }
  response.setHeader('content-type', types[path.extname(file)] ?? 'application/octet-stream');
  response.end(fs.readFileSync(file));
}).listen(0);
await new Promise((resolve) => server.once('listening', resolve));
const url = `http://localhost:${server.address().port}`;
const browser = await playwright.chromium.launch({});
const context = await browser.newContext({ viewport: { width: 900, height: 600 } });
await context.grantPermissions(['clipboard-read', 'clipboard-write'], { origin: url });
const tab = await context.newPage();
const errors = [];
tab.on('pageerror', (error) => errors.push(error.message));
await tab.goto(url);
await tab.waitForFunction('window.ready', null, { timeout: 10000 }).catch(() => { console.log('did not start:', errors.join('\n')); process.exit(1); });

let failed = 0;
const equal = (got, want, what) => { if (JSON.stringify(got) !== JSON.stringify(want)) throw new Error(`${what}: got ${JSON.stringify(got)}, want ${JSON.stringify(want)}`); };
const check = async (name, run) => {
  await tab.evaluate(() => { document.querySelector('.rb-grid').scrollTo(0, 0); window.reset(50); });
  errors.length = 0;
  try { await run(); equal(errors, [], 'page errors'); console.log('ok  ', name); }
  catch (error) { failed++; console.log('FAIL', name, '-', error.message.split('\n')[0]); }
};
const X = { name: 100, stage: 280, value: 390, won: 470, made: 560 };
const point = (row, column) => [X[column], 36 + 36 * row + 18];
const click = (row, column, options) => tab.mouse.click(...point(row, column), options);
const drag = async (from, to) => { await tab.mouse.move(...from); await tab.mouse.down(); await tab.mouse.move((from[0] + to[0]) / 2, (from[1] + to[1]) / 2, { steps: 3 }); await tab.mouse.move(...to, { steps: 3 }); await tab.mouse.up(); };
const key = (...keys) => keys.reduce((done, name) => done.then(() => tab.keyboard.press(name)), Promise.resolve());
const val = (id, column) => tab.evaluate(([id, column]) => window.val(id, column), [id, column]);
const selected = () => tab.evaluate(() => window.sel());
const reverse = () => tab.evaluate(() => window.setOrder((order) => [...order].reverse()));

await check('typing replaces a cell and Enter moves down', async () => {
  await click(1, 'name'); await tab.keyboard.type('Acme'); await key('Enter');
  equal(await val('r1', 'name'), 'Acme', 'value'); equal((await selected()).rowId, 'r2', 'active row');
});
await check('double click edits, Escape leaves it, blur saves it', async () => {
  await tab.mouse.dblclick(...point(2, 'value')); await tab.keyboard.type('77'); await key('Escape'); equal(await val('r2', 'value'), 20, 'after Escape');
  await tab.mouse.dblclick(...point(2, 'value')); await tab.keyboard.type('77'); await tab.click('#outside'); equal(await val('r2', 'value'), '77', 'after blur');
  equal((await tab.evaluate(() => window.log)).length, 1, 'changes sent');
});
await check('opening and leaving an editor sends no change', async () => {
  await click(2, 'name'); await key('Enter', 'Enter'); equal((await tab.evaluate(() => window.log)).length, 0, 'changes sent');
});
await check('an edit reaches its record when the rows move while typing', async () => {
  await click(1, 'name'); await tab.keyboard.type('Moved'); await reverse(); await key('Enter');
  equal([await val('r1', 'name'), await val('r48', 'name')], ['Moved', 'Name 48'], 'values');
});
await check('the selection follows its record; a block that is taken apart shrinks to the active cell', async () => {
  await click(3, 'name'); await reverse(); equal((await selected()).rowIds, ['r3'], 'one cell');
  await tab.evaluate(() => window.reset(50)); await drag(point(1, 'name'), point(3, 'value')); equal((await selected()).rowIds, ['r1', 'r2', 'r3'], 'block');
  await tab.evaluate(() => window.setOrder((order) => ['r1', 'r9', 'r2', ...order.filter((id) => !['r1', 'r2', 'r9'].includes(id))]));
  equal((await selected()).rowIds, ['r1'], 'after another record came between'); await key('Delete');
  equal([await val('r9', 'name'), await val('r2', 'name')], ['Name 9', 'Name 2'], 'untouched');
});
await check('copy and paste after a sort lands on the records shown there, stored values kept', async () => {
  await drag(point(0, 'name'), point(1, 'value')); await key('Control+c'); await reverse(); await tab.evaluate(() => document.querySelector('.rb-grid').scrollTo(0, 0));
  await click(0, 'name'); await key('Control+v');
  equal([await val('r49', 'name'), await val('r48', 'name'), await val('r49', 'value'), await val('r47', 'name')], ['Name 0', 'Name 1', 0, 'Name 47'], 'pasted');
  await key('Control+z'); equal([await val('r49', 'name'), await val('r48', 'value')], ['Name 49', 480], 'undone in one step');
});
await check('text from another program pastes as cells and past the end as new rows', async () => {
  await tab.evaluate(() => { window.reset(3); return navigator.clipboard.writeText('A\tLost\n"B ""x"""\tWon\nC\tLead'); });
  await click(1, 'name'); await key('Control+v'); const [{ changes }] = await tab.evaluate(() => window.log);
  equal([await val('r1', 'name'), await val('r2', 'name'), await val('r1', 'stage')], ['A', 'B "x"', 'Lost'], 'rows there');
  equal(changes.filter((c) => c.newRow !== undefined).map((c) => [c.rowId, c.newRow, c.columnId, c.text]), [[null, 0, 'name', 'C'], [null, 0, 'stage', 'Lead']], 'new row');
});
await check('one copied cell fills a selected block; read-only columns are left', async () => {
  await click(0, 'value'); await key('Control+c'); await drag(point(1, 'value'), point(3, 'made')); await key('Control+v');
  equal([await val('r1', 'value'), await val('r3', 'value'), await val('r3', 'made')], [0, 0, 'day 3'], 'values');
});
await check('the fill handle repeats the block', async () => {
  await drag(point(0, 'name'), point(1, 'name')); await drag([60 + 160 - 2, 36 + 72 - 2], point(5, 'name'));
  equal([await val('r2', 'name'), await val('r3', 'name'), await val('r5', 'name'), await val('r6', 'name')], ['Name 0', 'Name 1', 'Name 1', 'Name 6'], 'values');
  equal((await tab.evaluate(() => window.log)).map((entry) => entry.kind), ['fill'], 'one step');
});
await check('Enter and Tab walk inside a block', async () => {
  await drag(point(0, 'name'), point(1, 'stage')); await key('Tab', 'Tab'); const now = await selected();
  equal([now.rowId, now.columnId, now.rowIds.length], ['r1', 'name', 2], 'active cell'); await tab.keyboard.type('In'); await key('Enter'); equal(await val('r1', 'name'), 'In', 'typed there');
});
await check('a host editor and a toggle', async () => {
  await click(4, 'stage'); await key('Enter'); await tab.selectOption('#stage-editor', 'Lost'); await tab.focus('#stage-editor'); await key('Enter'); equal(await val('r4', 'stage'), 'Lost', 'picked');
  await click(4, 'won'); await key('Enter'); equal(await val('r4', 'won'), true, 'toggled');
  await tab.mouse.dblclick(...point(6, 'stage')); await tab.selectOption('#stage-editor', 'Lost'); await click(8, 'name'); equal(await val('r6', 'stage'), 'Lost', 'clicking elsewhere keeps it');
});
await check('bands are drawn across and passed over', async () => {
  await tab.evaluate(() => window.setOrder((order) => [{ band: 'Lead' }, ...order.slice(0, 2), { band: 'Won' }, ...order.slice(2)]));
  await click(2, 'name'); await key('ArrowDown'); equal((await selected()).rowId, 'r2', 'next record'); equal(await tab.locator('.rb-grid-band').allTextContents(), ['Lead', 'Won'], 'bands');
  await drag(point(1, 'name'), point(4, 'name')); await key('Delete'); equal([await val('r0', 'name'), await val('r1', 'name'), await val('r2', 'name')], [null, null, null], 'cleared');
});
await check('space opens the record, a header selects, a menu names its place', async () => {
  await click(2, 'name'); await key(' '); equal(await tab.evaluate(() => window.opened.at(-1)), 'r2', 'opened');
  await tab.mouse.click(X.stage, 18); equal([(await selected()).rowIds.length, (await selected()).columnIds], [50, ['stage']], 'column'); await tab.mouse.click(30, 36 * 3 + 18); equal([(await selected()).rowIds, (await selected()).columnIds.length], [['r2'], 6], 'row');
  await click(5, 'value', { button: 'right' }); equal(await tab.evaluate(() => window.log.at(-1)), { kind: 'menu', row: 'r5', column: 'value' }, 'menu');
});
await check('a column is resized by its edge', async () => {
  await drag([60 + 160 + 120 - 2, 18], [60 + 160 + 180 - 2, 18]); equal((await tab.evaluate(() => window.log.at(-1))), { kind: 'resize', id: 'stage', w: 180 }, 'width');
  await drag([60 + 160 + 180 - 2, 18], [60 + 160 + 120 - 2, 18]);
});
await check('the last header is followed by what the host puts there', async () => {
  await tab.evaluate(() => document.querySelector('.rb-grid').scrollTo(5000, 0)); await tab.click('#add'); equal(await tab.evaluate(() => window.log.at(-1)), { kind: 'add' }, 'pressed');
});
await check('the first column stays when scrolled sideways', async () => {
  await tab.evaluate(() => document.querySelector('.rb-grid').scrollTo(200, 0)); await tab.waitForTimeout(80);
  const left = await tab.evaluate(() => [...document.querySelectorAll('.rb-grid-cell')].find((el) => el.textContent === 'Name 0' && el.style.display !== 'none').getBoundingClientRect().left); equal(left, 60, 'left');
  await click(2, 'name'); equal((await selected()).columnId, 'name', 'click on it');
});
await check('a million rows: the last is reached, few cells are made, scrolling draws only new ones', async () => {
  await tab.evaluate(() => window.reset(1000000)); await click(0, 'name'); await key('Control+ArrowDown'); equal((await selected()).rowId, 'r999999', 'last'); await tab.waitForTimeout(50);
  const box = await tab.evaluate(() => { const cell = [...document.querySelectorAll('.rb-grid-cell')].find((el) => el.textContent === 'Name 999999' && el.style.display !== 'none'); const r = cell.getBoundingClientRect(); return [r.top >= 36, r.bottom <= 400, document.querySelectorAll('.rb-grid-cell').length < 200]; }); equal(box, [true, true, true], 'in view');
  await tab.evaluate(() => { window.reset(1000); document.querySelector('.rb-grid').scrollTo(0, 0); }); await tab.waitForTimeout(80); const before = await tab.evaluate(() => window.drawn()); await tab.evaluate(() => document.querySelector('.rb-grid').scrollBy(0, 36)); await tab.waitForTimeout(80);
  const more = (await tab.evaluate(() => window.drawn())) - before; if (more > 12) throw new Error(`one row further drew ${more} cells`);
});
await check('a cell changed elsewhere is drawn again, the others are not', async () => {
  const before = await tab.evaluate(() => window.drawn()); await tab.evaluate(() => { window.put('r3', 'name', 'From June'); window.grid.Refresh(); });
  equal([(await tab.evaluate(() => window.drawn())) - before, await tab.getByText('From June').count()], [1, 1], 'drawn');
});
if (process.env.SHOT) await tab.screenshot({ path: process.env.SHOT });
await browser.close(); server.close();
console.log(failed ? `${failed} failed` : 'all passed');
process.exit(failed ? 1 : 0);
