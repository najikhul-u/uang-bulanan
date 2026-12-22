// Jalankan: node --test apps-script/test/code.test.js
const test = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const SRC = fs.readFileSync(path.join(__dirname, '..', 'Code.gs'), 'utf8');
const EXEC = 'https://script.google.com/macros/s/DEPLOY_ID/exec';

function makeEnv(url = EXEC) {
  const sheets = new Map();
  class Sheet {
    constructor(name) { this.name = name; this.cells = []; this.hidden = false; }
    getDataRange() { const v = this.cells.length ? this.cells.map(r => r.slice()) : [['']]; return {getValues: () => v}; }
    clearContents() { this.cells = []; return this; }
    getRange(r, c, nr, nc) {
      const sh = this;
      return {
        setValues(v) {
          assert.strictEqual(v.length, nr);
          v.forEach((row, i) => { assert.strictEqual(row.length, nc); sh.cells[r - 1 + i] = Array.from(row); });
          return this;
        },
        setNumberFormat() { return this; },
      };
    }
    hideSheet() { this.hidden = true; return this; }
    setFrozenRows() { return this; }
  }
  const ss = {
    getSheetByName: n => sheets.get(n) || null,
    insertSheet(n) { const s = new Sheet(n); sheets.set(n, s); return s; },
  };
  const props = new Map();
  const lock = {held: false, tryLock() { if (this.held) return false; this.held = true; return true; }, releaseLock() { this.held = false; }};
  const ui = {
    alerts: [], dialogs: [],
    createMenu() { const m = {addItem: () => m, addToUi: () => m}; return m; },
    alert(msg) { this.alerts.push(msg); },
    showModalDialog(out) { this.dialogs.push(out.html); },
  };
  const html = s => { const o = {html: s, setTitle: () => o, addMetaTag: () => o, setWidth: () => o, setHeight: () => o}; return o; };
  let n = 0;
  const ctx = vm.createContext({
    SpreadsheetApp: {getActiveSpreadsheet: () => ss, getUi: () => ui},
    PropertiesService: {getScriptProperties: () => ({getProperty: k => props.has(k) ? props.get(k) : null, setProperty: (k, v) => props.set(k, String(v))})},
    LockService: {getScriptLock: () => lock},
    ContentService: {
      MimeType: {JSON: 'application/json'},
      createTextOutput: s => { const o = {content: s, setMimeType: m => { o.mime = m; return o; }}; return o; },
    },
    Utilities: {
      getUuid: () => `0000000${++n}-aaaa-4bbb-8ccc-dddddddddddd`,
      formatDate: d => d.toISOString(),
    },
    HtmlService: {createHtmlOutput: html},
    ScriptApp: {getService: () => ({getUrl: () => url})},
  });
  vm.runInContext(SRC, ctx);
  const post = (body, extra = {}) => {
    const out = ctx.doPost({postData: {contents: typeof body === 'string' ? body : JSON.stringify(body)}, ...extra});
    assert.strictEqual(out.mime, 'application/json');
    assert.strictEqual(lock.held, false, 'lock harus dilepas');
    return JSON.parse(out.content);
  };
  const secret = () => { ctx.doGet(); return props.get('SECRET'); };
  const txRows = () => sheets.get('Transaksi').cells;
  return {ctx, sheets, props, lock, ui, post, secret, txRows};
}

const tx = (id, updatedAt, f = {}) => ({id, kind: 'tx', updatedAt, deleted: false, type: 'out', amount: 1000, date: '2026-12-01', ...f});
const byId = recs => Object.fromEntries(recs.map(r => [r.id, r]));

test('merge last-write-wins, seri dimenangkan server', () => {
  const env = makeEnv(); const secret = env.secret();
  env.post({secret, records: [tx('a', 200, {amount: 2})]});
  let r = env.post({secret, records: [tx('a', 150, {amount: 3})]});
  assert.strictEqual(byId(r.records).a.amount, 2, 'versi lebih lama kalah');
  r = env.post({secret, records: [tx('a', 200, {amount: 9})]});
  assert.strictEqual(byId(r.records).a.amount, 2, 'seri: server menang');
  r = env.post({secret, records: [tx('a', 201, {amount: 5})]});
  assert.strictEqual(byId(r.records).a.amount, 5, 'versi lebih baru menang');
  assert.strictEqual(r.ok, true);
  assert.strictEqual(typeof r.serverTime, 'number');
});

test('tombstone lalu undo hapus', () => {
  const env = makeEnv(); const secret = env.secret();
  env.post({secret, records: [tx('a', 100), tx('b', 100)]});
  let r = env.post({secret, records: [{...tx('a', 200), deleted: true}]});
  assert.strictEqual(byId(r.records).a.deleted, true, 'tombstone tetap dikembalikan');
  assert.deepStrictEqual(env.txRows().slice(1).map(x => x[5]), ['b']);
  assert.ok(env.sheets.get('_sinkron').hidden);
  // HP lain yang masih punya versi lama tidak menghidupkan lagi
  r = env.post({secret, records: [tx('a', 100)]});
  assert.strictEqual(byId(r.records).a.deleted, true);
  r = env.post({secret, records: [tx('a', 300)]});
  assert.strictEqual(byId(r.records).a.deleted, false);
  assert.deepStrictEqual(env.txRows().slice(1).map(x => x[5]).sort(), ['a', 'b']);
});

test('union data dua HP yang sebelumnya terpisah', () => {
  const env = makeEnv(); const secret = env.secret();
  env.post({secret, records: [tx('hpA-1', 10), tx('hpA-2', 11), {id: 'target', kind: 'setting', key: 'target', value: 5, updatedAt: 10, deleted: false}]});
  let r = env.post({secret, records: [tx('hpB-1', 12), {id: 'target', kind: 'setting', key: 'target', value: 7, updatedAt: 20, deleted: false}]});
  assert.deepStrictEqual(r.records.map(x => x.id).sort(), ['hpA-1', 'hpA-2', 'hpB-1', 'target']);
  r = env.post({secret, records: []});
  assert.strictEqual(r.records.length, 4);
  assert.strictEqual(byId(r.records).target.value, 7);
});

test('secret salah, kosong, atau lewat query string ditolak tanpa menulis', () => {
  const env = makeEnv(); const secret = env.secret();
  for (const [body, extra] of [
    [{secret: 'salah', records: [tx('x', 1)]}],
    [{records: [tx('x', 1)]}, {parameter: {secret}}],
    ['bukan json'],
  ]) {
    const r = env.post(body, extra);
    assert.strictEqual(r.ok, false);
    assert.match(r.error, /salah|tidak bisa dibaca/);
  }
  assert.strictEqual(env.sheets.size, 0);
  const r = env.post({secret, records: [tx('x', 1), {id: 5, kind: 'tx', updatedAt: 1}]});
  assert.strictEqual(r.ok, false);
  assert.match(r.error, /urutan ke-2/);
  assert.strictEqual(env.sheets.size, 0, 'request tidak valid tidak menulis sebagian');
});

test('sheet Transaksi hanya baris hidup, urut tanggal, aman dari rumus', () => {
  const env = makeEnv(); const secret = env.secret();
  env.post({secret, records: [
    tx('c', 1, {date: '2026-12-03', type: 'sav', amount: 300}),
    tx('a', 1, {date: '2026-12-01', type: 'in', amount: 100, cat: 'Gaji'}),
    {...tx('d', 1, {date: '2026-11-30'}), deleted: true},
    tx('b', 1, {date: '2026-12-02', note: '=IMPORTXML("x")'}),
    {id: 'target', kind: 'setting', key: 'target', value: 1, updatedAt: 1, deleted: false},
  ]});
  const rows = env.txRows();
  assert.deepStrictEqual(rows[0], ['Tanggal', 'Jenis', 'Kategori', 'Jumlah', 'Catatan', 'id', 'diubah']);
  assert.deepStrictEqual(rows.slice(1).map(r => r.slice(0, 6)), [
    ['2026-12-01', 'Masuk', 'Gaji', 100, '', 'a'],
    ['2026-12-02', 'Keluar', '', 1000, '\'=IMPORTXML("x")', 'b'],
    ['2026-12-03', 'Tabung', '', 300, '', 'c'],
  ]);
  // isi asli tetap utuh di data sinkron
  const r = env.post({secret, records: []});
  assert.strictEqual(byId(r.records).b.note, '=IMPORTXML("x")');
});

test('kode sinkron hanya tampil sekali, menu menampilkannya lagi', () => {
  const env = makeEnv();
  assert.strictEqual(env.ctx.tampilkanKodeSinkron(), undefined);
  assert.strictEqual(env.ui.alerts.length, 1, 'menu sebelum deploy dibuka: minta buka link dulu');
  const first = env.ctx.doGet().html;
  const code = EXEC + '#' + env.props.get('SECRET');
  assert.ok(env.props.get('SECRET').length >= 64);
  assert.ok(first.includes(code));
  const second = env.ctx.doGet().html;
  assert.ok(second.includes('Sudah tersambung'));
  assert.ok(!second.includes(env.props.get('SECRET')));
  env.ctx.tampilkanKodeSinkron();
  assert.ok(env.ui.dialogs[0].includes(code));
  assert.strictEqual(env.lock.held, false);
});

test('URL /dev tidak menampilkan kode dan tidak menghabiskan jatah tampil', () => {
  const env = makeEnv('https://script.google.com/macros/s/HEAD_ID/dev');
  const html = env.ctx.doGet().html;
  assert.ok(html.includes('/exec'));
  assert.strictEqual(env.props.get('SECRET'), undefined);
  assert.strictEqual(env.props.get('CODE_SHOWN'), undefined);
});
