// Stub Apps Script di memori untuk menjalankan Code.gs asli di Node (dipakai tes dan server tiruan).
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
    PropertiesService: {getScriptProperties: () => ({getProperty: k => props.has(k) ? props.get(k) : null, setProperty: (k, v) => props.set(k, String(v)), deleteProperty: k => props.delete(k)})},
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

module.exports = {makeEnv, EXEC};
