/**
 * @OnlyCurrentDoc
 *
 * Sinkron Uang Bulanan: Apps Script yang terikat ke Google Sheet ini, di-deploy sebagai
 * Aplikasi web (Jalankan sebagai: Saya, Akses: Siapa saja).
 *
 * Kontrak untuk klien:
 * - Kode sinkron = "<URL /exec>#<secret>" (dipisah pada '#'); ditempel sekali di tiap HP.
 * - POST ke URL /exec, Content-Type: text/plain (tanpa preflight CORS), body JSON
 *   {secret, records:[...]}. Secret hanya di body, tidak pernah di query string.
 * - Respons: {ok:true, records:[semua record hasil merge, termasuk tombstone], serverTime}
 *   atau {ok:false, error}. Klien mengganti datanya dengan records hasil merge.
 * - Record: {id:string, kind:"tx"|"setting", updatedAt:number(ms), deleted:boolean, ...field}
 *   tx: type "in"|"out"|"sav", amount, date "YYYY-MM-DD", cat?, note?; setting: key, value.
 * - Merge per id: last-write-wins pada updatedAt, seri dimenangkan versi server.
 *   Hapus = tombstone (deleted:true, updatedAt baru). Undo/reset = kirim versi baru record.
 * - Semua record disimpan di sheet tersembunyi "_sinkron"; sheet "Transaksi" hanya tampilan
 *   (ditulis ulang tiap ada perubahan), jadi suntingan manual di sana akan tertimpa.
 */

var SHEET_TX = 'Transaksi';
var SHEET_DATA = '_sinkron';
var TZ = 'Asia/Jakarta';
var JENIS = {in: 'Masuk', out: 'Keluar', sav: 'Tabung'};

function doPost(e) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return json_({ok: false, error: 'Server sedang sibuk. Coba sinkron lagi sebentar.'});
  try {
    var body;
    try {
      body = JSON.parse(e.postData.contents);
    } catch (err) {
      return json_({ok: false, error: 'Data yang dikirim tidak bisa dibaca.'});
    }
    if (!body || typeof body.secret !== 'string' || body.secret !== getSecret_()) {
      return json_({ok: false, error: 'Kode sinkron salah. Tempel ulang kode sinkron dari Google Sheet.'});
    }
    if (!Array.isArray(body.records)) return json_({ok: false, error: 'Format data tidak dikenali.'});
    var incoming = [];
    for (var i = 0; i < body.records.length; i++) {
      var r = clean_(body.records[i]);
      if (!r) return json_({ok: false, error: 'Ada data dengan format tidak dikenali (urutan ke-' + (i + 1) + ').'});
      incoming.push(r);
    }
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var res = merge_(readRecords_(ss), incoming);
    if (res.changed || !ss.getSheetByName(SHEET_TX)) writeRecords_(ss, res.records);
    return json_({ok: true, records: res.records, serverTime: Date.now()});
  } catch (err) {
    return json_({ok: false, error: 'Terjadi kesalahan di server: ' + err.message});
  } finally {
    lock.releaseLock();
  }
}

// Kode sinkron tampil sekali, pada kunjungan pertama ke URL /exec. URL diambil di sini karena
// hanya dalam konteks /exec getUrl() pasti mengembalikan /exec (dari editor/menu bisa /dev).
function doGet() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return page_('Sedang sibuk', '<p>Muat ulang halaman ini sebentar lagi.</p>');
  try {
    var url = ScriptApp.getService().getUrl();
    if (!/\/exec$/.test(url)) {
      return page_('Link salah', '<p>Buka link Aplikasi web yang berakhiran <b>/exec</b> (lihat Terapkan &gt; Kelola deployment).</p>');
    }
    var p = PropertiesService.getScriptProperties();
    p.setProperty('EXEC_URL', url);
    if (p.getProperty('CODE_SHOWN')) {
      return page_('Sudah tersambung', '<p>Untuk melihat kode sinkron lagi, buka Google Sheet-nya lalu pilih menu <b>Uang Bulanan &gt; Tampilkan kode sinkron lagi</b>.</p>');
    }
    p.setProperty('CODE_SHOWN', '1');
    return codePage_(url + '#' + getSecret_(), 'Halaman ini hanya muncul sekali. Untuk melihatnya lagi, buka Google Sheet-nya lalu pilih menu <b>Uang Bulanan &gt; Tampilkan kode sinkron lagi</b>.');
  } finally {
    lock.releaseLock();
  }
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Uang Bulanan')
    .addItem('Tampilkan kode sinkron lagi', 'tampilkanKodeSinkron')
    .addToUi();
}

// Hanya penyunting Sheet yang bisa menjalankan menu ini, jadi kode boleh langsung ditampilkan.
function tampilkanKodeSinkron() {
  var ui = SpreadsheetApp.getUi();
  var url = PropertiesService.getScriptProperties().getProperty('EXEC_URL');
  if (!url) {
    ui.alert('Buka dulu link Aplikasi web (yang berakhiran /exec) sekali di browser, lalu coba lagi.');
    return;
  }
  ui.showModalDialog(codePage_(url + '#' + getSecret_(), '').setWidth(480).setHeight(320), 'Kode sinkron');
}

function getSecret_() {
  var p = PropertiesService.getScriptProperties();
  var s = p.getProperty('SECRET');
  if (!s) {
    s = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
    p.setProperty('SECRET', s);
  }
  return s;
}

function clean_(r) {
  if (!r || typeof r !== 'object' || Array.isArray(r)) return null;
  if (typeof r.id !== 'string' || !r.id || r.id.length > 200) return null;
  if (r.kind !== 'tx' && r.kind !== 'setting') return null;
  if (typeof r.updatedAt !== 'number' || !isFinite(r.updatedAt)) return null;
  var c = JSON.parse(JSON.stringify(r));
  c.deleted = r.deleted === true;
  return c;
}

function merge_(current, incoming) {
  var byId = new Map();
  current.forEach(function (r) { byId.set(r.id, r); });
  var changed = false;
  incoming.forEach(function (r) {
    var cur = byId.get(r.id);
    if (!cur || r.updatedAt > cur.updatedAt) {
      byId.set(r.id, r);
      changed = true;
    }
  });
  return {records: Array.from(byId.values()), changed: changed};
}

function readRecords_(ss) {
  var sh = ss.getSheetByName(SHEET_DATA);
  if (!sh) return [];
  var v = sh.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < v.length; i++) if (v[i][4]) out.push(JSON.parse(v[i][4]));
  return out;
}

function writeRecords_(ss, records) {
  var data = ss.getSheetByName(SHEET_DATA);
  if (!data) {
    data = ss.insertSheet(SHEET_DATA);
    data.hideSheet();
  }
  var rows = [['id', 'kind', 'updatedAt', 'deleted', 'json']].concat(records.map(function (r) {
    return [text_(r.id), r.kind, r.updatedAt, r.deleted, JSON.stringify(r)];
  }));
  data.clearContents();
  data.getRange(1, 1, rows.length, 5).setValues(rows);

  var tx = ss.getSheetByName(SHEET_TX) || ss.insertSheet(SHEET_TX, 0);
  var live = records.filter(function (r) { return r.kind === 'tx' && !r.deleted; });
  live.sort(function (a, b) {
    var da = String(a.date || ''), db = String(b.date || '');
    return da < db ? -1 : da > db ? 1 : a.updatedAt - b.updatedAt;
  });
  var txRows = [['Tanggal', 'Jenis', 'Kategori', 'Jumlah', 'Catatan', 'id', 'diubah']].concat(live.map(function (r) {
    return [text_(r.date), JENIS[r.type] || text_(r.type), text_(r.cat), Number(r.amount) || 0, text_(r.note), text_(r.id),
      Utilities.formatDate(new Date(r.updatedAt), TZ, 'yyyy-MM-dd HH:mm:ss')];
  }));
  tx.clearContents();
  tx.getRange(1, 1, txRows.length, 7).setValues(txRows);
  tx.setFrozenRows(1);
  if (live.length) tx.getRange(2, 4, live.length, 1).setNumberFormat('#,##0');
}

// Teks dari klien tidak boleh dibaca Sheets sebagai rumus.
function text_(s) {
  s = s == null ? '' : String(s);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function esc_(s) {
  return String(s).replace(/[&<>"']/g, function (c) {
    return {'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'}[c];
  });
}

function page_(title, bodyHtml) {
  return HtmlService.createHtmlOutput('<div style="font-family:sans-serif;max-width:560px;margin:16px">' +
      '<h2>' + esc_(title) + '</h2>' + bodyHtml + '</div>')
    .setTitle('Uang Bulanan: ' + title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function codePage_(code, note) {
  return page_('Kode sinkron',
    '<p>Tempel kode ini sekali di setiap HP, di aplikasi Uang Bulanan. Jangan bagikan ke orang lain.</p>' +
    '<textarea id="k" readonly rows="4" style="width:100%;font-family:monospace">' + esc_(code) + '</textarea>' +
    '<p><button onclick="salin()">Salin kode</button> <span id="m"></span></p>' +
    (note ? '<p>' + note + '</p>' : '') +
    '<script>function salin(){var k=document.getElementById("k");k.select();var ok=false;' +
    'try{ok=document.execCommand("copy")}catch(e){}' +
    'document.getElementById("m").textContent=ok?"Tersalin.":"Tekan Ctrl+C untuk menyalin.";}</script>');
}
