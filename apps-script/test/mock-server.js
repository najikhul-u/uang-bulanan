// Server tiruan Aplikasi web Apps Script untuk menguji app tanpa Google: Code.gs asli dengan stub gas-stub.js.
// Seperti /exec asli: POST /macros/s/<id>/exec membalas 302 ke origin lain (script.googleusercontent.com),
// yang membalas JSON dengan Access-Control-Allow-Origin: *.
// mock.mode: 'json' normal; 'html' balasan halaman HTML yang terbaca (dengan CORS);
// 'login' halaman login Google tanpa CORS (akses deployment bukan "Siapa saja"). mock.delay menahan balasan (ms).
// Untuk browser, arahkan script.google.com dan script.googleusercontent.com ke kedua server ini,
// misalnya Chromium --host-resolver-rules dengan sertifikat buatan sendiri.
const http = require('node:http');
const https = require('node:https');
const {makeEnv} = require('./gas-stub');

function createMock({echoOrigin, tls}) {
  const env = makeEnv();
  const results = new Map();
  let n = 0;
  const mock = {env, secret: env.secret(), mode: 'json', delay: 0, posts: 0};
  const server = h => tls ? https.createServer(tls, h) : http.createServer(h);
  mock.exec = server((req, res) => {
    if (req.method !== 'POST' || !/^\/macros\/s\/[^/?#]+\/exec$/.test(req.url)) { res.writeHead(404); return res.end(); }
    let body = '';
    req.setEncoding('utf8');
    req.on('data', c => body += c);
    req.on('end', () => setTimeout(() => {
      mock.posts++;
      const key = String(++n);
      results.set(key, mock.mode === 'json' ? env.ctx.doPost({postData: {contents: body}}).content : mock.mode);
      res.writeHead(302, {location: echoOrigin + '/macros/echo?user_content_key=' + key, 'access-control-allow-origin': '*'});
      res.end();
    }, mock.delay));
  });
  mock.echo = server((req, res) => {
    const key = new URL(req.url, 'http://x').searchParams.get('user_content_key');
    const out = results.get(key);
    results.delete(key);
    if (req.method !== 'GET' || out === undefined) { res.writeHead(404); return res.end(); }
    if (out === 'html' || out === 'login') {
      res.writeHead(200, {'content-type': 'text/html; charset=utf-8', ...(out === 'html' && {'access-control-allow-origin': '*'})});
      return res.end('<!doctype html><html><head><title>Login - Akun Google</title></head><body>Login</body></html>');
    }
    res.writeHead(200, {'content-type': 'application/json; charset=utf-8', 'access-control-allow-origin': '*'});
    res.end(out);
  });
  return mock;
}

module.exports = {createMock};
