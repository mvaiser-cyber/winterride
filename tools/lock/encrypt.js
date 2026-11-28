// Encrypts the readable page (src/index.html) into the public index.html.
// The code is read from the WR_CODE environment variable and is never written to disk.
//   WR_CODE='...' node tools/lock/encrypt.js src/index.html index.html
const fs = require('fs'), { webcrypto: crypto } = require('crypto');
const [, , src, out] = process.argv;
const code = process.env.WR_CODE;
if (!code || code.length < 4) { console.error('Set WR_CODE (4+ characters).'); process.exit(1); }
const ITER = 310000;
(async () => {
  const salt = crypto.getRandomValues(new Uint8Array(16)), iv = crypto.getRandomValues(new Uint8Array(12));
  const km = await crypto.subtle.importKey('raw', new TextEncoder().encode(code), 'PBKDF2', false, ['deriveKey']);
  const key = await crypto.subtle.deriveKey({ name: 'PBKDF2', salt, iterations: ITER, hash: 'SHA-256' }, km, { name: 'AES-GCM', length: 256 }, false, ['encrypt']);
  const ct = new Uint8Array(await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, key, new TextEncoder().encode(fs.readFileSync(src, 'utf8'))));
  const b64 = a => Buffer.from(a).toString('base64');
  const tpl = fs.readFileSync(__dirname + '/lock.html', 'utf8');
  fs.writeFileSync(out, tpl.replace('__PAYLOAD__', JSON.stringify({ v: 1, it: ITER, salt: b64(salt), iv: b64(iv), ct: b64(ct) })));
  console.log('wrote', out, fs.statSync(out).size, 'bytes');
})();
