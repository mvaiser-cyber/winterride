// Recovers the readable page from the encrypted index.html (for editing).
//   WR_CODE='...' node tools/lock/decrypt.js index.html src/index.html
const fs = require('fs'), { webcrypto: crypto } = require('crypto');
const [, , src, out] = process.argv;
const code = process.env.WR_CODE;
(async () => {
  const m = fs.readFileSync(src, 'utf8').match(/const P=(\{.*?\});/);
  const P = JSON.parse(m[1]), d = s => Buffer.from(s, 'base64');
  const km = await crypto.subtle.importKey('raw', new TextEncoder().encode(code), 'PBKDF2', false, ['deriveKey']);
  const key = await crypto.subtle.deriveKey({ name: 'PBKDF2', salt: d(P.salt), iterations: P.it, hash: 'SHA-256' }, km, { name: 'AES-GCM', length: 256 }, false, ['decrypt']);
  const pt = await crypto.subtle.decrypt({ name: 'AES-GCM', iv: d(P.iv) }, key, d(P.ct));
  fs.writeFileSync(out, Buffer.from(pt));
  console.log('wrote', out);
})().catch(() => { console.error('Wrong code or damaged file.'); process.exit(1); });
