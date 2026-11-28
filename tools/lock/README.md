# Private site lock

The public `index.html` is an encrypted copy of the readable page. Visitors see a code screen;
the right code decrypts the page in the browser (AES-256-GCM, key from PBKDF2-SHA256).
The same code must be in the Google Sheet (Settings → `site_code`), or the page can't read or
save anything.

The readable page lives in `src/index.html`, which is **not** committed (see `.gitignore`).

```bash
# recover the readable page to edit it
WR_CODE='your code' node tools/lock/decrypt.js index.html src/index.html
# re-encrypt after editing, or to change the code
WR_CODE='your code' node tools/lock/encrypt.js src/index.html index.html
```

To change the code: re-encrypt with the new code, publish, and put the same code in the sheet.
