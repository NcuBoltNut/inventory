// 在 Node 裡假裝 Apps Script 服務，讓同一份 Code.gs 可以本機執行。
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const crypto = require('crypto');

// 測試和預覽用的假資料。真正的初始清單 Seed.gs 不放進版本庫。
const SAMPLE = `
const SEED_CATEGORIES = [['傳動', '皮帶輪'], ['耗材', '束帶']];
const SEED_ITEMS = [['皮帶輪', '皮帶輪', '5M 26T', '範例', 6, '個', '']].concat(
  Array.from({ length: 36 }, (_, i) => ['束帶', '範例品項', String(i + 1), '範例', 1, '個', '']));
`;

function createBackend() {
  const sheets = {};
  const plain = (v) => (typeof v === 'string' && v.startsWith("'") ? v.slice(1) : v);
  const makeSheet = (name) => {
    const data = [];
    const put = (r, c, v) => {
      while (data.length < r) data.push([]);
      data[r - 1][c - 1] = plain(v);
    };
    const sheet = {
      data,
      name,
      hidden: false,
      setName: (next) => { delete sheets[sheet.name]; sheet.name = next; sheets[next] = sheet; },
      hideSheet: () => { sheet.hidden = true; },
      getDataRange: () => ({
        getValues: () => {
          const width = Math.max(...data.map((r) => r.length));
          return data.map((r) => Array.from({ length: width }, (_, i) => r[i] ?? ''));
        },
      }),
      getRange: (row, col) => {
        const range = {
          setValue: (v) => put(row, col, v),
          setValues: (values) => values.forEach((line, i) => line.forEach((v, j) => put(row + i, col + j, v))),
          setNumberFormat: () => range,
          setFontWeight: () => range,
        };
        return range;
      },
      appendRow: (line) => data.push(line.map(plain)),
      deleteRow: (n) => data.splice(n - 1, 1),
      getMaxRows: () => 1000,
      setFrozenRows: () => {},
    };
    return sheet;
  };
  const cache = new Map();
  const context = vm.createContext({
    console,
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getSheetByName: (name) => sheets[name] || null,
        insertSheet: (name) => (sheets[name] = makeSheet(name)),
        deleteSheet: (sheet) => { delete sheets[sheet.name]; },
      }),
      flush: () => {},
    },
    Session: { getEffectiveUser: () => ({ getEmail: () => 'admin@test.local' }) },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock: () => {} }) },
    CacheService: { getScriptCache: () => ({ get: (k) => cache.get(k) || null, put: (k, v) => cache.set(k, v) }) },
    ContentService: {
      MimeType: { JSON: 'json' },
      createTextOutput: (body) => ({ body, setMimeType() { return this; } }),
    },
    Utilities: {
      DigestAlgorithm: { SHA_256: 'sha256' },
      computeDigest: (_, value) => crypto.createHash('sha256').update(value).digest(),
      base64Encode: (bytes) => Buffer.from(bytes).toString('base64'),
      formatDate: (date) => new Date(date).toISOString(),
    },
    // 測試用 token："test:<email>"；"bad-aud:<email>" 模擬別的網站發的 token
    UrlFetchApp: {
      fetch: (url) => {
        const [kind, email] = decodeURIComponent(url.split('id_token=')[1]).split(':');
        const valid = kind === 'test' || kind === 'bad-aud';
        return {
          getResponseCode: () => (valid ? 200 : 400),
          getContentText: () => JSON.stringify({
            aud: kind === 'test' ? 'test-client' : 'someone-else', iss: 'https://accounts.google.com',
            exp: Math.floor(Date.now() / 1000) + 3600, email_verified: 'true', email, name: '名字 ' + email,
          }),
        };
      },
    },
  });
  const source = (fs.readFileSync(path.join(__dirname, '..', 'apps-script', 'Code.gs'), 'utf8') + SAMPLE)
    .replace(/const CLIENT_ID = '.*?';/, "const CLIENT_ID = 'test-client';");
  vm.runInContext(source, context);
  context.setup();
  sheets['使用者'].appendRow(['member@test.local', '測試社員', '社員']);
  const post = (body) => JSON.parse(context.doPost({ postData: { contents: body } }).body);
  return {
    sheets,
    insert: (name) => context.SpreadsheetApp.getActiveSpreadsheet().insertSheet(name),
    post,
    call: (email, action, data) => post(JSON.stringify({ token: email.includes(':') ? email : `test:${email}`, action, data })),
  };
}

module.exports = { createBackend };
