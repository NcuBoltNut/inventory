/**
 * BoltNut 資財管理後端。資料全部存在綁定的 Google 試算表。
 * 1. 把 CLIENT_ID 換成你的 Google OAuth 用戶端 ID
 * 2. 執行一次 setup()
 * 3. 部署為網頁應用程式（執行身分：我；存取權：所有人）
 */
const CLIENT_ID = '455066049916-d4tetee5e6bcqomj5ok483clucupb37a.apps.googleusercontent.com';

// 工作表與欄位。程式依「標題文字」找欄位，所以欄位可以調換順序，但標題不要改。
// 品項按大類分頁：「分類」裡的每個大類各有一個同名分頁，缺少的分頁會自動建立。
const ITEM_FIELDS = { id: '編號', category: '分類', name: '品名', spec: '規格', brand: '品牌', quantity: '總數', unit: '單位', min_quantity: '警戒值', location: '位置', note: '備註', cad: 'CAD連結', archived: '已移除' };
const SHEETS = {
  categories: ['分類', { id: '編號', group_name: '大類', name: '名稱' }],
  loans: ['借用', { id: '編號', item_id: '品項編號', quantity: '數量', returned: '已還', borrower: '借用人', email: '借用人Email', purpose: '用途', due_date: '預計歸還', created_at: '借出時間' }],
  log: ['紀錄', { created_at: '時間', item_id: '品項編號', item: '品項', kind: '類型', delta: '數量', unit: '單位', person: '經手人', email: 'Email', note: '備註' }],
  users: ['使用者', { email: 'Email', name: '姓名', role: '角色' }],
};
const OLD_ITEMS = '庫存'; // 舊版的單一庫存表，第一次執行時搬到分類分頁
const OLD_BACKUP = '庫存（舊）';
const RESERVED = Object.keys(SHEETS).map((key) => SHEETS[key][0]).concat(OLD_ITEMS, OLD_BACKUP);
const NUMBERS = ['id', 'item_id', 'quantity', 'returned', 'min_quantity', 'delta'];
const ADMIN = '幹部';
const PENDING = '待審核'; // 第一次登入的人，幹部改成「社員」或「幹部」後才能使用
const BLOCKED = [PENDING, '停用'];

/* ---------- 入口 ---------- */

function doPost(e) {
  try {
    const request = JSON.parse(e.postData.contents);
    const user = authenticate(request.token);
    migrate();
    const action = ACTIONS[request.action];
    if (!action) throw new AppError('不支援的操作');
    if (action.admin && user.role !== ADMIN) throw new AppError('只有幹部可以執行這個操作', 'forbidden');
    const data = action.write ? withLock(() => action.run(request.data || {}, user)) : action.run(request.data || {}, user);
    return reply({ ok: true, data: data });
  } catch (error) {
    if (!(error instanceof AppError)) console.error(error && error.stack || error);
    return reply({
      ok: false,
      code: error instanceof AppError ? error.code : 'server',
      error: error instanceof AppError ? error.message : '伺服器錯誤，請稍後再試',
    });
  }
}

function reply(body) {
  return ContentService.createTextOutput(JSON.stringify(body)).setMimeType(ContentService.MimeType.JSON);
}

class AppError extends Error {
  constructor(message, code) {
    super(message);
    this.code = code || 'invalid';
  }
}

function withLock(task) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new AppError('系統忙碌中，請再試一次');
  try {
    const result = task();
    SpreadsheetApp.flush();
    return result;
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 登入 ---------- */

// 向 Google 驗證 ID token，再到「使用者」工作表查角色。
// 角色每次都重新讀取，所以移除使用者會立刻生效。
function authenticate(token) {
  if (!token) throw new AppError('請先登入', 'auth');
  const cache = CacheService.getScriptCache();
  const key = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(token)));
  let identity = JSON.parse(cache.get(key) || 'null');
  if (!identity) {
    const response = UrlFetchApp.fetch(
      'https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(token), { muteHttpExceptions: true });
    const claims = response.getResponseCode() === 200 ? JSON.parse(response.getContentText()) : null;
    const left = claims ? Number(claims.exp) - Math.floor(Date.now() / 1000) : 0;
    if (!claims || claims.aud !== CLIENT_ID || String(claims.email_verified) !== 'true' || left <= 0
      || ['accounts.google.com', 'https://accounts.google.com'].indexOf(claims.iss) === -1) {
      throw new AppError('登入已失效，請重新登入', 'auth');
    }
    identity = { email: String(claims.email).toLowerCase(), name: text(claims.name, 40) };
    cache.put(key, JSON.stringify(identity), Math.min(left, 600));
  }
  const email = identity.email;
  const user = findUser(email) || register(identity);
  if (BLOCKED.indexOf(user.role.trim()) !== -1) {
    throw new AppError(user.role.trim() === PENDING
      ? email + ' 已登記，請等幹部開通後再登入'
      : email + ' 已停用，請聯絡幹部', 'denied');
  }
  return { email: email, name: user.name || email, role: user.role.trim() };
}

const findUser = (email) => read('users').find((row) => row.email.trim().toLowerCase() === email);

// 不在名單上的帳號記一列「待審核」。鎖住後再查一次，避免重複寫入。
function register(identity) {
  return withLock(() => {
    const existing = findUser(identity.email);
    if (existing) return existing;
    const user = { email: identity.email, name: identity.name || identity.email, role: PENDING };
    append('users', user);
    return user;
  });
}

/* ---------- 讀寫工作表 ---------- */

// key 是 SHEETS 的鍵，或 { title, fields } 指定某個分類分頁
function tableOf(key) {
  return typeof key === 'string' ? { title: SHEETS[key][0], fields: SHEETS[key][1] } : key;
}

const itemTable = (title) => ({ title: title, fields: ITEM_FIELDS });

const findSheet = (title) => SpreadsheetApp.getActiveSpreadsheet().getSheetByName(title);

function sheetOf(table) {
  const sheet = findSheet(table.title);
  if (!sheet) throw new AppError('找不到工作表「' + table.title + '」，請先執行 setup');
  return sheet;
}

function columns(table, header) {
  const result = {};
  Object.keys(table.fields).forEach((field) => {
    const index = header.indexOf(table.fields[field]);
    if (index === -1) throw new AppError('工作表「' + table.title + '」缺少欄位「' + table.fields[field] + '」');
    result[field] = index;
  });
  return result;
}

function read(key) {
  const table = tableOf(key);
  const values = sheetOf(table).getDataRange().getValues();
  // 舊版庫存表沒有 CAD 欄，搬移時要讀得到
  const fields = Object.keys(table.fields).filter((f) => f !== 'cad' || values[0].indexOf(table.fields[f]) !== -1);
  const col = columns({ title: table.title, fields: fields.reduce((o, f) => { o[f] = table.fields[f]; return o; }, {}) }, values[0]);
  return values.slice(1).map((line, i) => {
    const row = { _row: i + 2 };
    fields.forEach((field) => {
      let value = line[col[field]];
      if (value instanceof Date) {
        value = Utilities.formatDate(value, 'Asia/Taipei', field === 'due_date' ? 'yyyy-MM-dd' : "yyyy-MM-dd'T'HH:mm:ssXXX");
      }
      row[field] = NUMBERS.indexOf(field) === -1 ? String(value) : Number(value) || 0;
    });
    return row;
  }).filter((row) => fields.some((field) => row[field] !== '' && row[field] !== 0));
}

const unique = (list) => list.filter((value, i) => list.indexOf(value) === i);
const groupNames = () => unique(read('categories').filter((c) => c.name && c.group_name).map((c) => c.group_name));

// 所有大類分頁裡的品項。_tab 記住這一列實際在哪個分頁。
function readItems() {
  return groupNames().filter((g) => RESERVED.indexOf(g) === -1 && findSheet(g)).reduce((all, g) => all.concat(
    read(itemTable(g)).map((row) => Object.assign(row, { _tab: g }))), []);
}

// 使用者輸入若以 = + - @ 開頭，試算表會當成公式，所以前面加單引號。
function safe(value) {
  return typeof value === 'string' && /^[=+\-@]/.test(value) ? "'" + value : value;
}

function append(key, record) {
  const table = tableOf(key);
  const sheet = sheetOf(table);
  const header = sheet.getDataRange().getValues()[0];
  const col = columns(table, header);
  const line = header.map(() => '');
  Object.keys(col).forEach((field) => { if (record[field] !== undefined) line[col[field]] = safe(record[field]); });
  sheet.appendRow(line);
}

// 一次寫入多列，搬移資料時逐列寫會很慢
function appendAll(key, records) {
  if (!records.length) return;
  const table = tableOf(key);
  const sheet = sheetOf(table);
  const values = sheet.getDataRange().getValues();
  const col = columns(table, values[0]);
  const lines = records.map((record) => {
    const line = values[0].map(() => '');
    Object.keys(col).forEach((field) => { if (record[field] !== undefined) line[col[field]] = safe(record[field]); });
    return line;
  });
  sheet.getRange(values.length + 1, 1, lines.length, values[0].length).setValues(lines);
}

function update(key, rowNumber, changes) {
  const table = tableOf(key);
  const sheet = sheetOf(table);
  const col = columns(table, sheet.getDataRange().getValues()[0]);
  Object.keys(changes).forEach((field) => {
    sheet.getRange(rowNumber, col[field] + 1).setValue(safe(changes[field]));
  });
}

// 建立工作表：標題列加粗凍結，文字欄位設為純文字避免被自動轉型
function createSheet(table, rows) {
  const names = Object.keys(table.fields);
  const sheet = SpreadsheetApp.getActiveSpreadsheet().insertSheet(table.title);
  const all = [names.map((field) => table.fields[field])].concat(rows);
  names.forEach((field, i) => {
    if (NUMBERS.indexOf(field) === -1) sheet.getRange(1, i + 1, sheet.getMaxRows(), 1).setNumberFormat('@');
  });
  sheet.getRange(1, 1, all.length, names.length).setValues(all);
  sheet.getRange(1, 1, 1, names.length).setFontWeight('bold');
  sheet.setFrozenRows(1);
  return sheet;
}

const missingTabs = () => groupNames().filter((g) => RESERVED.indexOf(g) === -1 && !findSheet(g));

const createTabs = () => missingTabs().forEach((g) => createSheet(itemTable(g), []));

// 舊版「一個分類一個分頁」的表：有「總數」欄但沒有「分類」欄
function categoryTabs() {
  return read('categories').filter((c) => c.name && RESERVED.indexOf(c.name) === -1).reduce((found, c) => {
    [c.name, c.name + '（舊）'].forEach((title) => {
      const sheet = findSheet(title);
      if (!sheet) return;
      const header = sheet.getDataRange().getValues()[0];
      if (header.indexOf(ITEM_FIELDS.quantity) !== -1 && header.indexOf(ITEM_FIELDS.category) === -1) {
        found.push({ sheet: sheet, title: title, category: c.name });
      }
    });
    return found;
  }, []);
}

// 把舊版資料（單一「庫存」表，或各分類的分頁）搬到大類分頁。中途失敗可重跑，不會重複寫入。
function migrate() {
  if (!findSheet(OLD_ITEMS) && !categoryTabs().length) return;
  withLock(() => {
    const single = findSheet(OLD_ITEMS);
    const split = categoryTabs();
    if (!single && !split.length) return;
    // 分類分頁可能和大類同名，先改名讓出名稱
    split.forEach((tab) => {
      if (tab.title === tab.category) { tab.title = tab.category + '（舊）'; tab.sheet.setName(tab.title); }
    });

    let rows = [];
    if (single) {
      rows = read({ title: OLD_ITEMS, fields: ITEM_FIELDS }).filter((r) => r.name);
    }
    const oldFields = Object.assign({}, ITEM_FIELDS);
    delete oldFields.category;
    split.forEach((tab) => {
      const known = rows.map((r) => r.id);
      rows = rows.concat(read({ title: tab.title, fields: oldFields })
        .filter((r) => r.name && (!r.id || known.indexOf(r.id) === -1))
        .map((r) => Object.assign(r, { category: tab.category })));
    });

    const categories = read('categories');
    let categoryId = nextId(categories);
    rows.forEach((row) => {
      row.category = row.category || '未分類';
      if (!categories.some((c) => c.name === row.category)) {
        const added = { id: categoryId++, group_name: '其他', name: row.category };
        append('categories', added);
        categories.push(added);
      }
    });
    createTabs();
    const existing = readItems().map((r) => r.id);
    let id = nextId(rows.concat(existing.map((n) => ({ id: n }))));
    rows.forEach((row) => { if (!row.id) row.id = id++; });
    const order = categories.map((c) => c.name);
    rows.sort((a, b) => order.indexOf(a.category) - order.indexOf(b.category) || a.id - b.id);
    groupNames().forEach((group) => {
      const names = categories.filter((c) => c.group_name === group).map((c) => c.name);
      appendAll(itemTable(group), rows.filter((r) => names.indexOf(r.category) !== -1 && existing.indexOf(r.id) === -1));
    });

    split.forEach((tab) => SpreadsheetApp.getActiveSpreadsheet().deleteSheet(tab.sheet));
    if (single) {
      single.setName(OLD_BACKUP);
      single.hideSheet();
    }
  });
}

const nextId = (rows) => rows.reduce((max, row) => Math.max(max, row.id), 0) + 1;
const round = (n) => Math.round(n * 100) / 100;
const now = () => Utilities.formatDate(new Date(), 'Asia/Taipei', "yyyy-MM-dd'T'HH:mm:ssXXX");
const text = (value, max) => String(value === undefined || value === null ? '' : value).trim().slice(0, max || 200);

function amount(value) {
  const n = Number(value);
  if (value === '' || value === undefined || value === null || !isFinite(n) || n < 0 || n > 1000000) {
    throw new AppError('數量不正確');
  }
  return round(n);
}

function activeItem(id) {
  const item = readItems().find((row) => row.id === Number(id) && !row.archived);
  if (!item || !item.id) throw new AppError('找不到品項，可能已被移除');
  return item;
}

function lentOf(itemId, loans) {
  return round(loans.filter((l) => l.item_id === itemId).reduce((sum, l) => sum + l.quantity - l.returned, 0));
}

function record(user, item, kind, delta, person, note) {
  append('log', {
    created_at: now(), item_id: item.id, item: (item.name + ' ' + item.spec).trim(),
    kind: kind, delta: delta, unit: item.unit, person: person, email: user.email, note: note,
  });
}

/* ---------- 操作 ---------- */

// 直接在試算表新增的列沒有編號，補上後網站才能操作。缺少的分類分頁也在這裡建立。
// 傳入已讀到的品項，沒有要補的就直接回傳，避免每個分頁讀兩次。
function prepare(items) {
  const unnumbered = (row) => !row.id && row.name;
  const names = read('categories').map((c) => c.name);
  const unfiled = (row) => row.name && !row.archived && names.indexOf(row.category) === -1;
  if (!read('categories').some(unnumbered) && !missingTabs().length
    && !items.some(unnumbered) && !items.some(unfiled)) return items;
  withLock(() => {
    let categoryId = nextId(read('categories'));
    read('categories').filter((row) => !row.id && row.name)
      .forEach((row) => update('categories', row._row, { id: categoryId++ }));
    createTabs();
    let id = nextItemId();
    readItems().forEach((row) => {
      if (unnumbered(row)) update(itemTable(row._tab), row._row, { id: id++ });
    });
    // 直接在分頁新增、分類欄空白或還沒登記的列：歸到這個大類
    const categories = read('categories');
    let newId = nextId(categories);
    readItems().filter((row) => row.name && !row.archived && !categories.some((c) => c.name === row.category)).forEach((row) => {
      let category = categories.find((c) => row.category ? c.name === row.category : c.group_name === row._tab);
      if (!category) {
        category = { id: newId++, group_name: row._tab, name: row.category || row._tab };
        append('categories', category);
        categories.push(category);
      }
      if (row.category !== category.name) update(itemTable(row._tab), row._row, { category: category.name });
    });
  });
  return readItems();
}

// 編號跨分頁不重複，借用紀錄裡出現過的編號也不再使用
function nextItemId() {
  return nextId(readItems().concat(read('loans').map((l) => ({ id: l.item_id }))));
}

function load(data, user) {
  const all = prepare(readItems());
  const loans = read('loans');
  const items = all.filter((i) => i.name && !i.archived).map((i) => Object.assign(i, {
    unit: i.unit || '個', lent: lentOf(i.id, loans),
  }));
  const categories = read('categories').filter((c) => c.name);
  const byId = {};
  all.forEach((i) => { byId[i.id] = i; });
  return {
    me: user,
    items: items,
    categories: categories,
    loans: loans.filter((l) => round(l.quantity - l.returned) > 0).map((l) => {
      const item = byId[l.item_id] || { name: '（已刪除的品項）', spec: '', unit: '' };
      return {
        id: l.id, borrower: l.borrower, purpose: l.purpose, due_date: l.due_date,
        outstanding: round(l.quantity - l.returned), name: item.name, spec: item.spec, unit: item.unit,
        mine: l.email.toLowerCase() === user.email,
      };
    }).sort((a, b) => a.due_date.localeCompare(b.due_date)),
    log: read('log').slice(-200).reverse(),
  };
}

function borrow(data, user) {
  const item = activeItem(data.item_id);
  const quantity = amount(data.quantity);
  const due = text(data.due_date, 10);
  if (!quantity) throw new AppError('數量不正確');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(due)) throw new AppError('請填寫預計歸還日');
  const loans = read('loans');
  if (round(item.quantity - lentOf(item.id, loans)) < quantity) throw new AppError('可借數量不足');
  // 社員只能用自己的名字借；幹部可以代登記
  const other = user.role === ADMIN ? text(data.borrower, 40) : '';
  const borrower = other || user.name;
  const purpose = text(data.purpose);
  append('loans', {
    id: nextId(loans), item_id: item.id, quantity: quantity, returned: 0, borrower: borrower,
    email: borrower === user.name ? user.email : '', purpose: purpose, due_date: "'" + due, created_at: now(),
  });
  record(user, item, '借出', quantity, borrower, purpose);
}

function giveBack(data, user) {
  const loan = read('loans').find((l) => l.id === Number(data.id));
  const quantity = amount(data.quantity);
  if (!loan) throw new AppError('找不到這筆借用');
  if (user.role !== ADMIN && loan.email.toLowerCase() !== user.email) {
    throw new AppError('只能歸還自己借的資材', 'forbidden');
  }
  if (!quantity || quantity > round(loan.quantity - loan.returned)) throw new AppError('歸還數量超過未還數量');
  update('loans', loan._row, { returned: round(loan.returned + quantity) });
  const item = readItems().find((i) => i.id === loan.item_id) || { id: loan.item_id, name: '', spec: '', unit: '' };
  record(user, item, '歸還', quantity, loan.borrower, text(data.note));
}

// out 領用、in 入庫、count 盤點（填架上數量，借出中的另外加回）
function stock(data, user) {
  const item = activeItem(data.item_id);
  const value = amount(data.value);
  const kind = data.kind;
  if (['in', 'out', 'count'].indexOf(kind) === -1) throw new AppError('異動類型不正確');
  if (kind !== 'out' && user.role !== ADMIN) throw new AppError('只有幹部可以入庫或盤點', 'forbidden');
  if (kind !== 'count' && !value) throw new AppError('數量不正確');
  const lent = lentOf(item.id, read('loans'));
  if (kind === 'out' && round(item.quantity - lent) < value) throw new AppError('庫存不足');
  const next = round(kind === 'count' ? value + lent : item.quantity + (kind === 'out' ? -value : value));
  update(itemTable(item._tab), item._row, { quantity: next });
  const label = { in: '入庫', out: '領用', count: '盤點' }[kind];
  record(user, item, label, round(next - item.quantity), user.name, text(data.note));
}

const groupOf = (category) => (read('categories').find((c) => c.name === category) || {}).group_name;

// 把一列搬到另一個大類分頁
function moveItem(item, group, changes) {
  append(itemTable(group), Object.assign({}, item, changes));
  sheetOf(itemTable(item._tab)).deleteRow(item._row);
}

// 沒有分類的大類：空分頁刪掉，還有移除紀錄的就改名隱藏備查
function dropTab(group) {
  const sheet = findSheet(group);
  if (!sheet || RESERVED.indexOf(group) !== -1 || groupNames().indexOf(group) !== -1) return;
  if (read(itemTable(group)).length) {
    sheet.setName(group + '（已刪除 ' + Date.now() + '）');
    sheet.hideSheet();
  } else {
    SpreadsheetApp.getActiveSpreadsheet().deleteSheet(sheet);
  }
}

function itemSave(data) {
  const category = text(data.category, 40);
  const fields = {
    category: category, name: text(data.name, 80), spec: text(data.spec, 80),
    brand: text(data.brand, 40), unit: text(data.unit, 10) || '個',
    min_quantity: amount(data.min_quantity || 0), location: text(data.location, 80), note: text(data.note),
    cad: text(data.cad, 500),
  };
  if (!category || !fields.name) throw new AppError('分類和品名必填');
  if (fields.cad && !/^https:\/\//i.test(fields.cad)) throw new AppError('CAD 連結要以 https:// 開頭');
  const group = groupOf(category);
  if (!group) throw new AppError('分類不存在');
  createTabs();
  if (!data.id) {
    fields.id = nextItemId();
    fields.quantity = amount(data.quantity || 0);
    return append(itemTable(group), fields);
  }
  const item = activeItem(data.id);
  if (item._tab === group) return update(itemTable(group), item._row, fields);
  moveItem(item, group, fields);
}

function itemArchive(data) {
  const item = activeItem(data.id);
  if (lentOf(item.id, read('loans')) > 0) throw new AppError('還有未歸還的借用，無法移除');
  update(itemTable(item._tab), item._row, { archived: '是' });
}

function categorySave(data) {
  const name = text(data.name, 40);
  const group = text(data.group_name, 40);
  if (!name || !group) throw new AppError('大類和分類名稱必填');
  // 大類名稱同時是分頁名稱
  if (/[\[\]*?:\/\\]/.test(group) || /^'|'$/.test(group)) throw new AppError('大類名稱不能包含 [ ] * ? : / \\ 或以單引號開頭結尾');
  if (RESERVED.indexOf(group) !== -1) throw new AppError('「' + group + '」是系統使用的名稱');
  const rows = read('categories');
  if (rows.some((c) => c.name === name && c.id !== Number(data.id))) throw new AppError('分類名稱已存在');
  const current = data.id ? rows.find((c) => c.id === Number(data.id)) : null;
  if (data.id && !current) throw new AppError('找不到分類');
  if (groupNames().indexOf(group) === -1 && findSheet(group)) throw new AppError('已經有同名的分頁「' + group + '」');
  if (!current) {
    append('categories', { id: nextId(rows), group_name: group, name: name });
    return createTabs();
  }
  const before = current.group_name;
  const mine = readItems().filter((i) => i.category === current.name);
  update('categories', current._row, { name: name, group_name: group });
  createTabs();
  // 由下往上處理，刪列才不會讓後面的列號跑掉
  mine.sort((a, b) => b._row - a._row).forEach((item) => {
    if (item._tab === group) update(itemTable(group), item._row, { category: name });
    else moveItem(item, group, { category: name });
  });
  if (before !== group) dropTab(before);
}

function categoryDelete(data) {
  const current = read('categories').find((c) => c.id === Number(data.id));
  if (!current) throw new AppError('找不到分類');
  if (readItems().some((i) => i.category === current.name && i.name && !i.archived)) {
    throw new AppError('分類裡還有品項，無法刪除');
  }
  sheetOf(tableOf('categories')).deleteRow(current._row);
  dropTab(current.group_name);
}

const ACTIONS = {
  load: { run: load },
  borrow: { run: borrow, write: true },
  return: { run: giveBack, write: true },
  stock: { run: stock, write: true },
  itemSave: { run: itemSave, write: true, admin: true },
  itemArchive: { run: itemArchive, write: true, admin: true },
  categorySave: { run: categorySave, write: true, admin: true },
  categoryDelete: { run: categoryDelete, write: true, admin: true },
};

/* ---------- 初次建立 ---------- */

// 在 Apps Script 編輯器執行一次。已存在的工作表不會被覆蓋。
function setup() {
  Object.keys(SHEETS).forEach((key) => {
    if (findSheet(SHEETS[key][0])) return;
    let rows = [];
    // Seed.gs（初始清單）是選用的，沒有就建立空表
    if (key === 'categories' && typeof SEED_CATEGORIES !== 'undefined') rows = SEED_CATEGORIES.map((c, i) => [i + 1, c[0], c[1]]);
    if (key === 'users') rows = [[Session.getEffectiveUser().getEmail(), '管理員', ADMIN]];
    createSheet(tableOf(key), rows);
  });
  migrate();
  const empty = !readItems().length;
  createTabs();
  if (empty && typeof SEED_ITEMS !== 'undefined') {
    SEED_ITEMS.forEach((s, i) => append(itemTable(groupOf(s[0])), {
      id: i + 1, category: s[0], name: s[1], spec: s[2], brand: s[3], quantity: s[4], unit: s[5], min_quantity: 0, note: s[6],
    }));
  }
}
