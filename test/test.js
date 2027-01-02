const assert = require('assert');
const { createBackend } = require('./fake');

const b = createBackend();
const admin = 'admin@test.local';
const member = 'member@test.local';
const ok = (email, action, data) => {
  const r = b.call(email, action, data);
  assert.ok(r.ok, `${action}: ${r.error}`);
  return r.data;
};
const no = (email, action, data, code = 'invalid') => {
  const r = b.call(email, action, data);
  assert.strictEqual(r.ok, false, `${action} 應該失敗`);
  assert.strictEqual(r.code, code, `${action}: ${r.error}`);
};
const item = (id) => ok(admin, 'load').items.find((i) => i.id === id);

// 登入
assert.strictEqual(b.post(JSON.stringify({ action: 'load' })).code, 'auth');
no('garbage:x', 'load', {}, 'auth');
no(`bad-aud:${admin}`, 'load', {}, 'auth');
no('stranger@test.local', 'load', {}, 'denied');
no('stranger@test.local', 'borrow', { item_id: 1, quantity: 1, due_date: '2026-01-01' }, 'denied');
const users = b.sheets['使用者'].data;
const rows = users.filter((r) => r[0] === 'stranger@test.local');
assert.deepStrictEqual(rows.map((r) => [r[1], r[2]]), [['名字 stranger@test.local', '待審核']]);
rows[0][2] = '社員';
assert.strictEqual(ok('stranger@test.local', 'load').me.role, '社員');
rows[0][2] = '停用';
no('stranger@test.local', 'load', {}, 'denied');
assert.strictEqual(ok(admin, 'load').items.length, 37);

// 權限
no(member, 'itemArchive', { id: 1 }, 'forbidden');
no(member, 'categorySave', { group_name: 'a', name: 'b' }, 'forbidden');
no(member, 'stock', { item_id: 1, kind: 'count', value: 99 }, 'forbidden');

// 借用與歸還
ok(member, 'borrow', { item_id: 1, quantity: 2, borrower: '冒名', due_date: '2026-01-01' });
let loan = ok(member, 'load').loans[0];
assert.strictEqual(loan.borrower, '測試社員');
assert.strictEqual(loan.mine, true);
assert.strictEqual(item(1).lent, 2);
no(member, 'borrow', { item_id: 1, quantity: 5, due_date: '2026-01-01' });
no(member, 'stock', { item_id: 1, kind: 'out', value: 5 });
no(admin, 'itemArchive', { id: 1 });
ok(admin, 'borrow', { item_id: 2, quantity: 1, borrower: '學弟', due_date: '2026-02-01' });
const others = ok(member, 'load').loans.find((l) => l.borrower === '學弟');
no(member, 'return', { id: others.id, quantity: 1 }, 'forbidden');
no(member, 'return', { id: loan.id, quantity: 3 });
ok(member, 'return', { id: loan.id, quantity: 1 });
assert.strictEqual(item(1).lent, 1);

// 盤點填架上數量，借出中的要加回
ok(admin, 'stock', { item_id: 1, kind: 'count', value: 5 });
assert.strictEqual(item(1).quantity, 6);
ok(member, 'stock', { item_id: 1, kind: 'out', value: 5 });
assert.strictEqual(item(1).quantity, 1);

// 品項與分類
ok(admin, 'categorySave', { group_name: '工具', name: '手工具' });
no(admin, 'categorySave', { group_name: '工具', name: '手工具' });
ok(admin, 'itemSave', { category: '手工具', name: '=1+1', quantity: 2 });
assert.ok(ok(admin, 'load').items.some((i) => i.name === '=1+1'));
const cat = ok(admin, 'load').categories.find((c) => c.name === '手工具');
no(admin, 'categoryDelete', { id: cat.id });
ok(admin, 'categorySave', { id: cat.id, group_name: '工具', name: '扳手' });
assert.ok(ok(admin, 'load').items.some((i) => i.category === '扳手'));

// 直接在大類分頁加一列（沒有編號、沒填分類）
const add = (sheet, values) => {
  const header = sheet.data[0];
  sheet.appendRow(header.map((h) => values[h] ?? ''));
};
add(b.sheets['耗材'], { 品名: '手動新增', 總數: '7', 單位: '個' });
const manual = ok(admin, 'load').items.find((i) => i.name === '手動新增');
assert.ok(manual.id > 0 && manual.quantity === 7 && manual.category === '束帶');
add(b.sheets['耗材'], { 分類: '膠帶', 品名: '布膠帶', 總數: '2' });
assert.strictEqual(ok(admin, 'load').categories.find((c) => c.name === '膠帶').group_name, '耗材');

// 大類分頁：建立、分類改名、換大類、刪除
assert.ok(b.sheets['工具'] && b.sheets['傳動'] && !b.sheets['扳手'] && !b.sheets['皮帶輪']);
const moved = ok(admin, 'load').items.find((i) => i.name === '=1+1');
ok(admin, 'itemSave', { id: moved.id, category: '皮帶輪', name: '搬家', cad: 'https://example.com/a.step' });
let after = ok(admin, 'load').items.find((i) => i.id === moved.id);
assert.deepStrictEqual([after.category, after._tab, after.quantity, after.cad], ['皮帶輪', '傳動', 2, 'https://example.com/a.step']);
assert.strictEqual(b.sheets['工具'].data.length, 1);
no(admin, 'itemSave', { id: moved.id, category: '皮帶輪', name: 'x', cad: 'javascript:alert(1)' });
no(admin, 'categorySave', { group_name: '紀錄', name: 'b' });
no(admin, 'categorySave', { group_name: 'a/b', name: 'b' });
const belt = ok(admin, 'load').categories.find((c) => c.name === '皮帶輪');
const inBelt = ok(admin, 'load').items.filter((i) => i.category === '皮帶輪').length;
ok(admin, 'categorySave', { id: belt.id, group_name: '機構', name: '滑輪' });
const pulled = ok(admin, 'load').items.filter((i) => i.category === '滑輪');
assert.ok(inBelt > 1 && pulled.length === inBelt && pulled.every((i) => i._tab === '機構'));
assert.ok(!b.sheets['傳動'], '沒有分類的空大類分頁要刪掉');
ok(admin, 'categoryDelete', { id: cat.id });
assert.ok(!b.sheets['工具']);
b.sheets['分類'].appendRow(['', '工具', '電動工具']);
ok(admin, 'load');
assert.ok(b.sheets['工具']);

// 舊版資料自動搬到大類分頁：單一庫存表，以及一個分類一個分頁
const fresh = () => {
  const old = createBackend();
  Object.keys(old.sheets).filter((n) => !['分類', '借用', '紀錄', '使用者'].includes(n)).forEach((n) => delete old.sheets[n]);
  return old;
};
const summary = (data) => data.items.map((i) => [i.id, i._tab, i.category, i.name, i.quantity]);
const head = ['編號', '分類', '品名', '規格', '品牌', '總數', '單位', '警戒值', '位置', '備註', '已移除'];
let old = fresh();
const legacy = old.insert('庫存');
legacy.appendRow(head);
legacy.appendRow(['5', '束帶', '舊品項', '100', '', '3', '袋', '0', '', '', '']);
legacy.appendRow(['6', '新類別', '另一個', '', '', '1', '個', '0', '', '', '是']);
assert.deepStrictEqual(summary(old.call(admin, 'load').data), [[5, '耗材', '束帶', '舊品項', 3]]);
assert.strictEqual(old.sheets['其他'].data.length, 2);
assert.ok(!old.sheets['庫存'] && old.sheets['庫存（舊）'].hidden);
assert.strictEqual(old.call(admin, 'load').data.items.length, 1);

old = fresh();
[['皮帶輪', '8'], ['束帶', '9']].forEach(([name, id]) => {
  const tab = old.insert(name);
  tab.appendRow(head.filter((h) => h !== '分類').concat('CAD連結'));
  tab.appendRow([id, name + '品項', '', '', '4', '個', '0', '', '', '', 'https://example.com/x']);
});
const split = old.call(admin, 'load').data;
assert.deepStrictEqual(summary(split), [[8, '傳動', '皮帶輪', '皮帶輪品項', 4], [9, '耗材', '束帶', '束帶品項', 4]]);
assert.strictEqual(split.items[0].cad, 'https://example.com/x');
assert.ok(!old.sheets['皮帶輪'] && !old.sheets['束帶'] && !old.sheets['皮帶輪（舊）']);

// 移除使用者後立即失效
b.sheets['使用者'].deleteRow(3);
no(member, 'load', {}, 'denied');

console.log('全部通過');
