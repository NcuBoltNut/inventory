const $ = (selector) => document.querySelector(selector);
let items = [];
let categories = [];
let loans = [];
let picked = { type: '', value: '' };
let view = 'stock';
let current = null;

const CONFIG = window.BOLTNUT_CONFIG || {};
let token = sessionStorage.getItem('token') || '';
let me = null;
const isAdmin = () => me?.role === '幹部';

// Content-Type 用 text/plain，Apps Script 才收得到（它不回應 CORS 預檢請求）
async function api(action, data = {}) {
  const response = await fetch(CONFIG.apiUrl, {
    method: 'POST',
    headers: { 'content-type': 'text/plain;charset=utf-8' },
    body: JSON.stringify({ token, action, data }),
  });
  const result = await response.json().catch(() => null);
  if (!result) throw new Error('無法連線到後端，請確認 Apps Script 部署設定');
  if (!result.ok) {
    if (result.code === 'auth' || result.code === 'denied') signedOut(result.error);
    throw new Error(result.error);
  }
  return result.data;
}

function signedOut(message = '') {
  token = '';
  me = null;
  sessionStorage.removeItem('token');
  document.querySelectorAll('dialog[open]').forEach((d) => d.close());
  $('#app').hidden = true;
  $('#login').hidden = false;
  $('#login-error').textContent = message;
}

function signIn(credential) {
  token = credential;
  sessionStorage.setItem('token', token);
  $('#login-error').textContent = '登入中…';
  refresh();
}

// 一律用 textContent，使用者輸入不會被當成 HTML
function el(tag, text = '', className = '') {
  const node = document.createElement(tag);
  node.textContent = text;
  node.className = className;
  return node;
}

const available = (item) => Math.round((item.quantity - item.lent) * 100) / 100;
const today = () => new Date().toLocaleDateString('sv');
const isLow = (item) => item.min_quantity > 0 && available(item) <= item.min_quantity;
const groupOf = (name) => categories.find((c) => c.name === name)?.group_name;
const isUnsure = (item) => item.note.startsWith('待確認');

function visibleItems() {
  const query = $('#search').value.trim().toLowerCase();
  return items.filter((item) =>
    (!picked.type || (picked.type === 'group' ? groupOf(item.category) : item.category) === picked.value)
    && (!$('#flagged').checked || isLow(item) || isUnsure(item))
    && [item.category, item.name, item.spec, item.brand, item.location, item.note]
      .join(' ').toLowerCase().includes(query));
}

function renderCategories() {
  const button = (label, type, value, count, className = '') => {
    const node = el('button', label, `${className} ${picked.type === type && picked.value === value ? 'active' : ''}`);
    node.append(el('span', String(count)));
    node.onclick = () => { picked = { type, value }; renderCategories(); render(); };
    return node;
  };
  const nodes = [button('全部資材', '', '', items.length, 'group')];
  for (const group of new Set(categories.map((c) => c.group_name))) {
    nodes.push(button(group, 'group', group, items.filter((i) => groupOf(i.category) === group).length, 'group'));
    for (const c of categories.filter((c) => c.group_name === group)) {
      nodes.push(button(c.name, 'category', c.name, items.filter((i) => i.category === c.name).length));
    }
  }
  const manage = el('button', '管理分類', 'manage');
  manage.hidden = !isAdmin();
  manage.onclick = () => { renderCategoryList(); openDialog($('#cats')); };
  $('#categories').replaceChildren(...nodes, manage);
}

// 記住每個人展開了哪些區塊。預設大類展開、分類收合。
const folds = JSON.parse(localStorage.getItem('folds') || '{}');
const isOpen = (key) => folds[key] ?? key.startsWith('g:');
function setFold(keys, open) {
  keys.forEach((key) => { folds[key] = open; });
  localStorage.setItem('folds', JSON.stringify(folds));
  render();
}

function foldRow(key, label, count, open, className, number) {
  const row = el('tr', '', className);
  const cell = el('td');
  cell.colSpan = 5;
  const button = el('button', '', 'fold');
  button.setAttribute('aria-expanded', String(open));
  button.append(el('i'));
  if (number) button.append(el('b', `${number} /`));
  button.append(el('span', label), el('small', `${count} 項`));
  button.onclick = () => setFold([key], !open);
  cell.append(button);
  row.append(cell);
  return row;
}

function render() {
  const shown = visibleItems();
  // 搜尋、篩選或點了側欄分類時全部展開，結果才看得到
  const forced = Boolean($('#search').value.trim() || $('#flagged').checked || picked.type);
  const rows = [];
  [...new Set(categories.map((c) => c.group_name))].forEach((group, index) => {
    const inGroup = shown.filter((item) => groupOf(item.category) === group);
    if (!inGroup.length) return;
    const groupOpen = forced || isOpen(`g:${group}`);
    rows.push(foldRow(`g:${group}`, group, inGroup.length, groupOpen, 'section', String(index + 1).padStart(2, '0')));
    if (!groupOpen) return;
    for (const category of categories.filter((c) => c.group_name === group)) {
      const list = inGroup.filter((item) => item.category === category.name);
      if (!list.length) continue;
      const open = forced || isOpen(`c:${category.name}`);
      rows.push(foldRow(`c:${category.name}`, category.name, list.length, open, 'subsection'));
      if (!open) continue;
      for (const item of list) rows.push(itemRow(item));
    }
  });
  $('#items').replaceChildren(...rows);
  $('#fold-all').hidden = forced;
  $('#summary').textContent =
    `顯示 ${shown.length} / ${items.length} 項，低庫存 ${items.filter(isLow).length} 項，待確認 ${items.filter(isUnsure).length} 項`;
}

// Google 雲端硬碟的單一檔案分享連結改成直接下載；其他連結照原樣
function downloadUrl(url) {
  const id = url.match(/^https:\/\/drive\.google\.com\/(?:file\/d\/|open\?id=)([\w-]+)/);
  return id ? `https://drive.google.com/uc?export=download&id=${id[1]}` : url;
}

function itemRow(item) {
    const row = el('tr', '', isLow(item) ? 'item low' : 'item');
    const name = el('td', item.name);
    if (item.brand) name.append(el('small', item.brand));
    const stock = el('td', `${available(item)} ${item.unit}`, 'num');
    if (item.lent) stock.append(el('small', `借出 ${item.lent}／共 ${item.quantity}`));
    if (isLow(item)) stock.append(el('small', '低庫存'));
    const info = el('td', item.location);
    if (item.note) info.append(el('small', item.note, isUnsure(item) ? 'unsure' : ''));
    if (/^https:\/\//i.test(item.cad)) {
      const link = el('a', '下載 CAD', 'cad');
      link.href = downloadUrl(item.cad);
      link.target = '_blank';
      link.rel = 'noopener';
      info.append(link);
    }
    const actions = el('td', '', 'actions');
    const lend = el('button', '借用', 'primary');
    lend.disabled = available(item) <= 0;
    lend.onclick = () => openBorrow(item);
    const move = el('button', isAdmin() ? '領用／入庫' : '領用');
    move.onclick = () => openMove(item);
    const edit = el('button', '編輯');
    edit.onclick = () => openEdit(item);
    actions.append(lend, move);
    if (isAdmin()) actions.append(edit);
    row.append(name, el('td', item.spec, 'mono'), stock, info, actions);
    return row;
}

function renderLoans() {
  const overdue = loans.filter((l) => l.due_date < today()).length;
  $('#loan-count').textContent = loans.length ? String(loans.length) : '';
  $('#loan-count').className = overdue ? 'overdue' : '';
  const rows = loans.map((loan) => {
    const late = loan.due_date < today();
    const row = el('tr', '', late ? 'low' : '');
    const due = el('td', loan.due_date);
    if (late) due.append(el('small', '已逾期', 'late'));
    const actions = el('td', '', 'actions');
    const back = el('button', '歸還', 'primary');
    back.onclick = () => openReturn(loan);
    if (isAdmin() || loan.mine) actions.append(back);
    row.append(due, el('td', loan.borrower), el('td', `${loan.name} ${loan.spec}`),
      el('td', `${loan.outstanding} ${loan.unit}`, 'num'), el('td', loan.purpose), actions);
    return row;
  });
  if (!rows.length) {
    const row = el('tr');
    const cell = el('td', '目前沒有借出中的資材');
    cell.colSpan = 6;
    row.append(cell);
    rows.push(row);
  }
  $('#loans').replaceChildren(...rows);
}

let loading = false;
async function load() {
  const state = await api('load');
  me = state.me;
  items = state.items;
  categories = state.categories;
  loans = state.loans;
  if (picked.type && !categories.some((c) => (picked.type === 'group' ? c.group_name : c.name) === picked.value)) {
    picked = { type: '', value: '' };
  }
  $('#login').hidden = true;
  $('#app').hidden = false;
  $('#me').textContent = `${me.name} / ${me.role}`;
  $('#add').hidden = !isAdmin();
  renderCategories();
  render();
  renderLoans();
  renderLog(state.log);
}

function renderLog(entries) {
  $('#log').replaceChildren(...entries.map((m) => {
    const row = el('tr');
    const who = el('td', m.person);
    if (m.note) who.append(el('small', m.note));
    const sign = m.kind === '入庫' || (m.kind === '盤點' && m.delta > 0) ? '+' : '';
    row.append(
      el('td', new Date(m.created_at).toLocaleString('zh-TW', { hour12: false }), 'mono'),
      el('td', m.item),
      el('td', m.kind),
      el('td', `${sign}${m.delta} ${m.unit}`, 'num'),
      who,
    );
    return row;
  }));
}

function openBorrow(item) {
  current = item;
  const dialog = $('#borrow');
  const form = dialog.querySelector('form');
  form.reset();
  form.borrower.value = me.name;
  form.borrower.readOnly = !isAdmin();
  form.due_date.min = today();
  dialog.querySelector('h2').textContent = `借用：${item.name} ${item.spec}`;
  dialog.querySelector('.muted').textContent = `可借 ${available(item)} ${item.unit}`;
  openDialog(dialog);
}

function openReturn(loan) {
  current = loan;
  const dialog = $('#return');
  const form = dialog.querySelector('form');
  form.reset();
  form.quantity.value = loan.outstanding;
  dialog.querySelector('h2').textContent = `歸還：${loan.name} ${loan.spec}`;
  dialog.querySelector('.muted').textContent = `${loan.borrower} 尚有 ${loan.outstanding} ${loan.unit} 未還`;
  openDialog(dialog);
}

function renderCategoryList() {
  $('#cat-list').replaceChildren(...categories.map((c) => {
    const row = el('div', '', 'cat-row');
    const group = el('input');
    group.value = c.group_name;
    group.setAttribute('aria-label', '大類');
    const name = el('input');
    name.value = c.name;
    name.setAttribute('aria-label', '分類名稱');
    const save = el('button', '儲存');
    save.onclick = () => changeCategory('PUT', { id: c.id, group_name: group.value, name: name.value });
    const remove = el('button', '刪除', 'danger');
    remove.onclick = () => confirm(`確定刪除分類「${c.name}」？`) && changeCategory('DELETE', { id: c.id });
    row.append(group, name, save, remove);
    return row;
  }));
}

async function changeCategory(method, body) {
  const error = $('#cats .error');
  error.textContent = '';
  try {
    await api(method === 'DELETE' ? 'categoryDelete' : 'categorySave', body);
    await load();
    renderCategoryList();
    return true;
  } catch (e) {
    error.textContent = e.message;
    return false;
  }
}

function openDialog(dialog) {
  dialog.querySelector('.error').textContent = '';
  dialog.showModal();
}

function openMove(item) {
  current = item;
  const form = $('#move form');
  form.reset();
  for (const option of form.kind.options) option.disabled = !isAdmin() && option.value !== 'out';
  $('#move-title').textContent = `${item.name} ${item.spec}`;
  $('#move-stock').textContent = `架上 ${available(item)} ${item.unit}，借出中 ${item.lent}`;
  openDialog($('#move'));
}

function openEdit(item) {
  current = item;
  const form = $('#edit form');
  form.reset();
  form.elements.category.replaceChildren(...categories.map((c) => new Option(`${c.group_name} › ${c.name}`, c.name)));
  form.elements.category.add(new Option('＋ 新增分類…', NEW_CATEGORY));
  if (picked.type === 'category') form.elements.category.value = picked.value;
  if (item) {
    for (const key of ['category', 'name', 'spec', 'brand', 'unit', 'min_quantity', 'location', 'note', 'cad']) {
      form.elements[key].value = item[key] ?? '';
    }
  }
  $('#edit-title').textContent = item ? '編輯品項' : '新增品項';
  $('#initial').hidden = Boolean(item);
  $('#archive').hidden = !item;
  $('#group-names').replaceChildren(...[...new Set(categories.map((c) => c.group_name))].map((g) => new Option(g)));
  toggleNewCategory();
  openDialog($('#edit'));
}

const NEW_CATEGORY = '__new__';

// 停用的欄位不會被檢查必填，也不會送出
function toggleNewCategory() {
  const adding = $('#edit form').elements.category.value === NEW_CATEGORY;
  $('#new-category').hidden = !adding;
  $('#new-category').disabled = !adding;
}

// 送出時鎖住按鈕，避免重複扣庫存
async function submit(dialog, task) {
  const buttons = dialog.querySelectorAll('button');
  buttons.forEach((b) => { b.disabled = true; });
  try {
    await task();
    dialog.close();
    await load();
  } catch (error) {
    dialog.querySelector('.error').textContent = error.message;
  } finally {
    buttons.forEach((b) => { b.disabled = false; });
  }
}

$('#move form').onsubmit = (event) => {
  event.preventDefault();
  const data = Object.fromEntries(new FormData(event.target));
  submit($('#move'), () => api('stock', { ...data, item_id: current.id }));
};

$('#edit form').onsubmit = (event) => {
  event.preventDefault();
  // elements.name 之類會撞到表單屬性，所以用 FormData 取值
  const data = Object.fromEntries(new FormData(event.target));
  submit($('#edit'), async () => {
    if (data.category === NEW_CATEGORY) {
      const name = data.new_category.trim();
      await api('categorySave', { group_name: data.new_group, name });
      // 先選到剛建好的分類，品項儲存失敗時重送才不會重複建立
      const select = event.target.elements.category;
      select.add(new Option(`${data.new_group.trim()} › ${name}`, name), select.options.length - 1);
      select.value = data.category = name;
      categories.push({ id: 0, group_name: data.new_group.trim(), name });
      toggleNewCategory();
    }
    await api('itemSave', { ...data, id: current?.id });
  });
};
$('#edit form').elements.category.onchange = toggleNewCategory;

$('#borrow form').onsubmit = (event) => {
  event.preventDefault();
  const data = Object.fromEntries(new FormData(event.target));
  submit($('#borrow'), () => api('borrow', { ...data, item_id: current.id }));
};

$('#return form').onsubmit = (event) => {
  event.preventDefault();
  const data = Object.fromEntries(new FormData(event.target));
  submit($('#return'), () => api('return', { ...data, id: current.id }));
};

$('#cat-add').onsubmit = async (event) => {
  event.preventDefault();
  const form = event.target;
  if (await changeCategory('POST', Object.fromEntries(new FormData(form)))) form.reset();
};

$('#archive').onclick = () => {
  if (!confirm(`確定移除「${current.name} ${current.spec}」？異動紀錄會保留。`)) return;
  submit($('#edit'), () => api('itemArchive', { id: current.id }));
};

$('#export').onclick = () => {
  const keys = ['category', 'name', 'spec', 'brand', 'quantity', 'lent', 'unit', 'min_quantity', 'location', 'note', 'cad'];
  const header = ['分類', '品名', '規格', '品牌', '總數', '借出中', '單位', '警戒值', '位置', '備註', 'CAD連結'];
  // 開頭是 = + - @ 的儲存格加上引號，避免 Excel 當成公式
  const cell = (v) => `"${String(v).replace(/^[=+\-@]/, "'$&").replace(/"/g, '""')}"`;
  const lines = [header, ...visibleItems().map((item) => keys.map((k) => item[k]))]
    .map((line) => line.map(cell).join(','));
  const link = el('a');
  link.href = URL.createObjectURL(new Blob(['\ufeff' + lines.join('\r\n')], { type: 'text/csv' }));
  link.download = `boltnut-資財-${new Date().toLocaleDateString('sv')}.csv`;
  link.click();
  URL.revokeObjectURL(link.href);
};

$('#add').onclick = () => openEdit(null);
$('#fold-all').onclick = (event) => {
  const open = event.target.dataset.open !== 'true';
  event.target.dataset.open = String(open);
  event.target.textContent = open ? '全部收合' : '全部展開';
  // 收合時保留大類，只收起分類裡的品項
  categories.forEach((c) => { folds[`g:${c.group_name}`] = true; });
  setFold(categories.map((c) => `c:${c.name}`), open);
};
$('#search').oninput = render;
$('#flagged').onchange = render;
document.querySelectorAll('[data-close]').forEach((b) => { b.onclick = () => b.closest('dialog').close(); });
document.querySelectorAll('[data-view]').forEach((button) => {
  button.onclick = () => {
    document.querySelectorAll('[data-view]').forEach((b) => b.classList.toggle('active', b === button));
    view = button.dataset.view;
    for (const name of ['stock', 'loans', 'log']) $(`#view-${name}`).hidden = name !== view;
  };
});

const refresh = () => {
  if (loading || !token) return;
  loading = true;
  load()
    .catch((error) => {
      if (me) $('#summary').textContent = error.message;
      else if (token) $('#login-error').textContent = error.message;
    })
    .finally(() => { loading = false; });
};

// 每 30 秒和切回分頁時重新讀取。開著對話框時暫停。
const autoRefresh = () => { if (!document.hidden && !document.querySelector('dialog[open]')) refresh(); };
setInterval(autoRefresh, 30000);
document.addEventListener('visibilitychange', autoRefresh);

$('#logout').onclick = () => { window.google?.accounts.id.disableAutoSelect(); signedOut(); };

function initGoogle() {
  google.accounts.id.initialize({
    client_id: CONFIG.clientId,
    auto_select: true,
    callback: ({ credential }) => signIn(credential),
  });
  google.accounts.id.renderButton($('#google-button'), { theme: 'outline', size: 'large', locale: 'zh-TW' });
  if (!token) google.accounts.id.prompt();
}

if (!CONFIG.apiUrl || !CONFIG.clientId) {
  $('#login-error').textContent = '尚未設定：請依 README 填寫 config.js';
} else {
  const script = document.createElement('script');
  script.src = 'https://accounts.google.com/gsi/client';
  script.onload = initGoogle;
  document.head.append(script);
  refresh();
}
