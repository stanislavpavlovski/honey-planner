/**
 * 🐝 HONEY Планер — сервер (Google Apps Script)
 * Зберігає задачі в цій Google Таблиці і віддає їх застосунку (ПК / Android).
 *
 * Встановлення:
 *  1. Розширення → Apps Script → вставте цей код → Зберегти.
 *  2. Оновіть таблицю → меню «🐝 Планер» → «1. Налаштувати базу» (дасть дозволи, додасть службові колонки, створить ключ).
 *  3. Розгорнути → Нове розгортання → Тип «Вебзастосунок» →
 *     «Виконувати як: Я», «Хто має доступ: Усі» → Розгорнути → скопіюйте URL.
 *  4. У застосунку введіть URL і ключ (меню «🐝 Планер» → «Показати ключ доступу»).
 */

const CFG = { TASKS: 'Задачі', REF: 'Довідники', EXPORTS: '_exports', SUBS: 'Підзадачі', PROCS: 'Процеси', LOG: 'Журнал годин' };
const SERVICE_COLS = ['ID', 'Дата виконання', 'Оновлено', 'Власник', 'Видимість', 'Мітка', 'Доручив', 'Процес'];
const FLAG_VALUES = ['червона', 'помаранчева', 'зелена', 'синя', 'фіолетова'];
const DEFAULT_LISTS = {
  dirs: ['Загальне','Сад','Preschool','Ліцей','Муз. школа','Honey Camp','Honey Hub','Honey Events','Art & Coffee','Honey Theatre','Honey Coffee','Music days in UA','Освітній Фестіваль','Партнерство','Кейтеринг / Кухня','Honey Weekend','Новий бізнес-напрямок','Особисте / адмін','Гуртки','Культурний хаб'],
  period: ['Разова','1 / тиж','1/ два тиж','1/ місяць','1/ рік'],
  func: ['Аналітика','Блогери / амбасадори / PR медіа','Бренд / дизайн / креативи','Вн. реклама по Академії','Зовнішня / офлайн реклама','Івенти / офлайн-активності','Контекст. реклама (Google Ads)','Контент-стратегія та плани','Копірайтинг','Лендинги','Мітки на ГКартах / Репутація / Відгуки','Партнери','Перс. комунікація з існу. клієнтами','Планування маркет. акцій','Програма лояльності / бонусна','Промо','Сайт','Стратегія та позиціонування','Таргет / платна реклама','Фото / відео продакшн','CRM / DB marketing','SMM'],
  status: ['Зробити','В роботі','Виконано','Перенесено','Скасовано','Очікує плану'],
  prio: ['1 — Терм.','2 — Висок.','3 — Серед.','4 — Низьк.'],
  owner: ['Павловский С.','Денчик К.','Маркетолог -2','Аналитик','Салюкова К.','Зозуля В.','Богдан','Соболева А.','Нарижный'],
  type: ['Опер','Страт','Х'],
  norm: 8
};
const LIST_HEADERS = { dirs: 'Бізнес-напрями', period: 'Періодичність', func: 'Функція', status: 'Статуси', prio: 'Пріоритети', owner: 'Виконавець', type: 'Тип задачі' };
const FIELDS = ['n','start','dir','title','type','func','period','prio','owner','plan','fact','status','due','comment','doneAt','ownerUser','vis','flag','author','process'];
const PERSONAL = 'Особиста';
const normStatus_ = s => (s === 'Заплановано' ? 'Зробити' : s);

/* ================= меню ================= */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('🐝 Планер')
    .addItem('1. Налаштувати базу', 'setup')
    .addItem('📅 Календар: налаштувати', 'setupCalendar')
    .addItem('Показати ключ доступу', 'showKey')
    .addItem('Створити новий ключ (старий перестане працювати)', 'resetKey')
    .addToUi();
}

function setup() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(CFG.TASKS);
  if (!sh) throw new Error('Немає листа «' + CFG.TASKS + '». Перейменуйте лист із задачами на «' + CFG.TASKS + '».');
  let H = headerInfo_(sh);
  // службові колонки
  SERVICE_COLS.forEach(name => {
    const H2 = headerInfo_(sh);
    const key = name === 'ID' ? 'id' : name === 'Дата виконання' ? 'doneAt' : name === 'Оновлено' ? 'updated' : name === 'Власник' ? 'ownerUser' : name === 'Видимість' ? 'vis' : name === 'Мітка' ? 'flag' : name === 'Доручив' ? 'author' : 'process';
    if (!H2.c[key]) {
      const col = sh.getLastColumn() + 1;
      if (sh.getMaxColumns() < col) sh.insertColumnsAfter(sh.getMaxColumns(), col - sh.getMaxColumns());
      sh.getRange(H2.row, col).setValue(name).setFontWeight('bold');
    }
  });
  H = headerInfo_(sh);
  sh.getRange(H.row + 1, H.c.updated, Math.max(1, sh.getMaxRows() - H.row), 1).setNumberFormat('dd.mm.yyyy hh:mm');
  if (H.c.doneAt) sh.getRange(H.row + 1, H.c.doneAt, Math.max(1, sh.getMaxRows() - H.row), 1).setNumberFormat('dd.mm.yyyy');
  // ID для всіх рядків + формули
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { readAll_(true); refreshFormulas_(sh, H); } finally { lock.releaseLock(); }
  if (!ss.getSheetByName(CFG.REF)) writeLists_(DEFAULT_LISTS);
  H = headerInfo_(sh);
  migrateStatus_(sh, H);
  if (H.c.vis) {
    const last = sh.getLastRow();
    if (last > H.row) {
      const rng = sh.getRange(H.row + 1, H.c.vis, last - H.row, 1), v = rng.getValues();
      rng.setValues(v.map(r => [String(r[0]).trim() ? r[0] : 'Спільна']));
    }
    sh.getRange(H.row + 1, H.c.vis, Math.max(1, sh.getMaxRows() - H.row), 1)
      .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Спільна', PERSONAL], true).setAllowInvalid(false).build());
  }
  if (H.c.flag) {
    sh.getRange(H.row + 1, H.c.flag, Math.max(1, sh.getMaxRows() - H.row), 1)
      .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(FLAG_VALUES, true).setAllowInvalid(true).build());
  }
  subSheet_(true); procSheet_(true); logSheet_(true);
  getKey_();
  SpreadsheetApp.getUi().alert('Базу налаштовано ✓\n\nКлюч доступу: ' + getKey_() +
    '\n\nДалі: Розгорнути → Нове розгортання → Вебзастосунок (Виконувати як: Я; Доступ: Усі). ' +
    'URL розгортання і цей ключ введіть у застосунку.\n\nКолонка «Видимість»: «Спільна» — задачу бачать усі, «Особиста» — лише користувач із колонки «Власник».');
}
/** Одноразово: «Заплановано» -> «Зробити» у задачах і в довіднику статусів. */
function migrateStatus_(sh, H) {
  if (H.c.status) {
    const last = sh.getLastRow();
    if (last > H.row) {
      const rng = sh.getRange(H.row + 1, H.c.status, last - H.row, 1), v = rng.getValues();
      let changed = false;
      const out = v.map(r => { if (String(r[0]).trim() === 'Заплановано') { changed = true; return ['Зробити']; } return r; });
      if (changed) rng.setValues(out);
    }
  }
  const L = readLists_();
  if (L.status.indexOf('Заплановано') >= 0) writeLists_({ status: L.status.map(normStatus_) });
}
function getKey_() {
  const p = PropertiesService.getScriptProperties();
  let k = p.getProperty('API_KEY');
  if (!k) { k = Utilities.getUuid().replace(/-/g, '').slice(0, 24); p.setProperty('API_KEY', k); }
  return k;
}
function showKey() { SpreadsheetApp.getUi().alert('Ключ доступу для застосунку:\n\n' + getKey_()); }
function resetKey() { PropertiesService.getScriptProperties().deleteProperty('API_KEY'); showKey(); }

/* ================= HTTP API ================= */
function doGet(e) { return handle_(e.parameter || {}); }
function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData && e.postData.contents || '{}'); } catch (x) { return out_({ ok: false, error: 'bad_json' }); }
  return handle_(body);
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function handle_(q) {
  try {
    if (!q.key || q.key !== getKey_()) return out_({ ok: false, error: 'unauthorized' });
    const a = q.action || 'list';
    if (a === 'ping') return out_({ ok: true, name: SpreadsheetApp.getActive().getName() });
    if (a === 'list') return out_({ ok: true, tasks: withLock_(() => readAll_(true, q.user)), lists: readLists_(), exports: readExports_(), processes: readProcesses_(), log: readLog_(q.user), at: new Date().toISOString() });
    if (a === 'upsert') return out_(withLock_(() => upsert_(q.task, q.base, q.user)));
    if (a === 'bulk') return out_(withLock_(() => ({ ok: true, results: (q.tasks || []).map(t => upsert_(t, null, q.user)) })));
    if (a === 'delete') return out_(withLock_(() => del_(q.id, q.user)));
    if (a === 'saveLists') { writeLists_(q.lists || {}); return out_({ ok: true, lists: readLists_() }); }
    if (a === 'events') return out_(events_(q));
    if (a === 'logSet') return out_(withLock_(() => logSet_(q.entry, q.user)));
    if (a === 'saveProcesses') return out_(withLock_(() => { writeProcesses_(q.processes || []); return { ok: true, processes: readProcesses_() }; }));
    if (a === 'export') return out_(exportSheet_(q));
    return out_({ ok: false, error: 'unknown_action' });
  } catch (err) {
    return out_({ ok: false, error: 'server', message: String(err && err.message || err) });
  }
}
function withLock_(fn) { const l = LockService.getScriptLock(); l.waitLock(25000); try { return fn(); } finally { l.releaseLock(); } }

/* ================= читання / запис задач ================= */
function headerInfo_(sh) {
  const n = Math.min(12, sh.getMaxRows()), w = Math.max(1, sh.getLastColumn());
  const vals = sh.getRange(1, 1, n, w).getDisplayValues();
  for (let r = 0; r < vals.length; r++) {
    const row = vals[r].map(v => String(v).replace(/▾/g, '').trim());
    if (row.indexOf('Задача') < 0) continue;
    const low = row.map(x => x.toLowerCase());
    const f = t => { const i = low.findIndex(t); return i < 0 ? 0 : i + 1; };
    return { row: r + 1, c: {
      n: f(x => x === '№'), start: f(x => x.includes('взяття')), dir: f(x => x.includes('напрям')), title: row.indexOf('Задача') + 1,
      type: f(x => x === 'тип' || x.startsWith('тип ')), func: f(x => x.startsWith('функц')), period: f(x => x.startsWith('періодич')),
      prio: f(x => x.startsWith('пріоритет')), owner: f(x => x.startsWith('виконав')), plan: f(x => x.startsWith('план') && x.includes('год')),
      fact: f(x => x.startsWith('факт')), status: f(x => x.startsWith('статус')), due: f(x => x.startsWith('строк')),
      week: f(x => x.startsWith('тиждень')), comment: f(x => x.startsWith('коментар')), doneAt: f(x => x.startsWith('дата виконання')),
      overdue: f(x => x.startsWith('прострочено')), id: f(x => x === 'id'), updated: f(x => x.startsWith('оновлено')),
      ownerUser: f(x => x.startsWith('власник')), vis: f(x => x.startsWith('видимість')), flag: f(x => x === 'мітка'), author: f(x => x.startsWith('доручив')), process: f(x => x === 'процес')
    } };
  }
  throw new Error('На листі «' + sh.getName() + '» не знайдено заголовок «Задача»');
}
function sheet_() { const sh = SpreadsheetApp.getActive().getSheetByName(CFG.TASKS); if (!sh) throw new Error('Немає листа «Задачі»'); return sh; }
const tz_ = () => SpreadsheetApp.getActive().getSpreadsheetTimeZone();
function toIso_(v) {
  if (v instanceof Date && !isNaN(v)) { const x = Utilities.formatDate(v, tz_(), 'yyyy-MM-dd'); return +x.slice(0, 4) < 2020 ? '' : x; }
  const m = String(v || '').trim().match(/^(\d{1,2})[./](\d{1,2})[./](\d{2,4})$/);
  if (!m) return /^\d{4}-\d{2}-\d{2}$/.test(String(v)) ? String(v) : '';
  let y = +m[3]; if (y < 100) y += 2000; if (y < 2020) return '';
  return y + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
}
/** Дата yyyy-MM-dd -> північ у часовому поясі ТАБЛИЦІ (а не скрипта): інакше дата зсувається на день. */
function fromIso_(s) {
  const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) return '';
  try { return Utilities.parseDate(m[1] + '-' + m[2] + '-' + m[3], tz_(), 'yyyy-MM-dd'); } catch (e) { return ''; }
}
function numOrEmpty_(v) { if (v === '' || v === null || v === undefined) return ''; const x = parseFloat(String(v).replace(',', '.')); return isFinite(x) ? x : ''; }
const newId_ = () => 't' + Utilities.getUuid().replace(/-/g, '').slice(0, 12);

function readAll_(assignIds, user) {
  const sh = sheet_(), H = headerInfo_(sh), last = sh.getLastRow();
  if (last <= H.row) return [];
  const vals = sh.getRange(H.row + 1, 1, last - H.row, sh.getLastColumn()).getValues();
  const out = [], newIds = [], SM = readSubs_();
  vals.forEach((r, i) => {
    const g = k => H.c[k] ? r[H.c[k] - 1] : '';
    const title = String(g('title')).trim();
    if (!title) return;
    const vis = String(g('vis') || '').trim(), ow = String(g('ownerUser') || '').trim();
    if (user && vis === PERSONAL && ow !== user) return;   // особисті задачі бачить лише власник
    let id = String(g('id') || '').trim();
    if (!id && H.c.id && assignIds) { id = newId_(); newIds.push([H.row + 1 + i, id]); }
    const upd = g('updated');
    out.push({ id, n: numOrEmpty_(g('n')), start: toIso_(g('start')), dir: String(g('dir')).trim(), title,
      type: String(g('type')).trim(), func: String(g('func')).trim(), period: String(g('period')).trim(), prio: String(g('prio')).trim(),
      owner: String(g('owner')).trim(), plan: numOrEmpty_(g('plan')), fact: numOrEmpty_(g('fact')), status: normStatus_(String(g('status')).trim()) || 'Очікує плану',
      due: toIso_(g('due')), comment: String(g('comment')), doneAt: toIso_(g('doneAt')),
      ownerUser: ow, vis: vis, flag: String(g('flag')).trim(), author: String(g('author')).trim(), process: String(g('process') || '').trim(), subs: SM[id] || [], updatedAt: upd instanceof Date ? upd.toISOString() : '' });
  });
  newIds.forEach(([row, id]) => sh.getRange(row, H.c.id).setValue(id));
  return out;
}
function findRow_(sh, H, id) {
  if (!id || !H.c.id) return 0;
  const last = sh.getLastRow(); if (last <= H.row) return 0;
  const ids = sh.getRange(H.row + 1, H.c.id, last - H.row, 1).getValues();
  const i = ids.findIndex(r => String(r[0]) === String(id));
  return i < 0 ? 0 : H.row + 1 + i;
}
function rowToTask_(sh, H, row) {
  const r = sh.getRange(row, 1, 1, sh.getLastColumn()).getValues()[0];
  const g = k => H.c[k] ? r[H.c[k] - 1] : '';
  const upd = g('updated');
  return { id: String(g('id')), n: numOrEmpty_(g('n')), start: toIso_(g('start')), dir: String(g('dir')).trim(), title: String(g('title')).trim(),
    type: String(g('type')).trim(), func: String(g('func')).trim(), period: String(g('period')).trim(), prio: String(g('prio')).trim(),
    owner: String(g('owner')).trim(), plan: numOrEmpty_(g('plan')), fact: numOrEmpty_(g('fact')), status: normStatus_(String(g('status')).trim()),
    due: toIso_(g('due')), comment: String(g('comment')), doneAt: toIso_(g('doneAt')), ownerUser: String(g('ownerUser')).trim(),
    vis: String(g('vis')).trim(), flag: String(g('flag')).trim(), author: String(g('author')).trim(), process: String(g('process') || '').trim(), subs: readSubs_()[String(g('id'))] || [], updatedAt: upd instanceof Date ? upd.toISOString() : '' };
}
function canTouch_(cur, user) {
  return !(cur && cur.vis === PERSONAL && cur.ownerUser && user && cur.ownerUser !== user);
}
function upsert_(t, base, user) {
  if (!t || !String(t.title || '').trim()) return { ok: false, error: 'no_title' };
  const sh = sheet_(), H = headerInfo_(sh);
  if (!H.c.id || !H.c.updated) throw new Error('Запустіть «🐝 Планер → 1. Налаштувати базу»');
  let row = findRow_(sh, H, t.id);
  if (row && !canTouch_(rowToTask_(sh, H, row), user)) return { ok: false, error: 'forbidden' };
  if (row && base) {
    const cur = sh.getRange(row, H.c.updated).getValue();
    if (cur instanceof Date && cur.getTime() > new Date(base).getTime() + 1500) return { ok: false, conflict: true, task: rowToTask_(sh, H, row) };
  }
  const isNew = !row;
  if (isNew) {
    row = Math.max(sh.getLastRow(), H.row) + 1;
    if (!t.ownerUser && user) t.ownerUser = user;
    if (!t.vis) t.vis = 'Спільна';
    if (sh.getMaxRows() < row) sh.insertRowsAfter(sh.getMaxRows(), row - sh.getMaxRows());
    if (!t.id) t.id = newId_();
    if ((t.n === '' || t.n === undefined || t.n === null) && H.c.n) {
      const last = sh.getLastRow();
      const nums = last > H.row ? sh.getRange(H.row + 1, H.c.n, last - H.row, 1).getValues().map(r => parseFloat(r[0]) || 0) : [0];
      t.n = Math.max.apply(null, nums.concat([0])) + 1;
    }
  }
  // підзадачі: чистимо, а години задачі = сума по підзадачах
  let subs = null;
  if (Array.isArray(t.subs)) {
    subs = cleanSubs_(t.subs);
    if (subs.length) {
      const sp = subs.reduce((a, x) => a + (x.plan === '' ? 0 : x.plan), 0), sf = subs.reduce((a, x) => a + (x.fact === '' ? 0 : x.fact), 0);
      t.plan = sp > 0 ? Math.round(sp * 100) / 100 : '';
      t.fact = sf > 0 ? Math.round(sf * 100) / 100 : '';
    }
  }
  const width = sh.getLastColumn(), rng = sh.getRange(row, 1, 1, width);
  const vals = rng.getValues()[0], formulas = rng.getFormulas()[0];
  const setv = (k, v) => { if (H.c[k]) { vals[H.c[k] - 1] = v; formulas[H.c[k] - 1] = ''; } };
  FIELDS.forEach(k => {
    if (!(k in t)) return;
    let v = t[k];
    if (k === 'start' || k === 'due' || k === 'doneAt') v = fromIso_(v);
    else if (k === 'plan' || k === 'fact' || k === 'n') v = numOrEmpty_(v);
    else v = v === null || v === undefined ? '' : String(v);
    setv(k, v);
  });
  setv('id', t.id);
  setv('updated', new Date());
  // зберігаємо чужі формули в рядку, наші поля пишемо значеннями
  const merged = vals.map((v, i) => formulas[i] ? formulas[i] : v);
  rng.setValues([merged]);
  refreshFormulas_(sh, H, row);
  if (subs) replaceSubs_(t.id, t.n, subs);
  return { ok: true, task: rowToTask_(sh, H, row), created: isNew };
}
function del_(id, user) {
  const sh = sheet_(), H = headerInfo_(sh), row = findRow_(sh, H, id);
  if (row && !canTouch_(rowToTask_(sh, H, row), user)) return { ok: false, error: 'forbidden' };
  if (row) { sh.deleteRow(row); replaceSubs_(id, '', []); }
  return { ok: true, deleted: !!row };
}
/** Тиждень і Прострочено — формули, щоб завжди були актуальні */
function refreshFormulas_(sh, H, onlyRow) {
  const first = onlyRow || H.row + 1, last = onlyRow || sh.getLastRow();
  if (last < first) return;
  const n = last - first + 1;
  const C = k => 'C' + H.c[k];
  if (H.c.week && H.c.start) sh.getRange(first, H.c.week, n, 1).setFormulaR1C1('=IF(R[0]' + C('start') + '="","",ISOWEEKNUM(R[0]' + C('start') + '))');
  if (H.c.overdue && H.c.status && (H.c.due || H.c.start)) {
    const dl = H.c.due && H.c.start ? 'IF(R[0]' + C('due') + '<>"",R[0]' + C('due') + ',R[0]' + C('start') + ')' : 'R[0]' + (H.c.due ? C('due') : C('start'));
    sh.getRange(first, H.c.overdue, n, 1).setFormulaR1C1('=IF(AND(R[0]' + C('title') + '<>"",' + dl + '<>"",' + dl + '<TODAY(),R[0]' + C('status') + '<>"Виконано",R[0]' + C('status') + '<>"Скасовано"),"так","")');
  }
}

/* ================= підзадачі ================= */
const SUB_HEAD = ['ID підзадачі', 'ID задачі', '№ задачі', 'Підзадача', 'Виконавець', 'План, год', 'Факт, год', 'Готово', 'Порядок', 'Термін (план)', 'Дата факту'];
const PROC_HEAD = ['Процес', 'Напрям', 'Крок', 'Підзадача', 'Виконавець', 'План, год'];
function auxSheet_(name, head, create) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh && create) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#FDF1D4');
    sh.setFrozenRows(1);
  }
  return sh;
}
const subSheet_ = create => auxSheet_(CFG.SUBS, SUB_HEAD, create);
const procSheet_ = create => auxSheet_(CFG.PROCS, PROC_HEAD, create);
const newSubId_ = () => 's' + Utilities.getUuid().replace(/-/g, '').slice(0, 10);
function cleanSubs_(arr) {
  const out = [];
  (arr || []).forEach(s => {
    const title = String(s && s.title || '').trim();
    if (!title) return;
    out.push({ id: String(s.id || '') || newSubId_(), title: title, owner: String(s.owner || '').trim(),
      plan: numOrEmpty_(s.plan), fact: numOrEmpty_(s.fact), done: !!s.done, due: toIso_(s.due), doneAt: toIso_(s.doneAt) });
  });
  return out;
}
/** Усі підзадачі: { idЗадачі: [ {id,title,owner,plan,fact,done} ] } у порядку колонки «Порядок». */
function readSubs_() {
  const sh = subSheet_(false), m = {};
  if (!sh || sh.getLastRow() < 2) return m;
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, Math.min(11, sh.getMaxColumns())).getValues().map((r, i) => ({ r: r, i: i }));
  rows.sort((a, b) => (parseFloat(a.r[8]) || 0) - (parseFloat(b.r[8]) || 0) || a.i - b.i);
  rows.forEach(o => {
    const r = o.r, tid = String(r[1] || '').trim(), title = String(r[3] || '').trim();
    if (!tid || !title) return;
    (m[tid] = m[tid] || []).push({ id: String(r[0] || ''), title: title, owner: String(r[4] || '').trim(),
      plan: numOrEmpty_(r[5]), fact: numOrEmpty_(r[6]), done: String(r[7] || '').trim().toLowerCase() === 'так', due: toIso_(r[9]), doneAt: toIso_(r[10]) });
  });
  return m;
}
/** Замінює всі підзадачі однієї задачі (атомарно під замком разом із записом задачі). */
function replaceSubs_(taskId, n, subs) {
  let sh = subSheet_(false);
  if (!sh && !subs.length) return;
  sh = sh || subSheet_(true);
  const last = sh.getLastRow();
  if (sh.getLastColumn() < 11) sh.getRange(1, 10, 1, 2).setValues([[SUB_HEAD[9], SUB_HEAD[10]]]).setFontWeight('bold').setBackground('#FDF1D4');
  if (sh.getMaxColumns() < 11) sh.insertColumnsAfter(sh.getMaxColumns(), 11 - sh.getMaxColumns());
  let rows = last > 1 ? sh.getRange(2, 1, last - 1, 11).getValues() : [];
  const before = rows.length;
  rows = rows.filter(r => String(r[1]) !== String(taskId));
  if (!subs.length && rows.length === before) return;
  subs.forEach((s, i) => rows.push([s.id, taskId, n === undefined ? '' : n, s.title, s.owner, s.plan, s.fact, s.done ? 'так' : '', i + 1, fromIso_(s.due), fromIso_(s.doneAt)]));
  if (last > 1) sh.getRange(2, 1, last - 1, 11).clearContent();
  if (rows.length) {
    if (sh.getMaxRows() < rows.length + 1) sh.insertRowsAfter(sh.getMaxRows(), rows.length + 1 - sh.getMaxRows());
    sh.getRange(2, 1, rows.length, 11).setValues(rows);
  }
}

/* ================= шаблони процесів ================= */
function readProcesses_() {
  const sh = procSheet_(false);
  if (!sh || sh.getLastRow() < 2) return [];
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues();
  const map = {}, order = [];
  rows.forEach((r, i) => {
    const name = String(r[0] || '').trim(), title = String(r[3] || '').trim();
    if (!name || !title) return;
    if (!map[name]) { map[name] = { name: name, dir: String(r[1] || '').trim(), steps: [] }; order.push(name); }
    map[name].steps.push({ title: title, owner: String(r[4] || '').trim(), plan: numOrEmpty_(r[5]), k: parseFloat(r[2]) || 0, i: i });
  });
  return order.map(n => {
    const p = map[n];
    p.steps.sort((a, b) => a.k - b.k || a.i - b.i);
    p.steps = p.steps.map(x => ({ title: x.title, owner: x.owner, plan: x.plan }));
    return p;
  });
}
function writeProcesses_(list) {
  const sh = procSheet_(true), seen = {}, rows = [];
  (list || []).forEach(p => {
    const name = String(p && p.name || '').trim();
    if (!name || seen[name.toLowerCase()]) return;
    seen[name.toLowerCase()] = 1;
    (p.steps || []).forEach((s, i) => {
      const title = String(s && s.title || '').trim();
      if (title) rows.push([name, String(p.dir || '').trim(), i + 1, title, String(s.owner || '').trim(), numOrEmpty_(s.plan)]);
    });
  });
  const last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, 6).clearContent();
  if (rows.length) {
    if (sh.getMaxRows() < rows.length + 1) sh.insertRowsAfter(sh.getMaxRows(), rows.length + 1 - sh.getMaxRows());
    sh.getRange(2, 1, rows.length, 6).setValues(rows);
  }
}

/* ================= журнал годин (особистий) ================= */
const LOG_HEAD = ['ID', 'Дата', 'ID задачі', 'ID підзадачі', 'Опис', 'Напрям', 'Тип', 'Години', 'Користувач', 'Оновлено'];
const logSheet_ = create => auxSheet_(CFG.LOG, LOG_HEAD, create);
/** Записи журналу лише цього користувача (чужі сервер не віддає). */
function readLog_(user) {
  const sh = logSheet_(false);
  if (!user || !sh || sh.getLastRow() < 2) return [];
  const out = [];
  sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues().forEach(r => {
    if (String(r[8]).trim() !== user || !String(r[0]).trim()) return;
    const hours = numOrEmpty_(r[7]);
    if (!(hours > 0)) return;
    out.push({ id: String(r[0]), date: toIso_(r[1]), taskId: String(r[2] || ''), subId: String(r[3] || ''), title: String(r[4] || ''),
      dir: String(r[5] || ''), kind: String(r[6] || ''), hours: hours, user: user });
  });
  return out;
}
/** Один запис: hours > 0 — створити/замінити, інакше видалити. */
function logSet_(e, user) {
  if (!user) return { ok: false, error: 'no_user' };
  const id = String(e && e.id || '').trim();
  if (!id) return { ok: false, error: 'no_id' };
  const hours = numOrEmpty_(e.hours);
  const sh = logSheet_(hours > 0);
  if (!sh) return { ok: true, deleted: false };
  const last = sh.getLastRow();
  const ids = last > 1 ? sh.getRange(2, 1, last - 1, 9).getValues() : [];
  const i = ids.findIndex(r => String(r[0]) === id);
  let row = i < 0 ? 0 : i + 2;
  if (row && String(ids[i][8]).trim() !== user) return { ok: false, error: 'forbidden' };
  if (!(hours > 0)) { if (row) sh.deleteRow(row); return { ok: true, deleted: !!row }; }
  if (!row) { row = Math.max(last, 1) + 1; if (sh.getMaxRows() < row) sh.insertRowsAfter(sh.getMaxRows(), row - sh.getMaxRows()); }
  sh.getRange(row, 1, 1, 10).setValues([[id, fromIso_(e.date), String(e.taskId || ''), String(e.subId || ''), String(e.title || ''),
    String(e.dir || ''), String(e.kind || ''), hours, user, new Date()]]);
  sh.getRange(row, 2).setNumberFormat('dd.mm.yyyy');
  return { ok: true };
}

/* ================= Google Календар (лише для одного профілю, лише читання) ================= */
const CAL_ID_DEFAULT = 'marketing.honey.academy@gmail.com';
/** Меню «📅 Календар: налаштувати»: обирає, якому профілю планера показувати зустрічі, і перевіряє доступ. */
function setupCalendar() {
  const ui = SpreadsheetApp.getUi(), P = PropertiesService.getScriptProperties();
  const id = P.getProperty('CAL_ID') || CAL_ID_DEFAULT;
  const cal = CalendarApp.getCalendarById(id);
  if (!cal) { ui.alert('Календар «' + id + '» недоступний цьому акаунту.\n\nВідкрийте скрипт з акаунта, який має доступ до цього календаря, або додайте календар у «Мої календарі».'); return; }
  const r = ui.prompt('Зустрічі календаря «' + id + '» бачитиме лише один профіль у планері.\n\nВведіть ім’я профілю точно так, як у застосунку (напр. Павловский С.):', P.getProperty('CAL_PROFILE') || '', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const name = String(r.getResponseText() || '').trim();
  if (!name) { P.deleteProperty('CAL_PROFILE'); ui.alert('Календар вимкнено: нікому не показується.'); return; }
  P.setProperty('CAL_PROFILE', name);
  ui.alert('Готово ✓ Календар підключено для профілю «' + name + '».\n\nТепер створіть нову версію розгортання (Розгорнути → Керувати розгортаннями → ✎ → Нова версія).');
}
function events_(q) {
  const P = PropertiesService.getScriptProperties(), prof = P.getProperty('CAL_PROFILE') || '';
  if (!prof) return { ok: true, status: 'off', reason: 'not_configured', events: [] };
  if (!q.user || String(q.user) !== prof) return { ok: true, status: 'off', reason: 'other_profile', profile: prof, events: [] };
  const okD = x => /^\d{4}-\d{2}-\d{2}$/.test(String(x || ''));
  if (!okD(q.from) || !okD(q.to) || q.to < q.from || (Date.parse(q.to) - Date.parse(q.from)) > 62 * 86400000) return { ok: false, error: 'bad_range', message: 'Некоректний діапазон дат' };
  let cal = null;
  try { cal = CalendarApp.getCalendarById(P.getProperty('CAL_ID') || CAL_ID_DEFAULT); } catch (e) { return { ok: false, error: 'calendar_denied', message: 'Немає доступу до календаря: запустіть «📅 Календар: налаштувати» і підтвердьте дозволи' }; }
  if (!cal) return { ok: false, error: 'calendar_not_found', message: 'Календар недоступний акаунту, від імені якого працює скрипт' };
  // Час подій — за поясом САМОГО календаря (не таблиці): у таблиці пояс може бути іншим.
  let ctz = ''; try { ctz = cal.getTimeZone(); } catch (e) {}
  ctz = ctz || tz_();
  const nextDay = d => new Date(Date.parse(d) + 86400000).toISOString().slice(0, 10);
  const a = Utilities.parseDate(q.from, ctz, 'yyyy-MM-dd'), b = Utilities.parseDate(nextDay(q.to), ctz, 'yyyy-MM-dd');
  const out = [];
  cal.getEvents(a, b).forEach(ev => {
    let st = null; try { st = ev.getMyStatus(); } catch (e) {}
    if (st === CalendarApp.GuestStatus.NO) return;                       // відмовлені зустрічі не показуємо
    const allDay = ev.isAllDayEvent(), s = ev.getStartTime(), e = ev.getEndTime();
    const date = Utilities.formatDate(s, ctz, 'yyyy-MM-dd');
    if (date < q.from || date > q.to) return;
    const priv = ev.getVisibility() === CalendarApp.Visibility.PRIVATE;
    out.push({ id: String(ev.getId()), title: priv ? 'Зайнято' : String(ev.getTitle() || '(без назви)'), date: date,
      start: allDay ? '' : Utilities.formatDate(s, ctz, 'HH:mm'), end: allDay ? '' : Utilities.formatDate(e, ctz, 'HH:mm'),
      allDay: !!allDay, hours: allDay ? 0 : Math.min(12, Math.round((e.getTime() - s.getTime()) / 3600000 * 4) / 4) });
  });
  out.sort((x, y) => (x.date + x.start).localeCompare(y.date + y.start));
  return { ok: true, status: 'ok', events: out };
}

/* ================= довідники ================= */
function readLists_() {
  const L = JSON.parse(JSON.stringify(DEFAULT_LISTS));
  const sh = SpreadsheetApp.getActive().getSheetByName(CFG.REF);
  if (!sh || sh.getLastRow() < 2) return L;
  const vals = sh.getDataRange().getDisplayValues();
  for (let r = 0; r < Math.min(6, vals.length); r++) {
    const low = vals[r].map(x => String(x).trim().toLowerCase());
    if (low.indexOf('бізнес-напрями') < 0) continue;
    Object.keys(LIST_HEADERS).forEach(k => {
      const c = low.indexOf(LIST_HEADERS[k].toLowerCase()); if (c < 0) return;
      const arr = [];
      for (let rr = r + 1; rr < vals.length; rr++) { const v = String(vals[rr][c]).trim(); if (v) arr.push(v); }
      if (arr.length) L[k] = arr;
    });
    const pc = low.indexOf('параметри');
    if (pc >= 0) for (let rr = r + 1; rr < vals.length; rr++) if (/норма/i.test(vals[rr][pc])) { const x = parseFloat(String(vals[rr][pc + 1]).replace(',', '.')); if (x) L.norm = x; }
    break;
  }
  return L;
}
function writeLists_(lists) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(CFG.REF), hr = 0, cols = {};
  if (sh) {
    const vals = sh.getDataRange().getDisplayValues();
    for (let r = 0; r < Math.min(6, vals.length); r++) {
      const low = vals[r].map(x => String(x).trim().toLowerCase());
      if (low.indexOf('бізнес-напрями') < 0) continue;
      hr = r + 1; Object.keys(LIST_HEADERS).forEach(k => { const c = low.indexOf(LIST_HEADERS[k].toLowerCase()); if (c >= 0) cols[k] = c + 1; });
      const pc = low.indexOf('параметри'); if (pc >= 0) cols.norm = pc + 1;
      break;
    }
  } else sh = ss.insertSheet(CFG.REF);
  if (!hr) {
    hr = 1; let c = 1;
    Object.keys(LIST_HEADERS).forEach(k => { sh.getRange(1, c).setValue(LIST_HEADERS[k]).setFontWeight('bold'); cols[k] = c; c++; });
    sh.getRange(1, c).setValue('Параметри').setFontWeight('bold'); cols.norm = c;
  }
  Object.keys(LIST_HEADERS).forEach(k => {
    const arr = lists[k]; if (!arr || !cols[k]) return;
    const height = Math.max(sh.getMaxRows() - hr, arr.length);
    if (sh.getMaxRows() < hr + arr.length) sh.insertRowsAfter(sh.getMaxRows(), hr + arr.length - sh.getMaxRows());
    sh.getRange(hr + 1, cols[k], height, 1).clearContent();
    if (arr.length) sh.getRange(hr + 1, cols[k], arr.length, 1).setValues(arr.map(v => [v]));
  });
  if (cols.norm && lists.norm) sh.getRange(hr + 1, cols.norm, 1, 2).setValues([['Норма год/день', lists.norm]]);
}

/* ================= експорт у нову Google Таблицю ================= */
function exportSheet_(q) {
  const title = String(q.title || 'HONEY — задачі').slice(0, 150);
  const sheets = q.sheets || [];
  if (!sheets.length) return { ok: false, error: 'empty' };
  const ss = SpreadsheetApp.create(title);
  try { ss.setSpreadsheetTimeZone(tz_()); } catch (e) {}   // той самий пояс, що й у базі: дати не зсуваються
  sheets.forEach((s, i) => {
    const sh = i === 0 ? ss.getSheets()[0].setName(s.name) : ss.insertSheet(s.name);
    const rows = (s.rows || []).map(r => r.map((v, c) => (s.dateCols || []).indexOf(c) >= 0 && v ? fromIso_(v) : v));
    if (!rows.length) return;
    const w = Math.max.apply(null, rows.map(r => r.length));
    const norm = rows.map(r => r.concat(Array(w - r.length).fill('')));
    sh.getRange(1, 1, norm.length, w).setValues(norm);
    sh.getRange(1, 1, 1, w).setFontWeight('bold').setBackground('#FDF1D4');
    sh.setFrozenRows(1);
    (s.dateCols || []).forEach(c => sh.getRange(2, c + 1, Math.max(1, norm.length - 1), 1).setNumberFormat('dd.mm.yyyy'));
    (s.widths || []).forEach((px, c) => sh.setColumnWidth(c + 1, px));
    if (s.filter && norm.length > 1) sh.getRange(1, 1, norm.length, w).createFilter();
    if (s.wrapCol !== undefined) sh.getRange(2, s.wrapCol + 1, Math.max(1, norm.length - 1), 1).setWrap(true);
  });
  const url = ss.getUrl();
  let log = SpreadsheetApp.getActive().getSheetByName(CFG.EXPORTS);
  if (!log) { log = SpreadsheetApp.getActive().insertSheet(CFG.EXPORTS); log.hideSheet(); }
  log.appendRow([new Date(), title, url, q.count || '', q.scope || '']);
  return { ok: true, url, id: ss.getId() };
}
function readExports_() {
  const log = SpreadsheetApp.getActive().getSheetByName(CFG.EXPORTS);
  if (!log || log.getLastRow() < 1) return [];
  const n = log.getLastRow(), from = Math.max(1, n - 7);
  return log.getRange(from, 1, n - from + 1, 5).getValues().reverse()
    .map(r => ({ at: r[0] instanceof Date ? r[0].toISOString() : '', title: r[1], url: r[2], count: r[3], scope: r[4] }));
}
