// «Коммуналка» — сервер. Страница (то, что видно) лежит на GitHub Pages: PAGE_URL ниже.
// Здесь только данные и доступ: таблица «Коммуналка — данные», проверка ключа из ссылки, файлы на Диске.
// Страница обращается сюда запросами (doPost) без входа в Google, поэтому открывается при любом аккаунте.
// Развертывание: веб-приложение, «Выполнять от имени: Я», «У кого есть доступ: Все». Новое развертывание НЕ создавать —
// изменения выпускать через «Управление развертываниями → карандаш → Новая версия», иначе сменится адрес сервера.
// Ссылки для людей: функция links → «Выполнить», они появятся в журнале.
const PAGE_URL = 'https://ibonpoc.github.io/kommunalka/';
const PROPS = PropertiesService.getScriptProperties();
const COLS = ['apts', 'svcs', 'months', 'pays', 'todo'];

function setup() {
  if (!PROPS.getProperty('SHEET')) {
    const ss = SpreadsheetApp.create('Коммуналка — данные');
    const sh = ss.getSheets()[0]; sh.setName('docs');
    sh.getRange('A:D').setNumberFormat('@'); sh.appendRow(['collection', 'id', 'json', 'updated']); sh.setFrozenRows(1);
    PROPS.setProperty('SHEET', ss.getId());
  }
  if (!PROPS.getProperty('OWNER_KEY')) PROPS.setProperty('OWNER_KEY', Utilities.getUuid().replace(/-/g, ''));
  if (!PROPS.getProperty('TENANT_KEY')) PROPS.setProperty('TENANT_KEY', Utilities.getUuid().replace(/-/g, '').slice(0, 16));
  Logger.log('Готово. Таблица: ' + SpreadsheetApp.openById(PROPS.getProperty('SHEET')).getUrl());
  links();
}

function links() {
  Logger.log('ВАША ссылка (и мамы) — всё видно и можно править:\n' + PAGE_URL + '?k=' + PROPS.getProperty('OWNER_KEY'));
  Logger.log('ССЫЛКА ЖИЛЬЦА — только его счета, без права правки:\n' + PAGE_URL + '?k=' + PROPS.getProperty('TENANT_KEY'));
}

// Если ссылку жильца надо отозвать: выполните newTenantLink — старая перестанет работать.
function newTenantLink() { PROPS.setProperty('TENANT_KEY', Utilities.getUuid().replace(/-/g, '').slice(0, 16)); links(); }

// Все запросы страницы: {fn, args} → {ok, result} или {ok: false, error}. Доступ проверяется в каждой функции по ключу.
function doPost(e) {
  const api = {api_load: api_load, api_set: api_set, api_del: api_del, api_file: api_file};
  let out;
  try {
    const q = JSON.parse(e.postData.contents), f = api[q && q.fn];
    if (!f || !Array.isArray(q.args)) throw new Error('неверный запрос');
    out = {ok: true, result: f.apply(null, q.args)};
  } catch (err) { out = {ok: false, error: String(err && err.message || err)}; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// Старые ссылки вида script.google.com/…/exec?k=… ведут на страницу с тем же ключом.
function doGet(e) {
  const k = String((e && e.parameter && e.parameter.k) || '').replace(/[^\w-]/g, '').slice(0, 64);
  const t = HtmlService.createTemplate('<!doctype html><html><body style="margin:0;background:#0f1115;color:#e8eaed;font:16px -apple-system,system-ui,sans-serif">'
    + '<div style="max-width:420px;margin:18vh auto 0;padding:0 24px;text-align:center"><p style="font-size:20px;font-weight:600;margin:0 0 8px">Коммуналка переехала</p>'
    + '<p style="color:#9aa0a6;margin:0 0 20px">Откройте её по новому адресу и сохраните его в закладки.</p>'
    + '<a href="<?= url ?>" target="_top" style="display:inline-block;background:#5b8def;color:#fff;text-decoration:none;font-weight:600;padding:14px 22px;border-radius:12px">Открыть Коммуналку</a></div>'
    + '<script>try { window.top.location.replace(<?!= JSON.stringify(url) ?>); } catch (e) {}</script></body></html>');
  t.url = PAGE_URL + (k ? '?k=' + k : '');
  return t.evaluate().setTitle('Коммуналка').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function role_(k) {
  if (k && k === PROPS.getProperty('OWNER_KEY')) return 'owner';
  if (k && k === PROPS.getProperty('TENANT_KEY')) return 'tenant';
  throw new Error('нет доступа — откройте ссылку целиком');
}
function sheet_() { return SpreadsheetApp.openById(PROPS.getProperty('SHEET')).getSheetByName('docs'); }

function api_load(k) {
  const role = role_(k), data = {apts: [], svcs: [], months: [], pays: [], todo: []};
  sheet_().getDataRange().getValues().slice(1).forEach(r => {
    const c = String(r[0]); if (!data[c]) return;
    let x; try { x = JSON.parse(r[2]); } catch (e) { return; }
    x.id = String(r[1]); data[c].push(x);
  });
  if (role === 'tenant') { // жильцу — только его счета: без заметок, ссылок, дел и черновиков
    data.apts = data.apts.map(a => ({id: a.id, name: a.name, address: a.address, tenant: a.tenant, area: a.area, residents: a.residents, lang: a.lang, order: a.order}));
    data.svcs = data.svcs.map(s => { const y = Object.assign({}, s); delete y.info; delete y.links; delete y.send; delete y.pay; return y; });
    data.months = data.months.filter(m => m.issued).map(m => { const y = Object.assign({}, m); delete y.log; return y; });
    data.todo = [];
  }
  const out = {role: role, data: data};
  if (role === 'owner') out.tenantKey = PROPS.getProperty('TENANT_KEY'); // чтобы владелец видел ссылку жильца в «Настройках»
  return out;
}

function api_set(k, col, id, json) {
  if (role_(k) !== 'owner') throw new Error('только просмотр');
  if (COLS.indexOf(col) < 0 || !/^[\w.:@+~-]{1,200}$/.test(id) || json.length > 45000) throw new Error('неверные данные');
  JSON.parse(json);
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sh = sheet_(), n = sh.getLastRow(), ids = n > 1 ? sh.getRange(2, 1, n - 1, 2).getValues() : [];
    for (let i = 0; i < ids.length; i++) if (ids[i][0] === col && String(ids[i][1]) === id) { sh.getRange(i + 2, 3, 1, 2).setValues([[json, new Date().toISOString()]]); return true; }
    sh.appendRow([col, id, json, new Date().toISOString()]); return true;
  } finally { lock.releaseLock(); }
}

function api_del(k, col, id) {
  if (role_(k) !== 'owner') throw new Error('только просмотр');
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sh = sheet_(), n = sh.getLastRow(), ids = n > 1 ? sh.getRange(2, 1, n - 1, 2).getValues() : [];
    for (let i = ids.length - 1; i >= 0; i--) if (ids[i][0] === col && String(ids[i][1]) === id) sh.deleteRow(i + 2);
    return true;
  } finally { lock.releaseLock(); }
}

// PDF и копия данных: файл кладётся в папку «Коммуналка — файлы» на вашем Диске.
// PDF открывается по ссылке всем, у кого она есть (чтобы жилец мог скачать свой счёт); копия данных — только вам.
function api_file(k, name, b64, mime) {
  const role = role_(k), pdf = mime === 'application/pdf';
  if (role !== 'owner' && !pdf) throw new Error('только просмотр');
  if (b64.length > 8000000) throw new Error('файл слишком большой');
  const it = DriveApp.getFoldersByName('Коммуналка — файлы'), folder = it.hasNext() ? it.next() : DriveApp.createFolder('Коммуналка — файлы');
  const f = folder.createFile(Utilities.newBlob(Utilities.base64Decode(b64), mime, String(name).slice(0, 120)));
  if (pdf) f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return f.getUrl();
}