/**
 * レシピ帳の保存係（Google Apps Script）
 * レシピはこのスプレッドシートの「レシピ」シート、写真は自分のドライブの「レシピ帳の写真」に入る。
 * 使い方は README.md。
 */
const SHEET = 'レシピ';
const FOLDER = 'レシピ帳の写真';
const COLS = ['ID', '料理名', '何人分', '材料', '作り方', '調整メモ', '参考URL', '写真ID', '更新日時'];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('レシピ帳').addItem('合言葉を決める', 'setup').addToUi();
}

/** メニューから実行する。シートと写真フォルダを用意し、合言葉を決める（決め直しもこれ） */
function setup() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('合言葉を決める', '8文字以上。ほかのサービスのパスワードは使わないでください。', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const key = res.getResponseText().trim();
  if (key.length < 8) { ui.alert('8文字以上にしてください。'); return; }
  const props = PropertiesService.getScriptProperties();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(SHEET)) {
    const sh = ss.insertSheet(SHEET);
    sh.getRange(1, 1, sh.getMaxRows(), COLS.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  if (!props.getProperty('FOLDER_ID')) props.setProperty('FOLDER_ID', DriveApp.createFolder(FOLDER).getId());
  props.setProperty('KEY', key);
  ui.alert('準備ができました。');
}

function doGet() {
  return ContentService.createTextOutput('レシピ帳の保存係は動いています。');
}

function doPost(e) {
  let out;
  try {
    const q = JSON.parse(e.postData.contents);
    const key = PropertiesService.getScriptProperties().getProperty('KEY');
    if (!key) out = { ok: false, error: 'setup' };
    else if (String(q.key) !== key) { Utilities.sleep(1000); out = { ok: false, error: 'key' }; }
    else if (q.action === 'list') out = { ok: true, recipes: list_() };
    else if (q.action === 'photo') out = { ok: true, data: photo_(q.id) };
    else if (q.action === 'save') out = { ok: true, recipe: locked_(() => save_(q.recipe, q.photoData)) };
    else if (q.action === 'delete') { locked_(() => delete_(q.id)); out = { ok: true }; }
    else out = { ok: false, error: 'action' };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function locked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { const r = fn(); SpreadsheetApp.flush(); return r; } finally { lock.releaseLock(); }
}

function sheet_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET);
  if (!sh) throw new Error('「レシピ」シートがありません');
  return sh;
}

function rows_() {
  const sh = sheet_(), n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, COLS.length).getValues() : [];
}

/** 材料は「玉ねぎ：1/2個」を1行に1つ。シートで直接直してもよい */
function toRecipe_(r) {
  return {
    id: String(r[0]), title: String(r[1]), serves: Math.max(1, Math.round(Number(r[2])) || 1),
    ing: String(r[3]).split('\n').filter(x => x.trim()).map(x => {
      const m = x.match(/^(.*?)[：:](.*)$/);
      return m ? { n: m[1].trim(), a: m[2].trim() } : { n: x.trim(), a: '' };
    }),
    steps: String(r[4]), memo: String(r[5]), url: String(r[6]), photo: String(r[7])
  };
}

/** 新しい順（下の行ほど新しい） */
function list_() {
  return rows_().filter(r => r[0] && r[1]).map(toRecipe_).reverse();
}

/** 「=」などで始まる文字が数式にならないようにする */
function text_(s) {
  s = String(s == null ? '' : s);
  return /^[=+\-'@]/.test(s) ? "'" + s : s;
}

function save_(r, photoData) {
  if (!r || !/^[\w-]{1,40}$/.test(r.id) || !String(r.title || '').trim()) throw new Error('レシピの形が正しくありません');
  const sh = sheet_(), rows = rows_(), i = rows.findIndex(x => String(x[0]) === r.id);
  const old = i >= 0 ? String(rows[i][7]) : '';
  const photo = photoData ? savePhoto_(r.id, photoData) : old;
  const ing = (r.ing || []).map(x => {
    const n = String(x.n || '').replace(/[：:\n]/g, ' ').trim(), a = String(x.a || '').replace(/\n/g, ' ').trim();
    return a ? n + '：' + a : n;
  }).join('\n');
  const now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
  const row = [r.id, String(r.title).trim(), String(Math.max(1, Math.round(Number(r.serves)) || 1)), ing, r.steps, r.memo, r.url, photo, now];
  const at = i >= 0 ? i + 2 : sh.getLastRow() + 1;
  if (at > sh.getMaxRows()) sh.insertRowAfter(sh.getMaxRows());
  sh.getRange(at, 1, 1, COLS.length).setNumberFormat('@').setValues([row.map(text_)]);
  if (photoData && old) trash_(old);
  return toRecipe_(row.map(x => String(x == null ? '' : x)));
}

function savePhoto_(id, data) {
  const m = String(data).match(/^data:image\/jpeg;base64,([A-Za-z0-9+\/=]+)$/);
  if (!m || m[1].length > 6e6) throw new Error('写真の形が正しくありません');
  const folder = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('FOLDER_ID'));
  return folder.createFile(Utilities.newBlob(Utilities.base64Decode(m[1]), 'image/jpeg', id + '.jpg')).getId();
}

/** レシピのシートに載っている写真だけを返す（ドライブのほかのファイルは返さない） */
function photo_(id) {
  if (!id || !rows_().some(r => String(r[7]) === String(id))) throw new Error('写真がありません');
  return 'data:image/jpeg;base64,' + Utilities.base64Encode(DriveApp.getFileById(id).getBlob().getBytes());
}

/** 写真はドライブのゴミ箱へ。シートの行は消える（シートの変更履歴からは戻せる） */
function delete_(id) {
  const i = rows_().findIndex(r => String(r[0]) === String(id));
  if (i < 0) return;
  const photo = String(rows_()[i][7]);
  sheet_().deleteRow(i + 2);
  if (photo) trash_(photo);
}

function trash_(id) {
  try { DriveApp.getFileById(id).setTrashed(true); } catch (e) { console.warn(e); }
}
