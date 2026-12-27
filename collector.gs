// 轉出之前：成績收件程式（Google Apps Script）
// 部署步驟：
// 1. 新建一個 Google 試算表 → 擴充功能 → Apps Script，把這個檔案的內容整個貼上、存檔
// 2. 部署 → 新增部署作業 → 類型選「網頁應用程式」
//    執行身分：我；誰可以存取：所有人
// 3. 複製網址（https://script.google.com/macros/s/.../exec），貼到 index.html 的 COLLECT_URL
// 之後改這支程式要「管理部署作業 → 編輯 → 版本選新版本」，網址才會沿用

const SHEET = '成績';
const COLS = ['收件時間', '規則版本', '課程代碼', '教案', '裝置第幾局', '總分', '等級',
  '交班', '準備', '途中', '到院', '效率', '結果', '出發前分鐘', '未請示給藥', '事件', '中的陷阱',
  '姓名', '員工編號', '單位', '亂數種子', '模式', '職級', '難易度'];

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    // 只收遊戲送來的格式，其餘略過
    if (d.k !== 'end' || !/^[a-z0-9]{2,12}$/.test(String(d.case)) || !/^v\d{4}\.\d{2}\.\d{2}[a-z]?$/.test(d.v)) return out('skip');
    const num = (x, max) => { const n = Number(x); return isFinite(n) ? Math.max(0, Math.min(max, n)) : ''; };
    const txt = (x, len) => String(x == null ? '' : x).replace(/^[=+\-@]/, "'").slice(0, len);  // 防公式注入
    // 直接寫台北時間文字，不受試算表時區影響
    const row = [Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy/MM/dd HH:mm:ss'), d.v, txt(d.cls, 20), d.case, num(d.n, 100000), num(d.total, 100), txt(d.grade, 1),
      num(d.hand, 30), num(d.prep, 30), num(d.road, 50), num(d.arr, 30), num(d.eff, 30), txt(d.outcome, 20),
      num(d.used, 200), num(d.orderViol, 50), txt(d.events, 300), txt(d.traps, 1000),
      txt(d.name, 20), txt(d.emp, 20), txt(d.unit, 30), num(d.seed, 4294967296), txt(d.mode, 4), txt(d.role, 10), txt(d.diff, 4)];
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try { sheet().appendRow(row); } finally { lock.releaseLock(); }
    return out('ok');
  } catch (err) {
    return out('error');
  }
}

function sheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) { sh = ss.insertSheet(SHEET); sh.appendRow(COLS); sh.setFrozenRows(1); }
  // 新增欄位時補上表頭
  if (sh.getLastColumn() < COLS.length) sh.getRange(1, 1, 1, COLS.length).setValues([COLS]);
  return sh;
}

function out(s) { return ContentService.createTextOutput(s); }
