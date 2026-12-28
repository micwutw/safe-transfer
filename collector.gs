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
    if (d.k === 'oral') return oral(d);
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

// ===== 口頭交班 AI 評分（Gemini）=====
// 金鑰放在「專案設定 → 指令碼屬性」GEMINI_KEY；沒有金鑰就回 nokey，遊戲照樣用關鍵詞評分
function oral(d) {
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_KEY');
  if (!key) return json({ ok: false, err: 'nokey' });
  const txt = String(d.txt || '').slice(0, 1500);
  if (txt.length < 10 || !/^[a-z0-9]{2,12}$/.test(String(d.case))) return json({ ok: false, err: 'bad' });
  // 簡單限流：全站每分鐘 20 次，避免免費額度被灌爆
  const cache = CacheService.getScriptCache(), slot = 'rl' + Math.floor(Date.now() / 60000);
  const used = Number(cache.get(slot) || 0);
  if (used >= 20) return json({ ok: false, err: 'busy' });
  cache.put(slot, String(used + 1), 120);
  const list = (a) => (Array.isArray(a) ? a : []).slice(0, 15).map((x) => '- ' + String(x).slice(0, 200)).join('\n');
  const prompt = [
    '你是急診護理教師，評一段「轉院到院時的口頭交班」逐字稿（語音辨識產生，可能有錯字、同音字，請寬容判讀）。',
    '教案：' + String(d.title || '').slice(0, 80),
    '病人摘要：' + String(d.brief || '').slice(0, 400),
    '應交代的重點：\n' + list(d.keys),
    '途中實際發生的事：\n' + list(d.events),
    '到院時最後生命徵象：' + String(d.vitals || '').slice(0, 120),
    '逐字稿：「' + txt + '」',
    '你只看得到文字，不要評語速、語氣或音量。errors 只列「講出來但與摘要、事件或生命徵象矛盾」的內容；沒講到的放 missing，不放 errors。',
    '請依 SBAR 評分並只回 JSON：{"score":0到10的整數,"order":"順序是否合乎 SBAR，一句話","clarity":"用詞與條理是否清楚，一句話","errors":["講錯的數字或事實，逐條，沒有就空陣列"],"missing":["漏掉的關鍵資訊，最多 4 條"],"feedback":"給學員的建議，繁體中文 80 字內，具體可改進"}',
  ].join('\n\n');
  // 依序試：lite 系列 1 秒內回；flash-latest 實測要 2 分多鐘，不用。額度不足（429）或下架（404）就換下一個
  const payload = JSON.stringify({ contents: [{ parts: [{ text: prompt }] }], generationConfig: { responseMimeType: 'application/json', temperature: 0.2 } });
  let res, model;
  for (model of ['gemini-3.5-flash-lite', 'gemini-flash-lite-latest']) {
    res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { 'x-goog-api-key': key }, payload: payload });
    if (res.getResponseCode() === 200) break;
  }
  if (res.getResponseCode() !== 200) return json({ ok: false, err: 'api' + res.getResponseCode() });
  try {
    const t = JSON.parse(res.getContentText()).candidates[0].content.parts[0].text;
    const r = JSON.parse(t);
    return json({ ok: true, model: model, score: Math.max(0, Math.min(10, Number(r.score) || 0)), order: String(r.order || ''), clarity: String(r.clarity || ''),
      errors: (r.errors || []).slice(0, 5).map(String), missing: (r.missing || []).slice(0, 4).map(String), feedback: String(r.feedback || '').slice(0, 200) });
  } catch (err) {
    return json({ ok: false, err: 'parse' });
  }
}
function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// 編輯器內測試 AI 評分用
function testOral() {
  const r = oral({ case: 'aod', title: '主動脈剝離，轉心臟外科', brief: '52 歲男性，A 型主動脈剝離。', txt: '這位是52歲男性，A型主動脈剝離，轉來緊急手術。esmolol現在100，心跳72，血壓138/84。有給morphine，沒有給aspirin。最後血壓135/80、心跳70、血氧97。麻煩請開刀房準備。', keys: ['A 型剝離、範圍與心包膜積液', '雙手血壓差', 'esmolol 劑量與心跳、血壓變化', '已給 morphine，沒有給 aspirin', '最後一組生命徵象'], events: ['又痛起來，血壓上升'], vitals: 'HR 70、BP 135/80、SpO2 97%' });
  Logger.log(r.getContent());
}
