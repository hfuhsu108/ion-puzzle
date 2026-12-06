/**
 * 化合物拼圖「挑戰」頁的成績收件（PROJECT_PLAN D30、D41）。
 * 綁在老師新開的試算表上（擴充功能 → Apps Script），部署成網頁應用程式後，
 * 把網址貼進 index.html 的 UPLOAD_URL。三關寫進同一個工作表，用「關卡」欄區分。
 */
const SHEET_NAME = '成績';
const HEADER = ['時間', '關卡', '班級', '座號', '姓名', '範圍', '星數', '用時（秒）', '錯題'];
const FIELDS = ['level', 'cls', 'no', 'name', 'range', 'stars', 'seconds', 'wrong'];
const MAX_LEN = 500;

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const d = JSON.parse(e.postData.contents);
    if (!d.cls || !d.no || !d.name) return reply({ ok: false, error: '班級、座號、姓名要填' });
    // 多人同時送出時，第一次建表頭與 appendRow 要排隊，避免表頭寫兩次
    lock.waitLock(10000);
    // 去重（D42）：學生端逾時放棄後這裡仍會寫完，重送帶同一個 rid → 直接回成功、不再寫一列。查重要在鎖內，兩個請求才不會同時判定「沒寫過」
    const cache = CacheService.getScriptCache();
    const key = d.rid ? 'rid:' + String(d.rid).slice(0, 40) : '';
    if (key && cache.get(key)) return reply({ ok: true, dup: true });
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEADER);
      sh.setFrozenRows(1);
    }
    sh.appendRow([new Date()].concat(FIELDS.map(k => cell(d[k]))));
    if (key) cache.put(key, '1', 21600);   // 6 小時是 CacheService 上限
    return reply({ ok: true });
  } catch (err) {
    return reply({ ok: false, error: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

// 純數字（班級、座號）存成數字，老師好排序（D42）；學生輸入的字串若以 = + - @ 開頭，試算表會當成公式執行，前面補 ' 讓它保持文字
function cell(v) {
  if (typeof v === 'number') return v;
  const s = String(v == null ? '' : v).slice(0, MAX_LEN);
  if (/^\d{1,9}$/.test(s)) return Number(s);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
