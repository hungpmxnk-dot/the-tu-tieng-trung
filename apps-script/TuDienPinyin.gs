/**
 * Tự điền Pinyin cho Google Sheet "Thẻ tiếng Trung".
 *
 * - Gõ chữ Hán vào cột A  →  cột B (Pinyin) tự được điền.
 * - Pinyin bạn tự gõ sẽ được giữ nguyên, script không ghi đè.
 * - Sửa chữ Hán: nếu pinyin cũ là do script điền thì được cập nhật theo.
 * - Menu "Pinyin" → "Điền pinyin cho các ô còn trống" để điền cho từ đã có sẵn.
 *
 * Dùng thư viện pinyin-pro (nhận diện theo từ nên đọc đúng chữ đa âm, vd 银行 → yín háng).
 * Thanh nhẹ chưa nhận được (谢谢 → xiè xiè): sửa tay ở cột B, script sẽ giữ nguyên.
 */

const COT_HAN_TU = 1;   // cột A
const COT_PINYIN = 2;   // cột B
const DONG_TIEU_DE = 1; // dòng 1 là tiêu đề
const LIB_URL = 'https://cdn.jsdelivr.net/npm/pinyin-pro@3.26.0/dist/index.js';

/* ---------- menu ---------- */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Pinyin')
    .addItem('Bật tự động điền pinyin', 'batTuDong')
    .addItem('Điền pinyin cho các ô còn trống', 'dienTatCa')
    .addToUi();
}

/** Tạo trigger để mỗi lần sửa ô chữ Hán thì tự điền pinyin (chỉ cần chạy 1 lần). */
function batTuDong() {
  const ss = SpreadsheetApp.getActive();
  const daCo = ScriptApp.getProjectTriggers()
    .some(t => t.getHandlerFunction() === 'khiSuaO');
  if (!daCo) {
    ScriptApp.newTrigger('khiSuaO').forSpreadsheet(ss).onEdit().create();
  }
  dienTatCa();
  ss.toast('Đã bật. Từ giờ gõ chữ Hán ở cột A, pinyin sẽ tự hiện ở cột B.', 'Pinyin', 6);
}

/** Điền pinyin cho mọi dòng có chữ Hán mà cột Pinyin còn trống. */
function dienTatCa() {
  const sh = SpreadsheetApp.getActiveSheet();
  const last = sh.getLastRow();
  if (last <= DONG_TIEU_DE) return;
  const n = last - DONG_TIEU_DE;
  const han = sh.getRange(DONG_TIEU_DE + 1, COT_HAN_TU, n, 1).getValues();
  const pyRange = sh.getRange(DONG_TIEU_DE + 1, COT_PINYIN, n, 1);
  const py = pyRange.getValues();
  let dem = 0;
  for (let i = 0; i < n; i++) {
    const h = String(han[i][0]).trim();
    if (h && !String(py[i][0]).trim()) { py[i][0] = taoPinyin(h); dem++; }
  }
  if (dem) pyRange.setValues(py);
  SpreadsheetApp.getActive().toast(`Đã điền pinyin cho ${dem} từ.`, 'Pinyin', 4);
}

/* ---------- trigger khi sửa ô ---------- */
function khiSuaO(e) {
  const r = e.range;
  if (r.getColumn() > COT_HAN_TU || r.getLastColumn() < COT_HAN_TU) return;
  const sh = r.getSheet();
  const dau = Math.max(r.getRow(), DONG_TIEU_DE + 1);
  const cuoi = r.getLastRow();
  if (cuoi < dau) return;
  const n = cuoi - dau + 1;

  const han = sh.getRange(dau, COT_HAN_TU, n, 1).getValues();
  const pyRange = sh.getRange(dau, COT_PINYIN, n, 1);
  const py = pyRange.getValues();
  const motO = n === 1 && r.getNumRows() === 1;
  let doi = false;

  for (let i = 0; i < n; i++) {
    const h = String(han[i][0]).trim();
    const cu = String(py[i][0]).trim();
    if (!h) continue;
    // Ghi khi pinyin trống, hoặc khi pinyin cũ chính là do script tạo từ chữ Hán cũ
    const pyCuDoScript = motO && e.oldValue && cu === taoPinyin(String(e.oldValue).trim());
    if (!cu || pyCuDoScript) { py[i][0] = taoPinyin(h); doi = true; }
  }
  if (doi) pyRange.setValues(py);
}

/* ---------- chuyển chữ Hán → pinyin ---------- */
function taoPinyin(hanTu) {
  if (!/[㐀-鿿]/.test(hanTu)) return '';
  return thuVien_().pinyin(hanTu);
}

let _thuVien = null;
function thuVien_() {
  if (_thuVien) return _thuVien;
  const code = layMaThuVien_();
  const g = {};
  // Nạp thư viện dạng UMD vào đối tượng g (không đụng tới biến toàn cục)
  new Function('globalThis', 'self', 'exports', 'module', 'define', code)
    .call(g, g, g, undefined, undefined, undefined);
  _thuVien = g.pinyinPro;
  return _thuVien;
}

/** Lấy mã thư viện, lưu đệm 6 giờ (chia nhỏ vì mỗi mục đệm tối đa 100KB). */
function layMaThuVien_() {
  const cache = CacheService.getScriptCache();
  const KHOI = 90000;
  const soKhoi = Number(cache.get('pp_n') || 0);
  if (soKhoi) {
    const keys = Array.from({ length: soKhoi }, (_, i) => 'pp_' + i);
    const got = cache.getAll(keys);
    if (keys.every(k => got[k] != null)) return keys.map(k => got[k]).join('');
  }
  const code = UrlFetchApp.fetch(LIB_URL).getContentText();
  const parts = {};
  let i = 0;
  for (let p = 0; p < code.length; p += KHOI) parts['pp_' + i++] = code.slice(p, p + KHOI);
  parts.pp_n = String(i);
  try { cache.putAll(parts, 21600); } catch (err) { /* bỏ qua nếu đệm đầy */ }
  return code;
}
