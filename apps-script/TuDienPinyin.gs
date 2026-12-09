/**
 * Tự điền Pinyin và Nghĩa cho Google Sheet "Thẻ tiếng Trung".
 *
 * - Gõ chữ Hán vào cột A  →  cột B (Pinyin) và cột C (Nghĩa) tự được điền.
 * - Ô bạn tự gõ sẽ được giữ nguyên, script không ghi đè.
 * - Sửa chữ Hán: ô nào do script điền trước đó thì được cập nhật theo.
 * - Menu "Pinyin" → "Điền cho các ô còn trống" để điền cho các dòng đã có sẵn.
 *
 * Pinyin: thư viện pinyin-pro (nhận diện theo từ nên đọc đúng chữ đa âm, vd 银行 → yín háng).
 *   Thanh nhẹ chưa nhận được (谢谢 → xiè xiè): sửa tay ở cột B, script sẽ giữ nguyên.
 * Nghĩa: Google Dịch (LanguageApp). Với từ đơn lẻ, bản dịch đôi khi chưa sát — nên xem lại.
 */

const COT_HAN_TU = 1;   // cột A
const COT_PINYIN = 2;   // cột B
const COT_NGHIA = 3;    // cột C
const DONG_TIEU_DE = 1; // dòng 1 là tiêu đề
const LIB_URL = 'https://cdn.jsdelivr.net/npm/pinyin-pro@3.26.0/dist/index.js';

/* ---------- menu ---------- */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Pinyin')
    .addItem('Bật tự động điền pinyin + nghĩa', 'batTuDong')
    .addItem('Điền cho các ô còn trống', 'dienTatCa')
    .addToUi();
}

/** Tạo trigger để mỗi lần sửa ô chữ Hán thì tự điền (chỉ cần chạy 1 lần). */
function batTuDong() {
  const ss = SpreadsheetApp.getActive();
  const daCo = ScriptApp.getProjectTriggers()
    .some(t => t.getHandlerFunction() === 'khiSuaO');
  if (!daCo) {
    ScriptApp.newTrigger('khiSuaO').forSpreadsheet(ss).onEdit().create();
  }
  dienTatCa();
  ss.toast('Đã bật. Gõ chữ Hán ở cột A, pinyin và nghĩa sẽ tự hiện ở cột B, C.', 'Pinyin', 6);
}

/** Điền pinyin + nghĩa cho mọi dòng có chữ Hán mà ô còn trống. */
function dienTatCa() {
  const sh = SpreadsheetApp.getActiveSheet();
  const last = sh.getLastRow();
  if (last <= DONG_TIEU_DE) return;
  const dem = xuLyDong_(sh, DONG_TIEU_DE + 1, last - DONG_TIEU_DE, null);
  SpreadsheetApp.getActive().toast(`Đã điền ${dem} ô.`, 'Pinyin', 4);
}

/* ---------- trigger khi sửa ô ---------- */
function khiSuaO(e) {
  const r = e.range;
  if (r.getColumn() > COT_HAN_TU || r.getLastColumn() < COT_HAN_TU) return;
  const dau = Math.max(r.getRow(), DONG_TIEU_DE + 1);
  const cuoi = r.getLastRow();
  if (cuoi < dau) return;
  const motO = r.getNumRows() === 1 && r.getNumColumns() === 1;
  const hanCu = motO && e.oldValue ? String(e.oldValue).trim() : null;
  xuLyDong_(r.getSheet(), dau, cuoi - dau + 1, hanCu);
}

/**
 * Điền cột B, C cho n dòng bắt đầu từ dòng `dau`.
 * hanCu: chữ Hán trước khi sửa (chỉ có khi sửa 1 ô) — dùng để nhận ra ô do script điền.
 */
function xuLyDong_(sh, dau, n, hanCu) {
  const data = sh.getRange(dau, COT_HAN_TU, n, COT_NGHIA).getValues();
  const pyCu = hanCu ? taoPinyin(hanCu) : null;
  const nghiaCu = hanCu ? dich_(hanCu) : null;
  const py = [], nghia = [];
  let dem = 0;
  data.forEach(row => {
    const h = String(row[COT_HAN_TU - 1]).trim();
    let p = row[COT_PINYIN - 1], m = row[COT_NGHIA - 1];
    if (h) {
      const pStr = String(p).trim(), mStr = String(m).trim();
      if (!pStr || (pyCu && pStr === pyCu)) { p = taoPinyin(h); dem++; }
      if (!mStr || (nghiaCu && mStr === nghiaCu)) { m = dich_(h); dem++; }
    }
    py.push([p]); nghia.push([m]);
  });
  if (dem) {
    sh.getRange(dau, COT_PINYIN, n, 1).setValues(py);
    sh.getRange(dau, COT_NGHIA, n, 1).setValues(nghia);
  }
  return dem;
}

/* ---------- dịch nghĩa ---------- */
function dich_(hanTu) {
  if (!/[㐀-鿿]/.test(hanTu)) return '';
  try {
    const t = LanguageApp.translate(hanTu, 'zh-CN', 'vi');
    return t ? t.charAt(0).toLowerCase() + t.slice(1) : '';
  } catch (err) {
    return '';
  }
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
