/** ============================================================
 *  9 SẠCH - KPI_TenDayDu.gs   (FILE MỚI 02/12/2026 - thêm vào project Apps Script)
 *  HỌ VÀ TÊN ĐẦY ĐỦ của nhân viên để in trên phiếu đánh giá KPI.
 *   - Trên trang Thưởng KPI, bấm biểu tượng bút cạnh tên nhân viên -> nhập họ và tên đầy đủ.
 *   - Lưu ở sheet KPI_TenDayDu: [Tên ngắn (trên web) | Họ và tên đầy đủ | Cập nhật lúc].
 *   - Tên ngắn (khóa) KHÔNG đổi, nên mọi tính toán KPI / dữ liệu cũ giữ nguyên.
 *   - Phiếu KPI (exportKPIEvaluationDoc, exportQLB2BEvaluationDocV2) tự dùng họ tên đầy đủ nếu có.
 *  Dùng lại: _sheet (Code.gs).
 * ============================================================ */
const KPI_NAME_SHEET = 'KPI_TenDayDu';
const KPI_NAME_HEADERS = ['Tên ngắn (trên web)', 'Họ và tên đầy đủ', 'Cập nhật lúc'];

function _kpiNameKey_(s) { return String(s == null ? '' : s).normalize('NFC').replace(/\s+/g, ' ').trim().toLowerCase(); }
function _kpiNameSheet_() {
  const sh = _sheet(KPI_NAME_SHEET, KPI_NAME_HEADERS);
  if (sh.getLastColumn() < KPI_NAME_HEADERS.length) sh.getRange(1, 1, 1, KPI_NAME_HEADERS.length).setValues([KPI_NAME_HEADERS]);
  return sh;
}
// { tênNgắn: họTênĐầyĐủ } (chỉ các dòng có họ tên)
function _kpiNameRead_() {
  const sh = _kpiNameSheet_(), last = sh.getLastRow(), out = {};
  if (last < 2) return out;
  sh.getRange(2, 1, last - 1, 2).getValues().forEach(function (r) {
    const s = String(r[0] == null ? '' : r[0]).trim(), f = String(r[1] == null ? '' : r[1]).replace(/\s+/g, ' ').trim();
    if (s && f) out[s] = f;
  });
  return out;
}

// Trang web gọi: lấy toàn bộ bảng tên
function getKPIFullNames() {
  try { return { success: true, names: _kpiNameRead_() }; }
  catch (e) { return { success: false, error: e.toString() }; }
}

// Trang web gọi: lưu / xóa họ tên đầy đủ (fullName rỗng = xóa, quay về tên ngắn)
function saveKPIFullName(shortName, fullName) {
  const lock = LockService.getScriptLock();
  try { lock.waitLock(15000); } catch (e) { return { success: false, error: 'Hệ thống đang bận, thử lại sau vài giây.' }; }
  try {
    const sName = String(shortName == null ? '' : shortName).trim();
    const full = String(fullName == null ? '' : fullName).replace(/[\u0000-\u001f]/g, ' ').replace(/\s+/g, ' ').trim();
    if (!sName) return { success: false, error: 'Thiếu tên nhân viên.' };
    if (full.length > 80) return { success: false, error: 'Họ và tên quá dài (tối đa 80 ký tự).' };
    if (/^[=+\-@]/.test(full)) return { success: false, error: 'Họ và tên không hợp lệ.' };
    const sh = _kpiNameSheet_(), last = sh.getLastRow(), key = _kpiNameKey_(sName);
    let row = 0;
    if (last > 1) {
      const v = sh.getRange(2, 1, last - 1, 1).getValues();
      for (let i = 0; i < v.length; i++) if (_kpiNameKey_(v[i][0]) === key) { row = i + 2; break; }
    }
    if (!full) {                                   // xóa
      if (row) sh.deleteRow(row);
      return { success: true, fullName: '' };
    }
    row = row || (last + 1);
    sh.getRange(row, 1, 1, 2).setNumberFormat('@');
    sh.getRange(row, 1, 1, 3).setValues([[sName, full, new Date()]]);
    return { success: true, fullName: full };
  } catch (e) {
    return { success: false, error: e.toString() };
  } finally { lock.releaseLock(); }
}

// Dùng trong các hàm xuất phiếu: họ tên đầy đủ nếu có, không thì giữ tên ngắn
function _kpiFullName_(shortName) {
  const s = String(shortName == null ? '' : shortName).trim();
  try {
    const m = _kpiNameRead_(), key = _kpiNameKey_(s);
    const ks = Object.keys(m);
    for (let i = 0; i < ks.length; i++) if (_kpiNameKey_(ks[i]) === key) return m[ks[i]];
  } catch (e) {}
  return s;
}
