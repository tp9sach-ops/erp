/** ============================================================
 *  9 SẠCH - KPI_NewCustList.gs   (FILE MỚI 02/12/2026 - thêm vào project Apps Script)
 *  DANH SÁCH KHÁCH HÀNG MỚI ĐỦ ĐIỀU KIỆN NHẬN THƯỞNG - in trên Phiếu đánh giá KPI NV B2B và Quản lý B2B.
 *  Mỗi khách: Mã khách hàng | Tên khách hàng | Ngày đặt đơn | Số đơn trong tháng | Tổng giá trị đơn trong tháng | Điều kiện đạt.
 *
 *  Dùng ĐÚNG quy tắc của _newCustomersByEmployeeForMonth (bản 261118: khóa khách = SĐT, không có SĐT thì mã khách):
 *    - Khách là KH MỚI (đơn đầu tiên nằm trong tháng, hoặc được đánh dấu thủ công "Mới"; "Cũ" thì loại)
 *    - VÀ đủ điều kiện: đơn đầu tiên trong tháng > 3.000.000đ HOẶC đã đặt từ 3 đơn trở lên trong tháng
 *    - Chỉ tính đơn đã được duyệt (đúng như KPI).
 *  Dùng lại: _getOrdersForMonth, _custBookMemo_, _resolveCustomerKey_, _loadCustomerManualSegMap (không cần) , NEW_CUST_MIN_FIRST_ORDER, NEW_CUST_MIN_ORDERS.
 *  Được gọi từ: exportKPIEvaluationDoc (Code_KPIEvalDoc-261202) và exportQLB2BEvaluationDocV2 (KPI_QLB2B_Doc-261202).
 * ============================================================ */

// Trả về { 'Tên NV': [ {code,name,phone,dates:[dd/MM],n,total,firstTotal,why} ] } - chỉ khách MỚI & ĐỦ điều kiện
function _kpiNewCustDetailByEmp_(monthKey) {
  const minFirst = (typeof NEW_CUST_MIN_FIRST_ORDER !== 'undefined') ? NEW_CUST_MIN_FIRST_ORDER : 3000000;
  const minOrders = (typeof NEW_CUST_MIN_ORDERS !== 'undefined') ? NEW_CUST_MIN_ORDERS : 3;
  const orders = _getOrdersForMonth(monthKey).slice().sort(function (a, b) { return new Date(a.date) - new Date(b.date); });
  const parts = monthKey.split('-');
  const y = parseInt(parts[0], 10), m = parseInt(parts[1], 10) - 1;
  const from = new Date(y, m, 1, 0, 0, 0, 0), to = new Date(y, m + 1, 0, 23, 59, 59, 999);
  const book = _custBookMemo_();
  const tz = Session.getScriptTimeZone();
  const info = {};
  orders.forEach(function (o) {
    const ckey = _resolveCustomerKey_(book, o.phone, o.name, o.address).key;
    if (!ckey) return;
    const emp = o.emp || '(Không rõ)';
    const key = emp + '|' + ckey;
    const d = new Date(o.date);
    if (!info[key]) info[key] = { emp: emp, ckey: ckey, name: (o.name || '').toString(), phone: (o.phone || '').toString(),
      n: 0, total: 0, firstTotal: Number(o.total) || 0, dates: [] };
    const it = info[key];
    it.n++; it.total += Number(o.total) || 0;
    it.dates.push(Utilities.formatDate(d, tz, 'dd/MM'));
  });
  const byEmp = {};
  Object.keys(info).forEach(function (key) {
    const it = info[key];
    const manual = book.manualMap[it.ckey] || '';
    let isNew;
    if (manual === 'Cu') isNew = false;
    else if (manual === 'Moi') isNew = true;
    else { const first = book.firstMap[it.ckey]; isNew = first ? (first >= from && first <= to) : false; }
    const okFirst = it.firstTotal > minFirst, okCount = it.n >= minOrders;
    if (!(isNew && (okFirst || okCount))) return;
    const why = [];
    if (okFirst) why.push('Đơn đầu > 3.000.000đ');
    if (okCount) why.push('Đủ ' + it.n + ' đơn');
    const code = book.codeByKey[it.ckey] || (it.ckey.charAt(0) === 'C' ? it.ckey.slice(1) : '');
    (byEmp[it.emp] = byEmp[it.emp] || []).push({
      code: code, name: it.name, phone: it.phone, dates: it.dates, n: it.n, total: it.total, firstTotal: it.firstTotal, why: why.join('; ')
    });
  });
  return byEmp;
}

// Vẽ bảng vào tài liệu. rows: mảng khách; withEmp: thêm tên NV phụ trách dưới tên khách (dùng cho Quản lý B2B)
// Cỡ cột đặt sẵn theo tỉ lệ -> _kpiFinalizeDoc_ giữ nguyên tỉ lệ (không có sẵn tỉ lệ thì chia đều).
function _kpiAppendNewCustTable_(body, rows, withEmp, avail) {
  const money = function (v) { return Math.round(Number(v) || 0).toLocaleString('vi-VN') + 'đ'; };
  if (!rows || !rows.length) {
    body.appendParagraph('Không có khách hàng mới đủ điều kiện nhận thưởng trong tháng.').editAsText().setFontSize(10).setForegroundColor('#000000');
    return;
  }
  const data = [['STT', 'Mã khách hàng', 'Tên khách hàng', 'Ngày đặt đơn', 'Số đơn trong tháng', 'Tổng giá trị đơn trong tháng', 'Điều kiện đạt']];
  let sumN = 0, sumT = 0;
  rows.forEach(function (r, i) {
    sumN += r.n; sumT += r.total;
    data.push([String(i + 1), r.code || '-', (r.name || '') + (withEmp && r.emp ? '\n(NV: ' + r.emp + ')' : ''),
      r.dates.join(', '), String(r.n), money(r.total), r.why]);
  });
  data.push(['Cộng', '', rows.length + ' khách', '', String(sumN), money(sumT), '']);
  const t = body.appendTable(data);
  const fr = [0.06, 0.13, 0.22, 0.13, 0.09, 0.17, 0.20];
  t.setBorderWidth(0.75).setBorderColor('#000000');
  for (let c = 0; c < fr.length; c++) t.setColumnWidth(c, Math.round((avail || 485) * fr[c]));
  for (let r = 1; r < data.length - 1; r++) for (let c = 0; c < fr.length; c++)
    t.getRow(r).getCell(c).setBackgroundColor(r % 2 === 1 ? '#ffffff' : '#f2f2f2');
}
