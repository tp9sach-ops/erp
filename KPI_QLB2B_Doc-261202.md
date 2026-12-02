/** ============================================================
 *  9 SẠCH - KPI_QLB2B_Doc.gs   (FILE MỚI 02/12/2026 - thêm vào project Apps Script)
 *  PHIẾU ĐÁNH GIÁ KPI - QUẢN LÝ B2B (bản V2: bố cục chuẩn, canh đều, có HỌ VÀ TÊN ĐẦY ĐỦ).
 *  - Trang web gọi exportQLB2BEvaluationDocV2(payload) (payload do qlExportDoc trong index.html dựng sẵn,
 *    gồm các mục 1a/1b/2/3/4 và số liệu thưởng đã tính trên web -> không tính lại công thức ở đây).
 *  - Cùng khuôn với exportKPIEvaluationDoc: header công ty, bảng 5 cột có độ rộng cố định, khung ký 3 cột
 *    (chức danh -> chỗ ký -> họ tên đầy đủ nằm dưới chữ ký).
 *  - Hàm cũ exportQLB2BEvaluationDoc (nếu còn trong project) KHÔNG bị đụng tới; web tự lùi về hàm cũ nếu chưa dán file này.
 *  Cần có sẵn: _appendKPIDocHeader + _kpiFinalizeDoc_ (KPI_DocStyle.gs), _exportDocAsBase64Docx,
 *              _kpiFullName_ (KPI_TenDayDu.gs - không có vẫn chạy, in tên ngắn), _kpiVatOn_ (nếu có).
 * ============================================================ */
function exportQLB2BEvaluationDocV2(p) {
  try {
    p = p || {};
    const monthKey = String(p.monthKey || '');
    if (!/^\d{4}-\d{2}$/.test(monthKey)) return { success: false, error: 'Tháng không hợp lệ.' };
    const shortName = String(p.name || '').trim();
    if (!shortName) return { success: false, error: 'Thiếu tên nhân viên.' };
    const fullName = String(p.fullName || '').trim() ||
      ((typeof _kpiFullName_ === 'function') ? _kpiFullName_(shortName) : shortName);

    const BLACK = '#000000';
    const parts = monthKey.split('-'), yyyy = parts[0], mm = parts[1];
    const now = new Date();
    const ngayStr = 'ngày ' + now.getDate() + ' tháng ' + (now.getMonth() + 1) + ' năm ' + now.getFullYear();
    const money = function (v) { return Math.round(Number(v) || 0).toLocaleString('vi-VN') + 'đ'; };

    const doc = DocumentApp.create('TEMP_PHIEUKPI_QL_' + shortName.replace(/[^\w]/g, '') + '_' + monthKey + '_' + now.getTime());
    const body = doc.getBody();
    body.setMarginTop(45).setMarginBottom(45).setMarginLeft(55).setMarginRight(55);

    _appendKPIDocHeader(body, 'KPI-' + mm + yyyy, ngayStr);

    const pTitle = body.appendParagraph('PHIẾU ĐÁNH GIÁ KPI THÁNG ' + mm + '/' + yyyy);
    pTitle.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
    pTitle.editAsText().setBold(true).setFontSize(16).setForegroundColor(BLACK);
    const pSub = body.appendParagraph(fullName + ' — Quản Lý B2B');
    pSub.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
    pSub.editAsText().setBold(true).setFontSize(12).setForegroundColor(BLACK);
    body.appendParagraph('');

    body.appendParagraph(p.useActual
      ? '📌 Tính theo LŨY KẾ THỰC TẾ đến thời điểm xuất (không có phần dự kiến).'
      : '📌 Có bao gồm phần DỰ KIẾN hoàn thành đến cuối tháng cho các chỉ tiêu tháng hiện tại.')
      .editAsText().setBold(true).setFontSize(10).setForegroundColor(BLACK);
    let vatOn = false;
    try { vatOn = (typeof _kpiVatOn_ === 'function') && !!_kpiVatOn_(monthKey); } catch (e0) {}
    if (vatOn) {
      body.appendParagraph('📌 Từ tháng 11/2026: Target và Doanh thu dùng tính % hoàn thành đều là số CHƯA VAT (doanh thu có VAT ÷ 1,08; VAT 8%). Bảng có thêm số doanh thu CÓ VAT để đối chiếu.')
        .editAsText().setBold(true).setFontSize(10).setForegroundColor(BLACK);
    }
    body.appendParagraph('');

    // I. CHI TIẾT CÁC MỤC KPI
    body.appendParagraph('I. CHI TIẾT CÁC MỤC KPI').editAsText().setBold(true).setFontSize(13).setForegroundColor(BLACK);
    const table = body.appendTable();
    const h = table.appendTableRow();
    ['Mục', 'Hình thức tính / Target', 'Thực hiện', '% Hoàn thành', 'Thưởng'].forEach(function (t) {
      const c = h.appendTableCell(t);
      c.editAsText().setBold(true).setForegroundColor(BLACK).setFontSize(9.5);
      c.setBackgroundColor('#e8e8e8');
    });
    (p.rows || []).forEach(function (x, i) {
      const r = table.appendTableRow(), bg = (i % 2 === 0) ? '#ffffff' : '#f2f2f2';
      [x.label, x.rule, x.actual, x.pct].forEach(function (val) {
        const c = r.appendTableCell(String(val == null ? '' : val)); c.setBackgroundColor(bg);
      });
      r.appendTableCell(money(x.amount)).setBackgroundColor(bg);
    });

    // II. KHẤU TRỪ VI PHẠM
    body.appendParagraph('');
    body.appendParagraph('II. KHẤU TRỪ VI PHẠM (100.000đ/lỗi)').editAsText().setBold(true).setFontSize(12).setForegroundColor(BLACK);
    const vT = body.appendTable();
    const vh = vT.appendTableRow();
    ['Loại lỗi', 'Số lượng', 'Số tiền trừ'].forEach(function (t) {
      const c = vh.appendTableCell(t); c.editAsText().setBold(true).setForegroundColor(BLACK); c.setBackgroundColor('#e8e8e8');
    });
    const viol = p.viol || [0, 0, 0, 0];
    [['Không chủ động kế hoạch', viol[0]], ['Không nhắc đơn đại lý', viol[1]],
     ['Xử lý chậm >3 giờ', viol[2]], ['Công nợ trễ hạn', viol[3]]].forEach(function (v) {
      const r = vT.appendTableRow(), n = Number(v[1]) || 0;
      r.appendTableCell(v[0]).editAsText().setForegroundColor(BLACK);
      r.appendTableCell(String(n)).editAsText().setForegroundColor(BLACK);
      r.appendTableCell(money(100000 * n)).editAsText().setForegroundColor(BLACK);
    });
    const tv = vT.appendTableRow();
    tv.appendTableCell('Tổng số lỗi').editAsText().setBold(true).setForegroundColor(BLACK);
    tv.appendTableCell(String(Number(p.violations) || 0)).editAsText().setBold(true).setForegroundColor(BLACK);
    tv.appendTableCell(money(p.deduction)).editAsText().setBold(true).setForegroundColor(BLACK);

    if (p.blocked) {
      body.appendParagraph('');
      body.appendParagraph('⚠ MẤT TOÀN BỘ THƯỞNG KPI THÁNG NÀY DO VI PHẠM QUÁ NGƯỠNG (dưới 60/100 điểm).')
        .editAsText().setBold(true).setForegroundColor(BLACK);
    }

    // III. TỔNG KẾT THƯỞNG
    body.appendParagraph('');
    body.appendParagraph('III. TỔNG KẾT THƯỞNG').editAsText().setBold(true).setFontSize(13).setForegroundColor(BLACK);
    const sT = body.appendTable();
    function sumRow(label, val, hi) {
      const r = sT.appendTableRow();
      const lc = r.appendTableCell(label); lc.editAsText().setBold(true).setFontSize(hi ? 12 : 10).setForegroundColor(BLACK);
      const vc = r.appendTableCell(val); vc.editAsText().setBold(true).setFontSize(hi ? 13 : 10).setForegroundColor(BLACK);
      if (hi) { lc.setBackgroundColor('#e8e8e8'); vc.setBackgroundColor('#e8e8e8'); }
    }
    const pc = (p.pctCong == null ? 1 : Number(p.pctCong)) * 100;
    sumRow('Tổng các mục (trước khấu trừ)', money(p.raw), false);
    sumRow('Tổng khấu trừ vi phạm', '-' + money(p.deduction), false);
    sumRow('% Ngày công (' + (p.hours != null && p.hours !== '' ? p.hours : 208) + ' giờ ÷ 208 giờ)', pc.toFixed(1) + '%', false);
    sumRow('TỔNG THỰC NHẬN = (Tổng các mục − Khấu trừ) × % Ngày công', money(p.final), true);

    if (p.note) {
      body.appendParagraph('');
      body.appendParagraph('Ghi chú: ' + p.note).editAsText().setForegroundColor(BLACK);
    }

    // [MỚI 02/12/2026] IV. Danh sách khách hàng mới đủ điều kiện nhận thưởng
    body.appendParagraph('');
    body.appendParagraph('IV. DANH SÁCH KHÁCH HÀNG MỚI ĐỦ ĐIỀU KIỆN NHẬN THƯỞNG THÁNG ' + mm + '/' + yyyy).editAsText().setBold(true).setFontSize(13).setForegroundColor(BLACK);
    try {
      const byEmp = _kpiNewCustDetailByEmp_(monthKey);
      const team = [], self = [];
      Object.keys(byEmp).forEach(function (emp) {
        byEmp[emp].forEach(function (r) { r.emp = emp; (emp === shortName ? self : team).push(r); });
      });
      const byDate = function (a, b) { return String(a.dates[0]).split('/').reverse().join('').localeCompare(String(b.dates[0]).split('/').reverse().join('')); };
      team.sort(byDate); self.sort(byDate);
      body.appendParagraph('A. Khách hàng mới của các NVKD B2B (căn cứ Mục 1a - tổng KH mới toàn kênh)').editAsText().setBold(true).setFontSize(11).setForegroundColor(BLACK);
      _kpiAppendNewCustTable_(body, team, true, 595.3 - 110);
      body.appendParagraph('');
      body.appendParagraph('B. Khách hàng mới do Quản lý B2B phụ trách trên hệ thống (đối chiếu Mục 1b - số KH tự kiếm tính thưởng do nhập tay)').editAsText().setBold(true).setFontSize(11).setForegroundColor(BLACK);
      _kpiAppendNewCustTable_(body, self, false, 595.3 - 110);
      body.appendParagraph('Điều kiện: khách mới trong tháng và có đơn đầu tiên trên 3.000.000đ HOẶC đã đặt từ 3 đơn trở lên; chỉ tính đơn đã được duyệt. Giá trị = tổng tiền các đơn trong tháng.').editAsText().setFontSize(9.5).setForegroundColor(BLACK);
    } catch (eNc) {
      body.appendParagraph('Không lấy được danh sách khách hàng mới: ' + eNc).editAsText().setFontSize(10).setForegroundColor(BLACK);
    }

    // Khung ký: Nhân viên - Trưởng phòng Kinh doanh - Ban Giám Đốc (_kpiFinalizeDoc_ tự dàn lại: chức danh / chỗ ký / họ tên)
    body.appendParagraph('');
    body.appendParagraph('');
    const sig = body.appendTable();
    const sr = sig.appendTableRow();
    sr.appendTableCell('Nhân viên nhận thưởng — ' + fullName + '\n(Ký, ghi rõ họ tên)\n\n\n\n');
    sr.appendTableCell('Trưởng phòng Kinh doanh — Phan Trường Giang\n(Ký, ghi rõ họ tên)\n\n\n\n');
    sr.appendTableCell('Ban Giám Đốc\n(Ký, ghi rõ họ tên, đóng dấu)\n\n\n\n');
    for (let c = 0; c < 3; c++) {
      const cell = sr.getCell(c);
      cell.editAsText().setForegroundColor(BLACK);
      cell.setWidth(165);
      _kpiCenterCell_(cell);
    }

    _kpiFinalizeDoc_(doc);
    const base64 = _exportDocAsBase64Docx(doc);
    return { success: true, base64: base64, fileName: 'PhieuDanhGiaKPI_' + shortName.replace(/[^\w]/g, '') + '_Thang' + mm + '-' + yyyy + '.docx' };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}
