/** Manual Admin log entry. No changes to PG submissions or report calculations. */
function isAdminManualLogTable_(name) {
  return ['ChamCong', 'TonKhoNgay', 'TonKhoNgaySale', 'BanHang'].includes(name);
}
function adminLogHeaders_(sheet, cfg) {
  const headers = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), cfg.headers.length)).getValues()[0]
    .map(h => String(h || '').trim());
  cfg.headers.forEach(h => { if (!headers.includes(h)) throw new Error('Sheet thiếu cột ' + h); });
  const used = headers.filter(Boolean);
  if (new Set(used).size !== used.length) throw new Error('Sheet có tên cột bị trùng.');
  return headers;
}
function adminLogCatalog_(name) {
  const stores = rowsToObjects_(getSheet_('CuaHang').getDataRange().getValues())
    .filter(r => r.MaCH && r.TenCH).map(r => ({ MaCH: String(r.MaCH).trim().toUpperCase(), TenCH: String(r.TenCH).trim(), managerID: String(r.managerID || '').trim() }));
  const employees = name === 'TonKhoNgaySale' ? [] : rowsToObjects_(getSheet_('NhanVien').getDataRange().getValues())
    .filter(r => r.MaNV && r.TenNV).map(r => ({ MaNV: String(r.MaNV).trim().toUpperCase(), TenNV: String(r.TenNV).trim(), stores: [r.TenCH, r.TenCH_1, r.TenCH_2].map(v => String(v || '').trim()).filter(Boolean) }));
  const managers = name !== 'TonKhoNgaySale' ? [] : rowsToObjects_(getSheet_('TaiKhoanQuanLy').getDataRange().getValues())
    .filter(r => r.managerID && r.tenQuanLy).map(r => ({ managerID: String(r.managerID).trim(), tenQuanLy: String(r.tenQuanLy).trim() }));
  const products = name === 'ChamCong' ? [] : rowsToObjects_(getSheet_('SanPham').getDataRange().getValues())
    .filter(r => r.MaSP && r.TenSP).map(r => ({ MaSP: String(r.MaSP).trim().toUpperCase(), TenSP: String(r.TenSP).trim(), TienBan: Number(r.TienBan || 0) }));
  const priceRules = name !== 'BanHang' ? [] : pricingRead_().rows.map(r => ({ TenCH: String(r.TenCH).trim(), MaSP: String(r.MaSP).trim().toUpperCase(), rate: pricingRate_(r.PhanTramGiamGia) }));
  return { employees: employees, managers: managers, stores: stores, products: products, priceRules: priceRules };
}
function getAdminLogEntryOptions(token, name) {
  requireAdmin_(token);
  if (!isAdminManualLogTable_(name)) throw new Error('Bảng không hỗ trợ thêm nhật ký thủ công.');
  const cfg = getTableConfig_(name);
  const headers = adminLogHeaders_(getSheet_(cfg.sheetName), cfg).filter(Boolean);
  return Object.assign({ ok: true, headers: headers, shifts: ['Ca 8h-15h', 'Ca 8h-18h', 'Ca 15h-22h'], serverNow: Utilities.formatDate(new Date(), CONFIG.TIMEZONE, "yyyy-MM-dd'T'HH:mm:ss") }, adminLogCatalog_(name));
}
function adminLogOne_(items, field, value, label) {
  const matches = items.filter(r => r[field] === String(value || '').trim());
  if (matches.length !== 1) throw new Error('Vui lòng chọn ' + label + ' hợp lệ; mã không được trùng trong danh mục.');
  return matches[0];
}
function adminLogTime_(value) {
  let text = String(value || '').trim().replace('T', ' ');
  if (/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/.test(text)) text += ':00';
  if (!/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$/.test(text)) throw new Error('Ngày giờ không hợp lệ.');
  const date = Utilities.parseDate(text, CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
  if (!date || !isFinite(date.getTime()) || Utilities.formatDate(date, CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss') !== text) throw new Error('Ngày giờ không hợp lệ.');
  return date;
}
function adminLogNormalizeAdd_(name, row) {
  const data = adminLogCatalog_(name);
  const result = Object.assign({}, row);
  const store = adminLogOne_(data.stores, 'MaCH', String(row.MaCH || '').trim().toUpperCase(), 'cửa hàng');
  result.MaCH = store.MaCH; result.TenCH = store.TenCH;
  if (name === 'TonKhoNgaySale') {
    const manager = adminLogOne_(data.managers, 'managerID', row.managerID, 'quản lý');
    result.managerID = manager.managerID; result.tenQuanLy = manager.tenQuanLy;
  } else {
    const employee = adminLogOne_(data.employees, 'MaNV', String(row.MaNV || '').trim().toUpperCase(), 'nhân viên');
    result.MaNV = employee.MaNV; result.TenNV = employee.TenNV;
  }
  if (name !== 'ChamCong') {
    const product = adminLogOne_(data.products, 'MaSP', String(row.MaSP || '').trim().toUpperCase(), 'sản phẩm');
    result.MaSP = product.MaSP; result.TenSP = product.TenSP;
    if (String(row.SoLuong == null ? '' : row.SoLuong).trim() === '' || !isFinite(Number(row.SoLuong)) || Number(row.SoLuong) < 0) throw new Error('Số lượng phải là số không âm.');
    if (name === 'BanHang' && (String(row.TienBan == null ? '' : row.TienBan).trim() === '')) {
      const rules = data.priceRules.filter(r => pricingKey_(r.TenCH) === pricingKey_(store.TenCH) && r.MaSP === product.MaSP);
      if (rules.length > 1) throw new Error('Cấu hình giá cửa hàng và sản phẩm bị trùng.');
      result.TienBan = Number((product.TienBan * (1 - (rules.length ? rules[0].rate : 0))).toFixed(8));
    }
  }
  if (name === 'ChamCong' && !['checkin', 'checkout'].includes(String(row.LoaiChamCong || ''))) throw new Error('Chọn checkin hoặc checkout.');
  return result;
}
function saveAdminManualLogRecord_(token, payload) {
  requireAdmin_(token);
  const name = String(payload.tableName || '');
  if (!isAdminManualLogTable_(name)) throw new Error('Bảng không hợp lệ.');
  const cfg = getTableConfig_(name);
  const mode = payload.mode;
  if (!['add', 'edit'].includes(mode) || (mode === 'add' && !cfg.allowAdd) || (mode === 'edit' && !cfg.allowEdit)) throw new Error('Không có quyền ghi dữ liệu.');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sheet = getSheet_(cfg.sheetName);
    const headers = adminLogHeaders_(sheet, cfg);
    const submitted = payload.row || {};
    const row = mode === 'add' ? adminLogNormalizeAdd_(name, submitted) : Object.assign({}, submitted);
    row.ThoiGian = String(row.ThoiGian || '').replace('T', ' ');
    const cleaned = cleanAndValidateRow_(cfg, row, mode);
    if (name !== 'ChamCong' && (String(row.SoLuong == null ? '' : row.SoLuong).trim() === '' || !isFinite(Number(row.SoLuong)) || Number(row.SoLuong) < 0)) throw new Error('Số lượng phải là số không âm.');
    if (name === 'ChamCong' && !['checkin', 'checkout'].includes(cleaned.LoaiChamCong)) throw new Error('Chọn checkin hoặc checkout.');
    cleaned.ThoiGian = adminLogTime_(row.ThoiGian);
    headers.filter(Boolean).forEach(h => { if (!cfg.headers.includes(h)) cleaned[h] = String(row[h] == null ? '' : row[h]).trim(); });
    if (mode === 'add' && name === 'ChamCong' && headers.includes('CaLamViec') && !['Ca 8h-15h', 'Ca 8h-18h', 'Ca 15h-22h'].includes(cleaned.CaLamViec)) throw new Error('Vui lòng chọn ca làm việc đúng danh sách.');
    let number;
    if (mode === 'add') {
      sheet.appendRow(headers.map(h => h ? cleaned[h] : ''));
      number = sheet.getLastRow();
    } else {
      number = Number(payload.rowNumber);
      if (!Number.isInteger(number) || number < 2 || number > sheet.getLastRow()) throw new Error('Không tìm thấy dòng cần sửa.');
      const range = sheet.getRange(number, 1, 1, headers.length);
      const existing = range.getValues()[0], formulas = range.getFormulas()[0];
      if (payload.originalRow) {
        headers.filter(Boolean).forEach(h => {
          const i = headers.indexOf(h);
          if (!Object.prototype.hasOwnProperty.call(payload.originalRow, h) ||
              String(formatCellForClient_(existing[i], h)) !== String(payload.originalRow[h])) {
            throw new Error('Dòng dữ liệu đã thay đổi hoặc bị xóa. Hãy tải lại bảng trước khi sửa.');
          }
        });
      }
      const values = headers.map((h, i) => {
        if (!h || !Object.prototype.hasOwnProperty.call(submitted, h)) return formulas[i] || existing[i];
        const same = String(formatCellForClient_(existing[i], h)) === String(formatCellForClient_(cleaned[h], h));
        return same ? (formulas[i] || existing[i]) : cleaned[h];
      });
      range.setValues([values]);
    }
    sheet.getRange(number, headers.indexOf('ThoiGian') + 1).setNumberFormat('dd/MM/yyyy HH:mm:ss');
    if (headers.includes('hanSuDung')) sheet.getRange(number, headers.indexOf('hanSuDung') + 1).setNumberFormat('@');
    return { ok: true, message: mode === 'add' ? 'Đã thêm dữ liệu. Nếu chưa thấy dòng mới, hãy kiểm tra bộ lọc ngày và nhân viên.' : 'Đã cập nhật dữ liệu.', table: getTableData_(name, payload.filter || null), stats: getStats_() };
  } finally { lock.releaseLock(); }
}