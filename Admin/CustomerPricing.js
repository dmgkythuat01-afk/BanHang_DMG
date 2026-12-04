/** Store/product discounts. Existing Admin tables and PG calculations are unchanged. */
function pricingKey_(value) {
  return String(value || '').trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').replace(/\s+/g, ' ');
}
function pricingRate_(value) {
  const text = String(value == null ? '' : value).trim().replace(/\s/g, '');
  let n = Number(text.replace('%', '').replace(',', '.'));
  if (text.endsWith('%') || n > 1) n /= 100;
  if (!isFinite(n) || n < 0 || n > 1) throw new Error('Phần trăm giảm giá trong sheet không hợp lệ.');
  return n;
}
function pricingRead_() {
  const sheet = getSheet_('KhachHangVaGiaSanPham');
  const values = sheet.getDataRange().getValues();
  const headers = (values[0] || []).map(v => String(v || '').trim());
  const required = ['TenCH', 'MaSP', 'TenSP', 'PhanTramGiamGia'];
  required.forEach(h => { if (headers.indexOf(h) < 0) throw new Error('Sheet KhachHangVaGiaSanPham thiếu cột ' + h); });
  const rows = values.slice(1).map((row, i) => {
    const obj = { __rowNumber: i + 2 };
    required.forEach(h => { obj[h] = row[headers.indexOf(h)]; });
    return obj;
  }).filter(r => String(r.TenCH || '').trim() && String(r.MaSP || '').trim());
  return { sheet: sheet, values: values, headers: headers, rows: rows };
}
function pricingRevision_(state, store) {
  return JSON.stringify(state.rows.filter(r => pricingKey_(r.TenCH) === pricingKey_(store)));
}
function pricingCatalog_() {
  const stores = rowsToObjects_(getSheet_('CuaHang').getDataRange().getValues())
    .map(r => String(r.TenCH || '').trim()).filter(Boolean);
  const products = rowsToObjects_(getSheet_('SanPham').getDataRange().getValues())
    .filter(r => r.MaSP && r.TenSP).map(r => ({ MaSP: String(r.MaSP).trim().toUpperCase(), TenSP: String(r.TenSP).trim() }));
  return { stores: Array.from(new Set(stores)), products: products };
}
function getCustomerPricingData(token) {
  requireAdmin_(token);
  const state = pricingRead_();
  const catalog = pricingCatalog_();
  const revisions = Object.create(null);
  Array.from(new Set(catalog.stores.concat(state.rows.map(r => String(r.TenCH).trim()))))
    .forEach(store => { revisions[store] = pricingRevision_(state, store); });
  return {
    ok: true, stores: catalog.stores, products: catalog.products, revisions: revisions,
    rows: state.rows.map(r => ({
      TenCH: catalog.stores.find(s => pricingKey_(s) === pricingKey_(r.TenCH)) || String(r.TenCH).trim(), MaSP: String(r.MaSP).trim().toUpperCase(),
      TenSP: String(r.TenSP || ''), PhanTramGiamGia: pricingRate_(r.PhanTramGiamGia)
    }))
  };
}
function pricingAssertRevision_(state, store, revision) {
  if (typeof revision !== 'string' || revision !== pricingRevision_(state, store)) {
    throw new Error('Dữ liệu cửa hàng đã thay đổi. Hãy đóng bảng nhập và tải lại trước khi lưu.');
  }
}
function saveCustomerPricingBatch(token, payload) {
  requireAdmin_(token);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    payload = payload || {};
    const catalog = pricingCatalog_();
    const store = catalog.stores.find(s => s === String(payload.TenCH || '').trim());
    if (!store) throw new Error('Vui lòng chọn cửa hàng trong danh sách CuaHang.');
    const state = pricingRead_();
    state.rows.forEach(r => pricingRate_(r.PhanTramGiamGia));
    pricingAssertRevision_(state, store, payload.revision);
    const existing = new Map();
    state.rows.filter(r => pricingKey_(r.TenCH) === pricingKey_(store)).forEach(r => {
      const code = String(r.MaSP).trim().toUpperCase();
      if (existing.has(code)) throw new Error('Sheet có cấu hình trùng cửa hàng và sản phẩm ' + code + '. Vui lòng xử lý dòng trùng trước.');
      existing.set(code, r);
    });
    if (!Array.isArray(payload.items) || !payload.items.length) throw new Error('Chưa có sản phẩm để lưu.');
    const seen = new Set();
    const plans = [];
    payload.items.forEach(item => {
      const code = String(item.MaSP || '').trim().toUpperCase();
      if (seen.has(code)) throw new Error('Sản phẩm bị lặp: ' + code);
      seen.add(code);
      const productMatches = catalog.products.filter(p => p.MaSP === code);
      if (productMatches.length !== 1) throw new Error('Mã sản phẩm không tồn tại hoặc bị trùng trong SanPham: ' + code);
      const text = String(item.percent == null ? '' : item.percent).trim().replace(/%$/, '').trim();
      if (text === '') return;
      if (!/^\d+(?:[.,]\d+)?$/.test(text)) throw new Error('Giảm giá của ' + code + ' phải là số từ 0 đến 100%.');
      const percent = Number(text.replace(',', '.'));
      if (!isFinite(percent) || percent < 0 || percent > 100) throw new Error('Giảm giá của ' + code + ' phải từ 0 đến 100%.');
      plans.push({ product: productMatches[0], rate: percent / 100, old: existing.get(code) });
    });
    if (!plans.length) throw new Error('Chưa nhập mức giảm giá.');
    const appended = [];
    plans.forEach(plan => {
      if (plan.old) {
        state.sheet.getRange(plan.old.__rowNumber, state.headers.indexOf('TenSP') + 1).setValue(plan.product.TenSP);
        state.sheet.getRange(plan.old.__rowNumber, state.headers.indexOf('PhanTramGiamGia') + 1)
          .setValue(plan.rate).setNumberFormat('0.00%');
      } else {
        const row = Array(state.headers.length).fill('');
        const record = { TenCH: store, MaSP: plan.product.MaSP, TenSP: plan.product.TenSP, PhanTramGiamGia: plan.rate };
        Object.keys(record).forEach(h => { row[state.headers.indexOf(h)] = record[h]; });
        appended.push(row);
      }
    });
    if (appended.length) {
      const start = state.sheet.getLastRow() + 1;
      state.sheet.getRange(start, 1, appended.length, state.headers.length).setValues(appended);
      state.sheet.getRange(start, state.headers.indexOf('PhanTramGiamGia') + 1, appended.length, 1).setNumberFormat('0.00%');
    }
    return getCustomerPricingData(token);
  } finally { lock.releaseLock(); }
}
function deleteCustomerPricing(token, payload) {
  requireAdmin_(token);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    payload = payload || {};
    const state = pricingRead_();
    pricingAssertRevision_(state, payload.TenCH, payload.revision);
    const matches = state.rows.filter(r => pricingKey_(r.TenCH) === pricingKey_(payload.TenCH) &&
      String(r.MaSP).trim().toUpperCase() === String(payload.MaSP || '').trim().toUpperCase());
    if (matches.length !== 1) throw new Error('Không tìm thấy cấu hình duy nhất cần xóa. Hãy tải lại dữ liệu.');
    state.sheet.deleteRow(matches[0].__rowNumber);
    return getCustomerPricingData(token);
  } finally { lock.releaseLock(); }
}