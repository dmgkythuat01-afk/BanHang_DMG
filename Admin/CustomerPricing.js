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
  const assignments = rowsToObjects_(getSheet_('CuaHang').getDataRange().getValues())
    .filter(r => String(r.TenCH || '').trim())
    .map(r => ({ store: String(r.TenCH).trim(), group: String(r.nhomCH || '').trim() }));
  const stores = Array.from(new Set(assignments.map(r => r.store)));
  const groups = [];
  assignments.forEach(r => {
    if (!r.group) return;
    let group = groups.find(g => g.name === r.group);
    if (!group) { group = { name: r.group, stores: [] }; groups.push(group); }
    if (!group.stores.includes(r.store)) group.stores.push(r.store);
  });
  groups.forEach(g => g.stores.sort((a, b) => a.localeCompare(b, 'vi')));
  groups.sort((a, b) => a.name.localeCompare(b.name, 'vi'));
  const products = rowsToObjects_(getSheet_('SanPham').getDataRange().getValues())
    .filter(r => r.MaSP && r.TenSP).map(r => ({ MaSP: String(r.MaSP).trim().toUpperCase(), TenSP: String(r.TenSP).trim() }));
  return { stores: stores, products: products, groups: groups, assignments: assignments };
}
function pricingGroupRevision_(state, group) {
  return JSON.stringify(group.stores.map(store => [store, pricingRevision_(state, store)]));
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
    groups: catalog.groups.map(g => ({ name: g.name, stores: g.stores, revision: pricingGroupRevision_(state, g) })),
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
  return pricingSaveBatch_(token, payload, false);
}
function saveCustomerPricingGroupBatch(token, payload) {
  return pricingSaveBatch_(token, payload, true);
}
function pricingSaveBatch_(token, payload, byGroup) {
  requireAdmin_(token);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    payload = payload || {};
    const catalog = pricingCatalog_();
    const state = pricingRead_();
    state.rows.forEach(r => pricingRate_(r.PhanTramGiamGia));
    let stores;
    if (byGroup) {
      const group = catalog.groups.find(g => g.name === String(payload.nhomCH || '').trim());
      if (!group || !group.stores.length) throw new Error('Vui lòng chọn nhóm cửa hàng có trong cột nhomCH của CuaHang.');
      if (typeof payload.revision !== 'string' || payload.revision !== pricingGroupRevision_(state, group)) {
        throw new Error('Danh sách cửa hàng hoặc giá trong nhóm đã thay đổi. Hãy tải lại trước khi áp dụng.');
      }
      stores = group.stores;
      stores.forEach(store => {
        const aliases = catalog.assignments.filter(r => pricingKey_(r.store) === pricingKey_(store));
        if (aliases.some(r => r.store !== store || r.group !== group.name)) {
          throw new Error('Tên cửa hàng bị trùng hoặc thuộc nhiều nhóm: ' + store + '. Hãy kiểm tra sheet CuaHang.');
        }
      });
    } else {
      const store = catalog.stores.find(s => s === String(payload.TenCH || '').trim());
      if (!store) throw new Error('Vui lòng chọn cửa hàng trong danh sách CuaHang.');
      pricingAssertRevision_(state, store, payload.revision);
      stores = [store];
    }
    const existingByStore = new Map();
    stores.forEach(store => {
      const existing = new Map();
      state.rows.filter(r => pricingKey_(r.TenCH) === pricingKey_(store)).forEach(r => {
        const code = String(r.MaSP).trim().toUpperCase();
        if (existing.has(code)) throw new Error('Sheet có cấu hình trùng cửa hàng và sản phẩm ' + store + ' / ' + code + '. Hãy xử lý dòng trùng trước.');
        existing.set(code, r);
      });
      existingByStore.set(store, existing);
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
      stores.forEach(store => plans.push({ store: store, product: productMatches[0], rate: percent / 100, old: existingByStore.get(store).get(code) }));
    });
    if (!plans.length) throw new Error('Chưa nhập mức giảm giá.');
    pricingApplyPlans_(state, plans);
    return getCustomerPricingData(token);
  } finally { lock.releaseLock(); }
}
/** Write adjacent target rows together; never rewrite other columns or stores. */
function pricingApplyPlans_(state, plans) {
  const updates = plans.filter(p => p.old).sort((a, b) => a.old.__rowNumber - b.old.__rowNumber);
  const blocks = [];
  updates.forEach(plan => {
    let block = blocks[blocks.length - 1];
    if (!block || plan.old.__rowNumber !== block[block.length - 1].old.__rowNumber + 1) {
      block = []; blocks.push(block);
    }
    block.push(plan);
  });
  blocks.forEach(block => {
    const start = block[0].old.__rowNumber;
    state.sheet.getRange(start, state.headers.indexOf('TenSP') + 1, block.length, 1)
      .setValues(block.map(p => [p.product.TenSP]));
    state.sheet.getRange(start, state.headers.indexOf('PhanTramGiamGia') + 1, block.length, 1)
      .setValues(block.map(p => [p.rate])).setNumberFormat('0.00%');
  });
  const appended = plans.filter(p => !p.old).map(plan => {
    const row = Array(state.headers.length).fill('');
    const record = { TenCH: plan.store, MaSP: plan.product.MaSP, TenSP: plan.product.TenSP, PhanTramGiamGia: plan.rate };
    Object.keys(record).forEach(h => { row[state.headers.indexOf(h)] = record[h]; });
    return row;
  });
  if (appended.length) {
    const start = state.sheet.getLastRow() + 1;
    state.sheet.getRange(start, 1, appended.length, state.headers.length).setValues(appended);
    state.sheet.getRange(start, state.headers.indexOf('PhanTramGiamGia') + 1, appended.length, 1).setNumberFormat('0.00%');
  }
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