/**
 * DMG PG Sales Admin App - STANDALONE Google Apps Script
 *
 * Dùng Apps Script mới, tách riêng khỏi app PG.
 *
 * Cần các sheet:
 * AcountAdmin: TenTK, MatKhau, Role
 * NhanVien: MaNV, TenTK, MatKhau, TenNV, TrangThai, ThoiGianCheckin, ThoiGianCheckout, TienTheoGio, TenCH, TenCH_1, TenCH_2, TargetPG, managerID
 * CuaHang: MaCH, TenCH, Lat, Long, TargetCH, managerID
 * SanPham: MaSP, TenSP, TienHH, TienBan
 * ChamCong: ThoiGian, MaNV, TenNV, MaCH, TenCH, LoaiChamCong, Lat, Long, GoogleMap, Anh
 * TonKhoNgay: ThoiGian, MaNV, TenNV, MaCH, TenCH, TenSP, MaSP, SoLuong
 * BanHang: ThoiGian, MaNV, TenNV, MaCH, TenCH, MaSP, TenSP, SoLuong, Anh, TienBan, ThanhTien
 */

const CONFIG = {
  // BẮT BUỘC: Dán ID Google Sheet database của bạn vào đây.
  // Ví dụ link sheet:
  // https://docs.google.com/spreadsheets/d/1AbCDefGhijk123456789/edit
  // thì ID là: 1AbCDefGhijk123456789
  SPREADSHEET_ID: '1Hz58t1143aKKO0YlDGlfHaBZ63W8xnZKQggxAcSKym4',

  TIMEZONE: Session.getScriptTimeZone() || 'Asia/Ho_Chi_Minh',

  ADMIN_SHEET: 'AcountAdmin',

  TOKEN_TTL_SECONDS: 60 * 60 * 12,

  // Để nhẹ quota/thời gian chạy: 3 sheet log chỉ load mặc định 45 ngày gần nhất.
  DEFAULT_LOG_DAYS: 45,

  LOG_TABLES: ['ChamCong', 'TonKhoNgay', 'TonKhoNgaySale', 'BanHang', 'DonHangHomNay'],

  TABLES: {
    NhanVien: {
      sheetName: 'NhanVien',
      title: 'Nhân viên',
      key: 'MaNV',
      allowAdd: true,
      allowEdit: true,
      allowDelete: true,
      isLog: false,
      headers: [
        'MaNV',
        'TenTK',
        'MatKhau',
        'TenNV',
        'TrangThai',
        'ThoiGianCheckin',
        'ThoiGianCheckout',
        'TienTheoGio',
        'TenCH',
        'TenCH_1',
        'TenCH_2',
        'TargetPG',
        'managerID'
      ],
      required: ['MaNV', 'TenNV', 'TrangThai', 'TenCH'],
      numberFields: ['TienTheoGio', 'TargetPG'],
      selectFields: {
        TrangThai: ['Active', 'Inactive']
      }
    },

    CuaHang: {
      sheetName: 'CuaHang',
      title: 'Cửa hàng',
      key: 'MaCH',
      allowAdd: true,
      allowEdit: true,
      allowDelete: true,
      isLog: false,
      headers: ['MaCH', 'TenCH', 'Lat', 'Long', 'TargetCH', 'managerID'],
      required: ['MaCH', 'TenCH'],
      numberFields: ['Lat', 'Long', 'TargetCH'],
      selectFields: {}
    },

    SanPham: {
      sheetName: 'SanPham',
      title: 'Sản phẩm',
      key: 'MaSP',
      allowAdd: true,
      allowEdit: true,
      allowDelete: true,
      isLog: false,
      headers: ['MaSP', 'TenSP', 'TienHH', 'TienBan'],
      required: ['MaSP', 'TenSP'],
      numberFields: ['TienHH', 'TienBan'],
      selectFields: {}
    },

    ChamCong: {
      sheetName: 'ChamCong',
      title: 'Chấm công',
      key: '',
      allowAdd: true,
      allowEdit: true,
      allowDelete: true,
      isLog: true,
      dateField: 'ThoiGian',
      headers: ['ThoiGian', 'MaNV', 'TenNV', 'MaCH', 'TenCH', 'LoaiChamCong', 'Lat', 'Long', 'GoogleMap', 'Anh'],
      required: ['ThoiGian', 'MaNV', 'TenNV', 'MaCH', 'TenCH', 'LoaiChamCong'],
      numberFields: ['Lat', 'Long'],
      selectFields: {
        LoaiChamCong: ['checkin', 'checkout']
      }
    },

    TonKhoNgay: {
      sheetName: 'TonKhoNgay',
      title: 'Tồn kho ngày',
      key: '',
      allowAdd: true,
      allowEdit: true,
      allowDelete: true,
      isLog: true,
      dateField: 'ThoiGian',
      headers: ['ThoiGian', 'MaNV', 'TenNV', 'MaCH', 'TenCH', 'TenSP', 'MaSP', 'SoLuong', 'hanSuDung'],
      required: ['ThoiGian', 'MaNV', 'TenNV', 'MaCH', 'TenCH', 'TenSP', 'MaSP'],
      numberFields: ['SoLuong'],
      selectFields: {}
    },

    TonKhoNgaySale: {
      sheetName: 'TonKhoNgaySale',
      title: 'Tồn kho ngày Sale',
      key: '',
      allowAdd: true,
      allowEdit: true,
      allowDelete: true,
      isLog: true,
      dateField: 'ThoiGian',
      headers: ['ThoiGian', 'managerID', 'tenQuanLy', 'MaCH', 'TenCH', 'TenSP', 'MaSP', 'SoLuong', 'hanSuDung'],
      required: ['ThoiGian', 'managerID', 'tenQuanLy', 'MaCH', 'TenCH', 'TenSP', 'MaSP'],
      numberFields: ['SoLuong'],
      selectFields: {}
    },

    BanHang: {
      sheetName: 'BanHang',
      title: 'Bán hàng',
      key: '',
      allowAdd: true,
      allowEdit: true,
      allowDelete: true,
      isLog: true,
      dateField: 'ThoiGian',
      headers: ['ThoiGian', 'MaNV', 'TenNV', 'MaCH', 'TenCH', 'MaSP', 'TenSP', 'SoLuong', 'Anh', 'TienBan', 'ThanhTien'],
      required: ['ThoiGian', 'MaNV', 'TenNV', 'MaCH', 'TenCH', 'MaSP', 'TenSP'],
      numberFields: ['SoLuong', 'TienBan', 'ThanhTien'],
      selectFields: {}
    },

    DonHangHomNay: {
      sheetName: 'BanHang',
      title: 'Đơn hàng hôm nay',
      key: '',
      allowAdd: false,
      allowEdit: true,
      allowDelete: true,
      isLog: true,
      dateField: 'ThoiGian',
      headers: ['ThoiGian', 'MaNV', 'TenNV', 'MaCH', 'TenCH', 'MaSP', 'TenSP', 'SoLuong', 'Anh', 'TienBan', 'ThanhTien'],
      required: ['ThoiGian', 'MaNV', 'TenNV', 'MaCH', 'TenCH', 'MaSP', 'TenSP'],
      numberFields: ['SoLuong', 'TienBan', 'ThanhTien'],
      selectFields: {}
    }
  }
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('DMG PG Sales Admin')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Đăng nhập admin.
 * Chỉ Role = Admin mới được vào.
 */
function adminLogin(tenTK, matKhau) {
  tenTK = String(tenTK || '').trim();
  matKhau = String(matKhau || '').trim();

  if (!tenTK || !matKhau) {
    throw new Error('Vui lòng nhập tên đăng nhập và mật khẩu.');
  }

  const rows = rowsToObjects_(getSheet_(CONFIG.ADMIN_SHEET).getDataRange().getValues());

  const acc = rows.find(r =>
    String(r.TenTK || '').trim().toLowerCase() === tenTK.toLowerCase() &&
    String(r.MatKhau || '').trim() === matKhau
  );

  if (!acc) {
    throw new Error('Tên đăng nhập hoặc mật khẩu không đúng.');
  }

  if (String(acc.Role || '').trim().toLowerCase() !== 'admin') {
    throw new Error('Tài khoản này không có quyền Admin.');
  }

  const token = createToken_({
    tenTK: tenTK,
    role: 'Admin'
  });

  const defaultFilters = getDefaultLogFilters_();
  const initialData = getAdminBootstrap_(token, defaultFilters);

  return {
    ok: true,
    token: token,
    admin: {
      TenTK: tenTK,
      Role: 'Admin'
    },
    defaultFilters: defaultFilters,
    employeeOptions: initialData.employeeOptions,
    data: initialData
  };
}

/**
 * Load toàn bộ data cho trang admin.
 * filterMap dạng:
 * {
 *   ChamCong: {fromDate:'2026-04-01', toDate:'2026-05-17'},
 *   TonKhoNgay: {...},
 *   BanHang: {...}
 * }
 */
function getAdminData(token, filterMap) {
  requireAdmin_(token);
  return getAdminData_(token, filterMap || getDefaultLogFilters_());
}

function getAdminData_(token, filterMap) {
  requireAdmin_(token);

  filterMap = normalizeFilterMap_(filterMap);

  const data = {};
  Object.keys(CONFIG.TABLES).forEach(tableName => {
    data[tableName] = getTableData_(tableName, filterMap[tableName]);
  });

  return {
    ok: true,
    tables: data,
    stats: getStats_(),
    activeFilters: filterMap,
    employeeOptions: getEmployeeOptions_()
  };
}

/**
 * Lấy dữ liệu 1 bảng.
 */
function getTableData(tableName, token, filter) {
  requireAdmin_(token);
  return getTableData_(tableName, filter);
}

function getTableData_(tableName, filter) {
  const cfg = getTableConfig_(tableName);
  const sh = getSheet_(cfg.sheetName);
  ensureHeaders_(sh, cfg.headers);

  const values = sh.getDataRange().getValues();
  const headers = values[0].map(h => String(h || '').trim());
  const dateIndex = cfg.dateField ? headers.indexOf(cfg.dateField) : -1;

  const normalizedFilter = cfg.isLog ? normalizeOneFilter_(filter) : null;
  const fromDate = normalizedFilter ? parseDateOnly_(normalizedFilter.fromDate, false) : null;
  const toDateExclusive = normalizedFilter ? parseDateOnly_(normalizedFilter.toDate, true) : null;

  const rows = [];
  values.slice(1).forEach((row, index) => {
    const sheetRowNumber = index + 2;

    if (cfg.isLog && dateIndex >= 0) {
      const rowDate = parseSheetDate_(row[dateIndex]);
      if (!datePassesFilter_(rowDate, fromDate, toDateExclusive)) {
        return;
      }

      const filterMaNV = normalizedFilter && normalizedFilter.maNV
        ? String(normalizedFilter.maNV).trim().toUpperCase()
        : '';

      if (filterMaNV) {
        const maNVIndex = headers.indexOf(tableName === 'TonKhoNgaySale' ? 'managerID' : 'MaNV');
        const rowMaNV = maNVIndex >= 0 ? String(row[maNVIndex] || '').trim().toUpperCase() : '';
        if (rowMaNV !== filterMaNV) {
          return;
        }
      }
    }

    const obj = {};
    headers.forEach((h, i) => {
      obj[h] = formatCellForClient_(row[i], h);
    });

    const hasData = cfg.headers.some(h => String(obj[h] || '').trim() !== '');
    if (hasData) {
      obj.__rowNumber = sheetRowNumber;
      rows.push(obj);
    }
  });

  const selectFields = Object.assign({}, cfg.selectFields || {});

  // NhanVien.TenCH/TenCH_1/TenCH_2 lấy danh sách từ sheet CuaHang để tránh nhập sai.
  // TenCH là bắt buộc, TenCH_1 và TenCH_2 không bắt buộc.
  if (tableName === 'NhanVien') {
    const storeOptions = getStoreNameOptions_();
    selectFields.TenCH = storeOptions;
    selectFields.TenCH_1 = storeOptions;
    selectFields.TenCH_2 = storeOptions;
    selectFields.managerID = getManagerOptions_();
  }

  // CuaHang.managerID lấy từ sheet AcountAdmin.
  if (tableName === 'CuaHang') {
    selectFields.managerID = getManagerOptions_();
  }

  return {
    name: tableName,
    sheetName: cfg.sheetName,
    title: cfg.title,
    key: cfg.key,
    allowAdd: cfg.allowAdd,
    allowEdit: cfg.allowEdit,
    allowDelete: cfg.allowDelete,
    isLog: cfg.isLog,
    dateField: cfg.dateField || '',
    headers: isAdminManualLogTable_(tableName) ? headers.filter(Boolean) : cfg.headers,
    required: cfg.required,
    numberFields: cfg.numberFields || [],
    selectFields: selectFields,
    filter: normalizedFilter,
    rows: rows
  };
}

/**
 * Lọc riêng 1 sheet log.
 */
function filterLogTable(token, tableName, filter) {
  requireAdmin_(token);

  const cfg = getTableConfig_(tableName);
  if (!cfg.isLog) {
    throw new Error('Bảng này không phải sheet log nên không dùng lọc ngày.');
  }

  return {
    ok: true,
    table: getTableData_(tableName, filter),
    stats: getStats_()
  };
}

/**
 * Thêm hoặc sửa dữ liệu.
 * payload = {
 *   tableName: 'NhanVien',
 *   mode: 'add' | 'edit',
 *   rowNumber: 2,
 *   row: {...},
 *   filter: {fromDate:'...', toDate:'...'}
 * }
 */
function saveRecord(token, payload) {
  requireAdmin_(token);

  payload = payload || {};
  const tableName = String(payload.tableName || '').trim();
  const mode = String(payload.mode || '').trim();
  const row = payload.row || {};
  const rowNumber = Number(payload.rowNumber || 0);
  const filter = payload.filter || null;

  if (!['add', 'edit'].includes(mode)) {
    throw new Error('Mode không hợp lệ.');
  }

  if (isAdminManualLogTable_(tableName)) return saveAdminManualLogRecord_(token, payload);
  const cfg = getTableConfig_(tableName);
  if (mode === 'add' && !cfg.allowAdd) {
    throw new Error('Bảng ' + cfg.title + ' chỉ cho phép sửa/xóa, không cho thêm mới.');
  }
  if (mode === 'edit' && !cfg.allowEdit) {
    throw new Error('Bảng ' + cfg.title + ' không cho phép sửa.');
  }

  const sh = getSheet_(cfg.sheetName);
  ensureHeaders_(sh, cfg.headers);

  const cleaned = cleanAndValidateRow_(cfg, row, mode);

  if (mode === 'add') {
    if (cfg.key) {
      const keyValue = String(cleaned[cfg.key] || '').trim();
      assertKeyNotDuplicated_(sh, cfg, keyValue, null);
    }

    const newRow = cfg.headers.map(h => cleaned[h] !== undefined ? cleaned[h] : '');
    sh.appendRow(newRow);
  } else {
    if (!rowNumber || rowNumber < 2 || rowNumber > sh.getLastRow()) {
      throw new Error('Không tìm thấy dòng cần sửa.');
    }

    if (cfg.key) {
      const keyValue = String(cleaned[cfg.key] || '').trim();
      assertKeyNotDuplicated_(sh, cfg, keyValue, rowNumber);
    }

    const newRow = cfg.headers.map(h => cleaned[h] !== undefined ? cleaned[h] : '');
    sh.getRange(rowNumber, 1, 1, cfg.headers.length).setValues([newRow]);
  }

  return {
    ok: true,
    message: mode === 'add' ? 'Đã thêm dữ liệu thành công.' : 'Đã cập nhật dữ liệu thành công.',
    table: getTableData_(tableName, filter),
    stats: getStats_()
  };
}

/**
 * Xóa dữ liệu theo dòng sheet.
 */
function deleteRecord(token, payload) {
  requireAdmin_(token);

  payload = payload || {};
  const tableName = String(payload.tableName || '').trim();
  const rowNumber = Number(payload.rowNumber || 0);
  const filter = payload.filter || null;

  const cfg = getTableConfig_(tableName);
  if (!cfg.allowDelete) {
    throw new Error('Bảng ' + cfg.title + ' không cho phép xóa.');
  }

  const sh = getSheet_(cfg.sheetName);

  if (!rowNumber || rowNumber < 2 || rowNumber > sh.getLastRow()) {
    throw new Error('Không tìm thấy dòng cần xóa.');
  }

  sh.deleteRow(rowNumber);

  return {
    ok: true,
    message: 'Đã xóa dữ liệu thành công.',
    table: getTableData_(tableName, filter),
    stats: getStats_()
  };
}

/**
 * Tạo nhanh sheet AcountAdmin nếu chưa có.
 * Bạn có thể chạy hàm này 1 lần trong Apps Script nếu muốn.
 */
function setupAdminSheetExample() {
  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName(CONFIG.ADMIN_SHEET);
  if (!sh) {
    sh = ss.insertSheet(CONFIG.ADMIN_SHEET);
  }

  sh.clear();
  sh.getRange(1, 1, 1, 3).setValues([['TenTK', 'MatKhau', 'Role']]);
  sh.getRange(2, 1, 1, 3).setValues([['admin', '123456', 'Admin']]);
  sh.autoResizeColumns(1, 3);

  return 'Đã tạo sheet AcountAdmin mẫu.';
}

/* =========================
 * Helpers
 * ========================= */

function getStats_() {
  // Stats vẫn đếm theo số dòng có dữ liệu toàn sheet.
  return {
    nhanVien: countDataRows_('NhanVien'),
    cuaHang: countDataRows_('CuaHang'),
    sanPham: countDataRows_('SanPham'),
    chamCong: countDataRows_('ChamCong'),
    tonKhoNgay: countDataRows_('TonKhoNgay'),
    banHang: countDataRows_('BanHang')
  };
}

function countDataRows_(tableName) {
  const cfg = getTableConfig_(tableName);
  const sh = getSheet_(cfg.sheetName);
  if (sh.getLastRow() < 2) return 0;

  const values = sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(cfg.headers.length, sh.getLastColumn())).getValues();
  return values.filter(row => row.some(v => String(v || '').trim() !== '')).length;
}

function getDefaultLogFilters_() {
  const today = new Date();
  const from = new Date(today);
  from.setDate(from.getDate() - (CONFIG.DEFAULT_LOG_DAYS - 1));

  const filter = {
    fromDate: Utilities.formatDate(from, CONFIG.TIMEZONE, 'yyyy-MM-dd'),
    toDate: Utilities.formatDate(today, CONFIG.TIMEZONE, 'yyyy-MM-dd')
  };

  const todayOnly = {
    fromDate: Utilities.formatDate(today, CONFIG.TIMEZONE, 'yyyy-MM-dd'),
    toDate: Utilities.formatDate(today, CONFIG.TIMEZONE, 'yyyy-MM-dd')
  };

  return {
    ChamCong: Object.assign({}, filter),
    TonKhoNgay: Object.assign({}, filter),
    TonKhoNgaySale: Object.assign({}, filter),
    BanHang: Object.assign({}, filter),
    DonHangHomNay: Object.assign({}, todayOnly)
  };
}

function normalizeFilterMap_(filterMap) {
  const defaults = getDefaultLogFilters_();
  const out = {};

  Object.keys(CONFIG.TABLES).forEach(tableName => {
    const cfg = getTableConfig_(tableName);
    if (!cfg.isLog) return;

    out[tableName] = normalizeOneFilter_(
      filterMap && filterMap[tableName] ? filterMap[tableName] : defaults[tableName]
    );
  });

  return out;
}

function normalizeOneFilter_(filter) {
  filter = filter || {};
  const defaults = getDefaultLogFilters_();
  const defaultOne = defaults.ChamCong;

  let fromDate = String(filter.fromDate || defaultOne.fromDate || '').trim();
  let toDate = String(filter.toDate || defaultOne.toDate || '').trim();

  if (!isValidDateOnly_(fromDate)) fromDate = defaultOne.fromDate;
  if (!isValidDateOnly_(toDate)) toDate = defaultOne.toDate;

  if (fromDate > toDate) {
    throw new Error('Từ ngày không được lớn hơn đến ngày.');
  }

  const maNV = String(filter.maNV || '').trim().toUpperCase();

  return {
    fromDate: fromDate,
    toDate: toDate,
    maNV: maNV
  };
}

function isValidDateOnly_(s) {
  return /^\d{4}-\d{2}-\d{2}$/.test(String(s || ''));
}

function parseDateOnly_(s, endExclusive) {
  if (!isValidDateOnly_(s)) return null;

  const parts = String(s).split('-').map(Number);
  const d = new Date(parts[0], parts[1] - 1, parts[2]);

  if (endExclusive) {
    d.setDate(d.getDate() + 1);
  }

  return d;
}

function parseSheetDate_(value) {
  if (!value) return null;

  if (value instanceof Date) {
    return isNaN(value.getTime()) ? null : value;
  }

  const s = String(value).trim();
  if (!s) return null;

  // Hỗ trợ 'yyyy-MM-dd HH:mm:ss'
  let m = s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?$/);
  if (m) {
    return new Date(
      Number(m[1]),
      Number(m[2]) - 1,
      Number(m[3]),
      Number(m[4] || 0),
      Number(m[5] || 0),
      Number(m[6] || 0)
    );
  }

  // Hỗ trợ 'dd/MM/yyyy HH:mm:ss'
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:[ T](\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?$/);
  if (m) {
    return new Date(
      Number(m[3]),
      Number(m[2]) - 1,
      Number(m[1]),
      Number(m[4] || 0),
      Number(m[5] || 0),
      Number(m[6] || 0)
    );
  }

  const d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}

function datePassesFilter_(rowDate, fromDate, toDateExclusive) {
  if (!rowDate) return false;
  if (fromDate && rowDate < fromDate) return false;
  if (toDateExclusive && rowDate >= toDateExclusive) return false;
  return true;
}


function getEmployeeOptions_() {
  const cfg = CONFIG.TABLES.NhanVien;
  const sh = getSheet_(cfg.sheetName);
  ensureHeaders_(sh, cfg.headers);

  const rows = rowsToObjects_(sh.getDataRange().getValues());
  const seen = {};
  const options = [];

  rows.forEach(r => {
    const maNV = String(r.MaNV || '').trim().toUpperCase();
    const tenNV = String(r.TenNV || '').trim();
    if (!maNV || !tenNV || seen[maNV]) return;
    seen[maNV] = true;
    options.push({
      MaNV: maNV,
      TenNV: tenNV,
      label: maNV + ' - ' + tenNV
    });
  });

  return options.sort(function(a, b) {
    return a.TenNV.localeCompare(b.TenNV, 'vi');
  });
}

function getStoreNameOptions_() {
  const cfg = CONFIG.TABLES.CuaHang;
  const sh = getSheet_(cfg.sheetName);
  ensureHeaders_(sh, cfg.headers);

  const rows = rowsToObjects_(sh.getDataRange().getValues());
  const names = rows
    .map(r => String(r.TenCH || '').trim())
    .filter(Boolean);

  return Array.from(new Set(names)).sort(function(a, b) {
    return a.localeCompare(b, 'vi');
  });
}


function getManagerOptions_() {
  const sh = getSheet_(CONFIG.ADMIN_SHEET);
  const rows = rowsToObjects_(sh.getDataRange().getValues());
  const seen = {};
  const out = [];

  rows.forEach(r => {
    const tenTK = String(r.TenTK || '').trim();
    const role = String(r.Role || '').trim().toLowerCase();
    if (!tenTK || seen[tenTK]) return;
    if (!['admin', 'report'].includes(role)) return;

    seen[tenTK] = true;
    out.push(tenTK);
  });

  return out.sort(function(a, b) {
    return a.localeCompare(b, 'vi');
  });
}

function getTableConfig_(tableName) {
  const cfg = CONFIG.TABLES[tableName];
  if (!cfg) {
    throw new Error('Bảng không hợp lệ: ' + tableName);
  }
  return cfg;
}

function cleanAndValidateRow_(cfg, row, mode) {
  const cleaned = {};

  cfg.headers.forEach(h => {
    let value = row[h];

    if (value === null || value === undefined) value = '';
    value = String(value).trim();

    if ([cfg.key, 'MaNV', 'MaCH', 'MaSP'].includes(h)) {
      value = value.toUpperCase();
    }

    if ((cfg.numberFields || []).includes(h)) {
      if (value === '') {
        cleaned[h] = '';
      } else {
        const num = Number(value);
        if (!isFinite(num)) {
          throw new Error('Trường "' + h + '" phải là số.');
        }
        cleaned[h] = num;
      }
    } else {
      cleaned[h] = value;
    }
  });

  (cfg.required || []).forEach(h => {
    if (cleaned[h] === '' || cleaned[h] === null || cleaned[h] === undefined) {
      throw new Error('Vui lòng nhập trường bắt buộc: ' + h);
    }
  });

  if (['TonKhoNgay', 'TonKhoNgaySale'].includes(cfg.sheetName) && cleaned.hanSuDung) {
    const value = cleaned.hanSuDung;
    const date = new Date(value + 'T00:00:00Z');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(value) || !isFinite(date.getTime()) || date.toISOString().slice(0, 10) !== value) {
      throw new Error('H\u1ea1n s\u1eed d\u1ee5ng kh\u00f4ng h\u1ee3p l\u1ec7.');
    }
  }

  if (cfg.sheetName === 'NhanVien') {
    const storeFields = ['TenCH', 'TenCH_1', 'TenCH_2'];
    const seenStores = {};
    storeFields.forEach(h => {
      const v = String(cleaned[h] || '').trim();
      if (!v) return;
      const k = v.toLowerCase();
      if (seenStores[k]) {
        throw new Error('Nhân viên bị chọn trùng cửa hàng: ' + v);
      }
      seenStores[k] = true;
    });
  }

  if (cfg.sheetName === 'BanHang') {
    const soLuong = cleaned.SoLuong === '' ? 0 : Number(cleaned.SoLuong || 0);
    const tienBan = cleaned.TienBan === '' ? 0 : Number(cleaned.TienBan || 0);

    if (!isFinite(soLuong) || soLuong < 0) {
      throw new Error('Số lượng phải là số và không được nhỏ hơn 0.');
    }

    if (!isFinite(tienBan) || tienBan < 0) {
      throw new Error('Tiền bán phải là số và không được nhỏ hơn 0.');
    }

    cleaned.ThanhTien = soLuong * tienBan;
  }

  if (cfg.sheetName === 'CuaHang' || cfg.sheetName === 'ChamCong') {
    const lat = cleaned.Lat;
    const lng = cleaned.Long;

    if (lat !== '' && (lat < -90 || lat > 90)) {
      throw new Error('Lat phải nằm trong khoảng -90 đến 90.');
    }

    if (lng !== '' && (lng < -180 || lng > 180)) {
      throw new Error('Long phải nằm trong khoảng -180 đến 180.');
    }
  }

  return cleaned;
}

function assertKeyNotDuplicated_(sheet, cfg, keyValue, ignoreRowNumber) {
  if (!keyValue) {
    throw new Error('Vui lòng nhập mã: ' + cfg.key);
  }

  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return;

  const headers = values[0].map(h => String(h || '').trim());
  const keyIndex = headers.indexOf(cfg.key);
  if (keyIndex < 0) {
    throw new Error('Không tìm thấy cột khóa: ' + cfg.key);
  }

  for (let i = 1; i < values.length; i++) {
    const currentRowNumber = i + 1;
    if (ignoreRowNumber && currentRowNumber === ignoreRowNumber) continue;

    const existing = String(values[i][keyIndex] || '').trim().toUpperCase();
    if (existing && existing === keyValue.toUpperCase()) {
      throw new Error('Mã ' + cfg.key + ' đã tồn tại: ' + keyValue);
    }
  }
}

function ensureHeaders_(sheet, expectedHeaders) {
  const lastCol = Math.max(sheet.getLastColumn(), expectedHeaders.length);

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]);
    return;
  }

  const currentHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0]
    .map(h => String(h || '').trim());

  const isEmptyHeader = currentHeaders.every(h => !h);
  if (isEmptyHeader) {
    sheet.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]);
    return;
  }

  const missing = expectedHeaders.filter(h => !currentHeaders.includes(h));
  if (missing.length) {
    throw new Error(
      'Sheet "' + sheet.getName() + '" đang thiếu cột: ' + missing.join(', ') +
      '. Vui lòng thêm đúng header trước khi dùng admin.'
    );
  }
}

function formatCellForClient_(value, header) {
  if (value instanceof Date) {
    if (header === 'hanSuDung') return Utilities.formatDate(value, CONFIG.TIMEZONE, 'yyyy-MM-dd');
    if (header === 'ThoiGian') {
      return Utilities.formatDate(value, CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
    }
    return Utilities.formatDate(value, CONFIG.TIMEZONE, 'HH:mm');
  }
  return value === null || value === undefined ? '' : value;
}

function rowsToObjects_(values) {
  if (!values || values.length < 2) return [];

  const headers = values[0].map(h => String(h || '').trim());
  return values.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => {
      obj[h] = row[i];
    });
    return obj;
  });
}

function getSpreadsheet_() {
  if (!CONFIG.SPREADSHEET_ID || CONFIG.SPREADSHEET_ID === 'PASTE_GOOGLE_SHEET_ID_HERE') {
    throw new Error('Bạn chưa điền CONFIG.SPREADSHEET_ID trong Code.gs.');
  }
  return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
}

function getSheet_(name) {
  const sh = getSpreadsheet_().getSheetByName(name);
  if (!sh) {
    throw new Error('Không tìm thấy sheet: ' + name);
  }
  return sh;
}

/* =========================
 * Token
 * ========================= */

function createToken_(user) {
  const payload = {
    tenTK: user.tenTK,
    role: user.role,
    exp: Math.floor(Date.now() / 1000) + CONFIG.TOKEN_TTL_SECONDS,
    nonce: Utilities.getUuid()
  };

  const body = Utilities.base64EncodeWebSafe(JSON.stringify(payload));
  const sig = sign_(body);
  return body + '.' + sig;
}

function requireAdmin_(token) {
  const payload = verifyToken_(token);

  if (String(payload.role || '').toLowerCase() !== 'admin') {
    throw new Error('Bạn không có quyền Admin.');
  }

  return payload;
}

function verifyToken_(token) {
  if (!token || String(token).indexOf('.') < 0) {
    throw new Error('Phiên đăng nhập hết hạn. Vui lòng đăng nhập lại.');
  }

  const parts = String(token).split('.');
  const body = parts[0];
  const sig = parts[1];

  if (sign_(body) !== sig) {
    throw new Error('Phiên đăng nhập không hợp lệ. Vui lòng đăng nhập lại.');
  }

  const payload = JSON.parse(
    Utilities.newBlob(Utilities.base64DecodeWebSafe(body)).getDataAsString()
  );

  if (!payload.exp || payload.exp < Math.floor(Date.now() / 1000)) {
    throw new Error('Phiên đăng nhập hết hạn. Vui lòng đăng nhập lại.');
  }

  return payload;
}

function sign_(body) {
  const secret = getAuthSecret_();
  const bytes = Utilities.computeHmacSha256Signature(body, secret);
  return Utilities.base64EncodeWebSafe(bytes);
}

function getAuthSecret_() {
  const props = PropertiesService.getScriptProperties();
  let secret = props.getProperty('ADMIN_AUTH_SECRET');

  if (!secret) {
    secret = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('ADMIN_AUTH_SECRET', secret);
  }

  return secret;
}

/** Minimal first-screen response; logs are fetched only when their menu is opened. */
function getAdminBootstrap(token) {
  return getAdminBootstrap_(token, getDefaultLogFilters_());
}
function getAdminBootstrap_(token, filters) {
  requireAdmin_(token);
  const table = getTableData_('NhanVien', null);
  const seen = new Set();
  const options = [];
  table.rows.forEach(row => {
    const code = String(row.MaNV || '').trim().toUpperCase();
    const name = String(row.TenNV || '').trim();
    if (!code || !name || seen.has(code)) return;
    seen.add(code);
    options.push({ MaNV: code, TenNV: name, label: code + ' - ' + name });
  });
  options.sort((a, b) => a.TenNV.localeCompare(b.TenNV, 'vi'));
  return {
    ok: true, tables: { NhanVien: table }, stats: { nhanVien: table.rows.length },
    statsPending: true, activeFilters: filters, employeeOptions: options
  };
}
function getAdminSummary(token) {
  requireAdmin_(token);
  const stats = getStats_();
  const filters = getDefaultLogFilters_();
  stats.donHangHomNay = getTableData_('DonHangHomNay', filters.DonHangHomNay).rows.length;
  return { ok: true, stats: stats };
}