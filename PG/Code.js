/**
 * DMG PG Sales App - Google Apps Script backend
 * Database sheets expected:
 * NhanVien: MaNV, TenTK, MatKhau, TenNV, TrangThai, ThoiGianCheckin, ThoiGianCheckout, TienTheoGio, TenCH, TenCH_1, TenCH_2, TargetPG, managerID...
 * CuaHang: MaCH, TenCH, Lat, Long
 * SanPham: MaSP, TenSP, TienHH, TienBan
 * ChamCong: ThoiGian, MaNV, TenNV, MaCH, TenCH, LoaiChamCong, Lat, Long, GoogleMap, Anh, CaLamViec
 * TonKhoNgay: ThoiGian, MaNV, TenNV, MaCH, TenCH, TenSP, MaSP, SoLuong, hanSuDung
 * BanHang: ThoiGian, MaNV, TenNV, MaCH, TenCH, MaSP, TenSP, SoLuong, Anh, TienBan, ThanhTien
 */

const CONFIG = {
  // Nếu script gắn trực tiếp vào Google Sheet thì có thể để trống.
  // Nếu script độc lập, điền ID Google Sheet ở đây.
  SPREADSHEET_ID: '1Hz58t1143aKKO0YlDGlfHaBZ63W8xnZKQggxAcSKym4',

  SHEETS: {
    NHAN_VIEN: 'NhanVien',
    CUA_HANG: 'CuaHang',
    SAN_PHAM: 'SanPham',
    CHAM_CONG: 'ChamCong',
    CHAM_CONG_QUAN_LY: 'ChamCongQuanLy',
    TAI_KHOAN_QUAN_LY: 'TaiKhoanQuanLy',
    TON_KHO: 'TonKhoNgay',
    TON_KHO_SALE: 'TonKhoNgaySale',
    BAN_HANG: 'BanHang',
    KHACH_HANG_GIA_SP: 'KhachHangVaGiaSanPham'
  },
  // Khoảng cách tối đa được chấm công, đơn vị mét.
  MAX_DISTANCE_M: 120,

  // Folder Google Drive để lưu ảnh. Để trống thì script tự tạo folder.
  IMAGE_FOLDER_ID: '',

  TOKEN_TTL_SECONDS: 60 * 60 * 12,
  TIMEZONE: Session.getScriptTimeZone() || 'Asia/Ho_Chi_Minh'
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('DMG PG Sales App')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}

function login(tenTK, matKhau, light) {
  tenTK = String(tenTK || '').trim();
  matKhau = String(matKhau || '').trim();

  if (!tenTK || !matKhau) {
    throw new Error('Vui lòng nhập tên đăng nhập và mật khẩu.');
  }

  // =========================
  // 1. KIỂM TRA NHÂN VIÊN
  // =========================

  const employees = getEmployees_();

  const emp = employees.find(e =>
    String(e.TenTK || '').trim().toLowerCase() === tenTK.toLowerCase() &&
    String(e.MatKhau || '').trim() === matKhau
  );

  if (emp) {

    if (String(emp.TrangThai || '').trim().toLowerCase() !== 'active') {
      throw new Error(
        'Tài khoản đang không ở trạng thái Active. Vui lòng liên hệ quản lý.'
      );
    }

    const token = createToken_({
      type: 'employee',
      id: emp.MaNV
    });

    const data = light === 'deferred' ? getLightHome_(emp, false) : light === true ? getLegacyLightHome_(emp, false) : getHomeDataByEmployee_(emp);

    return {
      ok: true,
      token: token,

      user: {
        ...publicEmployee_(emp, data.stores),
        userType: 'employee'
      },

      data: data
    };
  }

  // =========================
  // 2. KIỂM TRA QUẢN LÝ
  // =========================

  const managers = getManagers_();

  const manager = managers.find(m =>
    String(m.managerID || '').trim().toLowerCase() === tenTK.toLowerCase() &&
    String(m.matKhauQuanLy || '').trim() === matKhau
  );

  if (manager) {

    const token = createToken_({
      type: 'manager',
      id: manager.managerID
    });

    const data = light === 'deferred' ? getLightHome_(manager, true) : light === true ? getLegacyLightHome_(manager, true) : getHomeDataByManager_(manager);

    return {
      ok: true,
      token: token,

      user: {
        managerID: manager.managerID,
        TenNV: manager.tenQuanLy,
        tenQuanLy: manager.tenQuanLy,
        userType: 'manager',
        Stores: data.stores
      },

      data: data
    };
  }

  throw new Error('Tên đăng nhập hoặc mật khẩu không đúng.');
}

function getStoresForManager_(managerID, allStores) {
  const stores = allStores || getStores_();

  // Quản lý được chọn tất cả cửa hàng trong sheet CuaHang.
  // Không còn lọc theo managerID.
  return stores.map(store => ({
    MaCH: store.MaCH,
    TenCH: store.TenCH,
    Lat: Number(store.Lat),
    Long: Number(store.Long)
  }));
}

function getSelectedStoreForManager_(managerID, storeValue, allStores) {

  const stores = getStoresForManager_(managerID, allStores);

  if (!stores.length) return null;

  const value = String(storeValue || '').trim();

  if (!value && stores.length === 1) {
    return stores[0];
  }

  if (!value) return null;

  const valueUpper = value.toUpperCase();
  const valueNorm = normalizeText_(value);

  return stores.find(s =>
    String(s.MaCH || '').trim().toUpperCase() === valueUpper ||
    normalizeText_(s.TenCH) === valueNorm
  ) || null;
}

function getHomeDataByManager_(manager) {

  const allStores = getStores_();

  const stores = getStoresForManager_(
    manager.managerID,
    allStores
  );

  const today = getTodayManagerData_(
    manager.managerID
  );

  return {
    products: getProducts_(),
    priceRules: [],

    store: stores[0] || null,
    stores: stores,

    target: null,

    today: today
  };
}

function getTodayManagerData_(managerID, light) {

  const todayKey = Utilities.formatDate(
    new Date(),
    CONFIG.TIMEZONE,
    'yyyy-MM-dd'
  );

  const rows = readRecentRows_(CONFIG.SHEETS.CHAM_CONG_QUAN_LY, false);

  const chamCong = rows
    .filter(r =>
      String(r.managerID || '').trim() === String(managerID || '').trim() &&
      sameDateKey_(r.thoiGianTao, todayKey)
    )
    .map(r => ({
      ThoiGian: displayTime_(r.thoiGianTao),
      TenNV: r.tenQuanLy,
      MaCH: r.MaCH,
      TenCH: r.TenCH,
      Anh: r.Anh
    }));

  const tonKho = (light ? [] : readRecentRows_(CONFIG.SHEETS.TON_KHO_SALE, false))
    .filter(r => String(r.managerID || '').trim() === String(managerID || '').trim() && sameDateKey_(r.ThoiGian, todayKey))
    .map(r => ({ThoiGian: displayTime_(r.ThoiGian), TenNV: r.tenQuanLy, TenCH: r.TenCH,
      MaSP: r.MaSP, TenSP: r.TenSP, SoLuong: Number(r.SoLuong || 0), hanSuDung: displayStockExpiry_(r.hanSuDung)}));

  return {
    chamCong: chamCong,
    banHang: [],
    tonKho: tonKho,

    chamCongSummary: {
      checkin: chamCong.length,
      checkout: 0
    }
  };
}

function submitChamCongQuanLy(token, payload) {

  const manager = requireManager_(token);

  payload = payload || {};

  // =========================
  // KIỂM TRA ẢNH
  // =========================

  if (!payload.image || !payload.image.dataUrl) {
    throw new Error('Vui lòng chụp ảnh chấm công.');
  }

  // =========================
  // VẪN BẮT BUỘC LẤY GPS
  // =========================

  const lat = Number(payload.lat);
  const lng = Number(payload.lng);

  if (!isFinite(lat) || !isFinite(lng)) {
    throw new Error(
      'Không lấy được vị trí hiện tại. Vui lòng bật GPS và cho phép trình duyệt truy cập vị trí.'
    );
  }

  // =========================
  // LẤY CỬA HÀNG
  // Quản lý được chọn tất cả cửa hàng
  // =========================

  const allStores = getStores_();

  const store = getSelectedStoreForManager_(
    manager.managerID,
    payload.storeValue,
    allStores
  );

  if (!store) {
    throw new Error(
      'Vui lòng chọn cửa hàng.'
    );
  }

  // =========================
  // QUẢN LÝ KHÔNG KIỂM TRA
  // KHOẢNG CÁCH VỚI CỬA HÀNG
  //
  // Vẫn lấy GPS để lưu vị trí thực tế.
  // =========================


  const lock = LockService.getScriptLock();

  lock.waitLock(10000);

  try {

    const now = new Date();

    // =========================
    // LƯU ẢNH
    // =========================

    const fileUrl = saveImage_(
      payload.image.dataUrl,
      'chamcong_quanly_' +
      manager.managerID +
      '_' +
      formatFileTime_(now) +
      '.jpg'
    );

    // =========================
    // LINK GOOGLE MAP
    // =========================

    const mapUrl =
      'https://maps.google.com/?q=' +
      lat + ',' + lng;


    // =========================
    // LƯU CHAMCONGQUANLY
    //
    // Thứ tự:
    // managerID
    // tenQuanLy
    // MaCH
    // TenCH
    // thoiGianTao
    // Lat
    // Long
    // GoogleMap
    // Anh
    // =========================

    getSheet_(
      CONFIG.SHEETS.CHAM_CONG_QUAN_LY
    ).appendRow([
      manager.managerID,
      manager.tenQuanLy,
      store.MaCH,
      store.TenCH,
      now,
      lat,
      lng,
      mapUrl,
      fileUrl
    ]);


    return {

      ok: true,

      message:
        'Đã chấm công quản lý thành công.',

      data:
        getHomeDataByManager_(manager)

    };

  } finally {

    lock.releaseLock();

  }
}

function getInitData(token, light) {

  const auth = verifyToken_(token);

  if (auth.type === 'manager') {

    const manager = requireManager_(token);

    const data = light === 'deferred' ? getLightHome_(manager, true) : light === true ? getLegacyLightHome_(manager, true) : getHomeDataByManager_(manager);

    return {
      ok: true,

      user: {
        managerID: manager.managerID,
        TenNV: manager.tenQuanLy,
        tenQuanLy: manager.tenQuanLy,
        userType: 'manager',
        Stores: data.stores
      },

      data: data
    };
  }

  const emp = requireEmployee_(token);

  const data = light === 'deferred' ? getLightHome_(emp, false) : light === true ? getLegacyLightHome_(emp, false) : getHomeDataByEmployee_(emp);

  return {
    ok: true,

    user: {
      ...publicEmployee_(emp, data.stores),
      userType: 'employee'
    },

    data: data
  };
}

function changePassword(token, payload) {
  const emp = requireEmployee_(token);
  payload = payload || {};

  const oldPassword = String(payload.oldPassword || '').trim();
  const newPassword = String(payload.newPassword || '').trim();
  const confirmPassword = String(payload.confirmPassword || '').trim();

  if (!oldPassword) throw new Error('Vui lòng nhập mật khẩu hiện tại.');
  if (!newPassword) throw new Error('Vui lòng nhập mật khẩu mới.');
  if (newPassword.length < 4) throw new Error('Mật khẩu mới phải có ít nhất 4 ký tự.');
  if (newPassword !== confirmPassword) throw new Error('Nhập lại mật khẩu mới không khớp.');
  if (oldPassword === newPassword) throw new Error('Mật khẩu mới không được trùng mật khẩu hiện tại.');

  if (String(emp.MatKhau || '').trim() !== oldPassword) {
    throw new Error('Mật khẩu hiện tại không đúng.');
  }

  const sh = getSheet_(CONFIG.SHEETS.NHAN_VIEN);
  const values = sh.getDataRange().getValues();
  if (!values || values.length < 2) throw new Error('Sheet NhanVien chưa có dữ liệu.');

  const headers = values[0].map(h => String(h || '').trim());
  const maNVIndex = headers.indexOf('MaNV');
  const matKhauIndex = headers.indexOf('MatKhau');

  if (maNVIndex < 0) throw new Error('Không tìm thấy cột MaNV trong sheet NhanVien.');
  if (matKhauIndex < 0) throw new Error('Không tìm thấy cột MatKhau trong sheet NhanVien.');

  let targetRow = -1;
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][maNVIndex] || '').trim() === String(emp.MaNV || '').trim()) {
      targetRow = i + 1;
      break;
    }
  }

  if (targetRow < 2) throw new Error('Không tìm thấy nhân viên cần đổi mật khẩu.');

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    sh.getRange(targetRow, matKhauIndex + 1).setValue(newPassword);
    return {
      ok: true,
      message: 'Đã đổi mật khẩu thành công. Lần đăng nhập sau hãy dùng mật khẩu mới.'
    };
  } finally {
    lock.releaseLock();
  }
}

function submitChamCong(token, payload) {
  const emp = requireEmployee_(token);
  payload = payload || {};

  const loai = String(payload.loai || '').trim().toLowerCase();
  const caLamViec = String(payload.caLamViec || '').trim();

  if (!['checkin', 'checkout'].includes(loai)) throw new Error('Vui lòng chọn loại chấm công.');
  if (!['Ca 8h-15h', 'Ca 8h-18h', 'Ca 15h-22h'].includes(caLamViec)) {
    throw new Error('Vui lòng chọn ca làm việc.');
  }
  if (!payload.image || !payload.image.dataUrl) throw new Error('Vui lòng chụp ảnh chấm công bằng camera điện thoại.');

  const lat = Number(payload.lat);
  const lng = Number(payload.lng);
  if (!isFinite(lat) || !isFinite(lng)) throw new Error('Không lấy được vị trí hiện tại. Vui lòng bật GPS và cho phép trình duyệt truy cập vị trí.');

  const allStores = getStores_();
  const store = getSelectedStoreForEmployee_(emp, payload.storeValue, allStores);
  if (!store) throw new Error('Vui lòng chọn cửa hàng hợp lệ của tài khoản này.');
  if (!isFinite(Number(store.Lat)) || !isFinite(Number(store.Long))) throw new Error('Cửa hàng chưa có Lat/Long nên không thể kiểm tra vị trí.');

  const distance = haversineMeters_(lat, lng, Number(store.Lat), Number(store.Long));
  if (distance > CONFIG.MAX_DISTANCE_M) {
    throw new Error('Bạn đang cách cửa hàng khoảng ' + Math.round(distance) + 'm, vượt quá giới hạn ' + CONFIG.MAX_DISTANCE_M + 'm. Không thể chấm công.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const now = new Date();
    const fileUrl = saveImage_(payload.image.dataUrl, 'chamcong_' + emp.MaNV + '_' + formatFileTime_(now) + '.jpg');
    const mapUrl = 'https://maps.google.com/?q=' + lat + ',' + lng;

    getSheet_(CONFIG.SHEETS.CHAM_CONG).appendRow([
      now,
      emp.MaNV,
      emp.TenNV,
      store.MaCH,
      store.TenCH,
      loai,
      lat,
      lng,
      mapUrl,
      fileUrl,
      caLamViec
    ]);

    return {
      ok: true,
      message: loai === 'checkin' ? 'Đã checkin thành công.' : 'Đã checkout thành công.',
      data: getHomeDataByEmployee_(emp, {
        allStores: allStores
      })
    };
  } finally {
    lock.releaseLock();
  }
}

function submitBanHang(token, payload) {
  const emp = requireEmployee_(token);
  payload = payload || {};
  const items = payload.items || [];
  if (!items.length) throw new Error('Vui lòng thêm ít nhất 1 sản phẩm bán hàng.');
  const allStores = getStores_();
  const store = getSelectedStoreForEmployee_(emp, payload.storeValue, allStores);
  if (!store) throw new Error('Vui lòng chọn cửa hàng hợp lệ của tài khoản này.');
  const products = getProducts_(), productsById = indexBy_(products, 'MaSP');
  const priceRules = getCustomerProductPriceRules_();
  const now = new Date();
  // Validate the entire submission before uploading any photos.
  const plans = items.map((item, index) => {
    const maSP = String(item.MaSP || item.maSP || '').trim().toUpperCase();
    const soLuong = Number(item.SoLuong || item.soLuong);
    if (!maSP) throw new Error('Dòng ' + (index + 1) + ': thiếu sản phẩm.');
    if (!isFinite(soLuong) || soLuong < 0) throw new Error('Dòng ' + (index + 1) + ': số lượng không hợp lệ.');
    if (!item.image || !item.image.dataUrl) throw new Error('Dòng ' + (index + 1) + ': thiếu ảnh bán hàng.');
    const product = productsById[maSP];
    if (!product) throw new Error('Không tìm thấy mã sản phẩm ' + maSP + ' trong sheet SanPham.');
    const price = getSalePriceForStoreProduct_(store.TenCH, maSP, Number(product.TienBan || 0), priceRules);
    if (!isFinite(price) || price < 0) throw new Error('Sản phẩm ' + product.TenSP + ' chưa có TienBan hợp lệ trong sheet SanPham.');
    return { item: item, product: product, code: maSP, quantity: soLuong, price: price };
  });
  // Slow Drive work happens before acquiring the shared sheet lock.
  const rows = plans.map((plan, index) => {
    const image = saveImage_(plan.item.image.dataUrl, 'banhang_' + emp.MaNV + '_' + plan.code + '_' + formatFileTime_(now) + '_' + (index + 1) + '.jpg');
    return [now, emp.MaNV, emp.TenNV, store.MaCH, store.TenCH, plan.code, plan.product.TenSP,
      plan.quantity, image, plan.price, plan.quantity * plan.price];
  });
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try { appendRows_(getSheet_(CONFIG.SHEETS.BAN_HANG), rows); SpreadsheetApp.flush(); }
  finally { lock.releaseLock(); }
  return { ok: true, message: 'Đã lưu bán hàng thành công.', deferred: payload.fastResponse === true,
    data: payload.fastResponse === true ? null : getHomeDataByEmployee_(emp, { allStores: allStores, products: products, priceRules: priceRules }) };
}
// Dates are stored as yyyy-MM-dd text to avoid timezone shifts.
function normalizeStockExpiry_(value) {
  const text = String(value || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(text)) throw new Error('Vui lòng nhập hạn sử dụng hợp lệ.');
  const d = new Date(text + 'T00:00:00Z');
  if (!isFinite(d.getTime()) || d.toISOString().slice(0, 10) !== text) throw new Error('Hạn sử dụng không hợp lệ.');
  return text;
}

// Only merge lines in this submission; previous stock snapshots stay unchanged.
function mergeDailyStockRows_(rows) {
  const groups = new Map();
  rows.forEach(row => {
    const key = JSON.stringify([Utilities.formatDate(row[0], CONFIG.TIMEZONE, 'yyyy-MM-dd'), row[1], row[3], row[6], row[8]]);
    if (groups.has(key)) groups.get(key)[7] += row[7];
    else groups.set(key, row.slice());
  });
  return Array.from(groups.values());
}

function displayStockExpiry_(value) {
  if (!value) return '';
  const text = value instanceof Date ? Utilities.formatDate(value, CONFIG.TIMEZONE, 'yyyy-MM-dd') : String(value).trim();
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(text);
  return match ? match[3] + '/' + match[2] + '/' + match[1] : text;
}

function submitTonKho(token, payload) {
  return submitStockForUser_(requireEmployee_(token), payload, false);
}

function submitTonKhoQuanLy(token, payload) {
  return submitStockForUser_(requireManager_(token), payload, true);
}

function submitStockForUser_(emp, payload, isManager) {
  payload = payload || {};
  const items = payload.items || [];
  if (!items.length) throw new Error('Vui lòng thêm ít nhất 1 sản phẩm tồn kho.');

  const allStores = getStores_();
  const store = isManager ? getSelectedStoreForManager_(emp.managerID, payload.storeValue, allStores)
    : getSelectedStoreForEmployee_(emp, payload.storeValue, allStores);
  if (!store) throw new Error('Vui lòng chọn cửa hàng hợp lệ của tài khoản này.');

  const products = getProducts_();
  const productsById = indexBy_(products, 'MaSP');
  const now = new Date();
  const rows = [];

  items.forEach((item, idx) => {
    const maSP = String(item.MaSP || item.maSP || '').trim().toUpperCase();
    const rawSoLuong = item.SoLuong !== undefined && item.SoLuong !== null && item.SoLuong !== ''
      ? item.SoLuong
      : item.soLuong;

    const soLuong = Number(rawSoLuong);
    if (!maSP) throw new Error('Dòng ' + (idx + 1) + ': thiếu sản phẩm.');
    if (!isFinite(soLuong) || soLuong < 0) throw new Error('Dòng ' + (idx + 1) + ': số lượng không hợp lệ.');
    const sp = productsById[maSP];
    if (!sp) throw new Error('Không tìm thấy mã sản phẩm ' + maSP + ' trong sheet SanPham.');
    const expiry = normalizeStockExpiry_(item.hanSuDung);
    rows.push([now, isManager ? emp.managerID : emp.MaNV, isManager ? emp.tenQuanLy : emp.TenNV, store.MaCH, store.TenCH, sp.TenSP, maSP, soLuong, expiry]);
  });

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSheet_(isManager ? CONFIG.SHEETS.TON_KHO_SALE : CONFIG.SHEETS.TON_KHO);
    if (isManager) {
      const expected = ['ThoiGian', 'managerID', 'tenQuanLy', 'MaCH', 'TenCH', 'TenSP', 'MaSP', 'SoLuong', 'hanSuDung'];
      const current = sheet.getRange(1, 1, 1, 9).getValues()[0].map(v => String(v || '').trim());
      if (current.every(v => !v)) sheet.getRange(1, 1, 1, 9).setValues([expected]);
      else if (expected.some((h,i) => current[i] !== h)) throw new Error('TonKhoNgaySale: headers must match ThoiGian, managerID, tenQuanLy, MaCH, TenCH, TenSP, MaSP, SoLuong, hanSuDung.');
    }
    const headers = sheet.getRange(1, 1, 1, Math.max(9, sheet.getLastColumn())).getValues()[0];
    if (!headers[8]) sheet.getRange(1, 9).setValue('hanSuDung');
    else if (String(headers[8]).trim() !== 'hanSuDung') throw new Error('Cột I của TonKhoNgay phải là hanSuDung.');
    const merged = mergeDailyStockRows_(rows);
    const start = sheet.getLastRow() + 1;
    sheet.getRange(start, 1, merged.length, 1).setNumberFormat('dd/MM/yyyy HH:mm:ss');
    sheet.getRange(start, 9, merged.length, 1).setNumberFormat('@');
    appendRows_(sheet, merged);
    SpreadsheetApp.flush();


  } finally {
    lock.releaseLock();
  }
    return {
      ok: true,
      message: 'Đã lưu tồn kho thành công.',
      deferred: payload.fastResponse === true,
      data: payload.fastResponse === true ? null : isManager ? getHomeDataByManager_(emp) : getHomeDataByEmployee_(emp, {
        allStores: allStores,
        products: products
      })
    };
}

function getHomeDataByEmployee_(emp, preload) {
  preload = preload || {};

  // Chỉ đọc mỗi sheet cần thiết 1 lần trong một request.
  // Không cache qua nhiều request để dữ liệu/giá luôn là dữ liệu hiện tại.
  const allStores = preload.allStores || getStores_();
  const stores = getStoresForEmployee_(emp, allStores);

  const products = preload.products || getProducts_();
  const priceRules = preload.priceRules || getCustomerProductPriceRules_();

  const banHangRows = preload.banHangRows ||
    readRecentRows_(CONFIG.SHEETS.BAN_HANG, true);

  const chamCongRows = preload.chamCongRows ||
    readRecentRows_(CONFIG.SHEETS.CHAM_CONG, false);

  const tonKhoRows = preload.tonKhoRows ||
    readRecentRows_(CONFIG.SHEETS.TON_KHO, false);

  const productsById = indexBy_(products, 'MaSP');

  return {
    products: products.map(p => ({
      MaSP: p.MaSP,
      TenSP: p.TenSP,
      TienHH: p.TienHH,
      TienBan: p.TienBan
    })),
    priceRules: priceRules,
    store: stores[0] || null,
    stores: stores,
    target: getTargetProgressByEmployee_(
      emp,
      productsById,
      priceRules,
      banHangRows
    ),
    today: getTodayData_(
      emp.MaNV,
      chamCongRows,
      banHangRows,
      tonKhoRows
    )
  };
}


function getTargetProgressByEmployee_(emp, productsById, priceRules, salesRows) {
  const target = Number(emp.TargetPG || 0);
  const now = new Date();
  const from = new Date(now.getFullYear(), now.getMonth(), 1);
  const toExclusive = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 1);

  productsById = productsById || indexBy_(getProducts_(), 'MaSP');
  priceRules = priceRules || getCustomerProductPriceRules_();

  const sourceSales = salesRows ||
    readRecentRows_(CONFIG.SHEETS.BAN_HANG, true);

  const sales = sourceSales.filter(r => {
    if (String(r.MaNV || '').trim() !== String(emp.MaNV || '').trim()) return false;
    const d = parseDateValue_(r.ThoiGian);
    return d && d >= from && d < toExclusive;
  });

  let revenue = 0;
  let qty = 0;

  sales.forEach(r => {
    const maSP = String(r.MaSP || '').trim().toUpperCase();
    const soLuong = Number(r.SoLuong || 0);
    if (!maSP || !isFinite(soLuong) || soLuong < 0) return;

    const sp = productsById[maSP] || {};
    const tienBanGoc = Number(sp.TienBan || 0);
    const tienBan = getSalePriceForStoreProduct_(
      r.TenCH,
      maSP,
      tienBanGoc,
      priceRules
    );
    const thanhTienDaLuu = Number(r.ThanhTien || 0);

    qty += soLuong;
    revenue += thanhTienDaLuu > 0 ? thanhTienDaLuu : (soLuong * tienBan);
  });

  const percent = target > 0 ? revenue / target * 100 : 0;

  return {
    monthStart: Utilities.formatDate(from, CONFIG.TIMEZONE, 'yyyy-MM-dd'),
    toDate: Utilities.formatDate(now, CONFIG.TIMEZONE, 'yyyy-MM-dd'),
    target: target,
    revenue: revenue,
    qty: qty,
    percent: percent,
    remaining: Math.max(0, target - revenue)
  };
}

function parseDateValue_(value) {
  if (!value) return null;
  if (value instanceof Date) return isNaN(value.getTime()) ? null : value;
  const d = new Date(value);
  return isNaN(d.getTime()) ? null : d;
}

function getTodayData_(maNV, chamCongRows, banHangRows, tonKhoRows) {
  const todayKey = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd');

  const chamCongSource = chamCongRows ||
    readRecentRows_(CONFIG.SHEETS.CHAM_CONG, false);

  const banHangSource = banHangRows ||
    readRecentRows_(CONFIG.SHEETS.BAN_HANG, true);

  const tonKhoSource = tonKhoRows ||
    readRecentRows_(CONFIG.SHEETS.TON_KHO, false);

  const chamCong = chamCongSource
    .filter(r =>
      sameDateKey_(r.ThoiGian, todayKey) &&
      String(r.MaNV) === String(maNV)
    )
    .map(r => ({
      ThoiGian: displayTime_(r.ThoiGian),
      MaNV: r.MaNV,
      TenNV: r.TenNV,
      MaCH: r.MaCH,
      TenCH: r.TenCH,
      LoaiChamCong: r.LoaiChamCong,
      CaLamViec: r.CaLamViec,
      Anh: r.Anh
    }));

  const banHang = banHangSource
    .filter(r =>
      sameDateKey_(r.ThoiGian, todayKey) &&
      String(r.MaNV) === String(maNV)
    )
    .map(r => ({
      ThoiGian: displayTime_(r.ThoiGian),
      TenNV: r.TenNV,
      TenCH: r.TenCH,
      MaSP: r.MaSP,
      TenSP: r.TenSP,
      SoLuong: Number(r.SoLuong || 0),
      Anh: r.Anh,
      TienBan: Number(r.TienBan || 0),
      ThanhTien: Number(r.ThanhTien || 0)
    }));

  const tonKho = tonKhoSource
    .filter(r =>
      sameDateKey_(r.ThoiGian, todayKey) &&
      String(r.MaNV) === String(maNV)
    )
    .map(r => ({
      ThoiGian: displayTime_(r.ThoiGian),
      TenNV: r.TenNV,
      TenCH: r.TenCH,
      MaSP: r.MaSP,
      TenSP: r.TenSP,
      SoLuong: Number(r.SoLuong || 0),
      hanSuDung: displayStockExpiry_(r.hanSuDung)
    }));

  return {
    chamCong: chamCong,
    banHang: banHang,
    tonKho: tonKho,
    chamCongSummary: {
      checkin: chamCong.filter(r =>
        String(r.LoaiChamCong).toLowerCase() === 'checkin'
      ).length,
      checkout: chamCong.filter(r =>
        String(r.LoaiChamCong).toLowerCase() === 'checkout'
      ).length
    }
  };
}

function getEmployees_() {
  return rowsToObjects_(getSheet_(CONFIG.SHEETS.NHAN_VIEN).getDataRange().getValues())
    .filter(r => r.MaNV && r.TenNV);
}

function getManagers_() {
  return rowsToObjects_(
    getSheet_(CONFIG.SHEETS.TAI_KHOAN_QUAN_LY)
      .getDataRange()
      .getValues()
  )
  .filter(r => r.managerID && r.tenQuanLy)
  .map(r => ({
    managerID: String(r.managerID || '').trim(),
    matKhauQuanLy: String(r.matKhauQuanLy || '').trim(),
    tenQuanLy: String(r.tenQuanLy || '').trim()
  }));
}

function getProducts_() {
  return rowsToObjects_(getSheet_(CONFIG.SHEETS.SAN_PHAM).getDataRange().getValues())
    .filter(r => r.MaSP && r.TenSP)
    .map(r => ({ MaSP: String(r.MaSP).trim().toUpperCase(), TenSP: r.TenSP, TienHH: r.TienHH, TienBan: r.TienBan }));
}

function getCustomerProductPriceRules_() {
  const sh = getSheet_(CONFIG.SHEETS.KHACH_HANG_GIA_SP);

  return rowsToObjects_(sh.getDataRange().getValues())
    .filter(r => r.TenCH && r.MaSP)
    .map(r => ({
      TenCH: String(r.TenCH || '').trim(),
      MaSP: String(r.MaSP || '').trim().toUpperCase(),
      TenSP: String(r.TenSP || '').trim(),
      PhanTramGiamGia: normalizeDiscountRate_(r.PhanTramGiamGia)
    }));
}

/**
 * Hỗ trợ cả 2 kiểu nhập trong Google Sheet:
 * - 10% (Google Sheet trả về 0.1)  -> 0.1
 * - nhập số 10                    -> 0.1
 * - 0.15                           -> 0.15
 */
function normalizeDiscountRate_(value) {
  if (value === null || value === undefined || value === '') return 0;

  let n;

  if (typeof value === 'number') {
    n = value;
  } else {
    let s = String(value).trim().replace(/\s/g, '');
    if (!s) return 0;

    if (s.endsWith('%')) {
      n = Number(s.slice(0, -1).replace(',', '.')) / 100;
    } else {
      n = Number(s.replace(',', '.'));
    }
  }

  if (!isFinite(n)) return 0;

  if (n > 1) n = n / 100;

  return Math.max(0, Math.min(1, n));
}

function getSalePriceForStoreProduct_(tenCH, maSP, basePrice, priceRules) {
  const storeKey = normalizeText_(tenCH);
  const productKey = String(maSP || '').trim().toUpperCase();
  const base = Number(basePrice || 0);

  if (!isFinite(base) || base < 0) return 0;

  const rule = (priceRules || []).find(r =>
    normalizeText_(r.TenCH) === storeKey &&
    String(r.MaSP || '').trim().toUpperCase() === productKey
  );

  const discountRate = rule ? Number(rule.PhanTramGiamGia || 0) : 0;

  return base * (1 - discountRate);
}

function getStores_() {
  return rowsToObjects_(getSheet_(CONFIG.SHEETS.CUA_HANG).getDataRange().getValues())
    .filter(r => r.MaCH && r.TenCH);
}

function getStoreNamesForEmployee_(emp) {
  const names = [];

  Object.keys(emp || {}).forEach(key => {
    if (/^TenCH(?:_\d+)?$/i.test(String(key || ''))) {
      const value = String(emp[key] || '').trim();
      if (value) names.push(value);
    }
  });

  const seen = {};
  return names.filter(name => {
    const k = normalizeText_(name);
    if (!k || seen[k]) return false;
    seen[k] = true;
    return true;
  });
}

function findStoreByName_(storeName, stores) {
  const tenCH = normalizeText_(storeName || '');
  if (!tenCH) return null;

  let store = stores.find(s => normalizeText_(s.TenCH) === tenCH);
  if (!store) {
    store = stores.find(s => normalizeText_(s.TenCH).includes(tenCH) || tenCH.includes(normalizeText_(s.TenCH)));
  }

  if (!store) return null;

  return {
    MaCH: store.MaCH,
    TenCH: store.TenCH,
    Lat: Number(store.Lat),
    Long: Number(store.Long)
  };
}

function getStoresForEmployee_(emp, allStores) {
  const storeNames = getStoreNamesForEmployee_(emp);
  const stores = allStores || getStores_();
  const out = [];
  const seen = {};

  storeNames.forEach(name => {
    const store = findStoreByName_(name, stores);
    if (!store) return;

    const key = String(store.MaCH || store.TenCH).trim().toUpperCase();
    if (seen[key]) return;
    seen[key] = true;
    out.push(store);
  });

  return out;
}

function getSelectedStoreForEmployee_(emp, storeValue, allStores) {
  const stores = getStoresForEmployee_(emp, allStores);
  if (!stores.length) return null;
  if (!storeValue && stores.length === 1) return stores[0];

  const value = String(storeValue || '').trim();
  if (!value) return null;

  const valueNorm = normalizeText_(value);
  const valueUpper = value.toUpperCase();

  return stores.find(s =>
    String(s.MaCH || '').trim().toUpperCase() === valueUpper ||
    normalizeText_(s.TenCH) === valueNorm
  ) || null;
}


function requireEmployee_(token) {

  const auth = verifyToken_(token);

  if (auth.type !== 'employee') {
    throw new Error(
      'Tài khoản này không phải tài khoản nhân viên.'
    );
  }

  const emp = getEmployees_().find(e =>
    String(e.MaNV) === String(auth.id)
  );

  if (!emp) {
    throw new Error(
      'Phiên đăng nhập không hợp lệ. Vui lòng đăng nhập lại.'
    );
  }

  return emp;
}

function requireManager_(token) {

  const auth = verifyToken_(token);

  if (auth.type !== 'manager') {
    throw new Error(
      'Tài khoản này không phải tài khoản quản lý.'
    );
  }

  const manager = getManagers_().find(m =>
    String(m.managerID) === String(auth.id)
  );

  if (!manager) {
    throw new Error(
      'Phiên đăng nhập quản lý không hợp lệ. Vui lòng đăng nhập lại.'
    );
  }

  return manager;
}

function publicEmployee_(emp, employeeStores) {
  const stores = employeeStores || getStoresForEmployee_(emp);
  return {
    MaNV: emp.MaNV,
    TenTK: emp.TenTK,
    TenNV: emp.TenNV,
    TrangThai: emp.TrangThai,
    TenCH: stores.map(s => s.TenCH).join(', '),
    TargetPG: Number(emp.TargetPG || 0),
    managerID: emp.managerID || '',
    Store: stores[0] || null,
    Stores: stores
  };
}

let requestSpreadsheet_;
function getSpreadsheet_() {
  if (!requestSpreadsheet_) requestSpreadsheet_ = CONFIG.SPREADSHEET_ID
    ? SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  return requestSpreadsheet_;
}

function getSheet_(name) {
  const sh = getSpreadsheet_().getSheetByName(name);
  if (!sh) throw new Error('Không tìm thấy sheet: ' + name);
  return sh;
}

function rowsToObjects_(values) {
  if (!values || values.length < 2) return [];
  const headers = values[0].map(h => String(h || '').trim());
  return values.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = row[i]);
    return obj;
  });
}

function appendRows_(sheet, rows) {
  if (!rows.length) return;
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function indexBy_(arr, key) {
  return arr.reduce((m, x) => {
    m[String(x[key]).trim().toUpperCase()] = x;
    return m;
  }, {});
}

function sameDateKey_(value, todayKey) {
  if (!value) return false;
  const d = value instanceof Date ? value : new Date(value);
  if (isNaN(d.getTime())) return false;
  return Utilities.formatDate(d, CONFIG.TIMEZONE, 'yyyy-MM-dd') === todayKey;
}

function displayTime_(value) {
  if (!value) return '';
  const d = value instanceof Date ? value : new Date(value);
  if (isNaN(d.getTime())) return '';
  return Utilities.formatDate(d, CONFIG.TIMEZONE, 'HH:mm');
}

function normalizeText_(s) {
  return String(s || '')
    .trim()
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/\s+/g, ' ');
}

function haversineMeters_(lat1, lon1, lat2, lon2) {
  const R = 6371000;
  const toRad = d => d * Math.PI / 180;
  const dLat = toRad(lat2 - lat1);
  const dLon = toRad(lon2 - lon1);
  const a = Math.sin(dLat / 2) * Math.sin(dLat / 2) +
    Math.cos(toRad(lat1)) * Math.cos(toRad(lat2)) *
    Math.sin(dLon / 2) * Math.sin(dLon / 2);
  return R * 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
}

function saveImage_(dataUrl, filename) {
  const match = String(dataUrl).match(/^data:(image\/\w+);base64,(.+)$/);
  if (!match) throw new Error('Ảnh không đúng định dạng base64.');
  const mime = match[1];
  const bytes = Utilities.base64Decode(match[2]);
  const blob = Utilities.newBlob(bytes, mime, filename);
  const folder = getImageFolder_();
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getUrl();
}

function getImageFolder_() {
  if (CONFIG.IMAGE_FOLDER_ID) return DriveApp.getFolderById(CONFIG.IMAGE_FOLDER_ID);
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('DMG_IMAGE_FOLDER_ID');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) { /* recreate */ }
  }
  const folder = DriveApp.createFolder('DMG_PG_Sales_App_Images');
  props.setProperty('DMG_IMAGE_FOLDER_ID', folder.getId());
  return folder;
}

function createToken_(account) {

  const payload = {
    type: account.type,
    id: account.id,
    exp: Math.floor(Date.now() / 1000) + CONFIG.TOKEN_TTL_SECONDS,
    n: Utilities.getUuid()
  };

  const body = Utilities.base64EncodeWebSafe(
    JSON.stringify(payload)
  );

  const sig = sign_(body);

  return body + '.' + sig;
}

function verifyToken_(token) {

  if (!token || String(token).indexOf('.') < 0) {
    throw new Error(
      'Phiên đăng nhập hết hạn. Vui lòng đăng nhập lại.'
    );
  }

  const parts = String(token).split('.');

  const body = parts[0];
  const sig = parts[1];

  if (sign_(body) !== sig) {
    throw new Error(
      'Phiên đăng nhập không hợp lệ. Vui lòng đăng nhập lại.'
    );
  }

  const payload = JSON.parse(
    Utilities.newBlob(
      Utilities.base64DecodeWebSafe(body)
    ).getDataAsString()
  );

  if (!payload.exp ||
      payload.exp < Math.floor(Date.now() / 1000)) {

    throw new Error(
      'Phiên đăng nhập hết hạn. Vui lòng đăng nhập lại.'
    );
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
  let secret = props.getProperty('AUTH_SECRET');
  if (!secret) {
    secret = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('AUTH_SECRET', secret);
  }
  return secret;
}

function formatFileTime_(d) {
  return Utilities.formatDate(d, CONFIG.TIMEZONE, 'yyyyMMdd_HHmmss');
}


// Read the date column first; preserve row order and include backdated rows.
// No cross-request cache: permissions, prices and records remain current.
function readRecentRows_(name, includeMonth) {
  const sh = getSheet_(name);
  const last = sh.getLastRow(), width = sh.getLastColumn();
  if (last < 2 || !width) return [];
  const headers = sh.getRange(1, 1, 1, width).getValues()[0];
  const dateHeader = name === CONFIG.SHEETS.CHAM_CONG_QUAN_LY ? 'thoiGianTao' : 'ThoiGian';
  const col = headers.map(h => String(h || '').trim()).lastIndexOf(dateHeader) + 1;
  if (!col) return rowsToObjects_(sh.getDataRange().getValues());
  const today = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd');
  const parts = today.split('-').map(Number);
  const tomorrow = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2] + 1)).toISOString().slice(0, 10);
  const from = Utilities.parseDate(includeMonth ? today.slice(0, 7) + '-01' : today, CONFIG.TIMEZONE, 'yyyy-MM-dd').getTime();
  const to = Utilities.parseDate(tomorrow, CONFIG.TIMEZONE, 'yyyy-MM-dd').getTime();
  const dates = sh.getRange(2, col, last - 1, 1).getValues();
  const wanted = new Set();
  const ranges = [];
  dates.forEach((row, i) => {
    const date = parseDateValue_(row[0]);
    if (!date || date.getTime() < from || date.getTime() >= to) return;
    const number = i + 2; wanted.add(number);
    const previous = ranges[ranges.length - 1];
    if (previous && number - previous.end <= 16) previous.end = number;
    else ranges.push({ start: number, end: number });
  });
  if (!ranges.length) return [];
  // Bound remote calls for very fragmented/backdated data; never assume date sorting.
  const blocks = ranges.length > 8 ? [{ start: ranges[0].start, end: ranges[ranges.length - 1].end }] : ranges;
  const rows = [];
  blocks.forEach(block => {
    sh.getRange(block.start, 1, block.end - block.start + 1, width).getValues().forEach((row, i) => {
      if (wanted.has(block.start + i)) rows.push(row);
    });
  });
  return rowsToObjects_([headers].concat(rows));
}
function getLightHome_(account, manager) {
  const stores = manager ? getStoresForManager_(account.managerID) : getStoresForEmployee_(account);
  return { products: [], priceRules: [], stores: stores, store: stores[0] || null,
    target: null, today: null, light: true, todayPending: true };
}
/** Catalog only: opening a selling/stock form must not wait for history scans. */
function getPGCatalog(token) {
  const auth = verifyToken_(token);
  if (auth.type === 'manager') {
    const manager = requireManager_(token);
    const stores = getStoresForManager_(manager.managerID);
    return { ok: true, data: { products: getProducts_(), priceRules: [], stores: stores, store: stores[0] || null } };
  }
  const employee = requireEmployee_(token);
  const stores = getStoresForEmployee_(employee);
  return { ok: true, data: { products: getProducts_(), priceRules: getCustomerProductPriceRules_(), stores: stores, store: stores[0] || null } };
}
/** Current totals and history refresh independently of form loading and writes. */
function getPGSummary(token) {
  const auth = verifyToken_(token);
  const data = auth.type === 'manager' ? getHomeDataByManager_(requireManager_(token)) : getHomeDataByEmployee_(requireEmployee_(token));
  return { ok: true, data: { target: data.target, today: data.today } };
}
// Active older pages that request boolean light mode still receive attendance data.
function getLegacyLightHome_(account, manager) {
  const stores = manager ? getStoresForManager_(account.managerID) : getStoresForEmployee_(account);
  const today = manager ? getTodayManagerData_(account.managerID, true)
    : getTodayData_(account.MaNV, readRecentRows_(CONFIG.SHEETS.CHAM_CONG, false), [], []);
  return { products: [], priceRules: [], stores: stores, store: stores[0] || null, target: null, today: today, light: true };
}