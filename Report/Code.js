/**
 * DMG PG Sales REPORT App - STANDALONE Google Apps Script
 *
 * Tạo Apps Script mới, tách riêng khỏi app PG/Admin.
 *
 * Sheet cần có:
 * AcountAdmin: TenTK, MatKhau, Role
 * NhanVien: MaNV, TenTK, MatKhau, TenNV, TrangThai, ThoiGianCheckin, ThoiGianCheckout, TienTheoGio, TenCH
 * CuaHang: MaCH, TenCH, Lat, Long, TargetCH, managerID
 * SanPham: MaSP, TenSP, TienHH, TienBan
 * ChamCong: ThoiGian, MaNV, TenNV, MaCH, TenCH, LoaiChamCong, Lat, Long, GoogleMap, Anh, CaLamViec
 * BanHang: ThoiGian, MaNV, TenNV, MaCH, TenCH, MaSP, TenSP, SoLuong, Anh
 *
 * Quyền được vào report: Role = Admin hoặc Report
 */

const CONFIG = {
  // BẮT BUỘC: dán ID Google Sheet database của bạn vào đây.
  SPREADSHEET_ID: '1Hz58t1143aKKO0YlDGlfHaBZ63W8xnZKQggxAcSKym4',

  TIMEZONE: Session.getScriptTimeZone() || 'Asia/Ho_Chi_Minh',
  ACCOUNT_SHEET: 'AcountAdmin',
  TOKEN_TTL_SECONDS: 60 * 60 * 12,

  SHEETS: {
    NHAN_VIEN: 'NhanVien',
    CUA_HANG: 'CuaHang',
    SAN_PHAM: 'SanPham',
    CHAM_CONG: 'ChamCong',
    CHAM_CONG_QUAN_LY: 'ChamCongQuanLy',
    BAN_HANG: 'BanHang',
    NHAP_HANG: 'NhapHang'
  }
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('DMG PG Sales Report')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* =========================
 * Auth
 * ========================= */

function login(tenTK, matKhau) {
  tenTK = String(tenTK || '').trim();
  matKhau = String(matKhau || '').trim();

  if (!tenTK || !matKhau) {
    throw new Error('Vui lòng nhập tên đăng nhập và mật khẩu.');
  }

  const accounts = rowsToObjects_(getSheet_(CONFIG.ACCOUNT_SHEET).getDataRange().getValues());
  const acc = accounts.find(r =>
    String(r.TenTK || '').trim().toLowerCase() === tenTK.toLowerCase() &&
    String(r.MatKhau || '').trim() === matKhau
  );

  if (!acc) {
    throw new Error('Tên đăng nhập hoặc mật khẩu không đúng.');
  }

  const role = String(acc.Role || '').trim();
  const roleLower = role.toLowerCase();

  if (!['admin', 'report'].includes(roleLower)) {
    throw new Error('Tài khoản này không có quyền xem báo cáo. Cần Role = Admin hoặc Report.');
  }

  const token = createToken_({
    tenTK: tenTK,
    role: roleLower === 'admin' ? 'Admin' : 'Report'
  });

  const defaultRange = getMonthToDateRange_();

  return {
    ok: true,
    token: token,
    user: {
      TenTK: tenTK,
      Role: roleLower === 'admin' ? 'Admin' : 'Report'
    },
    defaultRange: defaultRange,
    data: getReportData_(defaultRange.fromDate, defaultRange.toDate, '')
  };
}

function getReportData(token, fromDate, toDate, storeFilter) {
  requireReportUser_(token);
  return getReportData_(fromDate, toDate, storeFilter || '');
}

function createNhapHangOrder(token, payload) {
  const user = requireReportUser_(token);

  payload = payload || {};
  const store = payload.store || {};
  const items = Array.isArray(payload.items) ? payload.items : [];

  const maCH = str_(store.MaCH).toUpperCase();
  const tenCH = str_(store.TenCH);
  const ngayNhap = str_(payload.ngayNhap);

  if (!maCH && !tenCH) {
    throw new Error('Vui lòng chọn cửa hàng.');
  }

  if (!ngayNhap || !/^\d{4}-\d{2}-\d{2}$/.test(ngayNhap)) {
    throw new Error('Vui lòng chọn Ngày nhập.');
  }

  if (!items.length) {
    throw new Error('Vui lòng thêm sản phẩm vào danh sách.');
  }

  const now = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
  const rows = [];

  items.forEach(item => {
    const maSP = str_(item.MaSP).toUpperCase();
    const tenSP = str_(item.TenSP);
    const soLuong = number_(item.SoLuong);

    // Lấy đúng giá đã được người dùng nhập và thêm vào danh sách trên form.
    const tienBan = nhapHangMoneyValue_(item.TienBan);

    // Thành tiền luôn tính theo giá đã nhập trên form.
    const thanhTien = roundNhapHangNumber_(
      soLuong * tienBan
    );

    if (!maSP || !tenSP) {
      throw new Error('Có dòng thiếu sản phẩm.');
    }

    if (!isFinite(soLuong) || soLuong <= 0) {
      throw new Error('Số lượng phải lớn hơn 0.');
    }

    if (!isFinite(tienBan) || tienBan < 0) {
      throw new Error('Tiền bán không hợp lệ.');
    }

    rows.push([
      now,
      user.tenTK || '',
      ngayNhap,
      maCH,
      tenCH,
      maSP,
      tenSP,
      soLuong,
      tienBan,
      thanhTien
    ]);
  });

  const sh = ensureNhapHangSheet_();
  const startRow = sh.getLastRow() + 1;

  sh.getRange(startRow, 1, rows.length, rows[0].length).setValues(rows);

  // Format lại cột số để Google Sheet không tự hiểu sai dấu chấm
  sh.getRange(startRow, 8, rows.length, 1).setNumberFormat('#,##0');  // SoLuong
  sh.getRange(startRow, 9, rows.length, 1)
    .setNumberFormat('#,##0.###');

  sh.getRange(startRow, 10, rows.length, 1)
    .setNumberFormat('#,##0.###');

  return {
    ok: true,
    message: 'Đã tạo đơn nhập hàng thành công.',
    totalAmount: rows.reduce((s, r) => s + number_(r[9]), 0),
    totalQty: rows.reduce((s, r) => s + number_(r[7]), 0)
  };
}

function getNhapHangRows(token, filter) {
  requireReportUser_(token);

  filter = filter || {};
  const def = getMonthToDateRange_();

  const fromDate = str_(filter.fromDate) || def.fromDate;
  const toDate = str_(filter.toDate) || def.toDate;
  const tenCH = str_(filter.tenCH);

  if (fromDate > toDate) {
    throw new Error('Từ ngày không được lớn hơn đến ngày.');
  }

  return {
    ok: true,
    filter: {
      fromDate: fromDate,
      toDate: toDate,
      tenCH: tenCH
    },
    rows: getNhapHangManageRows_({
      fromDate: fromDate,
      toDate: toDate,
      tenCH: tenCH
    })
  };
}

function getNhapHangManageRows_(filter) {
  filter = filter || {};

  const sh = ensureNhapHangSheet_();
  const values = sh.getDataRange().getValues();

  if (!values || values.length < 2) return [];

  const headers = values[0].map(h => str_(h));
  const from = parseDateOnly_(filter.fromDate, false);
  const toExclusive = parseDateOnly_(filter.toDate, true);
  const storeFilter = normalizeText_(filter.tenCH);

  const rows = [];

  values.slice(1).forEach((row, idx) => {
    const obj = {
      __rowNumber: idx + 2
    };

    headers.forEach((h, i) => {
      obj[h] = row[i];
    });

    const d = parseSheetDate_(obj.NgayNhap || obj.ThoiGian);
    if (!d || d < from || d >= toExclusive) return;

    if (storeFilter) {
      const tenCH = normalizeText_(obj.TenCH);
      if (tenCH !== storeFilter) return;
    }

    obj.ThoiGian = formatSheetDateTime_(obj.ThoiGian);
    obj.NgayNhap = Utilities.formatDate(d, CONFIG.TIMEZONE, 'yyyy-MM-dd');

    obj.MaCH = str_(obj.MaCH).toUpperCase();
    obj.TenCH = str_(obj.TenCH);
    obj.MaSP = str_(obj.MaSP).toUpperCase();
    obj.TenSP = str_(obj.TenSP);
    obj.SoLuong = number_(obj.SoLuong);
    obj.TienBan = nhapHangMoneyValue_(obj.TienBan);

    obj.ThanhTien =
      nhapHangMoneyValue_(obj.ThanhTien) ||
      roundNhapHangNumber_(obj.SoLuong * obj.TienBan);

    rows.push(obj);
  });

  rows.sort((a, b) => {
    if (a.NgayNhap !== b.NgayNhap) return a.NgayNhap < b.NgayNhap ? 1 : -1;
    return Number(b.__rowNumber || 0) - Number(a.__rowNumber || 0);
  });

  return rows;
}

function formatSheetDateTime_(value) {
  const d = parseSheetDate_(value);
  if (!d) return str_(value);
  return Utilities.formatDate(d, CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
}

function updateNhapHangRow(token, payload) {
  requireReportUser_(token);

  payload = payload || {};

  const rowNumber = Number(payload.rowNumber);
  const row = payload.row || {};

  if (!rowNumber || rowNumber < 2) {
    throw new Error('Không xác định được dòng cần sửa.');
  }

  const ngayNhap = str_(row.NgayNhap);
  const maCH = str_(row.MaCH).toUpperCase();
  const tenCH = str_(row.TenCH);
  const maSP = str_(row.MaSP).toUpperCase();
  const tenSP = str_(row.TenSP);
  const soLuong = number_(row.SoLuong);

  // Lấy đúng giá người dùng đang nhập trên form sửa.
  // Không tra lại giá từ sheet SanPham.
  const tienBan = nhapHangMoneyValue_(row.TienBan);

  // Tính lại thành tiền từ số lượng và giá trên form.
  const thanhTien = roundNhapHangNumber_(
    soLuong * tienBan
  );

  if (!ngayNhap || !/^\d{4}-\d{2}-\d{2}$/.test(ngayNhap)) {
    throw new Error('Vui lòng chọn Ngày nhập.');
  }

  if (!maCH || !tenCH) {
    throw new Error('Vui lòng chọn cửa hàng.');
  }

  if (!maSP || !tenSP) {
    throw new Error('Vui lòng chọn sản phẩm.');
  }

  if (!isFinite(soLuong) || soLuong <= 0) {
    throw new Error('Số lượng phải lớn hơn 0.');
  }

  if (!isFinite(tienBan) || tienBan < 0) {
    throw new Error('Tiền bán không hợp lệ.');
  }

  const sh = ensureNhapHangSheet_();

  if (rowNumber > sh.getLastRow()) {
    throw new Error('Dòng cần sửa không còn tồn tại.');
  }

  const oldRow = sh.getRange(rowNumber, 1, 1, 10).getValues()[0];

  const newRow = [
    oldRow[0], // ThoiGian giữ nguyên lúc tạo
    oldRow[1], // NguoiTao giữ nguyên
    ngayNhap,
    maCH,
    tenCH,
    maSP,
    tenSP,
    soLuong,
    tienBan,
    thanhTien
  ];

  // Đây là lệnh đang bị thiếu trong code cũ.
  sh.getRange(rowNumber, 1, 1, newRow.length).setValues([newRow]);

  sh.getRange(rowNumber, 8).setNumberFormat('#,##0');
  sh.getRange(rowNumber, 9)
    .setNumberFormat('#,##0.###');

  sh.getRange(rowNumber, 10)
    .setNumberFormat('#,##0.###');

  return {
    ok: true,
    message: 'Đã cập nhật dòng nhập hàng.',
    data: {
      rowNumber: rowNumber,
      SoLuong: soLuong,
      TienBan: tienBan,
      ThanhTien: thanhTien
    }
  };
}

function deleteNhapHangRow(token, rowNumber) {
  requireReportUser_(token);

  rowNumber = Number(rowNumber);

  if (!rowNumber || rowNumber < 2) {
    throw new Error('Không xác định được dòng cần xóa.');
  }

  const sh = ensureNhapHangSheet_();

  if (rowNumber > sh.getLastRow()) {
    throw new Error('Dòng cần xóa không còn tồn tại.');
  }

  sh.deleteRow(rowNumber);

  return {
    ok: true,
    message: 'Đã xóa dòng nhập hàng.'
  };
}

function ensureNhapHangSheet_() {
  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName(CONFIG.SHEETS.NHAP_HANG);

  if (!sh) {
    sh = ss.insertSheet(CONFIG.SHEETS.NHAP_HANG);
  }

  const headers = ['ThoiGian', 'NguoiTao', 'NgayNhap', 'MaCH', 'TenCH', 'MaSP', 'TenSP', 'SoLuong', 'TienBan', 'ThanhTien'];

  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    return sh;
  }

  const current = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), headers.length)).getValues()[0]
    .map(h => str_(h));

  const isEmpty = current.every(h => !h);
  if (isEmpty) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    return sh;
  }

  const missing = headers.filter(h => !current.includes(h));
  if (missing.length) {
    throw new Error('Sheet NhapHang đang thiếu cột: ' + missing.join(', '));
  }

  return sh;
}

/* =========================
 * Chấm công quản lý
 * ========================= */

function getManagerAttendance(token, fromDate, toDate, managerFilter) {
  requireReportUser_(token);

  const range = normalizeDateRange_(fromDate, toDate);

  const from = parseDateOnly_(range.fromDate, false);
  const toExclusive = parseDateOnly_(range.toDate, true);

  const managerKey = normalizeText_(managerFilter);

  const sh = getSheet_(CONFIG.SHEETS.CHAM_CONG_QUAN_LY);

  const rows = rowsToObjects_(sh.getDataRange().getValues())
    .filter(r => {
      const d = parseSheetDate_(r.thoiGianTao);

      if (!d || d < from || d >= toExclusive) {
        return false;
      }

      if (managerKey) {
        const byId =
          normalizeText_(r.managerID) === managerKey;

        const byName =
          normalizeText_(r.tenQuanLy) === managerKey;

        if (!byId && !byName) {
          return false;
        }
      }

      return true;
    })
    .map(r => {
      const d = parseSheetDate_(r.thoiGianTao);

      return {
        managerID: str_(r.managerID),
        tenQuanLy: str_(r.tenQuanLy),

        MaCH: str_(r.MaCH).toUpperCase(),
        TenCH: str_(r.TenCH),

        thoiGianTao: d
          ? Utilities.formatDate(
              d,
              CONFIG.TIMEZONE,
              'yyyy-MM-dd HH:mm:ss'
            )
          : str_(r.thoiGianTao),

        Lat: r.Lat,
        Long: r.Long,

        GoogleMap: str_(r.GoogleMap),
        Anh: str_(r.Anh)
      };
    });

  // Mới nhất lên trên
  rows.sort((a, b) => {
    const da = parseSheetDate_(a.thoiGianTao);
    const db = parseSheetDate_(b.thoiGianTao);

    if (!da || !db) return 0;

    return db.getTime() - da.getTime();
  });

  // Danh sách quản lý dùng cho combobox
  const managerMap = {};

  rowsToObjects_(sh.getDataRange().getValues())
    .forEach(r => {
      const id = str_(r.managerID);
      const name = str_(r.tenQuanLy);

      if (!id && !name) return;

      const key = id || name;

      if (!managerMap[key]) {
        managerMap[key] = {
          managerID: id,
          tenQuanLy: name
        };
      }
    });

  const managers = Object.keys(managerMap)
    .map(k => managerMap[k])
    .sort((a, b) =>
      String(a.tenQuanLy || a.managerID)
        .localeCompare(
          String(b.tenQuanLy || b.managerID),
          'vi'
        )
    );

  return {
    ok: true,

    range: range,

    managerFilter: managerFilter || '',

    managers: managers,

    rows: rows,

    summary: {
      totalAttendance: rows.length,

      totalManagers: new Set(
        rows
          .map(r => r.managerID || r.tenQuanLy)
          .filter(Boolean)
      ).size,

      totalStores: new Set(
        rows
          .map(r => r.MaCH || r.TenCH)
          .filter(Boolean)
      ).size
    }
  };
}

/* =========================
 * Report engine
 * ========================= */

function getReportData_(fromDate, toDate, storeFilter) {
  const range = normalizeDateRange_(fromDate, toDate);
  const from = parseDateOnly_(range.fromDate, false);
  const toExclusive = parseDateOnly_(range.toDate, true);
  const store = normalizeStoreFilter_(storeFilter);

  const employees = getEmployees_();
  const products = getProducts_();
  const stores = getStores_();
  const chamCong = filterByStore_(getChamCong_(from, toExclusive), store);
  const banHang = filterByStore_(getBanHang_(from, toExclusive), store);
  const nhapHang = filterByStore_(getNhapHang_(from, toExclusive), store);

  const empByMa = indexBy_(employees, 'MaNV');
  const productByMa = indexBy_(products, 'MaSP');

  const attendance = buildAttendanceReport_(chamCong, empByMa);
  const attendanceByEmpStore = buildAttendanceHoursByEmpStore_(attendance.rows);
  const attendanceByEmp = buildAttendanceHoursByEmp_(attendance.rows);

  const sales = buildSalesReport_(banHang, products, productByMa);
  const performance = buildPerformanceReport_(sales.rows, attendance.rows, attendanceByEmpStore);
  // Dùng cùng tập dữ liệu banHang đã lọc theo Từ ngày/Đến ngày/Cửa hàng để KPI Doanh thu và Đã bán không lệch nhau.
  const targetProgress = buildTargetProgress_(employees, banHang, productByMa, range.fromDate, range.toDate);
  const managerTargetProgress = buildManagerTargetProgress_(
    stores,
    employees,
    nhapHang,
    range.fromDate,
    range.toDate,
    store
  );
  const managerSalesReport = buildManagerSalesReport_(stores, nhapHang);
  const productSummary = buildProductSummary_(banHang, productByMa);
  const dailySummary = buildDailySummary_(range, banHang, productByMa, attendance.rows);
  const salary = buildSalaryReport_(employees, attendance.rows, sales.commissionByEmp);

  const kpi = buildKpi_(sales.rows, salary.rows, productSummary.rows, dailySummary.rows, attendance.rows, targetProgress, managerTargetProgress);

  return {
    ok: true,
    range: range,
    storeFilter: store,
    generatedAt: Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss'),
    kpi: kpi,
    salesReport: sales,
    salesMatrix: buildSalesMatrix_(banHang, products, productByMa),
    managerSalesReport: managerSalesReport,
    performanceReport: performance,
    targetProgress: targetProgress,
    managerTargetProgress: managerTargetProgress,
    salaryReport: salary,
    attendanceReport: attendance,
    productSummary: productSummary,
    dailySummary: dailySummary,
    options: {
      employees: employees.map(e => ({
        MaNV: e.MaNV,
        TenNV: e.TenNV,
        TenCH: e.TenCH,
        TargetPG: e.TargetPG,
        managerID: e.managerID
      })),
      products: products.map(p => ({
        MaSP: p.MaSP,
        TenSP: p.TenSP,
        TienHH: p.TienHH,
        TienBan: p.TienBan,
        TienBanNhapHang: p.TienBanNhapHang
      })),
      stores: stores.map(s => ({
        MaCH: s.MaCH,
        TenCH: s.TenCH,
        TargetCH: s.TargetCH,
        managerID: s.managerID,
        label: s.MaCH ? (s.MaCH + ' - ' + s.TenCH) : s.TenCH
      }))
    }
  };
}



function buildTargetProgress_(employees, banHang, productByMa, fromDate, toDate) {
  const revenueByEmp = {};
  const qtyByEmp = {};
  let grandRevenue = 0;
  let grandQty = 0;

  // Dùng chính mảng banHang đã được lọc ở getReportData_ để cùng phạm vi với KPI Doanh thu.
  (banHang || []).forEach(r => {
    const maNV = str_(r.MaNV);
    const maSP = str_(r.MaSP).toUpperCase();
    const soLuong = number_(r.SoLuong);
    if (!maNV || !maSP || !soLuong || soLuong <= 0) return;

    const revenue = saleRevenue_(r, productByMa);

    grandRevenue += revenue;
    grandQty += soLuong;
    revenueByEmp[maNV] = (revenueByEmp[maNV] || 0) + revenue;
    qtyByEmp[maNV] = (qtyByEmp[maNV] || 0) + soLuong;
  });

  // Chống trùng MaNV trong sheet NhanVien. Nếu MaNV bị trùng, không được cộng doanh thu 2 lần.
  const empMap = {};
  (employees || []).forEach(emp => {
    const maNV = str_(emp.MaNV);
    const target = number_(emp.TargetPG);
    if (!maNV || target <= 0) return;

    if (!empMap[maNV]) {
      empMap[maNV] = Object.assign({}, emp, { TargetPG: target });
    } else {
      // Nếu lỡ có nhiều dòng cùng MaNV, lấy target lớn nhất để tránh nhân đôi doanh thu/target.
      empMap[maNV].TargetPG = Math.max(number_(empMap[maNV].TargetPG), target);
      if (!empMap[maNV].managerID && emp.managerID) empMap[maNV].managerID = emp.managerID;
      if (!empMap[maNV].TenNV && emp.TenNV) empMap[maNV].TenNV = emp.TenNV;
    }
  });

  const rows = Object.keys(empMap)
    .map(maNV => {
      const emp = empMap[maNV];
      const target = number_(emp.TargetPG);
      const revenue = number_(revenueByEmp[maNV]);
      const percent = target > 0 ? revenue / target * 100 : 0;

      return {
        MaNV: emp.MaNV,
        TenNV: emp.TenNV,
        TenCH: [emp.TenCH, emp.TenCH_1, emp.TenCH_2].filter(Boolean).join(', '),
        managerID: emp.managerID,
        TargetPG: target,
        DoanhThu: revenue,
        SoLuong: number_(qtyByEmp[maNV]),
        Percent: percent,
        Remaining: Math.max(0, target - revenue)
      };
    })
    .sort((a, b) => {
      if (b.Percent !== a.Percent) return b.Percent - a.Percent;
      return b.DoanhThu - a.DoanhThu;
    });

  const totalTarget = rows.reduce((s, r) => s + number_(r.TargetPG), 0);

  return {
    monthStart: fromDate,
    toDate: toDate,
    rows: rows,
    summary: {
      totalTarget: totalTarget,
      // Tổng đã bán của toàn bộ kỳ báo cáo, cùng số với KPI Doanh thu khi không lọc quản lý.
      totalRevenue: grandRevenue,
      totalQty: grandQty,
      percent: totalTarget > 0 ? grandRevenue / totalTarget * 100 : 0,
      remaining: Math.max(0, totalTarget - grandRevenue)
    }
  };
}

function buildManagerTargetProgress_(
  stores,
  employees,
  nhapHang,
  fromDate,
  toDate,
  storeFilter
) {
  const managerMap = {};
  const storeManagerMap = {};

  // Gom target cửa hàng theo quản lý.
  (stores || []).forEach(store => {
    const managerID = str_(store.managerID);

    if (!managerID) return;

    if (storeFilter) {
      const maCH = str_(store.MaCH).toUpperCase();
      const tenCH = normalizeText_(store.TenCH);
      const filterNorm = normalizeText_(storeFilter);

      if (
        maCH !== str_(storeFilter).toUpperCase() &&
        tenCH !== filterNorm
      ) {
        return;
      }
    }

    const maCHKey = str_(store.MaCH).toUpperCase();
    const tenCHKey = normalizeText_(store.TenCH);

    if (maCHKey) {
      storeManagerMap[maCHKey] = managerID;
    }

    if (tenCHKey) {
      storeManagerMap[tenCHKey] = managerID;
    }

    if (!managerMap[managerID]) {
      managerMap[managerID] = {
        managerID: managerID,
        TargetCH: 0,
        DoanhThu: 0,
        SoLuong: 0,
        StoreCount: 0,
        Stores: []
      };
    }

    managerMap[managerID].TargetCH +=
      number_(store.TargetCH);

    managerMap[managerID].StoreCount += 1;

    managerMap[managerID].Stores.push({
      MaCH: store.MaCH,
      TenCH: store.TenCH,
      TargetCH: number_(store.TargetCH)
    });
  });

  // Gom PG theo managerID.
  const employeeMapByManager = {};

  (employees || []).forEach(emp => {
    const managerID = str_(emp.managerID);
    const maNV = str_(emp.MaNV).toUpperCase();

    if (!managerID || !maNV) return;

    // Chỉ lấy PG thuộc các quản lý đang xuất hiện
    // trong managerMap.
    if (!managerMap[managerID]) return;

    if (storeFilter) {
      const filterName = normalizeText_(storeFilter);

      const employeeStores = [
        emp.TenCH,
        emp.TenCH_1,
        emp.TenCH_2
      ]
        .filter(Boolean)
        .map(v => normalizeText_(v));

      if (!employeeStores.includes(filterName)) {
        return;
      }
    }

    if (!employeeMapByManager[managerID]) {
      employeeMapByManager[managerID] = {};
    }

    if (!employeeMapByManager[managerID][maNV]) {
      employeeMapByManager[managerID][maNV] = {
        MaNV: maNV,
        TenNV: str_(emp.TenNV),
        TenCH: [
          emp.TenCH,
          emp.TenCH_1,
          emp.TenCH_2
        ]
          .filter(Boolean)
          .join(', ')
      };
    }
  });

  // Cộng doanh số nhập hàng theo quản lý.
  (nhapHang || []).forEach(r => {
    const maCH = str_(r.MaCH).toUpperCase();
    const tenCH = normalizeText_(r.TenCH);

    const managerID =
      storeManagerMap[maCH] ||
      storeManagerMap[tenCH];

    if (
      !managerID ||
      !managerMap[managerID]
    ) {
      return;
    }

    const soLuong = number_(r.SoLuong);
    const tienBan =
      nhapHangMoneyValue_(r.TienBan);

    const thanhTien =
      nhapHangMoneyValue_(r.ThanhTien) ||
      roundNhapHangNumber_(
        soLuong * tienBan
      );

    if (
      soLuong <= 0 &&
      thanhTien <= 0
    ) {
      return;
    }

    managerMap[managerID].DoanhThu =
      roundNhapHangNumber_(
        managerMap[managerID].DoanhThu +
        thanhTien
      );

    managerMap[managerID].SoLuong +=
      soLuong;
  });

  const rows = Object.keys(managerMap)
    .map(managerID => {
      const r = managerMap[managerID];

      const employeesOfManager =
        employeeMapByManager[managerID]
          ? Object.keys(
              employeeMapByManager[managerID]
            ).map(maNV =>
              employeeMapByManager[managerID][maNV]
            )
          : [];

      const percent =
        r.TargetCH > 0
          ? r.DoanhThu / r.TargetCH * 100
          : 0;

      return {
        managerID: r.managerID,
        TargetCH: r.TargetCH,
        DoanhThu: r.DoanhThu,
        SoLuong: r.SoLuong,
        Percent: percent,
        Remaining: Math.max(
          0,
          r.TargetCH - r.DoanhThu
        ),
        StoreCount: r.StoreCount,
        EmployeeCount: employeesOfManager.length,
        Stores: r.Stores,
        Employees: employeesOfManager
      };
    })
    .filter(r =>
      r.TargetCH > 0 ||
      r.DoanhThu > 0 ||
      r.EmployeeCount > 0
    )
    .sort((a, b) => {
      if (b.Percent !== a.Percent) {
        return b.Percent - a.Percent;
      }

      return b.DoanhThu - a.DoanhThu;
    });

  const totalTarget = rows.reduce(
    (sum, r) =>
      sum + number_(r.TargetCH),
    0
  );

  const totalRevenue = rows.reduce(
    (sum, r) =>
      sum + number_(r.DoanhThu),
    0
  );

  return {
    monthStart: fromDate,
    toDate: toDate,
    rows: rows,
    summary: {
      totalTarget: totalTarget,
      totalRevenue: totalRevenue,
      percent:
        totalTarget > 0
          ? totalRevenue / totalTarget * 100
          : 0,
      remaining: Math.max(
        0,
        totalTarget - totalRevenue
      )
    }
  };
}

function buildManagerSalesReport_(stores, nhapHang) {
  const storeManagerMap = {};

  (stores || []).forEach(store => {
    const managerID = str_(store.managerID);
    const maCH = str_(store.MaCH).toUpperCase();
    const tenCHKey = normalizeText_(store.TenCH);

    if (!managerID) return;

    if (maCH) {
      storeManagerMap[maCH] = managerID;
    }

    if (tenCHKey) {
      storeManagerMap[tenCHKey] = managerID;
    }
  });

  const map = {};

  // Chỉ duyệt dữ liệu đã đọc từ sheet NhapHang.
  (nhapHang || []).forEach(r => {
    const maCH = str_(r.MaCH).toUpperCase();
    const tenCH = str_(r.TenCH);
    const tenCHKey = normalizeText_(tenCH);

    const managerID =
      storeManagerMap[maCH] ||
      storeManagerMap[tenCHKey];

    if (!managerID) return;

    const maSP = str_(r.MaSP).toUpperCase();
    const tenSP = str_(r.TenSP) || maSP || 'Không rõ sản phẩm';

    // Lấy trực tiếp từ dòng NhapHang.
    const soLuong = number_(r.SoLuong);
    const tienBan = nhapHangMoneyValue_(r.TienBan);
    const thanhTienDaLuu = nhapHangMoneyValue_(r.ThanhTien);

    if ((!maSP && !tenSP) || soLuong <= 0) return;

    // Ưu tiên tuyệt đối ThanhTien đã lưu trong NhapHang.
    // Chỉ tính lại từ TienBan của chính dòng NhapHang nếu dòng cũ thiếu ThanhTien.
    const doanhThu = thanhTienDaLuu > 0
      ? thanhTienDaLuu
      : roundNhapHangNumber_(soLuong * tienBan);

    const key = managerID + '|' + (maCH || tenCHKey);

    if (!map[key]) {
      map[key] = {
        managerID: managerID,
        MaCH: maCH,
        TenCH: tenCH,
        TongSoLuong: 0,
        DoanhThu: 0,
        SanPham: {}
      };
    }

    if (!map[key].SanPham[tenSP]) {
      map[key].SanPham[tenSP] = {
        SoLuong: 0,
        DoanhThu: 0
      };
    }

    map[key].TongSoLuong += soLuong;

    map[key].DoanhThu = roundNhapHangNumber_(
      map[key].DoanhThu + doanhThu
    );

    map[key].SanPham[tenSP].SoLuong += soLuong;

    map[key].SanPham[tenSP].DoanhThu =
      roundNhapHangNumber_(
        map[key].SanPham[tenSP].DoanhThu + doanhThu
      );
  });

  const rows = Object.keys(map)
    .map(key => map[key])
    .sort((a, b) => {
      const managerCompare = String(a.managerID || '')
        .localeCompare(String(b.managerID || ''), 'vi');

      if (managerCompare !== 0) {
        return managerCompare;
      }

      if (b.DoanhThu !== a.DoanhThu) {
        return b.DoanhThu - a.DoanhThu;
      }

      return String(a.TenCH || '')
        .localeCompare(String(b.TenCH || ''), 'vi');
    });

  return {
    rows: rows,
    summary: {
      totalQty: rows.reduce(
        (sum, r) => sum + number_(r.TongSoLuong),
        0
      ),
      totalRevenue: rows.reduce(
        (sum, r) => sum + number_(r.DoanhThu),
        0
      )
    }
  };
}

/**
 * Ma trận bán hàng:
 * - Sản phẩm là hàng
 * - Nhân viên là cột
 * - Cell là số lượng bán
 * Có thêm tổng số lượng, doanh thu, hoa hồng theo sản phẩm.
 */
function buildSalesMatrix_(banHang, products, productByMa) {
  const empMap = {};
  const productMap = {};

  banHang.forEach(r => {
    const maNV = str_(r.MaNV);
    const tenNV = str_(r.TenNV) || maNV;
    const maSP = str_(r.MaSP).toUpperCase();
    const sp = productByMa[maSP] || {};
    const tenSP = str_(r.TenSP) || sp.TenSP || maSP || 'Không rõ SP';
    const soLuong = number_(r.SoLuong);

    if (!maNV || !maSP || !soLuong || soLuong <= 0) return;

    if (!empMap[maNV]) {
      empMap[maNV] = {
        MaNV: maNV,
        TenNV: tenNV,
        label: tenNV
      };
    }

    if (!productMap[maSP]) {
      productMap[maSP] = {
        MaSP: maSP,
        TenSP: tenSP,
        SoLuong: 0,
        DoanhThu: 0,
        HoaHong: 0,
        ByEmployee: {}
      };
    }

    productMap[maSP].ByEmployee[maNV] = (productMap[maSP].ByEmployee[maNV] || 0) + soLuong;
    productMap[maSP].SoLuong += soLuong;
    productMap[maSP].DoanhThu += saleRevenue_(r, productByMa);
    productMap[maSP].HoaHong += soLuong * number_(sp.TienHH);
  });

  const employees = Object.keys(empMap)
    .map(k => empMap[k])
    .sort((a, b) => a.TenNV.localeCompare(b.TenNV, 'vi'));

  const rows = Object.keys(productMap)
    .map(k => productMap[k])
    .sort((a, b) => b.DoanhThu - a.DoanhThu);

  return {
    employees: employees,
    rows: rows
  };
}

/**
 * Báo cáo bán hàng quan trọng nhất.
 * Gom theo Nhân viên + Cửa hàng.
 * Số giờ làm = tổng giờ chấm công của nhân viên tại cửa hàng đó trong khoảng ngày.
 * Sản phẩm bán = object động theo tên sản phẩm.
 */
function buildSalesReport_(banHang, products, productByMa) {
  const map = {};
  const productNames = products.map(p => p.TenSP).filter(Boolean);
  const commissionByEmp = {};

  banHang.forEach(r => {
    const maNV = str_(r.MaNV);
    const maCH = str_(r.MaCH);
    const tenNV = str_(r.TenNV);
    const tenCH = str_(r.TenCH);
    const maSP = str_(r.MaSP).toUpperCase();
    const sp = productByMa[maSP] || {};
    const tenSP = str_(r.TenSP) || sp.TenSP || '';

    const soLuong = number_(r.SoLuong);

    // Báo cáo bán hàng chỉ lấy dòng bán hàng hợp lệ từ sheet BanHang.
    // Bỏ qua dòng trống/dòng thiếu sản phẩm/số lượng = 0 để tránh hiện "Không rõ SP".
    if (!maNV && !tenNV) return;
    if (!maSP && !tenSP) return;
    if (!soLuong || soLuong <= 0) return;

    const tienBan = number_(sp.TienBan);
    const tienHH = number_(sp.TienHH);
    const doanhThu = saleRevenue_(r, productByMa);
    const hoaHong = soLuong * tienHH;

    const safeStoreName = tenCH || (maCH ? ('Mã CH: ' + maCH) : 'Không rõ cửa hàng');
    const safeEmployeeName = tenNV || maNV || 'Không rõ nhân viên';
    const safeProductName = tenSP || maSP || 'Không rõ SP';

    const key = safeStoreName + '|' + maNV + '|' + safeEmployeeName;

    if (!map[key]) {
      map[key] = {
        MaNV: maNV,
        TenNV: safeEmployeeName,
        MaCH: maCH,
        TenCH: safeStoreName,
        TongSoLuong: 0,
        DoanhThu: 0,
        HoaHong: 0,
        SanPham: {}
      };
    }

    if (!map[key].SanPham[safeProductName]) {
      map[key].SanPham[safeProductName] = {
        SoLuong: 0,
        DoanhThu: 0
      };
    }

    map[key].TongSoLuong += soLuong;
    map[key].DoanhThu += doanhThu;
    map[key].HoaHong += hoaHong;
    map[key].SanPham[safeProductName].SoLuong += soLuong;
    map[key].SanPham[safeProductName].DoanhThu += doanhThu;

    commissionByEmp[maNV] = (commissionByEmp[maNV] || 0) + hoaHong;
  });

  const rows = Object.keys(map).map(k => map[k]).sort((a, b) => {
    if (b.DoanhThu !== a.DoanhThu) return b.DoanhThu - a.DoanhThu;
    const storeCompare = String(a.TenCH).localeCompare(String(b.TenCH), 'vi');
    if (storeCompare !== 0) return storeCompare;
    return String(a.TenNV).localeCompare(String(b.TenNV), 'vi');
  });

  return {
    productNames: productNames,
    rows: rows,
    commissionByEmp: commissionByEmp
  };
}

/**
 * Chấm công theo ngày.
 * Mỗi người/mỗi ngày:
 * - checkinCount
 * - checkoutCount
 * - giờ checkin sớm nhất
 * - giờ checkout muộn nhất
 * - giờ làm = floor((checkout muộn nhất - checkin sớm nhất) theo giờ)
 */

function buildPerformanceReport_(salesRows, attendanceRows, attendanceByEmpStore) {
  const map = {};

  (salesRows || []).forEach(r => {
    const maNV = str_(r.MaNV);
    const maCH = str_(r.MaCH);
    const key = maNV + '|' + maCH;
    if (!maNV && !maCH) return;

    if (!map[key]) {
      map[key] = {
        MaNV: maNV,
        TenNV: str_(r.TenNV),
        MaCH: maCH,
        TenCH: str_(r.TenCH),
        DoanhThu: 0,
        SoGioLam: 0,
        SoCong: 0,
        HieuSuat: 0,
        HieuSuatCong: 0
      };
    }

    map[key].DoanhThu += number_(r.DoanhThu);
  });

  (attendanceRows || []).forEach(r => {
    const maNV = str_(r.MaNV);
    const maCH = str_(r.MaCH);
    const key = maNV + '|' + maCH;
    if (!maNV && !maCH) return;

    if (!map[key]) {
      map[key] = {
        MaNV: maNV,
        TenNV: str_(r.TenNV),
        MaCH: maCH,
        TenCH: str_(r.TenCH),
        DoanhThu: 0,
        SoGioLam: 0,
        HieuSuat: 0
      };
    }
  });

  Object.keys(map).forEach(key => {
    const r = map[key];
    const hours = number_(attendanceByEmpStore[key]);

    r.SoGioLam = hours;
    r.SoCong = hours > 0 ? hours / 6 : 0;

    // Hiệu suất theo giờ = Doanh thu / Số giờ
    r.HieuSuat = hours > 0 ? Math.round(number_(r.DoanhThu) / hours) : 0;

    // Hiệu suất theo công = Doanh thu / Số công
    r.HieuSuatCong = r.SoCong > 0 ? Math.round(number_(r.DoanhThu) / r.SoCong) : 0;
  });

  const rows = Object.keys(map)
    .map(k => map[k])
    .filter(r => number_(r.DoanhThu) > 0 || number_(r.SoGioLam) > 0)
    .sort((a, b) => {
      const diff = number_(b.HieuSuat) - number_(a.HieuSuat);
      if (diff !== 0) return diff;
      return number_(b.DoanhThu) - number_(a.DoanhThu);
    });

  return {
    rows: rows,
    summary: {
      totalRevenue: rows.reduce((s, r) => s + number_(r.DoanhThu), 0),
      totalHours: rows.reduce((s, r) => s + number_(r.SoGioLam), 0)
    }
  };
}

function buildAttendanceReport_(chamCong, empByMa) {
  const map = {};

  chamCong.forEach(r => {
    const d = parseSheetDate_(r.ThoiGian);
    if (!d) return;

    const maNV = str_(r.MaNV);
    const maCH = str_(r.MaCH);
    const caLamViec = str_(r.CaLamViec) || 'Không rõ ca';
    const day = Utilities.formatDate(d, CONFIG.TIMEZONE, 'yyyy-MM-dd');

    // Gom theo ca làm việc để người làm 2 ca/ngày không bị tính cả giờ nghỉ giữa ca.
    const key = day + '|' + maNV + '|' + maCH + '|' + caLamViec;

    const loai = str_(r.LoaiChamCong).toLowerCase();
    const emp = empByMa[maNV] || {};

    if (!map[key]) {
      map[key] = {
        Ngay: day,
        MaNV: maNV,
        TenNV: str_(r.TenNV) || emp.TenNV || '',
        MaCH: maCH,
        TenCH: str_(r.TenCH) || emp.TenCH || '',
        CaLamViec: caLamViec,
        CheckinCount: 0,
        CheckoutCount: 0,
        CheckinTimes: [],
        CheckoutTimes: [],
        FirstCheckinDate: null,
        LastCheckoutDate: null,
        FirstCheckin: '',
        LastCheckout: '',
        SoGioLam: 0,
        TienTheoGio: number_(emp.TienTheoGio),
        TienLuongGio: 0
      };
    }

    if (loai === 'checkin') {
      map[key].CheckinCount += 1;
      map[key].CheckinTimes.push(Utilities.formatDate(d, CONFIG.TIMEZONE, 'HH:mm'));
      if (!map[key].FirstCheckinDate || d < map[key].FirstCheckinDate) {
        map[key].FirstCheckinDate = d;
      }
    }

    if (loai === 'checkout') {
      map[key].CheckoutCount += 1;
      map[key].CheckoutTimes.push(Utilities.formatDate(d, CONFIG.TIMEZONE, 'HH:mm'));
      if (!map[key].LastCheckoutDate || d > map[key].LastCheckoutDate) {
        map[key].LastCheckoutDate = d;
      }
    }
  });

  const rows = Object.keys(map).map(k => {
    const r = map[k];

    r.CheckinTimes = r.CheckinTimes.sort().join(', ');
    r.CheckoutTimes = r.CheckoutTimes.sort().join(', ');

    if (r.FirstCheckinDate) {
      r.FirstCheckin = Utilities.formatDate(r.FirstCheckinDate, CONFIG.TIMEZONE, 'HH:mm');
    }

    if (r.LastCheckoutDate) {
      r.LastCheckout = Utilities.formatDate(r.LastCheckoutDate, CONFIG.TIMEZONE, 'HH:mm');
    }

    if (r.FirstCheckinDate && r.LastCheckoutDate && r.LastCheckoutDate > r.FirstCheckinDate) {
      const diffHours = (r.LastCheckoutDate.getTime() - r.FirstCheckinDate.getTime()) / 3600000;
      r.SoGioLam = Math.floor(diffHours);
    }

    r.TienLuongGio = r.SoGioLam * r.TienTheoGio;

    delete r.FirstCheckinDate;
    delete r.LastCheckoutDate;

    return r;
  }).sort((a, b) => {
    if (a.Ngay !== b.Ngay) return a.Ngay < b.Ngay ? -1 : 1;

    const nameCompare = String(a.TenNV).localeCompare(String(b.TenNV), 'vi');
    if (nameCompare !== 0) return nameCompare;

    const storeCompare = String(a.TenCH).localeCompare(String(b.TenCH), 'vi');
    if (storeCompare !== 0) return storeCompare;

    return String(a.CaLamViec).localeCompare(String(b.CaLamViec), 'vi');
  });

  const summary = {
    totalCheckin: rows.reduce((s, r) => s + r.CheckinCount, 0),
    totalCheckout: rows.reduce((s, r) => s + r.CheckoutCount, 0),
    totalHours: rows.reduce((s, r) => s + r.SoGioLam, 0),
    missingCheckout: rows.filter(r => r.CheckinCount > 0 && r.CheckoutCount === 0).length,
    missingCheckin: rows.filter(r => r.CheckoutCount > 0 && r.CheckinCount === 0).length
  };

  return {
    rows: rows,
    summary: summary
  };
}

function buildAttendanceHoursByEmpStore_(attendanceRows) {
  const out = {};
  attendanceRows.forEach(r => {
    const key = str_(r.MaNV) + '|' + str_(r.MaCH);
    out[key] = (out[key] || 0) + number_(r.SoGioLam);
  });
  return out;
}

function buildAttendanceHoursByEmp_(attendanceRows) {
  const out = {};
  attendanceRows.forEach(r => {
    const key = str_(r.MaNV);
    out[key] = (out[key] || 0) + number_(r.SoGioLam);
  });
  return out;
}

/**
 * Báo cáo lương:
 * Lương giờ = tổng giờ làm * TienTheoGio
 * Hoa hồng = tổng SoLuong * TienHH
 * Tổng lương = Lương giờ + Hoa hồng
 */
function buildSalaryReport_(employees, attendanceRows, commissionByEmp) {
  const map = {};

  employees.forEach(emp => {
    const maNV = str_(emp.MaNV);
    if (!maNV) return;

    map[maNV] = {
      MaNV: maNV,
      TenNV: str_(emp.TenNV),
      TenCH: str_(emp.TenCH),
      TienTheoGio: number_(emp.TienTheoGio),
      SoGioLam: 0,
      TienLuongGio: 0,
      HoaHong: number_(commissionByEmp[maNV]),
      TongLuong: 0
    };
  });

  attendanceRows.forEach(r => {
    const maNV = str_(r.MaNV);
    if (!map[maNV]) {
      map[maNV] = {
        MaNV: maNV,
        TenNV: str_(r.TenNV),
        TenCH: str_(r.TenCH),
        TienTheoGio: number_(r.TienTheoGio),
        SoGioLam: 0,
        TienLuongGio: 0,
        HoaHong: number_(commissionByEmp[maNV]),
        TongLuong: 0
      };
    }

    map[maNV].SoGioLam += number_(r.SoGioLam);
  });

  Object.keys(map).forEach(maNV => {
    const r = map[maNV];
    r.TienLuongGio = r.SoGioLam * number_(r.TienTheoGio);
    r.HoaHong = number_(commissionByEmp[maNV]);
    r.TongLuong = r.TienLuongGio + r.HoaHong;
  });

  const rows = Object.keys(map)
    .map(k => map[k])
    .filter(r => r.SoGioLam > 0 || r.HoaHong > 0)
    .sort((a, b) => b.TongLuong - a.TongLuong);

  const summary = {
    totalHours: rows.reduce((s, r) => s + r.SoGioLam, 0),
    totalHourlySalary: rows.reduce((s, r) => s + r.TienLuongGio, 0),
    totalCommission: rows.reduce((s, r) => s + r.HoaHong, 0),
    totalSalary: rows.reduce((s, r) => s + r.TongLuong, 0)
  };

  return {
    rows: rows,
    summary: summary
  };
}

function buildProductSummary_(banHang, productByMa) {
  const map = {};

  banHang.forEach(r => {
    const maSP = str_(r.MaSP).toUpperCase();
    const sp = productByMa[maSP] || {};
    const tenSP = str_(r.TenSP) || sp.TenSP || maSP || 'Không rõ SP';
    const soLuong = number_(r.SoLuong);
    if (!maSP || !soLuong || soLuong <= 0) return;

    const doanhThu = saleRevenue_(r, productByMa);
    const hoaHong = soLuong * number_(sp.TienHH);

    if (!map[maSP]) {
      map[maSP] = {
        MaSP: maSP,
        TenSP: tenSP,
        SoLuong: 0,
        DoanhThu: 0,
        HoaHong: 0
      };
    }

    map[maSP].SoLuong += soLuong;
    map[maSP].DoanhThu += doanhThu;
    map[maSP].HoaHong += hoaHong;
  });

  const rows = Object.keys(map).map(k => map[k]).sort((a, b) => b.DoanhThu - a.DoanhThu);

  return {
    rows: rows
  };
}

function buildDailySummary_(range, banHang, productByMa, attendanceRows) {
  const map = {};

  let cursor = parseDateOnly_(range.fromDate, false);
  const end = parseDateOnly_(range.toDate, false);

  while (cursor <= end) {
    const day = Utilities.formatDate(cursor, CONFIG.TIMEZONE, 'yyyy-MM-dd');
    map[day] = {
      Ngay: day,
      SoLuong: 0,
      DoanhThu: 0,
      HoaHong: 0,
      SoGioLam: 0
    };
    cursor.setDate(cursor.getDate() + 1);
  }

  banHang.forEach(r => {
    const d = parseSheetDate_(r.ThoiGian);
    if (!d) return;
    const day = Utilities.formatDate(d, CONFIG.TIMEZONE, 'yyyy-MM-dd');
    const maSP = str_(r.MaSP).toUpperCase();
    const sp = productByMa[maSP] || {};
    const soLuong = number_(r.SoLuong);
    if (!maSP || !soLuong || soLuong <= 0) return;

    if (!map[day]) {
      map[day] = {
        Ngay: day,
        SoLuong: 0,
        DoanhThu: 0,
        HoaHong: 0,
        SoGioLam: 0
      };
    }

    map[day].SoLuong += soLuong;
    map[day].DoanhThu += saleRevenue_(r, productByMa);
    map[day].HoaHong += soLuong * number_(sp.TienHH);
  });

  attendanceRows.forEach(r => {
    const day = str_(r.Ngay);
    if (!map[day]) return;
    map[day].SoGioLam += number_(r.SoGioLam);
  });

  return {
    rows: Object.keys(map).sort().map(k => map[k])
  };
}

function buildKpi_(salesRows, salaryRows, productRows, dailyRows, attendanceRows, targetProgress, managerTargetProgress) {
  const totalRevenue = salesRows.reduce((s, r) => s + number_(r.DoanhThu), 0);
  const totalQty = salesRows.reduce((s, r) => s + number_(r.TongSoLuong), 0);
  const totalCommission = salesRows.reduce((s, r) => s + number_(r.HoaHong), 0);
  const totalHours = salaryRows.reduce((s, r) => s + number_(r.SoGioLam), 0);
  const totalHourlySalary = salaryRows.reduce((s, r) => s + number_(r.TienLuongGio), 0);
  const totalSalary = salaryRows.reduce((s, r) => s + number_(r.TongLuong), 0);
  const activeEmployees = new Set(salesRows.map(r => r.MaNV).filter(Boolean)).size;
  const bestProduct = productRows.length ? productRows[0] : null;
  const bestEmployee = salesRows.length ? salesRows[0] : null;

  const attendanceIssueCount = attendanceRows.filter(r =>
    (r.CheckinCount > 0 && r.CheckoutCount === 0) ||
    (r.CheckoutCount > 0 && r.CheckinCount === 0)
  ).length;

  const targetSummary = targetProgress && targetProgress.summary ? targetProgress.summary : {
    totalTarget: 0,
    totalRevenue: 0,
    percent: 0,
    remaining: 0
  };

  const managerTargetSummary = managerTargetProgress && managerTargetProgress.summary ? managerTargetProgress.summary : {
    totalTarget: 0,
    totalRevenue: 0,
    percent: 0,
    remaining: 0
  };

  return {
    totalRevenue: totalRevenue,
    totalQty: totalQty,
    totalCommission: totalCommission,
    totalHours: totalHours,
    totalHourlySalary: totalHourlySalary,
    totalSalary: totalSalary,
    activeEmployees: activeEmployees,
    bestProduct: bestProduct,
    bestEmployee: bestEmployee,
    attendanceIssueCount: attendanceIssueCount,
    targetTotal: targetSummary.totalTarget,
    // KPI Target PG dùng cùng doanh thu với card Doanh thu để không lệch số.
    targetRevenue: totalRevenue,
    targetPercent: targetSummary.totalTarget > 0 ? totalRevenue / targetSummary.totalTarget * 100 : 0,
    targetRemaining: Math.max(0, targetSummary.totalTarget - totalRevenue),
    managerTargetTotal: managerTargetSummary.totalTarget,
    managerTargetRevenue: managerTargetSummary.totalRevenue,
    managerTargetPercent: managerTargetSummary.percent,
    managerTargetRemaining: managerTargetSummary.remaining
  };
}

/* =========================
 * Data readers
 * ========================= */

function getEmployees_() {
  return rowsToObjects_(getSheet_(CONFIG.SHEETS.NHAN_VIEN).getDataRange().getValues())
    .filter(r => r.MaNV)
    .map(r => ({
      MaNV: str_(r.MaNV).toUpperCase(),
      TenTK: str_(r.TenTK),
      TenNV: str_(r.TenNV),
      TrangThai: str_(r.TrangThai),
      TienTheoGio: number_(r.TienTheoGio),
      TenCH: str_(r.TenCH),
      TenCH_1: str_(r.TenCH_1),
      TenCH_2: str_(r.TenCH_2),
      TargetPG: number_(r.TargetPG),
      managerID: str_(r.managerID)
    }));
}



function saleRevenue_(row, productByMa) {
  const stored = number_(row.ThanhTien);
  if (stored > 0) return stored;

  const maSP = str_(row.MaSP).toUpperCase();
  const soLuong = number_(row.SoLuong);
  const sp = productByMa[maSP] || {};
  return soLuong * number_(sp.TienBan);
}

function salePrice_(row, productByMa) {
  const stored = number_(row.TienBan);
  if (stored > 0) return stored;

  const maSP = str_(row.MaSP).toUpperCase();
  const sp = productByMa[maSP] || {};
  return number_(sp.TienBan);
}

function getStores_() {
  return rowsToObjects_(getSheet_(CONFIG.SHEETS.CUA_HANG).getDataRange().getValues())
    .filter(r => r.MaCH || r.TenCH)
    .map(r => ({
      MaCH: str_(r.MaCH).toUpperCase(),
      TenCH: str_(r.TenCH),
      TargetCH: number_(r.TargetCH),
      managerID: str_(r.managerID)
    }));
}

function normalizeStoreFilter_(storeFilter) {
  return str_(storeFilter).toUpperCase();
}

function filterByStore_(rows, storeFilter) {
  if (!storeFilter) return rows;

  return rows.filter(r => {
    const maCH = str_(r.MaCH).toUpperCase();
    const tenCH = normalizeText_(r.TenCH);
    const filterNorm = normalizeText_(storeFilter);

    return maCH === storeFilter || tenCH === filterNorm;
  });
}

function getProducts_() {
  return rowsToObjects_(getSheet_(CONFIG.SHEETS.SAN_PHAM).getDataRange().getValues())
    .filter(r => r.MaSP)
    .map(r => ({
      MaSP: str_(r.MaSP).toUpperCase(),
      TenSP: str_(r.TenSP),
      TienHH: number_(r.TienHH),

      // Giá bán cho PG bán hàng, vẫn dùng cho sheet BanHang
      TienBan: moneyValue_(r.TienBan),

      TienBanNhapHang: nhapHangMoneyValue_(
        r.tienBanNhapHang ||
        r.TienBanNhapHang ||
        r.TienBan
      )
    }));
}

function getChamCong_(from, toExclusive) {
  return rowsToObjects_(getSheet_(CONFIG.SHEETS.CHAM_CONG).getDataRange().getValues())
    .filter(r => {
      const d = parseSheetDate_(r.ThoiGian);
      return d && d >= from && d < toExclusive;
    });
}

function getBanHang_(from, toExclusive) {
  return rowsToObjects_(getSheet_(CONFIG.SHEETS.BAN_HANG).getDataRange().getValues())
    .filter(r => {
      const d = parseSheetDate_(r.ThoiGian);
      return d && d >= from && d < toExclusive;
    });
}

function getNhapHang_(from, toExclusive) {
  const sh = ensureNhapHangSheet_();

  return rowsToObjects_(sh.getDataRange().getValues())
    .filter(r => {
      // Ưu tiên lọc theo NgayNhap để target quản lý đúng theo ngày nhập hàng.
      // Nếu dòng cũ chưa có NgayNhap thì fallback về ThoiGian.
      const d = parseSheetDate_(r.NgayNhap || r.ThoiGian);
      return d && d >= from && d < toExclusive;
    });
}

/* =========================
 * Utilities
 * ========================= */


function getMonthStartForDate_(dateText) {
  const d = parseDateOnly_(dateText, false);
  return new Date(d.getFullYear(), d.getMonth(), 1);
}

function getMonthToDateRange_() {
  const now = new Date();
  const first = new Date(now.getFullYear(), now.getMonth(), 1);

  return {
    fromDate: Utilities.formatDate(first, CONFIG.TIMEZONE, 'yyyy-MM-dd'),
    toDate: Utilities.formatDate(now, CONFIG.TIMEZONE, 'yyyy-MM-dd')
  };
}

function normalizeDateRange_(fromDate, toDate) {
  const def = getMonthToDateRange_();

  fromDate = str_(fromDate) || def.fromDate;
  toDate = str_(toDate) || def.toDate;

  if (!/^\d{4}-\d{2}-\d{2}$/.test(fromDate)) fromDate = def.fromDate;
  if (!/^\d{4}-\d{2}-\d{2}$/.test(toDate)) toDate = def.toDate;

  if (fromDate > toDate) {
    throw new Error('Từ ngày không được lớn hơn đến ngày.');
  }

  return {
    fromDate: fromDate,
    toDate: toDate
  };
}

function parseDateOnly_(s, endExclusive) {
  const parts = str_(s).split('-').map(Number);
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

  const s = str_(value);
  if (!s) return null;

  // yyyy-MM-dd HH:mm:ss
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

  // dd/MM/yyyy HH:mm:ss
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

function indexBy_(arr, key) {
  const out = {};
  arr.forEach(item => {
    const k = str_(item[key]).toUpperCase();
    if (k) out[k] = item;
  });
  return out;
}

function rowsToObjects_(values) {
  if (!values || values.length < 2) return [];
  const headers = values[0].map(h => str_(h));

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
  if (!sh) throw new Error('Không tìm thấy sheet: ' + name);
  return sh;
}

function normalizeText_(v) {
  return str_(v)
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/\s+/g, ' ');
}

function str_(v) {
  return String(v === null || v === undefined ? '' : v).trim();
}

function number_(v) {
  if (v === null || v === undefined || v === '') return 0;

  if (typeof v === 'number') {
    return isFinite(v) ? v : 0;
  }

  let s = String(v).trim();

  if (!s) return 0;

  // Bỏ ký hiệu tiền, khoảng trắng
  s = s
    .replace(/đ/g, '')
    .replace(/vnd/gi, '')
    .replace(/\s/g, '')
    .trim();

  if (!s) return 0;

  // Dạng Việt Nam: 1.369.728 hoặc 12.958.626,528
  // Nếu có cả "." và "," thì "." là phân cách nghìn, "," là phần thập phân.
  if (s.includes('.') && s.includes(',')) {
    s = s.replace(/\./g, '').replace(',', '.');
  }
  // Nếu chỉ có nhiều dấu "." thì coi "." là phân cách nghìn.
  else if ((s.match(/\./g) || []).length >= 1 && !s.includes(',')) {
    const parts = s.split('.');
    const last = parts[parts.length - 1];

    // Nếu phần cuối có đúng 3 chữ số thì coi là phân cách nghìn: 171.216 -> 171216
    if (last.length === 3) {
      s = s.replace(/\./g, '');
    }
  }
  // Nếu chỉ có "," thì coi "," là dấu thập phân hoặc phân cách nghìn
  else if (s.includes(',')) {
    const parts = s.split(',');
    const last = parts[parts.length - 1];

    if (last.length === 3) {
      s = s.replace(/,/g, '');
    } else {
      s = s.replace(',', '.');
    }
  }

  const n = Number(s);
  return isFinite(n) ? n : 0;
}

function moneyValue_(v) {
  if (v === null || v === undefined || v === '') return 0;

  // Nếu Google Sheet đã đọc thành number nhưng là số thập phân kiểu 98.172,
  // thì hiểu là người dùng đang muốn nhập 98.172 đồng = 98172.
  if (typeof v === 'number') {
    if (!isFinite(v)) return 0;

    if (Number.isInteger(v)) {
      return v;
    }

    // 98.172    -> 98172
    // 2356.128  -> 2356128
    return Math.round(Number(String(v).replace('.', '')));
  }

  return Math.round(number_(v));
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

function requireReportUser_(token) {
  const payload = verifyToken_(token);
  const role = str_(payload.role).toLowerCase();

  if (!['admin', 'report'].includes(role)) {
    throw new Error('Bạn không có quyền xem báo cáo.');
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
  let secret = props.getProperty('REPORT_AUTH_SECRET');

  if (!secret) {
    secret = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('REPORT_AUTH_SECRET', secret);
  }

  return secret;
}

/**
 * Tạo nhanh tài khoản mẫu nếu cần chạy test.
 * Có thể chạy thủ công 1 lần trong Apps Script.
 */
function setupReportAccountExample() {
  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName(CONFIG.ACCOUNT_SHEET);
  if (!sh) sh = ss.insertSheet(CONFIG.ACCOUNT_SHEET);

  sh.clear();
  sh.getRange(1, 1, 1, 3).setValues([['TenTK', 'MatKhau', 'Role']]);
  sh.getRange(2, 1, 2, 3).setValues([
    ['admin', '123456', 'Admin'],
    ['report', '123456', 'Report']
  ]);
  sh.autoResizeColumns(1, 3);

  return 'Đã tạo AcountAdmin mẫu.';
}

function Khong_Chay_Ham_Nay_fixNhapHangMoneyFromSanPham() {
  const sh = ensureNhapHangSheet_();
  const products = getProducts_();
  const productByMa = indexBy_(products, 'MaSP');

  const values = sh.getDataRange().getValues();
  if (!values || values.length < 2) return 'Không có dữ liệu NhapHang.';

  const headers = values[0].map(h => str_(h));

  const idxMaSP = headers.indexOf('MaSP');
  const idxSoLuong = headers.indexOf('SoLuong');
  const idxTienBan = headers.indexOf('TienBan');
  const idxThanhTien = headers.indexOf('ThanhTien');

  if (idxMaSP < 0 || idxSoLuong < 0 || idxTienBan < 0 || idxThanhTien < 0) {
    throw new Error('Sheet NhapHang thiếu MaSP, SoLuong, TienBan hoặc ThanhTien.');
  }

  let fixed = 0;

  for (let r = 1; r < values.length; r++) {
    const maSP = str_(values[r][idxMaSP]).toUpperCase();
    const soLuong = number_(values[r][idxSoLuong]);

    if (!maSP || soLuong <= 0) continue;

    const sp = productByMa[maSP];
    if (!sp) continue;

    const tienBanDung = moneyValue_(sp.TienBanNhapHang || sp.TienBan);
    const thanhTienDung = Math.round(soLuong * tienBanDung);

    values[r][idxTienBan] = tienBanDung;
    values[r][idxThanhTien] = thanhTienDung;

    fixed++;
  }

  sh.getRange(1, 1, values.length, values[0].length).setValues(values);

  sh.getRange(2, idxSoLuong + 1, values.length - 1, 1).setNumberFormat('#,##0');
  sh.getRange(2, idxTienBan + 1, values.length - 1, 1).setNumberFormat('#,##0');
  sh.getRange(2, idxThanhTien + 1, values.length - 1, 1).setNumberFormat('#,##0');

  return 'Đã cập nhật lại TienBan/ThanhTien cho ' + fixed + ' dòng NhapHang.';
}

/**
 * Đọc giá nhập hàng và giữ số thập phân.
 * Không làm tròn thành số nguyên như moneyValue_().
 */
function nhapHangMoneyValue_(value) {
  if (value === null || value === undefined || value === '') {
    return 0;
  }

  if (typeof value === 'number') {
    return isFinite(value)
      ? roundNhapHangNumber_(value)
      : 0;
  }

  let text = String(value)
    .trim()
    .replace(/đ/gi, '')
    .replace(/vnd/gi, '')
    .replace(/\s/g, '');

  if (!text) return 0;

  const lastDot = text.lastIndexOf('.');
  const lastComma = text.lastIndexOf(',');

  if (lastDot >= 0 && lastComma >= 0) {
    if (lastComma > lastDot) {
      // 12.500,5
      text = text
        .replace(/\./g, '')
        .replace(',', '.');
    } else {
      // 12,500.5
      text = text.replace(/,/g, '');
    }
  } else if (lastComma >= 0) {
    // 12500,5
    text = text.replace(',', '.');
  } else if (lastDot >= 0) {
    // 12500.5
    const parts = text.split('.');

    if (parts.length > 2) {
      const decimalPart = parts.pop();
      text = parts.join('') + '.' + decimalPart;
    }
  }

  text = text.replace(/[^0-9.-]/g, '');

  const numberValue = Number(text);

  return isFinite(numberValue)
    ? roundNhapHangNumber_(numberValue)
    : 0;
}


function roundNhapHangNumber_(value) {
  return Math.round(
    (Number(value) + Number.EPSILON) * 1000
  ) / 1000;
}
