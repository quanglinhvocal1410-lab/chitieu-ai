/**
 * ============================================================================
 * QUẢN LÝ CHI TIÊU CÁ NHÂN — GOOGLE APPS SCRIPT BACKEND (Code.gs — v8)
 * ============================================================================
 * v8 (2026-12-11):
 * - Payload có thêm `legacy` (dữ liệu dạng gốc của Sheet) cho giao diện nhiều
 *   menu Index.html, và `investments` cho menu Tích luỹ & Đầu tư.
 * - Tab mới TichLuy_DauTu + API apiAdd/Update/DeleteInvestment.
 * - "Chốt vào Sổ" lịch dạy/hát ghi 1 giao dịch duy nhất (mã CHOT-<id>), nguồn
 *   "Chốt sổ dạy nhạc" / "Chốt sổ đi hát" để hiện ngay trong tab Giao dịch.
 * - Email cảnh báo vượt 100% hạn mức BẬT mặc định (tắt bằng CanhBaoVuotHanMuc=TAT).
 * - ?page=dashboard mở trang Tổng quan 1 trang (Dashboard.html).
 * ============================================================================
 * Viết lại cho giao diện ChiTiêu AI mới (dashboard Tổng quan dựng lại).
 *
 * Khác biệt chính so với v6:
 * 1. apiGetDashboardData() trả về ĐÚNG cấu trúc mà HTML mới cần:
 *    { totalLimit, plannedSalary, today, months[], budgets[{cat,limit}],
 *      tx[{id,date,type:'Thu'|'Chi',cat,amount,note,src}],
 *      events[{id,date,name,cat,amount,done,note}] }
 *    Front-end không phải tự quy đổi tên cột / tên loại nữa.
 * 2. Chuẩn hoá tên danh mục 2 chiều: Sheet dùng tên dài, giao diện dùng tên
 *    ngắn. toUiCategory_() / toSheetCategory_() dịch qua lại, nên không còn
 *    cảnh cắt chuỗi bằng split(',')[0] làm mất nghĩa danh mục.
 * 3. Trả thêm serverToday để giao diện lọc "lịch sắp tới" theo giờ máy chủ VN,
 *    không phụ thuộc đồng hồ máy người dùng.
 * 4. Bổ sung guard cho mọi sheet có thể thiếu, trả lỗi rõ ràng thay vì
 *    "Cannot read property of null".
 * 5. Giữ nguyên toàn bộ nghiệp vụ v6: đồng bộ Calendar cả tháng, tự chuyển
 *    show đã diễn sang thực thu, điều chỉnh thực nhận, cảnh báo vượt hạn mức,
 *    báo cáo tuần qua Gmail, cấu hình Luong_PhanBo 2 chiều.
 * ============================================================================
 */

const SHEET_NAMES = {
  TRANSACTIONS: 'GiaoDich',
  BUDGETS: 'HanMuc',
  MONTHLY: 'TongHop_Thang',
  CONFIG: 'CauHinh',
  EVENTS: 'KeHoach_SuKien',
  SALARY: 'Luong_PhanBo',
  INVEST: 'TichLuy_DauTu'
};

/* Cột tab TichLuy_DauTu (tự tạo khi ghi khoản đầu tiên) */
const INVEST_HEADERS = ['ID', 'Ngay', 'LoaiTaiSan', 'TrangThai', 'TenTaiSan', 'SoLuong',
  'DonVi', 'DonGia', 'SoTien', 'GiaTriHienTai', 'GhiChu', 'GhiNhanLuc'];

const TIMEZONE = 'Asia/Ho_Chi_Minh';
const VN_OFFSET_MS = 7 * 3600000;
const DASHBOARD_CACHE_KEY = 'CHITIEU_DASHBOARD_V8';
const CACHE_TTL_SEC = 120;

/* Sheet (tên dài, giữ nguyên để không phải sửa dữ liệu cũ) -> giao diện (tên ngắn) */
const CATEGORY_UI = {
  'Ăn uống, Skincare, Dịch vụ cá nhân, Giải trí': 'Ăn uống & cá nhân',
  'Di chuyển': 'Di chuyển',
  'Thuê nhà, Gửi xe,Giặt đồ': 'Thuê nhà & tiện ích',
  'Mua sắm, Du lịch': 'Mua sắm & du lịch',
  'Sức khỏe': 'Sức khỏe',
  'Giáo dục & Phát triển': 'Giáo dục & phát triển',
  'Tình yêu': 'Tình yêu',
  'Đầu tư': 'Đầu tư',
  'Lương': 'Lương',
  'Đi hát': 'Đi hát',
  'Đi dạy': 'Đi dạy',
  'Thưởng': 'Thưởng',
  'Thu nhập khác': 'Thu nhập khác'
};

/* Các biến thể cũ từng tồn tại trong Sheet -> tên chuẩn trong Sheet */
const CATEGORY_ALIASES = {
  'Ăn uống': 'Ăn uống, Skincare, Dịch vụ cá nhân, Giải trí',
  'Giải trí': 'Ăn uống, Skincare, Dịch vụ cá nhân, Giải trí',
  'Skincare': 'Ăn uống, Skincare, Dịch vụ cá nhân, Giải trí',
  'Dịch vụ cá nhân': 'Ăn uống, Skincare, Dịch vụ cá nhân, Giải trí',
  'Nhà cửa & Hóa đơn': 'Thuê nhà, Gửi xe,Giặt đồ',
  'Thuê nhà': 'Thuê nhà, Gửi xe,Giặt đồ',
  'Gửi xe': 'Thuê nhà, Gửi xe,Giặt đồ',
  'Giặt đồ': 'Thuê nhà, Gửi xe,Giặt đồ',
  'Mua sắm': 'Mua sắm, Du lịch',
  'Du lịch': 'Mua sắm, Du lịch'
};

let CATEGORY_SHEET_REVERSE_ = null;

function toSheetCategory_(raw) {
  const s = String(raw || '').trim();
  if (!s) return '';
  if (CATEGORY_UI[s]) return s;                 // đã là tên chuẩn trong Sheet
  if (CATEGORY_ALIASES[s]) return CATEGORY_ALIASES[s];
  if (!CATEGORY_SHEET_REVERSE_) {
    CATEGORY_SHEET_REVERSE_ = {};
    Object.keys(CATEGORY_UI).forEach(k => { CATEGORY_SHEET_REVERSE_[CATEGORY_UI[k]] = k; });
  }
  return CATEGORY_SHEET_REVERSE_[s] || s;
}

function toUiCategory_(raw) {
  const sheetCat = toSheetCategory_(raw);
  return CATEGORY_UI[sheetCat] || sheetCat || 'Khác';
}

/* ========================================================================== */
/* 0. TIỆN ÍCH CHUNG                                                          */
/* ========================================================================== */

function fastDateVN_(val) {
  if (val && typeof val.getTime === 'function') {
    return new Date(val.getTime() + VN_OFFSET_MS).toISOString().slice(0, 10);
  }
  return String(val || '').substring(0, 10);
}

function fastDateTimeVN_(val) {
  if (val && typeof val.getTime === 'function') {
    return new Date(val.getTime() + VN_OFFSET_MS).toISOString().replace('T', ' ').slice(0, 19);
  }
  return String(val || '');
}

function formatDate_(d) {
  return Utilities.formatDate(d, TIMEZONE, 'yyyy-MM-dd');
}

function todayVN_() {
  return Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd');
}

function monthVN_() {
  return Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM');
}

function formatVND_(num) {
  return Number(num || 0).toLocaleString('vi-VN') + ' ₫';
}

function formatShortVND_(num) {
  const n = Number(num || 0);
  if (n <= 0) return '';
  if (n >= 1000000) {
    const tr = n / 1000000;
    return (Number.isInteger(tr) ? String(tr) : String(parseFloat(tr.toFixed(2)))) + 'tr';
  }
  if (n >= 1000) return Math.round(n / 1000) + 'k';
  return String(n);
}

function invalidateDashboardCache_() {
  try { CacheService.getScriptCache().remove(DASHBOARD_CACHE_KEY); } catch (e) {}
}

function sheetOrThrow_(ss, name) {
  const sh = (ss || SpreadsheetApp.getActiveSpreadsheet()).getSheetByName(name);
  if (!sh) throw new Error('Không tìm thấy tab "' + name + '" trong Google Sheet.');
  return sh;
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ========================================================================== */
/* 1. MENU & TRIGGER                                                          */
/* ========================================================================== */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('💰 Quản Lý Chi Tiêu')
    .addItem('🔄 Đồng bộ Lịch Đi hát cả tháng ngay', 'syncCalendarManual')
    .addSeparator()
    .addItem('⚙️ Cài đặt lịch tự động (Đồng bộ + Cảnh báo 15p + Báo cáo tuần)', 'setupTriggers')
    .addItem('🚨 Kiểm tra hạn mức tháng này ngay', 'checkAllBudgetsManual')
    .addItem('📧 Gửi thử Báo cáo tuần ngay', 'sendWeeklyReport')
    .addToUi();
}

function setupTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => {
    const fn = t.getHandlerFunction();
    if (fn === 'sendWeeklyReport' || fn === 'onSheetChangeTrigger' || fn === 'checkBudgetsScheduled') {
      ScriptApp.deleteTrigger(t);
    }
  });

  try { getTargetCalendar_().getName(); } catch (e) { Logger.log('Calendar auth: ' + e); }

  ScriptApp.newTrigger('checkBudgetsScheduled').timeBased().everyMinutes(15).create();
  ScriptApp.newTrigger('sendWeeklyReport').timeBased()
    .onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(20).create();
  ScriptApp.newTrigger('onSheetChangeTrigger')
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet()).onChange().create();

  try {
    SpreadsheetApp.getUi().alert(
      '✅ Đã cài đặt tự động thành công!\n' +
      '- Đồng bộ lịch Đi hát cả tháng mỗi 15 phút.\n' +
      '- Rà soát hạn mức mỗi 15 phút, gửi email khi vượt.\n' +
      '- Báo cáo tuần 20:00 Chủ Nhật.'
    );
  } catch (e) { Logger.log('Triggers installed.'); }
}

/* ========================================================================== */
/* 2. WEB APP & REST API                                                      */
/* ========================================================================== */

function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  const action = params.action || '';

  if (action === 'data' || action === 'get_all' || action === 'reload') {
    if (!verifyApiKey_(params.key)) {
      return jsonResponse_({ status: 'error', message: 'Sai mã bảo mật API (ApiSecretKey).' });
    }
    const t0 = Date.now();
    const skipCache = action === 'reload' || params.fresh === '1' || params.fresh === 'true';
    return jsonResponse_({
      status: 'ok',
      elapsedMs: Date.now() - t0,
      serverTime: fastDateTimeVN_(new Date()),
      data: buildDashboardPayload_({ skipCache: skipCache })
    });
  }

  if (action === 'sync_calendar') {
    if (!verifyApiKey_(params.key)) {
      return jsonResponse_({ status: 'error', message: 'Sai mã bảo mật API.' });
    }
    const sync = syncCalendarIncome_({
      autoMode: false,
      month: params.month || '',
      fromDate: params.fromDate || '',
      toDate: params.toDate || '',
      forceIncludeToday: params.includeToday === '1' || params.includeToday === 'true'
    });
    return jsonResponse_({
      status: sync.ok ? 'ok' : 'error',
      sync: sync,
      data: buildDashboardPayload_({ skipCache: true })
    });
  }

  if (action === 'send_weekly_report') {
    if (!verifyApiKey_(params.key)) {
      return jsonResponse_({ status: 'error', message: 'Sai mã bảo mật API.' });
    }
    sendWeeklyReport();
    return jsonResponse_({ status: 'ok', message: 'Đã gửi báo cáo tuần qua email.' });
  }

  try {
    /* ?page=dashboard mở trang Tổng quan 1 trang (Dashboard.html) */
    const page = String(params.page || '').toLowerCase() === 'dashboard' ? 'Dashboard' : 'Index';
    return HtmlService.createHtmlOutputFromFile(page)
      .setTitle('ChiTiêu AI — Tổng quan thu chi')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
  } catch (err) {
    return jsonResponse_({ status: 'ok', message: 'API ChiTiêu AI đang hoạt động.' });
  }
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const payload = JSON.parse(raw);

    if (!verifyApiKey_(payload.key)) {
      return jsonResponse_({ status: 'error', message: 'Sai mã bảo mật API (ApiSecretKey).' });
    }

    const action = payload.action || 'add_transaction';
    const withData = () => buildDashboardPayload_({ skipCache: true });

    if (action === 'add_transaction') {
      return jsonResponse_({ status: 'ok', ...addTransaction_(payload), data: withData() });
    }
    if (action === 'update_transaction') {
      const r = updateTransaction_(payload);
      return jsonResponse_({ status: r.ok ? 'ok' : 'not_found', ...r, data: withData() });
    }
    if (action === 'delete_transaction') {
      const ok = deleteTransaction_(payload.id);
      return jsonResponse_({ status: ok ? 'ok' : 'not_found', id: payload.id, data: withData() });
    }
    if (action === 'update_budgets') {
      updateBudgets_(payload.budgets || [], payload.totalLimit);
      return jsonResponse_({ status: 'ok', message: 'Đã cập nhật hạn mức.', data: withData() });
    }
    if (action === 'update_luong_phanbo') {
      const res = updateLuongPhanBo_(payload);
      return jsonResponse_({ status: 'ok', luongPhanBo: res, data: withData() });
    }
    if (action === 'add_event') {
      return jsonResponse_({ status: 'ok', event: addEvent_(payload), data: withData() });
    }
    if (action === 'update_event_status') {
      const ok = updateEventStatus_(payload.id, payload.status);
      return jsonResponse_({ status: ok ? 'ok' : 'not_found', id: payload.id, data: withData() });
    }
    if (action === 'delete_event') {
      const ok = deleteEvent_(payload.id);
      return jsonResponse_({ status: ok ? 'ok' : 'not_found', id: payload.id, data: withData() });
    }
    if (action === 'complete_event') {
      const r = completeEventAndRecord_(payload);
      return jsonResponse_({ status: r.ok ? 'ok' : 'not_found', ...r, data: withData() });
    }
    if (action === 'add_investment') {
      return jsonResponse_({ status: 'ok', investment: addInvestment_(payload), data: withData() });
    }
    if (action === 'update_investment') {
      const ok = updateInvestment_(payload);
      return jsonResponse_({ status: ok ? 'ok' : 'not_found', id: payload.id, data: withData() });
    }
    if (action === 'delete_investment') {
      const ok = deleteInvestment_(payload.id);
      return jsonResponse_({ status: ok ? 'ok' : 'not_found', id: payload.id, data: withData() });
    }
    if (action === 'reload') {
      const t0 = Date.now();
      const sync = payload.syncCalendar === true ? syncCalendarIncome_(payload) : null;
      return jsonResponse_({
        status: 'ok', elapsedMs: Date.now() - t0,
        serverTime: fastDateTimeVN_(new Date()), sync: sync, data: withData()
      });
    }
    if (action === 'sync_calendar') {
      const sync = syncCalendarIncome_(payload);
      return jsonResponse_({ status: sync.ok ? 'ok' : 'error', sync: sync, data: withData() });
    }
    if (action === 'send_weekly_report') {
      sendWeeklyReport();
      return jsonResponse_({ status: 'ok', message: 'Đã gửi báo cáo tuần.' });
    }

    return jsonResponse_({ status: 'error', message: 'Hành động không hợp lệ: ' + action });
  } catch (err) {
    return jsonResponse_({ status: 'error', message: err.toString() });
  }
}

/* ========================================================================== */
/* 3. API CHO google.script.run (Index.html gọi trực tiếp)                     */
/* ========================================================================== */

function apiGetDashboardData() {
  const t0 = Date.now();
  try {
    return {
      status: 'ok',
      elapsedMs: Date.now() - t0,
      serverTime: fastDateTimeVN_(new Date()),
      data: buildDashboardPayload_({ skipCache: false })
    };
  } catch (err) {
    return { status: 'error', message: err.toString() };
  }
}

function apiQuickReload(options) {
  const t0 = Date.now();
  const opts = options || {};
  try {
    const sync = opts.syncCalendar === true ? syncCalendarIncome_(opts) : null;
    return {
      status: 'ok',
      elapsedMs: Date.now() - t0,
      serverTime: fastDateTimeVN_(new Date()),
      sync: sync,
      data: buildDashboardPayload_({ skipCache: true })
    };
  } catch (err) {
    return { status: 'error', message: err.toString() };
  }
}

function apiAddTransaction(payload) {
  try {
    const r = addTransaction_(payload);
    return { status: 'ok', ...r, data: buildDashboardPayload_({ skipCache: true }) };
  } catch (err) {
    return { status: 'error', message: err.toString() };
  }
}

function apiUpdateTransaction(payload) {
  const r = updateTransaction_(payload || {});
  return { status: r.ok ? 'ok' : 'not_found', ...r, data: buildDashboardPayload_({ skipCache: true }) };
}

function apiDeleteTransaction(id) {
  const ok = deleteTransaction_(id);
  return { status: ok ? 'ok' : 'not_found', id: id, data: buildDashboardPayload_({ skipCache: true }) };
}

function apiAddEvent(payload) {
  try {
    return { status: 'ok', event: addEvent_(payload), data: buildDashboardPayload_({ skipCache: true }) };
  } catch (err) {
    return { status: 'error', message: err.toString() };
  }
}

function apiCompleteEvent(id) {
  const r = completeEventAndRecord_({ id: id });
  return { status: r.ok ? 'ok' : 'not_found', ...r, data: buildDashboardPayload_({ skipCache: true }) };
}

function apiUpdateEventStatus(id, status) {
  const ok = updateEventStatus_(id, status);
  return { status: ok ? 'ok' : 'not_found', id: id, data: buildDashboardPayload_({ skipCache: true }) };
}

function apiDeleteEvent(id) {
  const ok = deleteEvent_(id);
  return { status: ok ? 'ok' : 'not_found', id: id, data: buildDashboardPayload_({ skipCache: true }) };
}

function apiUpdateBudgets(budgets, totalLimit) {
  updateBudgets_(budgets || [], totalLimit);
  return { status: 'ok', data: buildDashboardPayload_({ skipCache: true }) };
}

function apiUpdateLuongPhanBo(payload) {
  const lp = updateLuongPhanBo_(payload || {});
  return { status: 'ok', luongPhanBo: lp, data: buildDashboardPayload_({ skipCache: true }) };
}

function apiAddInvestment(payload) {
  try {
    return { status: 'ok', investment: addInvestment_(payload || {}), data: buildDashboardPayload_({ skipCache: true }) };
  } catch (err) {
    return { status: 'error', message: err.toString() };
  }
}

function apiUpdateInvestment(payload) {
  const ok = updateInvestment_(payload || {});
  return { status: ok ? 'ok' : 'not_found', data: buildDashboardPayload_({ skipCache: true }) };
}

function apiDeleteInvestment(id) {
  const ok = deleteInvestment_(id);
  return { status: ok ? 'ok' : 'not_found', id: id, data: buildDashboardPayload_({ skipCache: true }) };
}

function apiSendWeeklyReport() {
  sendWeeklyReport();
  return { status: 'ok', message: 'Đã gửi báo cáo tuần.' };
}

function apiSyncCalendar(options) {
  const sync = syncCalendarIncome_(options || {});
  return {
    status: sync.ok ? 'ok' : 'error',
    sync: sync,
    data: buildDashboardPayload_({ skipCache: true })
  };
}

/* ========================================================================== */
/* 4. DỰNG GÓI DỮ LIỆU CHO GIAO DIỆN MỚI                                      */
/* ========================================================================== */

/**
 * Trả về đúng cấu trúc HTML mới dùng:
 * {
 *   today:'2026-12-05', serverMonth:'2026-12',
 *   totalLimit:15300000, plannedSalary:17600000,
 *   months:['2026-12','2026-11',...],
 *   budgets:[{cat,limit,warnRatio,pct}],
 *   tx:[{id,date,month,type:'Thu'|'Chi',cat,amount,note,src}],
 *   events:[{id,date,name,cat,amount,done,cancelled,note}]
 * }
 */
function buildDashboardPayload_(options) {
  const skipCache = Boolean(options && options.skipCache);
  const cache = CacheService.getScriptCache();

  if (!skipCache) {
    try {
      const cached = cache.get(DASHBOARD_CACHE_KEY);
      if (cached) {
        const obj = JSON.parse(cached);
        obj.today = todayVN_();          // ngày luôn tươi, kể cả khi đọc cache
        obj.serverMonth = monthVN_();
        return obj;
      }
    } catch (e) {}
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = getConfig_(ss);
  const lp = getLuongPhanBoData_(ss);

  const txRaw = getTransactions_(ss);
  const evRaw = getAllEvents_(ss);
  const bgRaw = getBudgets_(ss);

  const tx = txRaw.map(t => ({
    id: t.id,
    date: t.date,
    month: t.month,
    type: t.type === 'Thu nhập' ? 'Thu' : 'Chi',
    cat: toUiCategory_(t.category),
    amount: t.amount,
    note: t.note,
    src: t.source
  }));

  const events = evRaw
    .filter(e => String(e.type || '').indexOf('Thu') !== -1)
    .map(e => ({
      id: e.id,
      date: e.date,
      name: e.name,
      cat: toUiCategory_(e.category),
      amount: e.amount,
      done: e.status === 'Đã hoàn thành',
      cancelled: e.status === 'Đã hủy',
      note: e.note
    }));

  const pctMap = {};
  (lp.allocations || []).forEach(a => { pctMap[toSheetCategory_(a.category)] = a.pct; });

  const budgets = bgRaw.map(b => ({
    cat: toUiCategory_(b.category),
    limit: b.limit,
    warnRatio: b.warnRatio,
    pct: Number(pctMap[toSheetCategory_(b.category)] || 0)
  }));

  const monthSet = {};
  tx.forEach(t => { if (/^\d{4}-\d{2}$/.test(t.month)) monthSet[t.month] = true; });
  events.forEach(e => {
    const m = String(e.date || '').substring(0, 7);
    if (/^\d{4}-\d{2}$/.test(m)) monthSet[m] = true;
  });
  monthSet[monthVN_()] = true;
  const months = Object.keys(monthSet).sort().reverse();

  const payload = {
    today: todayVN_(),
    serverMonth: monthVN_(),
    totalLimit: Number(cfg.HanMucTongThang || 0),
    plannedSalary: Number(lp.customExpectedSalary || 0),
    baseSalary: Number(lp.baseSalary || 0),
    extraSalary: Number(lp.extraSalary || 0),
    months: months,
    budgets: budgets,
    tx: tx,
    events: events,
    investments: getInvestments_(ss),
    /* Dữ liệu dạng gốc của Sheet cho giao diện nhiều menu (Index.html) */
    legacy: {
      transactions: txRaw,
      events: evRaw,
      budgets: bgRaw.map(b => ({
        category: b.category,
        limit: b.limit,
        warnRatio: b.warnRatio,
        pct: Number(pctMap[toSheetCategory_(b.category)] || 0)
      })),
      config: {
        HanMucTongThang: Number(cfg.HanMucTongThang || 0),
        LuongDuKienCustom: cfg.LuongDuKienCustom === undefined ? '' : cfg.LuongDuKienCustom
      },
      luongPhanBo: lp
    }
  };

  try {
    const raw = JSON.stringify(payload);
    if (raw.length < 95000) cache.put(DASHBOARD_CACHE_KEY, raw, CACHE_TTL_SEC);
  } catch (e) {}

  return payload;
}

/* ========================================================================== */
/* 5. ĐỌC DỮ LIỆU THÔ TỪ SHEET                                                */
/* ========================================================================== */

function getTransactions_(ssOpt) {
  const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.TRANSACTIONS);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, 9).getValues();
  const list = [];
  for (let i = 0; i < values.length; i++) {
    const r = values[i];
    if (!r[0] && r[6] === '') continue;
    const dateVal = fastDateVN_(r[1]);
    const monthVal = r[3] ? String(r[3]).substring(0, 7) : dateVal.substring(0, 7);
    list.push({
      id: String(r[0]),
      date: dateVal,
      recordedAt: fastDateTimeVN_(r[2]),
      month: monthVal,
      type: String(r[4] || 'Chi tiêu'),
      category: String(r[5] || 'Khác'),
      amount: Number(r[6] || 0),
      note: String(r[7] || ''),
      source: String(r[8] || 'WebApp')
    });
  }
  return list;
}

function getAllEvents_(ssOpt) {
  const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.EVENTS);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const colCount = Math.min(Math.max(sheet.getLastColumn(), 7), 8);
  const values = sheet.getRange(2, 1, lastRow - 1, colCount).getValues();
  const list = [];
  for (let i = 0; i < values.length; i++) {
    const r = values[i];
    if (!r[1] && !r[2]) continue;
    const name = String(r[2] || '');
    const type = String(r[3] || 'Sự kiện chung');
    const note = String(r[6] || '');
    list.push({
      id: String(r[0] || ('SK-' + (i + 1))),
      date: fastDateVN_(r[1]),
      name: name,
      type: type,
      amount: Number(r[4] || 0),
      status: String(r[5] || 'Sắp diễn ra'),
      note: note,
      category: String(r[7] || '').trim() || inferEventCategory_(name, type, note)
    });
  }
  return list;
}

function getBudgets_(ssOpt) {
  const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.BUDGETS);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
  const list = [];
  for (let i = 0; i < values.length; i++) {
    const cat = String(values[i][0] || '').trim();
    if (!cat || cat.toUpperCase().indexOf('TỔNG') !== -1) continue;
    list.push({
      category: cat,
      limit: Number(values[i][1] || 0),
      warnRatio: Number(values[i][2] || 0.8)
    });
  }
  return list;
}

function getConfig_(ssOpt) {
  const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.CONFIG);
  if (!sheet) return {};
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return {};
  const values = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  const cfg = {};
  for (let i = 0; i < values.length; i++) {
    if (values[i][0]) cfg[String(values[i][0]).trim()] = values[i][1];
  }
  return cfg;
}

function getLuongPhanBoData_(ssOpt) {
  const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
  const lpSheet = ss.getSheetByName(SHEET_NAMES.SALARY);
  const cfg = getConfig_(ss);

  const res = { baseSalary: 0, extraSalary: 0, customExpectedSalary: 0, allocations: [] };

  if (lpSheet) {
    res.baseSalary = Number(lpSheet.getRange('C2').getValue()) || 0;
    res.extraSalary = Number(lpSheet.getRange('C3').getValue()) || 0;
    const lastRow = lpSheet.getLastRow();
    if (lastRow >= 10) {
      lpSheet.getRange(10, 1, lastRow - 9, 2).getValues().forEach(r => {
        const cat = String(r[0] || '').trim();
        if (!cat) return;
        const upper = cat.toUpperCase();
        if (upper.indexOf('TỔNG') === 0 || upper.indexOf('SỐ DƯ') === 0) return;
        const rawPct = Number(r[1]) || 0;
        res.allocations.push({
          category: cat,
          pct: rawPct <= 1 ? Math.round(rawPct * 1000) / 10 : Math.round(rawPct * 10) / 10
        });
      });
    }
  }

  if (cfg.LuongDuKienCustom !== undefined && cfg.LuongDuKienCustom !== '') {
    res.customExpectedSalary = Number(cfg.LuongDuKienCustom) || 0;
  } else {
    res.customExpectedSalary = res.baseSalary + res.extraSalary;
  }
  return res;
}

function getExistingTransactionIds_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.TRANSACTIONS);
  const map = {};
  if (!sheet || sheet.getLastRow() < 2) return map;
  const ids = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    const k = String(ids[i][0] || '').trim();
    if (k) map[k] = true;
  }
  return map;
}

function verifyApiKey_(providedKey) {
  const cfg = getConfig_();
  const configured = String(cfg.ApiSecretKey || '').trim();
  if (!configured || configured === 'THAY_MA_BI_MAT_CUA_BAN') return true;
  return String(providedKey || '').trim() === configured;
}

/* ========================================================================== */
/* 6. GHI / SỬA / XOÁ GIAO DỊCH, HẠN MỨC, LUONG_PHANBO                        */
/* ========================================================================== */

function addTransaction_(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = sheetOrThrow_(ss, SHEET_NAMES.TRANSACTIONS);
  const now = new Date();

  /* Giao diện mới gửi type 'Thu'/'Chi'; vẫn nhận 'Thu nhập'/'Chi tiêu' của bản cũ */
  let rawType = String(payload.type || '').trim();
  let type = (rawType === 'Thu' || rawType === 'Thu nhập') ? 'Thu nhập'
           : (rawType === 'Chi' || rawType === 'Chi tiêu') ? 'Chi tiêu' : '';

  const tx = {
    date: payload.date || '',
    type: type,
    category: toSheetCategory_(payload.cat || payload.category || ''),
    amount: Number(payload.amount || 0),
    note: payload.note || '',
    source: payload.src || payload.source || 'WebApp'
  };

  if (payload.voiceText && (!tx.amount || !tx.date)) {
    const parsed = parseVoiceCommand_(payload.voiceText, now);
    tx.date = tx.date || parsed.date;
    tx.type = tx.type || parsed.type;
    tx.category = tx.category || parsed.category;
    tx.amount = tx.amount || parsed.amount;
    tx.note = tx.note || payload.voiceText;
    tx.source = payload.src || payload.source || 'Voice API';
  }

  if (!tx.date) tx.date = formatDate_(now);
  if (!tx.type) tx.type = 'Chi tiêu';
  if (!tx.category) {
    tx.category = tx.type === 'Thu nhập' ? 'Thu nhập khác' : 'Ăn uống, Skincare, Dịch vụ cá nhân, Giải trí';
  }
  if (!tx.amount || tx.amount <= 0) throw new Error('Số tiền giao dịch phải lớn hơn 0.');

  const nextRow = sheet.getLastRow() + 1;
  const id = payload.id || ('GD-' + tx.date.replace(/-/g, '') + '-' + String(nextRow - 1).padStart(3, '0'));
  const recordedAt = Utilities.formatDate(now, TIMEZONE, 'yyyy-MM-dd HH:mm:ss');

  sheet.getRange(nextRow, 1, 1, 9).setValues([[
    id, tx.date, recordedAt,
    '=IF(B' + nextRow + '="","",TEXT(B' + nextRow + ',"yyyy-mm"))',
    tx.type, tx.category, tx.amount, tx.note, tx.source
  ]]);

  SpreadsheetApp.flush();
  invalidateDashboardCache_();

  const monthKey = tx.date.substring(0, 7);
  ensureMonthRowExists_(monthKey);

  let alertInfo = null;
  if (tx.type === 'Chi tiêu') {
    alertInfo = checkBudgetAndAlert_(tx.category, monthKey, { ...tx, id });
  }

  return {
    transaction: {
      id: id, date: tx.date, month: monthKey,
      type: tx.type === 'Thu nhập' ? 'Thu' : 'Chi',
      cat: toUiCategory_(tx.category),
      amount: tx.amount, note: tx.note, src: tx.source
    },
    alert: alertInfo
  };
}

function updateTransaction_(payload) {
  const id = payload && payload.id ? String(payload.id).trim() : '';
  if (!id) return { ok: false, message: 'Thiếu mã giao dịch.' };

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.TRANSACTIONS);
  if (!sheet) return { ok: false, message: 'Không tìm thấy tab GiaoDich.' };

  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim() !== id) continue;

    const rowIdx = i + 1;
    const newAmount = Math.max(0, Number(payload.amount !== undefined ? payload.amount : values[i][6]) || 0);
    let newNote = payload.note !== undefined ? String(payload.note).trim() : String(values[i][7] || '');
    if (payload.isCancelled && newNote.indexOf('Hủy show') === -1 && newNote.indexOf('Không nhận tiền') === -1) {
      newNote = (newNote ? newNote + ' • ' : '') + '[Hủy show / Không nhận tiền]';
    }

    sheet.getRange(rowIdx, 7).setValue(newAmount);
    sheet.getRange(rowIdx, 8).setValue(newNote);
    const newCat = payload.cat || payload.category;
    if (newCat) sheet.getRange(rowIdx, 6).setValue(toSheetCategory_(newCat));
    if (payload.date) sheet.getRange(rowIdx, 2).setValue(String(payload.date));

    SpreadsheetApp.flush();
    invalidateDashboardCache_();

    const dateVal = payload.date ? String(payload.date) : fastDateVN_(values[i][1]);
    return {
      ok: true,
      transaction: {
        id: id, date: dateVal, month: dateVal.substring(0, 7),
        type: String(values[i][4] || 'Thu nhập') === 'Thu nhập' ? 'Thu' : 'Chi',
        cat: toUiCategory_(newCat || values[i][5]),
        amount: newAmount, note: newNote, src: String(values[i][8] || 'WebApp')
      }
    };
  }
  return { ok: false, message: 'Không tìm thấy giao dịch cần điều chỉnh.' };
}

function deleteTransaction_(id) {
  if (!id) return false;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.TRANSACTIONS);
  if (!sheet) return false;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      invalidateDashboardCache_();
      return true;
    }
  }
  return false;
}

function updateBudgets_(budgets, totalLimit) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const budgetSheet = ss.getSheetByName(SHEET_NAMES.BUDGETS);
  if (budgetSheet) {
    const data = budgetSheet.getDataRange().getValues();
    budgets.forEach(item => {
      const target = toSheetCategory_(item.cat || item.category);
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]).trim() === target) {
          if (item.limit !== undefined) budgetSheet.getRange(i + 1, 2).setValue(Number(item.limit));
          if (item.warnRatio !== undefined) budgetSheet.getRange(i + 1, 3).setValue(Number(item.warnRatio));
          break;
        }
      }
    });
  }
  if (totalLimit !== undefined && Number(totalLimit) > 0) {
    upsertConfigValue_(ss, 'HanMucTongThang', Number(totalLimit), 'Tổng hạn mức chi tiêu tối đa mỗi tháng (VNĐ)');
  }
  SpreadsheetApp.flush();
  invalidateDashboardCache_();
}

function updateLuongPhanBo_(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const data = payload || {};
  const lpSheet = ss.getSheetByName(SHEET_NAMES.SALARY);

  if (lpSheet) {
    if (typeof data.baseSalary === 'number' && !isNaN(data.baseSalary)) {
      lpSheet.getRange('C2').setValue(data.baseSalary);
    }
    if (typeof data.extraSalary === 'number' && !isNaN(data.extraSalary)) {
      lpSheet.getRange('C3').setValue(data.extraSalary);
    }
    if (Array.isArray(data.allocations) && data.allocations.length) {
      const lastRow = lpSheet.getLastRow();
      if (lastRow >= 10) {
        const catRange = lpSheet.getRange(10, 1, lastRow - 9, 1).getValues();
        const pctMap = {};
        data.allocations.forEach(item => {
          const key = toSheetCategory_(item.cat || item.category);
          const val = Number(item.pct || 0);
          pctMap[key] = val > 1 ? val / 100 : val;
        });
        for (let i = 0; i < catRange.length; i++) {
          const catName = String(catRange[i][0] || '').trim();
          if (Object.prototype.hasOwnProperty.call(pctMap, catName)) {
            lpSheet.getRange(10 + i, 2).setValue(pctMap[catName]);
          }
        }
      }
    }
  }

  if (typeof data.customExpectedSalary === 'number' && !isNaN(data.customExpectedSalary)) {
    upsertConfigValue_(ss, 'LuongDuKienCustom', data.customExpectedSalary,
      'Mức lương dự kiến tự nhập trên WebApp (VNĐ)');
  }

  SpreadsheetApp.flush();
  invalidateDashboardCache_();
  return getLuongPhanBoData_(ss);
}

function upsertConfigValue_(ss, key, value, description) {
  const cfgSheet = ss.getSheetByName(SHEET_NAMES.CONFIG);
  if (!cfgSheet) return;
  const rows = cfgSheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim() === key) {
      cfgSheet.getRange(i + 1, 2).setValue(value);
      return;
    }
  }
  cfgSheet.appendRow([key, value, description || '']);
}

function ensureMonthRowExists_(monthKey) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.MONTHLY);
  if (!sheet) return;                       // tab tổng hợp là tuỳ chọn, không chặn ghi giao dịch
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim() === monthKey) return;
  }
  const lastRow = sheet.getLastRow();
  if (lastRow < 1) return;
  const isSummary = String(values[lastRow - 1][0]).toUpperCase().indexOf('TỔNG') !== -1;
  const insertAt = isSummary ? lastRow : lastRow + 1;
  if (isSummary) sheet.insertRowBefore(insertAt);
  sheet.getRange(insertAt, 1, 1, 5).setValues([[
    monthKey,
    '=SUMIFS(GiaoDich!$G$2:$G,GiaoDich!$E$2:$E,"Thu nhập",GiaoDich!$D$2:$D,A' + insertAt + ')',
    '=SUMIFS(GiaoDich!$G$2:$G,GiaoDich!$E$2:$E,"Chi tiêu",GiaoDich!$D$2:$D,A' + insertAt + ')',
    '=B' + insertAt + '-C' + insertAt,
    insertAt > 2 ? '=IF(C' + (insertAt - 1) + '>0,(C' + insertAt + '-C' + (insertAt - 1) + ')/C' + (insertAt - 1) + ',0)' : '-'
  ]]);
}

/* ========================================================================== */
/* 7. SỰ KIỆN / KẾ HOẠCH THU                                                  */
/* ========================================================================== */

function ensureEventsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAMES.EVENTS);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAMES.EVENTS);
    sheet.getRange(1, 1, 1, 8).setValues([[
      'ID', 'NgaySuKien', 'TenSuKien', 'Loai', 'SoTienDuKien', 'TrangThai', 'GhiChu', 'DanhMuc'
    ]]);
  } else if (sheet.getLastColumn() < 8) {
    if (!String(sheet.getRange(1, 8).getValue() || '').trim()) {
      sheet.getRange(1, 8).setValue('DanhMuc');
    }
  }
  return sheet;
}

function inferEventCategory_(name, type, note) {
  const combined = (String(name || '') + ' ' + String(note || '')).toLowerCase();
  const isInc = String(type || '').indexOf('Thu') !== -1;
  if (isTeachText_(combined)) return 'Đi dạy';
  if (isSingText_(combined)) return 'Đi hát';
  if (isInc) {
    if (/lương/.test(combined)) return 'Lương';
    if (/thưởng|hoa hồng/.test(combined)) return 'Thưởng';
    return 'Thu nhập khác';
  }
  if (/(xăng|grab|taxi|be|xe|vé máy bay|vé tàu)/.test(combined)) return 'Di chuyển';
  if (/(nhà|trọ|điện|nước|wifi|internet|hóa đơn|gửi xe|giặt)/.test(combined)) return 'Thuê nhà, Gửi xe,Giặt đồ';
  if (/(mua|quần|áo|giày|shopee|lazada|du lịch)/.test(combined)) return 'Mua sắm, Du lịch';
  if (/(thuốc|khám|bệnh viện|bác sĩ|gym|sức khỏe|bảo hiểm)/.test(combined)) return 'Sức khỏe';
  return 'Ăn uống, Skincare, Dịch vụ cá nhân, Giải trí';
}

function addEvent_(payload) {
  const sheet = ensureEventsSheet_();
  const dateStr = payload.date || formatDate_(new Date());
  const name = String(payload.name || '').trim();
  const type = payload.type || 'Thu dự kiến';
  const amount = Number(payload.amount || 0);
  const status = payload.status || 'Sắp diễn ra';
  let note = String(payload.note || '').trim();
  const category = toSheetCategory_(payload.cat || payload.category) || inferEventCategory_(name, type, note);

  let id = payload.id || '';
  let calendarCreated = false;
  let calendarWarn = '';

  const shouldPushCalendar =
    payload.syncToCalendar === true ||
    (payload.syncToCalendar !== false && (category === 'Đi hát' || category === 'Đi dạy')
      && String(id).indexOf('CALSK-') !== 0);

  if (shouldPushCalendar && name) {
    const calRes = createCalendarEventForSchedule_({
      date: dateStr, startTime: payload.startTime || '', endTime: payload.endTime || '',
      name: name, category: category, amount: amount, note: note
    });
    if (calRes.created && calRes.hash) {
      id = 'CALSK-' + dateStr.replace(/-/g, '') + '-' + calRes.hash;
      calendarCreated = true;
      if (note.indexOf('Google Calendar') === -1) {
        note = note ? (note + ' • Đã tạo trên Google Calendar') : 'Đã tạo trên Google Calendar';
      }
    } else if (calRes.warn) {
      calendarWarn = calRes.warn;
    }
  }

  const nextRow = sheet.getLastRow() + 1;
  if (!id) id = 'SK-' + dateStr.replace(/-/g, '') + '-' + String(nextRow - 1).padStart(3, '0');

  sheet.getRange(nextRow, 1, 1, 8).setValues([[
    id, dateStr, name, type, amount, status, note, category
  ]]);
  invalidateDashboardCache_();

  return {
    id: id, date: dateStr, name: name, cat: toUiCategory_(category),
    amount: amount, done: status === 'Đã hoàn thành', note: note,
    calendarCreated: calendarCreated, calendarWarn: calendarWarn
  };
}

function completeEventAndRecord_(payload) {
  const id = payload && payload.id ? String(payload.id) : '';
  if (!id) return { ok: false };
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.EVENTS);
  if (!sheet) return { ok: false };

  const values = sheet.getDataRange().getValues();
  let foundRow = -1;
  let ev = null;
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) !== id) continue;
    foundRow = i + 1;
    const r = values[i];
    const name = String(r[2] || '');
    const type = String(r[3] || 'Thu dự kiến');
    const note = String(r[6] || '');
    ev = {
      id: id, date: fastDateVN_(r[1]), name: name, type: type,
      amount: Number(r[4] || 0), note: note,
      category: String(r[7] || '').trim() || inferEventCategory_(name, type, note)
    };
    break;
  }
  if (foundRow === -1 || !ev) return { ok: false };

  sheet.getRange(foundRow, 6).setValue('Đã hoàn thành');
  invalidateDashboardCache_();

  let txResult = null;
  if (ev.amount > 0 && ev.type !== 'Sự kiện chung') {
    /* Mã giao dịch cố định theo lịch => bấm "Chốt vào Sổ" nhiều lần cũng chỉ ghi 1 dòng */
    const fromCal = id.indexOf('CALSK-') === 0;
    const txId = fromCal ? id.replace(/^CALSK-/, 'CAL-') : 'CHOT-' + id;
    const existingIds = getExistingTransactionIds_();
    if (!existingIds[txId]) {
      const isInc = ev.type.indexOf('Thu') !== -1;
      const sheetCat = toSheetCategory_(ev.category);
      txResult = addTransaction_({
        id: txId, date: ev.date, type: isInc ? 'Thu nhập' : 'Chi tiêu',
        category: ev.category, amount: ev.amount,
        note: 'Chốt sổ: ' + ev.name,
        source: sheetCat === 'Đi dạy' ? 'Chốt sổ dạy nhạc'
              : sheetCat === 'Đi hát' ? 'Chốt sổ đi hát'
              : (fromCal ? 'Google Calendar' : 'Kế hoạch tháng')
      });
    }
  }

  return {
    ok: true,
    event: { id: ev.id, date: ev.date, name: ev.name, cat: toUiCategory_(ev.category),
             amount: ev.amount, done: true, note: ev.note },
    transaction: txResult ? txResult.transaction : null,
    alert: txResult ? txResult.alert : null
  };
}

function updateEventStatus_(id, status) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.EVENTS);
  if (!sheet || !id) return false;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) {
      sheet.getRange(i + 1, 6).setValue(status || 'Đã hoàn thành');
      invalidateDashboardCache_();
      return true;
    }
  }
  return false;
}

function deleteEvent_(id) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.EVENTS);
  if (!sheet || !id) return false;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      invalidateDashboardCache_();
      return true;
    }
  }
  return false;
}

function getUpcomingEvents_(fromDateStr, toDateStr) {
  return getAllEvents_().filter(e =>
    e.status !== 'Đã hủy' && e.date >= fromDateStr && e.date <= toDateStr
  ).sort((a, b) => a.date.localeCompare(b.date));
}

/* ========================================================================== */
/* 8. NHẬN DIỆN LỆNH GIỌNG NÓI                                                */
/* ========================================================================== */

function isTeachText_(text) {
  const s = String(text || '').toLowerCase();
  return /(?:^|[\s,.;:()\-/])(đi dạy|dạy học|dạy hát|dạy thanh nhạc|dạy vocal|dạy nhạc|dạy đàn|dạy piano|dạy guitar|dạy ca|dạy lớp|dạy bé|dạy hv|dạy học viên|dạy kèm|ca dạy|buổi dạy|học phí|học viên|hv|gia sư|lớp vocal|lớp thanh nhạc|lớp nhạc|dạy)(?=$|[\s,.;:()\-/])/.test(s);
}

function isSingText_(text) {
  const s = String(text || '').toLowerCase();
  if (/karaoke/.test(s) && !/(cát xê|cát-xê|catxe|đi hát show)/.test(s)) return false;
  return /(?:^|[\s,.;:()\-/])(đi hát|hát ở|hát tại|hát phòng trà|hát acoustic|hát show|hát tiệc|hát cưới|hát đám cưới|hát sự kiện|hát quán|hát lounge|hát pub|show|biểu diễn|cát xê|cát-xê|catxe|phòng trà|acoustic|đệm đàn)(?=$|[\s,.;:()\-/])/.test(s);
}

function parseVoiceCommand_(text, refDate) {
  const lower = String(text || '').toLowerCase();
  const targetDate = new Date(refDate.getTime());

  const daysAgoMatch = lower.match(/(\d+)\s*(ngày|hôm)\s*trước/);
  const explicitDateMatch = lower.match(/(?:ngày\s*)?(\d{1,2})[\/\-](\d{1,2})(?:[\/\-](\d{2,4}))?/);

  if (lower.indexOf('hôm kia') !== -1) targetDate.setDate(targetDate.getDate() - 2);
  else if (lower.indexOf('hôm qua') !== -1) targetDate.setDate(targetDate.getDate() - 1);
  else if (daysAgoMatch) targetDate.setDate(targetDate.getDate() - parseInt(daysAgoMatch[1], 10));
  else if (explicitDateMatch) {
    const day = parseInt(explicitDateMatch[1], 10);
    const month = parseInt(explicitDateMatch[2], 10) - 1;
    let year = explicitDateMatch[3] ? parseInt(explicitDateMatch[3], 10) : targetDate.getFullYear();
    if (year < 100) year += 2000;
    targetDate.setFullYear(year, month, day);
  }

  const amount = parseExplicitCurrencyAmount_(lower);

  let type = 'Chi tiêu';
  let category = 'Ăn uống, Skincare, Dịch vụ cá nhân, Giải trí';

  const hasExplicitExpense =
    /(?:^|[\s,.;:()\-])(chi|chi tiêu|trả tiền|mừng cưới|karaoke)(?=$|[\s,.;:()\-])/.test(lower) &&
    !/(?:^|[\s,.;:()\-])(thu|cát xê|cát-xê|catxe|nhận|học phí|đóng tiền)(?=$|[\s,.;:()\-])/.test(lower);

  if (!hasExplicitExpense && (isTeachText_(lower) || isSingText_(lower) ||
      /(?:^|[\s,.;:()\-])(lương|nhận lương|thưởng|hoa hồng|thu nhập|bán hàng|được cho|hoàn tiền|lãi|thu|đóng tiền)(?=$|[\s,.;:()\-])/.test(lower))) {
    type = 'Thu nhập';
    if (isTeachText_(lower) || /đóng tiền/.test(lower)) category = 'Đi dạy';
    else if (isSingText_(lower)) category = 'Đi hát';
    else if (/lương/.test(lower)) category = 'Lương';
    else if (/thưởng|hoa hồng/.test(lower)) category = 'Thưởng';
    else category = 'Thu nhập khác';
  } else {
    if (/(xăng|grab|taxi|be|xe|vé máy bay|vé tàu|đi lại|bảo dưỡng xe|rửa xe)/.test(lower)) category = 'Di chuyển';
    else if (/(nhà|trọ|điện|nước|wifi|internet|mạng|rác|hóa đơn|chung cư|gửi xe|giặt)/.test(lower)) category = 'Thuê nhà, Gửi xe,Giặt đồ';
    else if (/(mua|quần|áo|giày|dép|shopee|lazada|tiki|du lịch|đồ dùng|điện tử)/.test(lower)) category = 'Mua sắm, Du lịch';
    else if (/(thuốc|khám|bệnh viện|bác sĩ|nha khoa|gym|thể thao|sức khỏe|bảo hiểm)/.test(lower)) category = 'Sức khỏe';
    else if (/(sách|học|khóa học|tiếng anh|tiếng trung|giáo dục)/.test(lower)) category = 'Giáo dục & Phát triển';
    else if (/(tình yêu|hẹn hò|người yêu|quà)/.test(lower)) category = 'Tình yêu';
    else if (/(đầu tư|chứng khoán|vàng|tiết kiệm)/.test(lower)) category = 'Đầu tư';
  }

  return { date: formatDate_(targetDate), type: type, category: category, amount: amount };
}

function parseExplicitCurrencyAmount_(text) {
  const s = String(text || '').toLowerCase();
  const trShort = s.match(/(\d+)\s*(?:tr|triệu)\s*(\d+)/);
  const trDec = s.match(/(\d+(?:[.,]\d+)?)\s*(?:tr|triệu)/);
  const kMatch = s.match(/(\d+(?:[.,]\d+)?)\s*(?:k|nghìn|ngàn)/);
  const dotVnd = s.match(/(\d{1,3}(?:[.,]\d{3})+)\s*(?:đ|vnd|vnđ|đồng)?/);
  const explicitVnd = s.match(/(\d{4,})\s*(?:đ|vnd|vnđ|đồng)?/);
  if (trShort) {
    const whole = parseInt(trShort[1], 10);
    const frac = parseInt(trShort[2], 10) / Math.pow(10, trShort[2].length);
    return Math.round((whole + frac) * 1000000);
  }
  if (trDec) return Math.round(parseFloat(trDec[1].replace(',', '.')) * 1000000);
  if (kMatch) return Math.round(parseFloat(kMatch[1].replace(',', '.')) * 1000);
  if (dotVnd) return parseInt(dotVnd[1].replace(/[.,]/g, ''), 10);
  if (explicitVnd) return parseInt(explicitVnd[1], 10);
  return 0;
}

function parseAmountToken_(raw) {
  const s = String(raw || '').toLowerCase().trim();
  const direct = parseExplicitCurrencyAmount_(s);
  if (direct > 0) return direct;
  const shortKMatch = s.match(/^(\d{2,4})$/);
  if (shortKMatch) {
    const num = parseInt(shortKMatch[1], 10);
    if (num >= 50 && !(num >= 2020 && num <= 2035)) return num * 1000;
  }
  return 0;
}

/* ========================================================================== */
/* 8b. TÍCH LUỸ & ĐẦU TƯ (tab TichLuy_DauTu)                                  */
/* ========================================================================== */

function ensureInvestSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAMES.INVEST);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAMES.INVEST);
    sheet.getRange(1, 1, 1, INVEST_HEADERS.length).setValues([INVEST_HEADERS]).setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.getRange('F:F').setNumberFormat('#,##0.##');
    sheet.getRange('H:J').setNumberFormat('#,##0');
  }
  return sheet;
}

function getInvestments_(ssOpt) {
  const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.INVEST);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, INVEST_HEADERS.length).getValues();
  const list = [];
  values.forEach(r => {
    if (!r[0] && !r[8]) return;
    list.push({
      id: String(r[0]),
      date: fastDateVN_(r[1]),
      assetType: String(r[2] || 'Khác'),
      status: String(r[3] || 'Đã mua'),
      name: String(r[4] || ''),
      quantity: Number(r[5] || 0),
      unit: String(r[6] || ''),
      unitPrice: Number(r[7] || 0),
      amount: Number(r[8] || 0),
      currentValue: r[9] === '' || r[9] === null ? null : Number(r[9]),
      note: String(r[10] || '')
    });
  });
  return list;
}

function addInvestment_(payload) {
  const sheet = ensureInvestSheet_();
  const now = new Date();
  const date = String(payload.date || formatDate_(now)).substring(0, 10);
  const qty = Number(payload.quantity || 0);
  const unitPrice = Number(payload.unitPrice || 0);
  const amount = Number(payload.amount || 0) || Math.round(qty * unitPrice);
  if (!amount || amount <= 0) throw new Error('Số tiền tích luỹ / đầu tư phải lớn hơn 0.');
  const nextRow = sheet.getLastRow() + 1;
  const id = payload.id || ('DT-' + date.replace(/-/g, '') + '-' + String(nextRow - 1).padStart(3, '0'));
  const cur = payload.currentValue === undefined || payload.currentValue === null || payload.currentValue === ''
    ? '' : Number(payload.currentValue);
  sheet.getRange(nextRow, 1, 1, INVEST_HEADERS.length).setValues([[
    id, date, String(payload.assetType || 'Khác'), String(payload.status || 'Đã mua'),
    String(payload.name || ''), qty || '', String(payload.unit || ''), unitPrice || '',
    amount, cur, String(payload.note || ''),
    Utilities.formatDate(now, TIMEZONE, 'yyyy-MM-dd HH:mm:ss')
  ]]);

  /* Tuỳ chọn: ghi luôn khoản đã mua thành Chi tiêu danh mục "Đầu tư" trong GiaoDich */
  let transaction = null;
  if (payload.recordExpense === true && String(payload.status || 'Đã mua') === 'Đã mua') {
    transaction = addTransaction_({
      id: 'INV-' + id, date: date, type: 'Chi tiêu', category: 'Đầu tư', amount: amount,
      note: 'Tích luỹ: ' + (payload.assetType || '') + ' ' + (payload.name || ''),
      source: 'Tích luỹ & Đầu tư'
    }).transaction;
  }
  SpreadsheetApp.flush();
  invalidateDashboardCache_();
  return { id: id, amount: amount, transaction: transaction };
}

function updateInvestment_(payload) {
  const id = String(payload && payload.id || '');
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.INVEST);
  if (!sheet || !id) return false;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) !== id) continue;
    if (payload.status) sheet.getRange(i + 1, 4).setValue(String(payload.status));
    if (payload.amount !== undefined && Number(payload.amount) > 0) sheet.getRange(i + 1, 9).setValue(Number(payload.amount));
    if (payload.currentValue !== undefined) {
      sheet.getRange(i + 1, 10).setValue(payload.currentValue === '' || payload.currentValue === null ? '' : Number(payload.currentValue));
    }
    if (payload.note !== undefined) sheet.getRange(i + 1, 11).setValue(String(payload.note));
    SpreadsheetApp.flush();
    invalidateDashboardCache_();
    return true;
  }
  return false;
}

function deleteInvestment_(id) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.INVEST);
  if (!sheet || !id) return false;
  const values = sheet.getDataRange().getValues();
  for (let i = values.length - 1; i >= 1; i--) {
    if (String(values[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      invalidateDashboardCache_();
      return true;
    }
  }
  return false;
}

/* ========================================================================== */
/* 9. CẢNH BÁO VƯỢT HẠN MỨC                                                   */
/* ========================================================================== */

function checkBudgetsScheduled() {
  const cfg = getConfig_();
  if (cfg.DongBoLichTuDong !== 'TAT') {
    try { syncCalendarIncome_({ autoMode: true }); }
    catch (e) { Logger.log('Auto sync skipped: ' + e); }
  }
  const monthKey = monthVN_();
  ensureMonthRowExists_(monthKey);
  checkBudgetAndAlert_(null, monthKey, null, false);
}

function onSheetChangeTrigger() {
  invalidateDashboardCache_();
  checkBudgetAndAlert_(null, monthVN_(), null, false);
}

function checkAllBudgetsManual() {
  const monthKey = monthVN_();
  const res = checkBudgetAndAlert_(null, monthKey, null, true);
  try {
    SpreadsheetApp.getUi().alert(res.sent
      ? '🚨 Đã phát hiện vượt hạn mức và gửi email cảnh báo!'
      : '✅ Tất cả danh mục tháng ' + monthKey + ' vẫn nằm trong hạn mức.');
  } catch (e) {}
}

function checkBudgetAndAlert_(focusCategory, monthKey, latestTx, forceSend) {
  const config = getConfig_();
  /* Mặc định BẬT cảnh báo khi chi vượt 100% hạn mức; chỉ tắt khi CauHinh ghi 'TAT' */
  if (String(config.CanhBaoVuotHanMuc || 'BAT').toUpperCase() === 'TAT') {
    return { sent: false, reason: 'Cảnh báo đang tắt trong tab CauHinh' };
  }
  const email = config.EmailNhanThongBao || Session.getActiveUser().getEmail();
  if (!email) return { sent: false, reason: 'Chưa cấu hình email' };

  const transactions = getTransactions_();
  const budgets = getBudgets_();
  const totalLimit = Number(config.HanMucTongThang || 0);

  const spentByCategory = {};
  let totalSpentMonth = 0;
  transactions.forEach(t => {
    if (t.type === 'Chi tiêu' && t.month === monthKey) {
      const key = toSheetCategory_(t.category);
      spentByCategory[key] = (spentByCategory[key] || 0) + t.amount;
      totalSpentMonth += t.amount;
    }
  });

  const alerts = [];
  const props = PropertiesService.getScriptProperties();

  budgets.forEach(b => {
    const key = toSheetCategory_(b.category);
    if (focusCategory && key !== toSheetCategory_(focusCategory)) return;
    const spent = spentByCategory[key] || 0;
    if (b.limit > 0 && spent > b.limit) {
      const propKey = 'ALERT_' + monthKey + '_' + key;
      const lastAlerted = Number(props.getProperty(propKey) || 0);
      if (forceSend || spent > lastAlerted) {
        alerts.push({
          scope: 'Danh mục: ' + toUiCategory_(key),
          spent: spent, limit: b.limit, over: spent - b.limit,
          pct: (spent / b.limit * 100).toFixed(1), propKey: propKey
        });
      }
    }
  });

  if (totalLimit > 0 && totalSpentMonth > totalLimit) {
    const propKey = 'ALERT_' + monthKey + '_TONG_THANG';
    const lastAlerted = Number(props.getProperty(propKey) || 0);
    if (forceSend || totalSpentMonth > lastAlerted) {
      alerts.push({
        scope: 'TỔNG CHI TIÊU THÁNG ' + monthKey,
        spent: totalSpentMonth, limit: totalLimit, over: totalSpentMonth - totalLimit,
        pct: (totalSpentMonth / totalLimit * 100).toFixed(1), propKey: propKey
      });
    }
  }

  if (!alerts.length) return { sent: false, reason: 'Trong hạn mức' };

  const rowsHtml = alerts.map(a =>
    '<tr>' +
    '<td style="padding:10px;border-bottom:1px solid #eee;"><strong>' + a.scope + '</strong></td>' +
    '<td style="padding:10px;border-bottom:1px solid #eee;text-align:right;color:#b91c1c;font-weight:bold;">' + formatVND_(a.spent) + '</td>' +
    '<td style="padding:10px;border-bottom:1px solid #eee;text-align:right;">' + formatVND_(a.limit) + '</td>' +
    '<td style="padding:10px;border-bottom:1px solid #eee;text-align:right;color:#b91c1c;">+' + formatVND_(a.over) + ' (' + a.pct + '%)</td>' +
    '</tr>').join('');

  const latestHtml = latestTx
    ? '<p style="background:#fef2f2;padding:12px;border-left:4px solid #b91c1c;border-radius:4px;">' +
      '<strong>Giao dịch vừa ghi nhận:</strong> ' + toUiCategory_(latestTx.category) +
      ' — <strong>' + formatVND_(latestTx.amount) + '</strong> (Ngày ' + latestTx.date + ')</p>'
    : '';

  MailApp.sendEmail({
    to: email,
    subject: '🚨 [Cảnh báo chi tiêu] Vượt hạn mức tháng ' + monthKey,
    htmlBody:
      '<div style="font-family:Arial,sans-serif;max-width:620px;margin:auto;color:#1f2937;">' +
      '<div style="background:#b91c1c;color:#fff;padding:18px 24px;border-radius:10px 10px 0 0;">' +
      '<h2 style="margin:0;font-size:20px;">🚨 Cảnh Báo Chi Tiêu Vượt Hạn Mức</h2>' +
      '<p style="margin:4px 0 0;opacity:.9;font-size:13px;">Tháng ' + monthKey + ' • ChiTiêu AI</p></div>' +
      '<div style="border:1px solid #e5e7eb;border-top:none;padding:20px 24px;border-radius:0 0 10px 10px;">' +
      latestHtml +
      '<table style="width:100%;border-collapse:collapse;font-size:14px;margin-top:12px;">' +
      '<thead><tr style="background:#f9fafb;text-align:left;">' +
      '<th style="padding:10px;border-bottom:2px solid #e5e7eb;">Hạng mục</th>' +
      '<th style="padding:10px;border-bottom:2px solid #e5e7eb;text-align:right;">Đã chi</th>' +
      '<th style="padding:10px;border-bottom:2px solid #e5e7eb;text-align:right;">Hạn mức</th>' +
      '<th style="padding:10px;border-bottom:2px solid #e5e7eb;text-align:right;">Vượt</th>' +
      '</tr></thead><tbody>' + rowsHtml + '</tbody></table>' +
      '<p style="margin-top:18px;font-size:13px;color:#6b7280;">Mở bảng dữ liệu: <a href="' +
      SpreadsheetApp.getActiveSpreadsheet().getUrl() + '">Google Sheet ChiTiêu AI</a></p>' +
      '</div></div>'
  });

  alerts.forEach(a => props.setProperty(a.propKey, String(a.spent)));
  return { sent: true, alerts: alerts };
}

/* ========================================================================== */
/* 10. BÁO CÁO TUẦN QUA EMAIL                                                 */
/* ========================================================================== */

function sendWeeklyReport() {
  const config = getConfig_();
  if (config.BaoCaoTuan === 'TAT') return;
  const email = config.EmailNhanThongBao || Session.getActiveUser().getEmail();
  if (!email) return;

  const now = new Date();
  const startStr = formatDate_(new Date(now.getTime() - 6 * 86400000));
  const endStr = formatDate_(now);
  const nextWeekEndStr = formatDate_(new Date(now.getTime() + 10 * 86400000));

  const curMonth = monthVN_();
  const prevMonth = Utilities.formatDate(
    new Date(now.getFullYear(), now.getMonth() - 1, 1), TIMEZONE, 'yyyy-MM');

  const transactions = getTransactions_();
  const budgets = getBudgets_();
  const upcomingEvents = getUpcomingEvents_(endStr, nextWeekEndStr);
  const calForecast = scanNextWeekCalendarIncome_(now);

  let weekExpense = 0, weekIncome = 0, weekSing = 0, weekTeach = 0;
  const weekCatMap = {}, curMonthCatMap = {};
  const monthStats = {};
  monthStats[prevMonth] = { income: 0, expense: 0 };
  monthStats[curMonth] = { income: 0, expense: 0 };

  transactions.forEach(t => {
    const key = toSheetCategory_(t.category);
    if (t.date >= startStr && t.date <= endStr) {
      if (t.type === 'Chi tiêu') {
        weekExpense += t.amount;
        weekCatMap[key] = (weekCatMap[key] || 0) + t.amount;
      } else {
        weekIncome += t.amount;
        if (key === 'Đi hát') weekSing += t.amount;
        if (key === 'Đi dạy') weekTeach += t.amount;
      }
    }
    if (monthStats[t.month]) {
      if (t.type === 'Chi tiêu') {
        monthStats[t.month].expense += t.amount;
        if (t.month === curMonth) curMonthCatMap[key] = (curMonthCatMap[key] || 0) + t.amount;
      } else {
        monthStats[t.month].income += t.amount;
      }
    }
  });

  const curInc = monthStats[curMonth].income, curExp = monthStats[curMonth].expense;
  const prevInc = monthStats[prevMonth].income, prevExp = monthStats[prevMonth].expense;
  const expDiffPct = prevExp > 0
    ? (((curExp - prevExp) / prevExp) * 100).toFixed(1) + '%'
    : 'Chưa có dữ liệu tháng trước';

  const weekCatRows = Object.keys(weekCatMap)
    .sort((a, b) => weekCatMap[b] - weekCatMap[a])
    .map(cat => {
      const pct = weekExpense > 0 ? (weekCatMap[cat] / weekExpense * 100).toFixed(1) : '0,0';
      return '<tr><td style="padding:8px;border-bottom:1px solid #eee;">' + toUiCategory_(cat) + '</td>' +
        '<td style="padding:8px;border-bottom:1px solid #eee;text-align:right;font-weight:bold;">' + formatVND_(weekCatMap[cat]) + '</td>' +
        '<td style="padding:8px;border-bottom:1px solid #eee;text-align:right;color:#6b7280;">' + pct + '%</td></tr>';
    }).join('') ||
    '<tr><td colspan="3" style="padding:10px;text-align:center;color:#6b7280;">Không có khoản chi nào trong 7 ngày qua.</td></tr>';

  const budgetRows = budgets
    .map(b => {
      const key = toSheetCategory_(b.category);
      const spent = curMonthCatMap[key] || 0;
      return { name: toUiCategory_(key), spent: spent, limit: b.limit,
               pct: b.limit > 0 ? (spent / b.limit * 100) : 0 };
    })
    .sort((a, b) => b.pct - a.pct)
    .map(b => {
      const color = b.pct > 100 ? '#b91c1c' : (b.pct >= 80 ? '#92400e' : '#047857');
      return '<tr><td style="padding:8px;border-bottom:1px solid #eee;">' + b.name + '</td>' +
        '<td style="padding:8px;border-bottom:1px solid #eee;text-align:right;">' + formatVND_(b.spent) + '</td>' +
        '<td style="padding:8px;border-bottom:1px solid #eee;text-align:right;">' + formatVND_(b.limit) + '</td>' +
        '<td style="padding:8px;border-bottom:1px solid #eee;text-align:right;font-weight:bold;color:' + color + ';">' +
        b.pct.toFixed(1) + '%</td></tr>';
    }).join('');

  const eventRows = upcomingEvents.map(ev => {
    const amtStr = ev.amount > 0 ? formatVND_(ev.amount) : '-';
    return '<tr><td style="padding:8px;border-bottom:1px solid #eee;white-space:nowrap;">' + ev.date + '</td>' +
      '<td style="padding:8px;border-bottom:1px solid #eee;"><strong>' + ev.name + '</strong>' +
      (ev.note ? '<br/><span style="color:#6b7280;font-size:12px;">' + ev.note + '</span>' : '') + '</td>' +
      '<td style="padding:8px;border-bottom:1px solid #eee;">' + toUiCategory_(ev.category) + '</td>' +
      '<td style="padding:8px;border-bottom:1px solid #eee;text-align:right;font-weight:bold;color:#047857;">' + amtStr + '</td></tr>';
  }).join('') ||
  '<tr><td colspan="4" style="padding:10px;text-align:center;color:#6b7280;">Chưa có sự kiện nào cho tuần tới.</td></tr>';

  MailApp.sendEmail({
    to: email,
    subject: '📊 Báo cáo chi tiêu tuần (' + startStr + ' – ' + endStr + ') & Kế hoạch tuần tới',
    htmlBody:
      '<div style="font-family:Arial,sans-serif;max-width:660px;margin:auto;color:#1f2937;">' +
      '<div style="background:#0f766e;color:#fff;padding:20px 24px;border-radius:10px 10px 0 0;">' +
      '<h2 style="margin:0;font-size:20px;">📊 Báo Cáo Tuần & Kế Hoạch Tuần Tới</h2>' +
      '<p style="margin:4px 0 0;opacity:.9;font-size:13px;">Kỳ báo cáo: ' + startStr + ' đến ' + endStr + '</p></div>' +
      '<div style="border:1px solid #e5e7eb;border-top:none;padding:22px 24px;border-radius:0 0 10px 10px;">' +
      '<h3 style="margin-top:0;color:#0f766e;">1. Tổng kết 7 ngày qua</h3>' +
      '<table style="width:100%;border-collapse:collapse;margin-bottom:16px;"><tr>' +
      '<td style="width:50%;padding:12px;background:#ecfdf5;border-radius:8px;text-align:center;">' +
      '<div style="font-size:12px;color:#047857;">TỔNG THU TUẦN</div>' +
      '<div style="font-size:18px;font-weight:bold;color:#047857;margin-top:4px;">' + formatVND_(weekIncome) + '</div></td>' +
      '<td style="width:8px;"></td>' +
      '<td style="width:50%;padding:12px;background:#fef2f2;border-radius:8px;text-align:center;">' +
      '<div style="font-size:12px;color:#b91c1c;">TỔNG CHI TUẦN</div>' +
      '<div style="font-size:18px;font-weight:bold;color:#b91c1c;margin-top:4px;">' + formatVND_(weekExpense) + '</div></td>' +
      '</tr></table>' +
      '<table style="width:100%;border-collapse:collapse;font-size:13px;margin-bottom:20px;">' +
      '<thead><tr style="background:#f9fafb;"><th style="padding:8px;text-align:left;">Danh mục chi (tuần)</th>' +
      '<th style="padding:8px;text-align:right;">Số tiền</th><th style="padding:8px;text-align:right;">Tỷ trọng</th></tr></thead>' +
      '<tbody>' + weekCatRows + '</tbody></table>' +
      '<h3 style="color:#0f766e;">2. So sánh tháng ' + curMonth + ' với ' + prevMonth + '</h3>' +
      '<table style="width:100%;border-collapse:collapse;font-size:13px;margin-bottom:20px;">' +
      '<thead><tr style="background:#f9fafb;"><th style="padding:8px;text-align:left;">Chỉ tiêu</th>' +
      '<th style="padding:8px;text-align:right;">' + prevMonth + '</th>' +
      '<th style="padding:8px;text-align:right;">' + curMonth + '</th></tr></thead><tbody>' +
      '<tr><td style="padding:8px;border-bottom:1px solid #eee;">Tổng thu</td>' +
      '<td style="padding:8px;border-bottom:1px solid #eee;text-align:right;">' + formatVND_(prevInc) + '</td>' +
      '<td style="padding:8px;border-bottom:1px solid #eee;text-align:right;color:#047857;font-weight:bold;">' + formatVND_(curInc) + '</td></tr>' +
      '<tr><td style="padding:8px;border-bottom:1px solid #eee;">Tổng chi</td>' +
      '<td style="padding:8px;border-bottom:1px solid #eee;text-align:right;">' + formatVND_(prevExp) + '</td>' +
      '<td style="padding:8px;border-bottom:1px solid #eee;text-align:right;color:#b91c1c;font-weight:bold;">' + formatVND_(curExp) + '</td></tr>' +
      '<tr><td style="padding:8px;border-bottom:1px solid #eee;"><strong>Tiết kiệm ròng</strong></td>' +
      '<td style="padding:8px;border-bottom:1px solid #eee;text-align:right;">' + formatVND_(prevInc - prevExp) + '</td>' +
      '<td style="padding:8px;border-bottom:1px solid #eee;text-align:right;font-weight:bold;">' + formatVND_(curInc - curExp) + '</td></tr>' +
      '<tr><td style="padding:8px;">Biến động chi so với tháng trước</td>' +
      '<td colspan="2" style="padding:8px;text-align:right;font-weight:bold;">' + expDiffPct + '</td></tr>' +
      '</tbody></table>' +
      '<h3 style="color:#0f766e;">3. Hạn mức tháng ' + curMonth + ' (sắp theo mức rủi ro)</h3>' +
      '<table style="width:100%;border-collapse:collapse;font-size:13px;margin-bottom:20px;">' +
      '<thead><tr style="background:#f9fafb;"><th style="padding:8px;text-align:left;">Danh mục</th>' +
      '<th style="padding:8px;text-align:right;">Đã chi</th><th style="padding:8px;text-align:right;">Hạn mức</th>' +
      '<th style="padding:8px;text-align:right;">Tỷ lệ</th></tr></thead><tbody>' + budgetRows + '</tbody></table>' +
      '<h3 style="color:#0f766e;">4. Dự báo thu Đi hát &amp; Đi dạy tuần tới (' + calForecast.rangeLabel + ')</h3>' +
      '<p style="font-size:12px;color:#4b5563;margin:0 0 10px;">Thực thu 7 ngày qua: Đi hát <strong>' +
      formatVND_(weekSing) + '</strong> • Đi dạy <strong>' + formatVND_(weekTeach) + '</strong></p>' +
      '<table style="width:100%;border-collapse:collapse;font-size:13px;margin-bottom:20px;">' +
      '<thead><tr style="background:#f9fafb;"><th style="padding:8px;text-align:left;">Ngày</th>' +
      '<th style="padding:8px;text-align:left;">Lịch trên Calendar</th><th style="padding:8px;text-align:left;">Nhóm</th>' +
      '<th style="padding:8px;text-align:right;">Số tiền</th></tr></thead><tbody>' + calForecast.rowsHtml + '</tbody></table>' +
      '<h3 style="color:#0f766e;">5. Sự kiện &amp; kế hoạch tuần tới</h3>' +
      '<table style="width:100%;border-collapse:collapse;font-size:13px;">' +
      '<thead><tr style="background:#f9fafb;"><th style="padding:8px;text-align:left;">Ngày</th>' +
      '<th style="padding:8px;text-align:left;">Sự kiện</th><th style="padding:8px;text-align:left;">Nhóm</th>' +
      '<th style="padding:8px;text-align:right;">Dự kiến</th></tr></thead><tbody>' + eventRows + '</tbody></table>' +
      '</div></div>'
  });
}

/* ========================================================================== */
/* 11. ĐỒNG BỘ GOOGLE CALENDAR CẢ THÁNG                                       */
/* ========================================================================== */

function getTargetCalendar_() {
  const calId = String(getConfig_().CalendarId || '').trim();
  if (calId) {
    const custom = CalendarApp.getCalendarById(calId);
    if (custom) return custom;
  }
  return CalendarApp.getDefaultCalendar();
}

function makeCalSyncHash_(calEventId, startSlot) {
  const raw = String(calEventId || '') + '|' + String(startSlot || '');
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, raw, Utilities.Charset.UTF_8);
  const hex = [];
  for (let i = 0; i < 6 && i < digest.length; i++) {
    hex.push(('0' + (digest[i] & 0xff).toString(16)).slice(-2));
  }
  return hex.join('').toUpperCase();
}

function parseLocalDate_(dateStr, hour, minute, second) {
  const parts = String(dateStr || '').split('-').map(Number);
  if (parts.length !== 3 || !parts[0]) return new Date();
  return new Date(parts[0], parts[1] - 1, parts[2], hour || 0, minute || 0, second || 0);
}

function createCalendarEventForSchedule_(info) {
  try {
    const cal = getTargetCalendar_();
    let calTitle = String(info.name || '').trim();
    if (info.category === 'Đi dạy' && !isTeachText_(calTitle)) calTitle = 'Dạy ' + calTitle;
    else if (info.category === 'Đi hát' && !isSingText_(calTitle) && !/\([^)]+\)/.test(calTitle)) {
      calTitle = 'Đi hát ' + calTitle;
    }

    const parenMatches = calTitle.match(/\(([^)]+)\)/g) || [];
    const hasAmount = parenMatches.some(p => parseAmountToken_(p.slice(1, -1)) > 0);
    if (info.amount > 0 && !hasAmount) calTitle += ' (' + formatShortVND_(info.amount) + ')';

    const desc = [
      'Danh mục: ' + (info.category || ''),
      info.amount > 0 ? ('Số tiền dự kiến: ' + formatVND_(info.amount)) : '',
      info.note || ''
    ].filter(Boolean).join('\n');

    let calEv, startSlot;
    if (info.startTime && /^\d{1,2}:\d{2}$/.test(String(info.startTime).trim())) {
      const st = String(info.startTime).trim().split(':').map(Number);
      const startDt = parseLocalDate_(info.date, st[0], st[1], 0);
      let endDt;
      if (info.endTime && /^\d{1,2}:\d{2}$/.test(String(info.endTime).trim())) {
        const et = String(info.endTime).trim().split(':').map(Number);
        endDt = parseLocalDate_(info.date, et[0], et[1], 0);
        if (endDt <= startDt) endDt = new Date(startDt.getTime() + 2 * 3600000);
      } else {
        endDt = new Date(startDt.getTime() + (info.category === 'Đi dạy' ? 1.5 : 2) * 3600000);
      }
      calEv = cal.createEvent(calTitle, startDt, endDt, { description: desc });
      startSlot = Utilities.formatDate(startDt, TIMEZONE, 'yyyyMMdd_HHmm');
    } else {
      calEv = cal.createAllDayEvent(calTitle, parseLocalDate_(info.date, 0, 0, 0), { description: desc });
      startSlot = info.date.replace(/-/g, '') + '_ALLDAY';
    }

    return { created: true, calTitle: calTitle, hash: makeCalSyncHash_(calEv.getId(), startSlot) };
  } catch (err) {
    return { created: false, warn: 'Chưa thể ghi lên Google Calendar (' + err.toString() + ')' };
  }
}

function parseCalendarIncomeEvent_(ev) {
  const title = String(ev.getTitle() || '').trim();
  if (!title) return { matched: false };
  const desc = String(ev.getDescription() || '').trim();
  const lowerTitle = title.toLowerCase();
  const combined = (title + ' ' + desc).toLowerCase();

  if (lowerTitle.indexOf('nhắc gia hạn') !== -1) return { matched: false };

  const isExplicitExpense =
    /(?:^|[\s,.;:()\-])(chi|chi tiêu|đóng tiền|trả tiền|mua sắm|mừng cưới|tiền nhà|tiền điện|khám bệnh|karaoke)(?=$|[\s,.;:()\-])/.test(lowerTitle) &&
    !/(cát xê|cát-xê|catxe|học phí|đi dạy|đi hát show)/.test(lowerTitle);
  if (isExplicitExpense) return { matched: false };

  let amount = 0, foundInParens = false;
  const parenMatches = title.match(/\(([^)]+)\)/g) || [];
  for (let i = parenMatches.length - 1; i >= 0; i--) {
    const parsed = parseAmountToken_(parenMatches[i].slice(1, -1));
    if (parsed > 0) { amount = parsed; foundInParens = true; break; }
  }

  const teachMatched = isTeachText_(combined);
  let evColor = '';
  try { evColor = String(ev.getColor() || ''); } catch (e) {}
  const isRed = evColor === '11' || evColor === '4' ||
    (CalendarApp.EventColor && (evColor === String(CalendarApp.EventColor.RED) ||
      evColor === String(CalendarApp.EventColor.FLAMINGO)));
  const singMatched = isSingText_(combined) || (isRed && !teachMatched);

  if (amount <= 0 && (teachMatched || singMatched)) {
    amount = parseExplicitCurrencyAmount_(title);
    if (amount <= 0 && desc) {
      const descParens = desc.match(/\(([^)]+)\)/g) || [];
      for (let j = descParens.length - 1; j >= 0; j--) {
        const p = parseAmountToken_(descParens[j].slice(1, -1));
        if (p > 0) { amount = p; break; }
      }
      if (amount <= 0) amount = parseExplicitCurrencyAmount_(desc);
    }
  }
  if (amount <= 0) return { matched: false };

  let category = '';
  if (teachMatched) category = 'Đi dạy';
  else if (singMatched || foundInParens) category = 'Đi hát';
  else return { matched: false };

  const isAllDay = ev.isAllDayEvent();
  const startTime = ev.getStartTime();
  const dateStr = formatDate_(startTime);
  const timeLabel = isAllDay ? '' : Utilities.formatDate(startTime, TIMEZONE, 'HH:mm');
  const startSlot = isAllDay ? (dateStr.replace(/-/g, '') + '_ALLDAY')
    : Utilities.formatDate(startTime, TIMEZONE, 'yyyyMMdd_HHmm');

  return {
    matched: true, calEventId: ev.getId(),
    hash: makeCalSyncHash_(ev.getId(), startSlot),
    title: title, category: category, amount: amount, isAllDay: isAllDay,
    startTime: startTime, endTime: ev.getEndTime(),
    date: dateStr, timeLabel: timeLabel
  };
}

function syncCalendarManual() {
  const sync = syncCalendarIncome_({ autoMode: false });
  try {
    if (!sync.ok) {
      SpreadsheetApp.getUi().alert('⚠️ Không thể đồng bộ Google Calendar:\n' + (sync.error || 'Chưa cấp quyền đọc Lịch.'));
      return;
    }
    SpreadsheetApp.getUi().alert(
      '✅ Đồng bộ lịch Đi hát cả tháng thành công!\n\n' +
      '• Khoảng quét: ' + sync.rangeFrom + ' → ' + sync.rangeTo + '\n' +
      '• Kế hoạch Đi hát tháng: ' + sync.plannedSingMonthCount + ' buổi (' + formatVND_(sync.plannedSingMonthAmount) + ')\n' +
      '• Đã chuyển sang thực thu: ' + sync.addedSingCount + ' buổi (+' + formatVND_(sync.addedSingAmount) + ')\n' +
      '• Còn sắp diễn ra: ' + sync.upcomingSingCount + ' buổi (+' + formatVND_(sync.upcomingSingAmount) + ')'
    );
  } catch (e) {}
}

function syncCalendarIncome_(options) {
  const opts = options || {};
  const autoMode = Boolean(opts.autoMode);
  const recordPast = opts.recordPast !== false;
  const syncUpcoming = opts.syncUpcoming !== false;
  const forceIncludeToday = Boolean(opts.forceIncludeToday);

  const summary = {
    ok: false, monthKey: '', calendarName: '', rangeFrom: '', rangeTo: '',
    scannedCount: 0, matchedCount: 0, addedCount: 0,
    addedSingCount: 0, addedSingAmount: 0, addedTotalAmount: 0,
    upcomingSyncedCount: 0, upcomingSingCount: 0, upcomingSingAmount: 0,
    plannedSingMonthCount: 0, plannedSingMonthAmount: 0,
    addedTransactions: []
  };

  try {
    const now = new Date();
    const todayStr = formatDate_(now);
    const currentHour = Number(Utilities.formatDate(now, TIMEZONE, 'H'));
    const props = PropertiesService.getScriptProperties();

    let rangeStart, rangeEnd;
    if (opts.fromDate && opts.toDate) {
      rangeStart = parseLocalDate_(opts.fromDate, 0, 0, 0);
      rangeEnd = parseLocalDate_(opts.toDate, 23, 59, 59);
      summary.monthKey = String(opts.fromDate).substring(0, 7);
    } else if (opts.month && /^\d{4}-\d{2}$/.test(String(opts.month).trim())) {
      const mp = String(opts.month).trim().split('-').map(Number);
      rangeStart = new Date(mp[0], mp[1] - 1, 1, 0, 0, 0);
      rangeEnd = new Date(mp[0], mp[1], 0, 23, 59, 59);
      summary.monthKey = String(opts.month).trim();
    } else {
      rangeStart = new Date(now.getFullYear(), now.getMonth(), 1, 0, 0, 0);
      rangeEnd = new Date(now.getFullYear(), now.getMonth() + 1, 0, 23, 59, 59);
      summary.monthKey = monthVN_();
    }

    const explicitCalId = String(getConfig_().CalendarId || '').trim();
    let calendars = [];
    if (explicitCalId) {
      calendars = [getTargetCalendar_()];
    } else {
      try { calendars = CalendarApp.getAllOwnedCalendars() || []; } catch (e) { calendars = []; }
      if (!calendars.length) calendars = [getTargetCalendar_()];
    }

    summary.calendarName = calendars.map(c => c.getName()).join(', ');
    summary.rangeFrom = formatDate_(rangeStart);
    summary.rangeTo = formatDate_(rangeEnd);

    const calEvents = [];
    calendars.forEach(c => {
      try { calEvents.push.apply(calEvents, c.getEvents(rangeStart, rangeEnd) || []); } catch (e) {}
    });
    summary.scannedCount = calEvents.length;

    const existingTxIds = getExistingTransactionIds_();
    const evSheet = ensureEventsSheet_();
    const evValues = evSheet.getDataRange().getValues();
    const skRowMap = {};
    for (let i = 1; i < evValues.length; i++) {
      const sid = String(evValues[i][0] || '').trim();
      if (sid) skRowMap[sid] = { rowIndex: i + 1, status: String(evValues[i][5] || 'Sắp diễn ra') };
    }

    let history = [];
    try {
      history = JSON.parse(props.getProperty('CAL_AUTO_SYNCED_V1') || '[]');
      if (!Array.isArray(history)) history = [];
    } catch (e) { history = []; }
    const historySet = {};
    history.forEach(k => { historySet[k] = true; });
    let historyChanged = false;

    calEvents.forEach(ev => {
      const parsed = parseCalendarIncomeEvent_(ev);
      if (!parsed.matched) return;
      summary.matchedCount++;
      if (parsed.category !== 'Đi hát') return;   // lịch Đi dạy quản lý riêng theo khoá

      const dateCompact = parsed.date.replace(/-/g, '');
      const txId = 'CAL-' + dateCompact + '-' + parsed.hash;
      const skId = 'CALSK-' + dateCompact + '-' + parsed.hash;
      const existingSk = skRowMap[skId];
      if (existingSk && existingSk.status === 'Đã hủy') return;

      const isCompleted = parsed.isAllDay
        ? (parsed.date < todayStr || (parsed.date === todayStr && (forceIncludeToday || (!autoMode && currentHour >= 21))))
        : (parsed.endTime.getTime() <= now.getTime() || (forceIncludeToday && parsed.date === todayStr));

      const targetStatus = (isCompleted || existingTxIds[txId]) ? 'Đã hoàn thành' : 'Sắp diễn ra';
      const skNote = parsed.timeLabel ? ('Google Calendar • ' + parsed.timeLabel) : 'Google Calendar';

      if (syncUpcoming || isCompleted) {
        if (existingSk) {
          evSheet.getRange(existingSk.rowIndex, 2, 1, 7).setValues([[
            parsed.date, parsed.title, 'Thu dự kiến', parsed.amount, targetStatus, skNote, parsed.category
          ]]);
          existingSk.status = targetStatus;
        } else {
          const nextRow = evSheet.getLastRow() + 1;
          evSheet.getRange(nextRow, 1, 1, 8).setValues([[
            skId, parsed.date, parsed.title, 'Thu dự kiến', parsed.amount, targetStatus, skNote, parsed.category
          ]]);
          skRowMap[skId] = { rowIndex: nextRow, status: targetStatus };
        }
        summary.plannedSingMonthCount++;
        summary.plannedSingMonthAmount += parsed.amount;
        if (targetStatus === 'Sắp diễn ra') {
          summary.upcomingSyncedCount++;
          summary.upcomingSingCount++;
          summary.upcomingSingAmount += parsed.amount;
        }
      }

      if (isCompleted && recordPast) {
        const already = Boolean(existingTxIds[txId]) || (autoMode && Boolean(historySet[txId]));
        if (!already) {
          const prefix = parsed.timeLabel ? ('[Lịch ' + parsed.timeLabel + '] ') : '[Lịch] ';
          const txRes = addTransaction_({
            id: txId, date: parsed.date, type: 'Thu nhập', category: parsed.category,
            amount: parsed.amount, note: prefix + parsed.title, source: 'Google Calendar'
          });
          existingTxIds[txId] = true;
          if (!historySet[txId]) { history.push(txId); historySet[txId] = true; historyChanged = true; }
          summary.addedCount++;
          summary.addedTotalAmount += parsed.amount;
          summary.addedSingCount++;
          summary.addedSingAmount += parsed.amount;
          summary.addedTransactions.push(txRes.transaction);
        }
      }
    });

    if (historyChanged) {
      if (history.length > 500) history = history.slice(-500);
      props.setProperty('CAL_AUTO_SYNCED_V1', JSON.stringify(history));
    }

    SpreadsheetApp.flush();
    invalidateDashboardCache_();
    summary.ok = true;
  } catch (err) {
    summary.ok = false;
    summary.error = err.toString();
  }
  return summary;
}

function scanNextWeekCalendarIncome_(refDate) {
  const result = { singTotal: 0, teachTotal: 0, grandTotal: 0, items: [], rangeLabel: '', rowsHtml: '' };
  try {
    const base = new Date(refDate.getFullYear(), refDate.getMonth(), refDate.getDate());
    const dow = base.getDay();
    const nextMon = new Date(base.getTime() + (dow === 0 ? 1 : (8 - dow)) * 86400000);
    const nextSunEnd = new Date(nextMon.getTime() + 6 * 86400000);
    nextSunEnd.setHours(23, 59, 59, 999);

    result.rangeLabel = formatDate_(nextMon) + ' đến ' + formatDate_(nextSunEnd);

    getTargetCalendar_().getEvents(nextMon, nextSunEnd).forEach(ev => {
      const parsed = parseCalendarIncomeEvent_(ev);
      if (!parsed.matched) return;
      if (parsed.category === 'Đi dạy') result.teachTotal += parsed.amount;
      else result.singTotal += parsed.amount;
      result.grandTotal += parsed.amount;
      result.items.push({
        date: parsed.date + (parsed.timeLabel ? (' ' + parsed.timeLabel) : ''),
        title: parsed.title, group: parsed.category, amount: parsed.amount
      });
    });

    result.rowsHtml = result.items.length
      ? result.items.map(it =>
          '<tr><td style="padding:8px;border-bottom:1px solid #eee;white-space:nowrap;">' + it.date + '</td>' +
          '<td style="padding:8px;border-bottom:1px solid #eee;">' + it.title + '</td>' +
          '<td style="padding:8px;border-bottom:1px solid #eee;">' + it.group + '</td>' +
          '<td style="padding:8px;border-bottom:1px solid #eee;text-align:right;font-weight:bold;color:#047857;">' +
          formatVND_(it.amount) + '</td></tr>').join('')
      : '<tr><td colspan="4" style="padding:10px;text-align:center;color:#6b7280;">Không có lịch Đi hát / Đi dạy có số tiền trong tuần tới.</td></tr>';
  } catch (err) {
    result.rowsHtml = '<tr><td colspan="4" style="padding:10px;text-align:center;color:#92400e;">Chưa cấp quyền đọc Google Calendar (chạy lại setupTriggers()).</td></tr>';
  }
  return result;
}