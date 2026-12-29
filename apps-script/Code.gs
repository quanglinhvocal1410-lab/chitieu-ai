/**
 * ============================================================================
 * QUẢN LÝ CHI TIÊU CÁ NHÂN - GOOGLE APPS SCRIPT BACKEND (Code.gs - v6)
 * ============================================================================
 * Tính năng:
 * 1. API RESTful (doGet / doPost) & google.script.run kết nối WebApp ChiTiêu AI v8.
 * 2. Đồng bộ lịch Đi hát cho NGUYÊN 1 THÁNG (từ ngày 01 đến ngày cuối tháng), không giới hạn 1 tuần.
 * 3. Khi qua ngày/giờ đi hát, tự động chuyển số tiền sang thực tế thu (GiaoDich),
 *    đồng thời VẪN GIỮ NGUYÊN số tiền kế hoạch trong tab KeHoach_SuKien để làm báo cáo tháng.
 * 4. Hỗ trợ điều chỉnh số tiền thực nhận (apiUpdateTransaction / update_transaction)
 *    khi show bị hủy hoặc chưa nhận được tiền (cho phép đặt về 0đ và chống đồng bộ ghi đè lại).
 * 5. Đọc & ghi cấu hình 2 chiều cho sheet Luong_PhanBo và Lương dự kiến tự custom.
 * 6. Cảnh báo vượt hạn mức và báo cáo tổng kết tuần qua Gmail.
 * ----------------------------------------------------------------------------
 * Bổ sung 2026-12-14 (giữ nguyên toàn bộ nghiệp vụ v6 ở trên):
 * 7. Tab mới TichLuy_DauTu + API apiAdd/Update/DeleteInvestment cho menu
 *    "Tích luỹ & Đầu tư" (vàng đã mua, chứng khoán dự kiến...).
 * 8. "Chốt vào Sổ" lịch dạy / hát chỉ ghi 1 giao dịch (mã CHOT-<id>), nguồn
 *    "Chốt sổ dạy nhạc" / "Chốt sổ đi hát", ngày = ngày buổi dạy.
 * 9. Email cảnh báo chi vượt 100% hạn mức BẬT mặc định (CanhBaoVuotHanMuc=TAT để tắt).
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
const DASHBOARD_CACHE_KEY = 'CHITIEU_DASHBOARD_FAST_V6B';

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

function invalidateDashboardCache_() {
  try {
    CacheService.getScriptCache().remove(DASHBOARD_CACHE_KEY);
  } catch (e) {}
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('💰 Quản Lý Chi Tiêu')
    .addItem('🔄 Đồng bộ Lịch Đi hát cả tháng ngay', 'syncCalendarManual')
    .addSeparator()
    .addItem('⚙️ Cài đặt lịch tự động (Đồng bộ Lịch + Cảnh báo 15p + Báo cáo tuần)', 'setupTriggers')
    .addItem('🚨 Kiểm tra hạn mức tháng này ngay', 'checkAllBudgetsManual')
    .addItem('📧 Gửi thử Báo cáo tuần & Sự kiện tuần tới ngay', 'sendWeeklyReport')
    .addToUi();
}

function setupTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => {
    const fn = t.getHandlerFunction();
    if (fn === 'sendWeeklyReport' || fn === 'onSheetChangeTrigger' || fn === 'checkBudgetsScheduled') {
      ScriptApp.deleteTrigger(t);
    }
  });

  try {
    getTargetCalendar_().getName();
  } catch (calErr) {
    Logger.log('Calendar auth check: ' + calErr);
  }

  ScriptApp.newTrigger('checkBudgetsScheduled')
    .timeBased()
    .everyMinutes(15)
    .create();

  ScriptApp.newTrigger('sendWeeklyReport')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.SUNDAY)
    .atHour(20)
    .create();

  ScriptApp.newTrigger('onSheetChangeTrigger')
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onChange()
    .create();

  try {
    SpreadsheetApp.getUi().alert(
      '✅ Đã cài đặt tự động thành công!\n' +
      '- Tự động đồng bộ lịch Đi hát cả tháng mỗi 15 phút (qua ngày tự chuyển sang Thực thu, vẫn giữ Kế hoạch tháng).\n' +
      '- Tự động rà soát hạn mức mỗi 15 phút và gửi email cảnh báo nếu vượt mức.\n' +
      '- Tự động gửi Báo cáo tuần vào 20:00 Chủ Nhật.'
    );
  } catch (e) {
    Logger.log('Triggers installed successfully.');
  }
}

/**
 * ============================================================================
 * 1. WEB APP & REST API ENDPOINTS (doGet / doPost)
 * ============================================================================
 */

function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  const action = params.action || '';

  if (action === 'data' || action === 'get_all' || action === 'reload') {
    if (!verifyApiKey_(params.key)) {
      return jsonResponse_({ status: 'error', message: 'Sai mã bảo mật API (ApiSecretKey).' });
    }
    const t0 = Date.now();
    const skipCache = action === 'reload' || params.fresh === '1' || params.fresh === 'true';
    const data = getFullDashboardData_({ skipCache: skipCache });
    return jsonResponse_({
      status: 'ok',
      elapsedMs: Date.now() - t0,
      serverTime: fastDateTimeVN_(new Date()),
      data: data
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
      data: getFullDashboardData_({ skipCache: true })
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
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Quản Lý Chi Tiêu Cá Nhân — ChiTiêu AI')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (err) {
    return jsonResponse_({
      status: 'ok',
      message: 'API Quản Lý Chi Tiêu đang hoạt động.'
    });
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

    if (action === 'add_transaction') {
      const added = addTransaction_(payload);
      return jsonResponse_({ status: 'ok', ...added, data: getFullDashboardData_({ skipCache: true }) });
    }

    if (action === 'update_transaction') {
      const updated = updateTransaction_(payload);
      return jsonResponse_({ status: updated.ok ? 'ok' : 'not_found', ...updated });
    }

    if (action === 'delete_transaction') {
      const deleted = deleteTransaction_(payload.id, payload.tx || payload);
      return jsonResponse_({
        status: deleted ? 'ok' : 'not_found',
        id: payload.id,
        data: deleted ? getFullDashboardData_({ skipCache: true }) : null
      });
    }

    if (action === 'update_budgets') {
      updateBudgets_(payload.budgets || [], payload.totalLimit);
      invalidateDashboardCache_();
      return jsonResponse_({ status: 'ok', message: 'Đã cập nhật hạn mức.' });
    }

    if (action === 'update_luong_phanbo') {
      const res = updateLuongPhanBo_(payload);
      return jsonResponse_({ status: 'ok', luongPhanBo: res, message: 'Đã cập nhật Luong_PhanBo & Lương dự kiến.' });
    }

    if (action === 'add_event') {
      const ev = addEvent_(payload);
      return jsonResponse_({ status: 'ok', event: ev, data: getFullDashboardData_({ skipCache: true }) });
    }

    if (action === 'update_event_status') {
      const ok = updateEventStatus_(payload.id, payload.status);
      return jsonResponse_({ status: ok ? 'ok' : 'not_found', id: payload.id });
    }

    if (action === 'delete_event') {
      const ok = deleteEvent_(payload.id);
      return jsonResponse_({ status: ok ? 'ok' : 'not_found', id: payload.id });
    }

    if (action === 'complete_event') {
      const doneRes = completeEventAndRecord_(payload);
      return jsonResponse_({
        status: doneRes.ok ? 'ok' : 'not_found',
        ...doneRes,
        data: doneRes.ok ? getFullDashboardData_({ skipCache: true }) : null
      });
    }

    if (action === 'reload') {
      const t0 = Date.now();
      let sync = null;
      if (payload.syncCalendar === true) {
        sync = syncCalendarIncome_(payload);
      }
      const data = getFullDashboardData_({ skipCache: true });
      return jsonResponse_({
        status: 'ok',
        elapsedMs: Date.now() - t0,
        serverTime: fastDateTimeVN_(new Date()),
        sync: sync,
        data: data
      });
    }

    if (action === 'add_investment') {
      return jsonResponse_({ status: 'ok', investment: addInvestment_(payload), data: getFullDashboardData_({ skipCache: true }) });
    }
    if (action === 'update_investment') {
      const ok = updateInvestment_(payload);
      return jsonResponse_({ status: ok ? 'ok' : 'not_found', id: payload.id });
    }
    if (action === 'delete_investment') {
      const ok = deleteInvestment_(payload.id);
      return jsonResponse_({ status: ok ? 'ok' : 'not_found', id: payload.id });
    }
    if (action === 'delete_investments') {
      const deletedCount = deleteInvestments_(payload.ids || []);
      return jsonResponse_({ status: 'ok', deletedCount: deletedCount, data: getFullDashboardData_({ skipCache: true }) });
    }

    if (action === 'sync_calendar') {
      const sync = syncCalendarIncome_(payload);
      return jsonResponse_({
        status: sync.ok ? 'ok' : 'error',
        sync: sync,
        data: getFullDashboardData_({ skipCache: true })
      });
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

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * ============================================================================
 * 2. NGHIỆP VỤ GHI / SỬA / XÓA GIAO DỊCH, HẠN MỨC & LUONG_PHANBO
 * ============================================================================
 */

function addTransaction_(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.TRANSACTIONS);
  const now = new Date();

  let tx = {
    date: payload.date || '',
    type: payload.type || '',
    category: payload.category || '',
    amount: Number(payload.amount || 0),
    note: payload.note || '',
    source: payload.source || 'WebApp'
  };

  if (payload.voiceText && (!tx.amount || !tx.date)) {
    const parsed = parseVoiceCommand_(payload.voiceText, now);
    tx.date = tx.date || parsed.date;
    tx.type = tx.type || parsed.type;
    tx.category = tx.category || parsed.category;
    tx.amount = tx.amount || parsed.amount;
    tx.note = tx.note || payload.voiceText;
    tx.source = payload.source || 'Voice API';
  }

  if (!tx.date) tx.date = formatDate_(now);
  if (!tx.type) tx.type = 'Chi tiêu';
  if (!tx.category) tx.category = tx.type === 'Thu nhập' ? 'Thu nhập khác' : 'Khác';
  if (!tx.amount || tx.amount <= 0) {
    throw new Error('Số tiền giao dịch phải lớn hơn 0.');
  }

  const nextRow = sheet.getLastRow() + 1;
  const dateCompact = tx.date.replace(/-/g, '');
  const id = payload.id || ('GD-' + dateCompact + '-' + String(nextRow - 1).padStart(3, '0'));
  const recordedAt = Utilities.formatDate(now, TIMEZONE, 'yyyy-MM-dd HH:mm:ss');

  sheet.getRange(nextRow, 1, 1, 9).setValues([[
    id,
    tx.date,
    recordedAt,
    '=IF(B' + nextRow + '="","",TEXT(B' + nextRow + ',"yyyy-mm"))',
    tx.type,
    tx.category,
    tx.amount,
    tx.note,
    tx.source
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
    transaction: { id, ...tx, month: monthKey, recordedAt },
    alert: alertInfo
  };
}

/**
 * Điều chỉnh số tiền thực nhận / ghi chú của một giao dịch đã ghi (hỗ trợ đặt = 0đ khi show hủy hoặc chưa nhận tiền).
 * Giữ nguyên mã ID (CAL-...) để đồng bộ tự động không ghi đè lại show đã điều chỉnh/hủy.
 */
function updateTransaction_(payload) {
  const id = payload && payload.id ? String(payload.id).trim() : '';
  if (!id) return { ok: false, message: 'Thiếu mã giao dịch.' };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.TRANSACTIONS);
  if (!sheet) return { ok: false, message: 'Không tìm thấy tab GiaoDich.' };

  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim() === id) {
      const rowIdx = i + 1;
      const newAmount = Math.max(0, Number(payload.amount !== undefined ? payload.amount : values[i][6]) || 0);
      let newNote = payload.note !== undefined ? String(payload.note).trim() : String(values[i][7] || '');
      if (payload.isCancelled && newNote.indexOf('Hủy show') === -1 && newNote.indexOf('Không nhận tiền') === -1) {
        newNote = (newNote ? newNote + ' • ' : '') + '[Hủy show / Không nhận tiền]';
      }

      sheet.getRange(rowIdx, 7).setValue(newAmount);
      sheet.getRange(rowIdx, 8).setValue(newNote);
      if (payload.category) {
        sheet.getRange(rowIdx, 6).setValue(String(payload.category));
      }
      if (payload.date) {
        sheet.getRange(rowIdx, 2).setValue(String(payload.date));
      }

      SpreadsheetApp.flush();
      invalidateDashboardCache_();

      const dateVal = payload.date ? String(payload.date) : fastDateVN_(values[i][1]);
      return {
        ok: true,
        transaction: {
          id: id,
          date: dateVal,
          month: dateVal.substring(0, 7),
          type: String(values[i][4] || 'Thu nhập'),
          category: payload.category ? String(payload.category) : String(values[i][5] || ''),
          amount: newAmount,
          note: newNote,
          source: String(values[i][8] || 'WebApp')
        }
      };
    }
  }
  return { ok: false, message: 'Không tìm thấy giao dịch cần điều chỉnh.' };
}

function deleteTransaction_(id, fallbackTx) {
  const targetId = String(id || '').trim();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.TRANSACTIONS);
  if (!sheet) return false;
  const values = sheet.getDataRange().getValues();

  if (targetId) {
    for (let i = values.length - 1; i >= 1; i--) {
      if (String(values[i][0] || '').trim() === targetId) {
        sheet.deleteRow(i + 1);
        SpreadsheetApp.flush();
        invalidateDashboardCache_();
        return true;
      }
    }
  }

  if (fallbackTx && fallbackTx.date && fallbackTx.amount !== undefined) {
    const fDate = String(fallbackTx.date || '').trim();
    const fType = String(fallbackTx.type || '').trim();
    const fCat = String(fallbackTx.category || '').trim();
    const fAmt = Number(fallbackTx.amount || 0);
    const fNote = String(fallbackTx.note || '').trim();
    for (let i = values.length - 1; i >= 1; i--) {
      const r = values[i];
      if (
        fastDateVN_(r[1]) === fDate &&
        String(r[4] || '').trim() === fType &&
        String(r[5] || '').trim() === fCat &&
        Number(r[6] || 0) === fAmt &&
        (!fNote || String(r[7] || '').trim() === fNote)
      ) {
        sheet.deleteRow(i + 1);
        SpreadsheetApp.flush();
        invalidateDashboardCache_();
        return true;
      }
    }
  }

  return false;
}

function updateBudgets_(budgets, totalLimit) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const budgetSheet = ss.getSheetByName(SHEET_NAMES.BUDGETS);
  const data = budgetSheet.getDataRange().getValues();
  const list = Array.isArray(budgets) ? budgets : [];

  const desiredMap = {};
  list.forEach(item => {
    const cat = String(item.category || '').trim();
    if (cat) desiredMap[cat] = item;
  });

  // Xóa các hạng mục không còn trong danh sách (từ dưới lên)
  for (let i = data.length - 1; i >= 1; i--) {
    const rowCat = String(data[i][0] || '').trim();
    if (!desiredMap[rowCat]) {
      budgetSheet.deleteRow(i + 1);
    }
  }

  // Cập nhật các hạng mục hiện có hoặc thêm mới nếu chưa tồn tại
  const afterData = budgetSheet.getDataRange().getValues();
  const existingRowMap = {};
  for (let i = 1; i < afterData.length; i++) {
    const rowCat = String(afterData[i][0] || '').trim();
    if (rowCat) existingRowMap[rowCat] = i + 1;
  }

  list.forEach(item => {
    const cat = String(item.category || '').trim();
    if (!cat) return;
    const rowIdx = existingRowMap[cat];
    if (rowIdx) {
      if (item.limit !== undefined) {
        budgetSheet.getRange(rowIdx, 2).setValue(Number(item.limit));
      }
      if (item.warnRatio !== undefined) {
        budgetSheet.getRange(rowIdx, 3).setValue(Number(item.warnRatio));
      }
    } else {
      budgetSheet.appendRow([
        cat,
        Number(item.limit || 0),
        item.warnRatio !== undefined ? Number(item.warnRatio) : 0.8
      ]);
    }
  });

  if (totalLimit !== undefined && Number(totalLimit) > 0) {
    upsertConfigValue_(ss, 'HanMucTongThang', Number(totalLimit), 'Tổng hạn mức chi tiêu tối đa mỗi tháng (VNĐ)');
  }
  invalidateDashboardCache_();
  SpreadsheetApp.flush();
}

function getLuongPhanBoData_(ssOpt) {
  const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
  const lpSheet = ss.getSheetByName(SHEET_NAMES.SALARY);
  const cfg = getConfig_(ss);

  const res = {
    baseSalary: 14000000,
    extraSalary: 3600000,
    customExpectedSalary: 17600000,
    allocations: []
  };

  if (lpSheet) {
    res.baseSalary = Number(lpSheet.getRange('C2').getValue()) || 0;
    res.extraSalary = Number(lpSheet.getRange('C3').getValue()) || 0;

    const lastRow = lpSheet.getLastRow();
    if (lastRow >= 10) {
      const rows = lpSheet.getRange(10, 1, lastRow - 9, 2).getValues();
      rows.forEach(r => {
        const cat = String(r[0] || '').trim();
        if (!cat) return;
        const upper = cat.toUpperCase();
        if (upper.indexOf('TỔNG') === 0 || upper.indexOf('SỐ DƯ') === 0) return;
        const rawPct = Number(r[1]) || 0;
        const pct = rawPct <= 1 ? Math.round(rawPct * 1000) / 10 : Math.round(rawPct * 10) / 10;
        res.allocations.push({ category: cat, pct: pct });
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
          const key = String(item.category || '').trim();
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
    upsertConfigValue_(
      ss,
      'LuongDuKienCustom',
      data.customExpectedSalary,
      'Mức lương dự kiến tự nhập trên WebApp (VNĐ)'
    );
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

function parseVoiceCommand_(text, refDate) {
  const lower = String(text || '').toLowerCase();
  const targetDate = new Date(refDate.getTime());

  const daysAgoMatch = lower.match(/(\d+)\s*(ngày|hôm)\s*trước/);
  const explicitDateMatch = lower.match(/(?:ngày\s*)?(\d{1,2})[\/\-](\d{1,2})(?:[\/\-](\d{2,4}))?/);

  if (lower.includes('hôm kia')) {
    targetDate.setDate(targetDate.getDate() - 2);
  } else if (lower.includes('hôm qua')) {
    targetDate.setDate(targetDate.getDate() - 1);
  } else if (daysAgoMatch) {
    targetDate.setDate(targetDate.getDate() - parseInt(daysAgoMatch[1], 10));
  } else if (explicitDateMatch) {
    const day = parseInt(explicitDateMatch[1], 10);
    const month = parseInt(explicitDateMatch[2], 10) - 1;
    let year = explicitDateMatch[3] ? parseInt(explicitDateMatch[3], 10) : targetDate.getFullYear();
    if (year < 100) year += 2000;
    targetDate.setFullYear(year, month, day);
  }

  let amount = 0;
  const trShort = lower.match(/(\d+)\s*(?:tr|triệu)\s*(\d+)/);
  const trDec = lower.match(/(\d+(?:[.,]\d+)?)\s*(?:tr|triệu)/);
  const kMatch = lower.match(/(\d+(?:[.,]\d+)?)\s*(?:k|nghìn|ngàn)/);
  const rawMatch = lower.match(/(\d{1,3}(?:[.,]\d{3})+|\d{4,})\s*(?:đ|vnd|vnđ|đồng)?/);

  if (trShort) {
    const whole = parseInt(trShort[1], 10);
    const fracStr = trShort[2];
    const frac = parseInt(fracStr, 10) / Math.pow(10, fracStr.length);
    amount = Math.round((whole + frac) * 1000000);
  } else if (trDec) {
    amount = Math.round(parseFloat(trDec[1].replace(',', '.')) * 1000000);
  } else if (kMatch) {
    amount = Math.round(parseFloat(kMatch[1].replace(',', '.')) * 1000);
  } else if (rawMatch) {
    amount = parseInt(rawMatch[1].replace(/[.,]/g, ''), 10);
  }

  let type = 'Chi tiêu';
  let category = 'Ăn uống, Skincare, Dịch vụ cá nhân, Giải trí';

  const hasExplicitExpense =
    /(?:^|[\s,.;:()\-])(chi|chi tiêu|trả tiền|mừng cưới|karaoke)(?=$|[\s,.;:()\-])/.test(lower) &&
    !/(?:^|[\s,.;:()\-])(thu|cát xê|cát-xê|catxe|nhận|học phí|đóng tiền)(?=$|[\s,.;:()\-])/.test(lower);

  if (
    !hasExplicitExpense &&
    (isTeachText_(lower) ||
      isSingText_(lower) ||
      /(?:^|[\s,.;:()\-])(lương|nhận lương|thưởng|hoa hồng|thu nhập|bán hàng|được cho|hoàn tiền|lãi|thu|đóng tiền)(?=$|[\s,.;:()\-])/.test(lower))
  ) {
    type = 'Thu nhập';
    if (isTeachText_(lower) || /đóng tiền/.test(lower)) category = 'Đi dạy';
    else if (isSingText_(lower)) category = 'Đi hát';
    else if (/lương/.test(lower)) category = 'Lương';
    else if (/thưởng|hoa hồng/.test(lower)) category = 'Thưởng';
    else category = 'Thu nhập khác';
  } else {
    if (/(xăng|grab|taxi|be|xe|vé máy bay|vé tàu|đi lại|bảo dưỡng xe|rửa xe)/.test(lower)) {
      category = 'Di chuyển';
    } else if (/(nhà|trọ|điện|nước|wifi|internet|mạng|rác|hóa đơn|chung cư|gửi xe|giặt)/.test(lower)) {
      category = 'Thuê nhà, Gửi xe,Giặt đồ';
    } else if (/(mua|quần|áo|giày|dép|shopee|lazada|tiki|du lịch|đồ dùng|điện tử)/.test(lower)) {
      category = 'Mua sắm, Du lịch';
    } else if (/(thuốc|khám|bệnh viện|bác sĩ|nha khoa|gym|thể thao|sức khỏe|bảo hiểm)/.test(lower)) {
      category = 'Sức khỏe';
    } else if (/(sách|học|khóa học|tiếng anh|tiếng trung|giáo dục)/.test(lower)) {
      category = 'Giáo dục & Phát triển';
    } else if (/(tình yêu|hẹn hò|người yêu|quà)/.test(lower)) {
      category = 'Tình yêu';
    } else if (/(đầu tư|chứng khoán|vàng|tiết kiệm)/.test(lower)) {
      category = 'Đầu tư';
    }
  }

  return {
    date: formatDate_(targetDate),
    type,
    category,
    amount
  };
}

function isTeachText_(text) {
  const s = String(text || '').toLowerCase();
  return /(?:^|[\s,.;:()\-/])(đi dạy|dạy học|dạy hát|dạy thanh nhạc|dạy vocal|dạy nhạc|dạy đàn|dạy piano|dạy guitar|dạy ca|dạy lớp|dạy bé|dạy hv|dạy học viên|dạy kèm|ca dạy|buổi dạy|học phí|học viên|hv|gia sư|lớp vocal|lớp thanh nhạc|lớp nhạc|dạy)(?=$|[\s,.;:()\-/])/.test(s);
}

function isSingText_(text) {
  const s = String(text || '').toLowerCase();
  if (/karaoke/.test(s) && !/(cát xê|cát-xê|catxe|đi hát show)/.test(s)) return false;
  return /(?:^|[\s,.;:()\-/])(đi hát|hát ở|hát tại|hát phòng trà|hát acoustic|hát show|hát tiệc|hát cưới|hát đám cưới|hát sự kiện|hát quán|hát lounge|hát pub|show|biểu diễn|cát xê|cát-xê|catxe|phòng trà|acoustic|đệm đàn)(?=$|[\s,.;:()\-/])/.test(s);
}

/**
 * ============================================================================
 * 3. CẢNH BÁO TỰ ĐỘNG QUA EMAIL KHI VƯỢT HẠN MỨC & ĐỒNG BỘ LỊCH ĐỊNH KỲ
 * ============================================================================
 */

function checkBudgetsScheduled() {
  const cfg = getConfig_();
  if (cfg.DongBoLichTuDong !== 'TAT') {
    try {
      syncCalendarIncome_({ autoMode: true });
    } catch (calErr) {
      Logger.log('Auto sync calendar skipped: ' + calErr);
    }
  }
  const monthKey = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM');
  ensureMonthRowExists_(monthKey);
  checkBudgetAndAlert_(null, monthKey, null, false);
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
      '• Tổng kế hoạch Đi hát tháng: ' + sync.plannedSingMonthCount + ' buổi (' + formatVND_(sync.plannedSingMonthAmount) + ')\n' +
      '• Đã tự động chuyển sang Thực thu (GiaoDich): ' + sync.addedSingCount + ' buổi mới (+' + formatVND_(sync.addedSingAmount) + ')\n' +
      '• Buổi sắp diễn ra còn lại: ' + sync.upcomingSingCount + ' buổi (+' + formatVND_(sync.upcomingSingAmount) + ')'
    );
  } catch (e) {}
}

function onSheetChangeTrigger() {
  invalidateDashboardCache_();
  const monthKey = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM');
  checkBudgetAndAlert_(null, monthKey, null, false);
}

function checkAllBudgetsManual() {
  const monthKey = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM');
  const res = checkBudgetAndAlert_(null, monthKey, null, true);
  try {
    SpreadsheetApp.getUi().alert(
      res.sent
        ? '🚨 Đã phát hiện vượt hạn mức và gửi email cảnh báo!'
        : '✅ Tất cả danh mục tháng ' + monthKey + ' hiện vẫn nằm trong hạn mức.'
    );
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
      spentByCategory[t.category] = (spentByCategory[t.category] || 0) + t.amount;
      totalSpentMonth += t.amount;
    }
  });

  const alerts = [];
  const props = PropertiesService.getScriptProperties();

  budgets.forEach(b => {
    if (focusCategory && b.category !== focusCategory) return;
    const spent = spentByCategory[b.category] || 0;
    if (b.limit > 0 && spent > b.limit) {
      const propKey = 'ALERT_' + monthKey + '_' + b.category;
      const lastAlertedSpent = Number(props.getProperty(propKey) || 0);
      if (forceSend || spent > lastAlertedSpent) {
        alerts.push({
          scope: 'Danh mục: ' + b.category,
          spent,
          limit: b.limit,
          over: spent - b.limit,
          pct: Math.round((spent / b.limit) * 100),
          propKey
        });
      }
    }
  });

  if (totalLimit > 0 && totalSpentMonth > totalLimit) {
    const propKey = 'ALERT_' + monthKey + '_TONG_THANG';
    const lastAlertedSpent = Number(props.getProperty(propKey) || 0);
    if (forceSend || totalSpentMonth > lastAlertedSpent) {
      alerts.push({
        scope: 'TỔNG CHI TIÊU THÁNG ' + monthKey,
        spent: totalSpentMonth,
        limit: totalLimit,
        over: totalSpentMonth - totalLimit,
        pct: Math.round((totalSpentMonth / totalLimit) * 100),
        propKey
      });
    }
  }

  if (alerts.length === 0) {
    return { sent: false, reason: 'Trong hạn mức' };
  }

  const rowsHtml = alerts.map(a =>
    '<tr>' +
    '<td style="padding:10px;border-bottom:1px solid #eee;"><strong>' + a.scope + '</strong></td>' +
    '<td style="padding:10px;border-bottom:1px solid #eee;text-align:right;color:#dc2626;font-weight:bold;">' + formatVND_(a.spent) + '</td>' +
    '<td style="padding:10px;border-bottom:1px solid #eee;text-align:right;">' + formatVND_(a.limit) + '</td>' +
    '<td style="padding:10px;border-bottom:1px solid #eee;text-align:right;color:#dc2626;">+' + formatVND_(a.over) + ' (' + a.pct + '%)</td>' +
    '</tr>'
  ).join('');

  const latestHtml = latestTx
    ? '<p style="background:#fef2f2;padding:12px;border-left:4px solid #dc2626;border-radius:4px;">' +
      '<strong>Giao dịch vừa ghi nhận:</strong> ' + latestTx.category + ' — <strong>' + formatVND_(latestTx.amount) + '</strong> ' +
      '(Ngày ' + latestTx.date + ')<br/><em>Ghi chú: ' + (latestTx.note || 'Không có') + '</em></p>'
    : '';

  const htmlBody =
    '<div style="font-family:Arial,sans-serif;max-width:620px;margin:auto;color:#1f2937;">' +
    '<div style="background:#dc2626;color:#fff;padding:18px 24px;border-radius:10px 10px 0 0;">' +
    '<h2 style="margin:0;font-size:20px;">🚨 Cảnh Báo Chi Tiêu Vượt Hạn Mức</h2>' +
    '<p style="margin:4px 0 0;opacity:0.9;font-size:13px;">Tháng ' + monthKey + ' • Hệ thống Quản Lý Chi Tiêu Cá Nhân</p>' +
    '</div>' +
    '<div style="border:1px solid #e5e7eb;border-top:none;padding:20px 24px;border-radius:0 0 10px 10px;">' +
    latestHtml +
    '<table style="width:100%;border-collapse:collapse;font-size:14px;margin-top:12px;">' +
    '<thead><tr style="background:#f9fafb;text-align:left;">' +
    '<th style="padding:10px;border-bottom:2px solid #e5e7eb;">Hạng mục</th>' +
    '<th style="padding:10px;border-bottom:2px solid #e5e7eb;text-align:right;">Đã chi</th>' +
    '<th style="padding:10px;border-bottom:2px solid #e5e7eb;text-align:right;">Hạn mức</th>' +
    '<th style="padding:10px;border-bottom:2px solid #e5e7eb;text-align:right;">Vượt mức</th>' +
    '</tr></thead><tbody>' + rowsHtml + '</tbody></table>' +
    '<p style="margin-top:18px;font-size:13px;color:#6b7280;">' +
    'Mở bảng dữ liệu: <a href="' + SpreadsheetApp.getActiveSpreadsheet().getUrl() + '">Google Sheet Quản Lý Chi Tiêu</a></p>' +
    '</div></div>';

  MailApp.sendEmail({
    to: email,
    subject: '🚨 [Cảnh báo chi tiêu] Bạn đã vượt hạn mức tháng ' + monthKey,
    htmlBody: htmlBody
  });

  alerts.forEach(a => props.setProperty(a.propKey, String(a.spent)));

  return { sent: true, alerts };
}

/**
 * ============================================================================
 * 4. BÁO CÁO TUẦN QUA EMAIL + SO SÁNH THÁNG + SỰ KIỆN TUẦN TỚI
 * ============================================================================
 */

function formatDateDDMMYYYY_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, TIMEZONE, 'dd/MM/yyyy');
  }
  const s = String(val || '').trim();
  if (!s) return '';
  const mFull = s.match(/^(\d{4})-(\d{2})-(\d{2})(.*)$/);
  if (mFull) return mFull[3] + '/' + mFull[2] + '/' + mFull[1] + mFull[4];
  const mMonth = s.match(/^(\d{4})-(\d{2})$/);
  if (mMonth) return mMonth[2] + '/' + mMonth[1];
  return s;
}

function sendWeeklyReport() {
  const config = getConfig_();
  if (config.BaoCaoTuan === 'TAT') return;

  const email = config.EmailNhanThongBao || Session.getActiveUser().getEmail();
  if (!email) return;

  const now = new Date();
  const weekAgo = new Date(now.getTime() - 6 * 24 * 60 * 60 * 1000);
  const nextWeekEnd = new Date(now.getTime() + 10 * 24 * 60 * 60 * 1000);
  const startStr = formatDate_(weekAgo);
  const endStr = formatDate_(now);
  const startVN = formatDateDDMMYYYY_(weekAgo);
  const endVN = formatDateDDMMYYYY_(now);
  const nextWeekEndStr = formatDate_(nextWeekEnd);

  const curMonth = Utilities.formatDate(now, TIMEZONE, 'yyyy-MM');
  const prevDate = new Date(now.getFullYear(), now.getMonth() - 1, 1);
  const prevMonth = Utilities.formatDate(prevDate, TIMEZONE, 'yyyy-MM');
  const curMonthVN = formatDateDDMMYYYY_(curMonth);
  const prevMonthVN = formatDateDDMMYYYY_(prevMonth);

  const transactions = getTransactions_();
  const budgets = getBudgets_();
  const upcomingEvents = getUpcomingEvents_(endStr, nextWeekEndStr);
  const calForecast = scanNextWeekCalendarIncome_(now);

  let weekExpense = 0;
  let weekIncome = 0;
  let weekSingIncome = 0;
  let weekTeachIncome = 0;
  const weekCatMap = {};

  const monthStats = {};
  [prevMonth, curMonth].forEach(m => {
    monthStats[m] = { income: 0, expense: 0 };
  });
  const curMonthCatMap = {};

  transactions.forEach(t => {
    if (t.date >= startStr && t.date <= endStr) {
      if (t.type === 'Chi tiêu') {
        weekExpense += t.amount;
        weekCatMap[t.category] = (weekCatMap[t.category] || 0) + t.amount;
      } else {
        weekIncome += t.amount;
        if (t.category === 'Đi hát') weekSingIncome += t.amount;
        if (t.category === 'Đi dạy') weekTeachIncome += t.amount;
      }
    }

    if (monthStats[t.month]) {
      if (t.type === 'Chi tiêu') {
        monthStats[t.month].expense += t.amount;
        if (t.month === curMonth) {
          curMonthCatMap[t.category] = (curMonthCatMap[t.category] || 0) + t.amount;
        }
      } else {
        monthStats[t.month].income += t.amount;
      }
    }
  });

  const curInc = monthStats[curMonth].income;
  const curExp = monthStats[curMonth].expense;
  const curNet = curInc - curExp;
  const prevInc = monthStats[prevMonth].income;
  const prevExp = monthStats[prevMonth].expense;
  const prevNet = prevInc - prevExp;

  const expDiffPct = prevExp > 0
    ? (((curExp - prevExp) / prevExp) * 100).toFixed(1) + '%'
    : 'Chưa có dữ liệu tháng trước';

  const weekCatRows = Object.keys(weekCatMap)
    .sort((a, b) => weekCatMap[b] - weekCatMap[a])
    .map(cat => {
      const pct = weekExpense > 0 ? Math.round((weekCatMap[cat] / weekExpense) * 100) : 0;
      return '<tr><td style="padding:8px;border-bottom:1px solid #eee;">' + cat + '</td>' +
        '<td style="padding:8px;border-bottom:1px solid #eee;text-align:right;font-weight:bold;">' + formatVND_(weekCatMap[cat]) + '</td>' +
        '<td style="padding:8px;border-bottom:1px solid #eee;text-align:right;color:#6b7280;">' + pct + '%</td></tr>';
    }).join('') || '<tr><td colspan="3" style="padding:10px;text-align:center;color:#6b7280;">Không có khoản chi nào trong 7 ngày qua.</td></tr>';

  const budgetRows = budgets.map(b => {
    const spent = curMonthCatMap[b.category] || 0;
    const pct = b.limit > 0 ? Math.round((spent / b.limit) * 100) : 0;
    const color = pct > 100 ? '#dc2626' : (pct >= 80 ? '#d97706' : '#059669');
    return '<tr><td style="padding:8px;border-bottom:1px solid #eee;">' + b.category + '</td>' +
      '<td style="padding:8px;border-bottom:1px solid #eee;text-align:right;">' + formatVND_(spent) + '</td>' +
      '<td style="padding:8px;border-bottom:1px solid #eee;text-align:right;">' + formatVND_(b.limit) + '</td>' +
      '<td style="padding:8px;border-bottom:1px solid #eee;text-align:right;font-weight:bold;color:' + color + ';">' + pct + '%</td></tr>';
  }).join('');

  const eventRows = upcomingEvents.map(ev => {
    const color = ev.type.indexOf('Thu') !== -1 ? '#059669' : (ev.type.indexOf('Chi') !== -1 ? '#dc2626' : '#374151');
    const amtStr = ev.amount > 0 ? formatVND_(ev.amount) : '-';
    return '<tr><td style="padding:8px;border-bottom:1px solid #eee;white-space:nowrap;">' + formatDateDDMMYYYY_(ev.date) + '</td>' +
      '<td style="padding:8px;border-bottom:1px solid #eee;"><strong>' + ev.name + '</strong>' + (ev.note ? '<br/><span style="color:#6b7280;font-size:12px;">' + ev.note + '</span>' : '') + '</td>' +
      '<td style="padding:8px;border-bottom:1px solid #eee;">' + ev.type + '</td>' +
      '<td style="padding:8px;border-bottom:1px solid #eee;text-align:right;font-weight:bold;color:' + color + ';">' + amtStr + '</td></tr>';
  }).join('') || '<tr><td colspan="4" style="padding:10px;text-align:center;color:#6b7280;">Chưa có sự kiện nào được ghi nhận cho tuần tới.</td></tr>';

  const htmlBody =
    '<div style="font-family:Arial,sans-serif;max-width:660px;margin:auto;color:#1f2937;">' +
    '<div style="background:#0f766e;color:#fff;padding:20px 24px;border-radius:10px 10px 0 0;">' +
    '<h2 style="margin:0;font-size:20px;">📊 Báo Cáo Chi Tiêu Tuần, So Sánh Tháng & Sự Kiện Tuần Tới</h2>' +
    '<p style="margin:4px 0 0;opacity:0.9;font-size:13px;">Kỳ báo cáo tuần: ' + startVN + ' đến ' + endVN + '</p>' +
    '</div>' +
    '<div style="border:1px solid #e5e7eb;border-top:none;padding:22px 24px;border-radius:0 0 10px 10px;">' +
    '<h3 style="margin-top:0;color:#0f766e;">1. Tổng kết 7 ngày qua</h3>' +
    '<table style="width:100%;border-collapse:collapse;margin-bottom:16px;"><tr>' +
    '<td style="width:50%;padding:12px;background:#ecfdf5;border-radius:8px;text-align:center;">' +
    '<div style="font-size:12px;color:#047857;">TỔNG THU TUẦN NÀY</div>' +
    '<div style="font-size:18px;font-weight:bold;color:#059669;margin-top:4px;">' + formatVND_(weekIncome) + '</div></td>' +
    '<td style="width:8px;"></td>' +
    '<td style="width:50%;padding:12px;background:#fef2f2;border-radius:8px;text-align:center;">' +
    '<div style="font-size:12px;color:#b91c1c;">TỔNG CHI TUẦN NÀY</div>' +
    '<div style="font-size:18px;font-weight:bold;color:#dc2626;margin-top:4px;">' + formatVND_(weekExpense) + '</div></td>' +
    '</tr></table>' +
    '<table style="width:100%;border-collapse:collapse;font-size:13px;margin-bottom:20px;">' +
    '<thead><tr style="background:#f9fafb;"><th style="padding:8px;text-align:left;">Danh mục chi (Tuần)</th>' +
    '<th style="padding:8px;text-align:right;">Số tiền</th><th style="padding:8px;text-align:right;">Tỷ trọng</th></tr></thead>' +
    '<tbody>' + weekCatRows + '</tbody></table>' +
    '<h3 style="color:#0f766e;">2. So sánh Thu - Chi hằng tháng (' + curMonthVN + ' vs ' + prevMonthVN + ')</h3>' +
    '<table style="width:100%;border-collapse:collapse;font-size:13px;margin-bottom:20px;">' +
    '<thead><tr style="background:#f9fafb;"><th style="padding:8px;text-align:left;">Chỉ tiêu</th>' +
    '<th style="padding:8px;text-align:right;">Tháng ' + prevMonthVN + '</th><th style="padding:8px;text-align:right;">Tháng ' + curMonthVN + '</th></tr></thead><tbody>' +
    '<tr><td style="padding:8px;border-bottom:1px solid #eee;">Tổng Thu</td><td style="padding:8px;border-bottom:1px solid #eee;text-align:right;">' + formatVND_(prevInc) + '</td><td style="padding:8px;border-bottom:1px solid #eee;text-align:right;color:#059669;font-weight:bold;">' + formatVND_(curInc) + '</td></tr>' +
    '<tr><td style="padding:8px;border-bottom:1px solid #eee;">Tổng Chi</td><td style="padding:8px;border-bottom:1px solid #eee;text-align:right;">' + formatVND_(prevExp) + '</td><td style="padding:8px;border-bottom:1px solid #eee;text-align:right;color:#dc2626;font-weight:bold;">' + formatVND_(curExp) + '</td></tr>' +
    '<tr><td style="padding:8px;border-bottom:1px solid #eee;"><strong>Chênh lệch (Tiết kiệm)</strong></td><td style="padding:8px;border-bottom:1px solid #eee;text-align:right;">' + formatVND_(prevNet) + '</td><td style="padding:8px;border-bottom:1px solid #eee;text-align:right;font-weight:bold;">' + formatVND_(curNet) + '</td></tr>' +
    '<tr><td style="padding:8px;">Biến động chi so với tháng trước</td><td colspan="2" style="padding:8px;text-align:right;font-weight:bold;">' + expDiffPct + '</td></tr>' +
    '</tbody></table>' +
    '<h3 style="color:#0f766e;">3. Tình hình hạn mức tháng ' + curMonthVN + '</h3>' +
    '<table style="width:100%;border-collapse:collapse;font-size:13px;margin-bottom:20px;">' +
    '<thead><tr style="background:#f9fafb;"><th style="padding:8px;text-align:left;">Danh mục</th>' +
    '<th style="padding:8px;text-align:right;">Đã chi</th><th style="padding:8px;text-align:right;">Hạn mức</th>' +
    '<th style="padding:8px;text-align:right;">Tỷ lệ</th></tr></thead><tbody>' + budgetRows + '</tbody></table>' +
    '<h3 style="color:#0f766e;">4. Dự báo Thu nhập Đi hát & Đi dạy tuần tới (' + calForecast.rangeLabel + ')</h3>' +
    '<p style="font-size:12px;color:#4b5563;margin:0 0 10px;">Thực thu 7 ngày qua: Đi hát <strong>' + formatVND_(weekSingIncome) + '</strong> • Đi dạy <strong>' + formatVND_(weekTeachIncome) + '</strong></p>' +
    '<table style="width:100%;border-collapse:collapse;font-size:13px;margin-bottom:20px;">' +
    '<thead><tr style="background:#f9fafb;"><th style="padding:8px;text-align:left;">Ngày</th><th style="padding:8px;text-align:left;">Lịch trên Calendar</th><th style="padding:8px;text-align:left;">Nhóm</th><th style="padding:8px;text-align:right;">Số tiền</th></tr></thead>' +
    '<tbody>' + calForecast.rowsHtml + '</tbody></table>' +
    '<h3 style="color:#0f766e;">5. Sự kiện & Kế hoạch tuần tới</h3>' +
    '<table style="width:100%;border-collapse:collapse;font-size:13px;">' +
    '<thead><tr style="background:#f9fafb;"><th style="padding:8px;text-align:left;">Ngày</th><th style="padding:8px;text-align:left;">Sự kiện</th><th style="padding:8px;text-align:left;">Loại</th><th style="padding:8px;text-align:right;">Dự kiến</th></tr></thead><tbody>' + eventRows + '</tbody></table>' +
    '</div></div>';

  MailApp.sendEmail({
    to: email,
    subject: '📊 Báo cáo chi tiêu tuần (' + startVN + ' - ' + endVN + ') & Kế hoạch tuần tới',
    htmlBody: htmlBody
  });
}

/**
 * ============================================================================
 * 5. HÀM HỖ TRỢ ĐỌC DỮ LIỆU & ĐỊNH DẠNG
 * ============================================================================
 */

function getFullDashboardData_(options) {
  const skipCache = Boolean(options && options.skipCache);
  const cache = CacheService.getScriptCache();

  if (!skipCache) {
    try {
      const cached = cache.get(DASHBOARD_CACHE_KEY);
      if (cached) return JSON.parse(cached);
    } catch (e) {}
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const snapshot = {
    transactions: getTransactions_(ss),
    events: getAllEvents_(ss),
    budgets: getBudgets_(ss),
    config: getConfig_(ss),
    luongPhanBo: getLuongPhanBoData_(ss),
    investments: getInvestments_(ss)
  };

  try {
    const raw = JSON.stringify(snapshot);
    if (raw.length < 95000) {
      cache.put(DASHBOARD_CACHE_KEY, raw, 120);
    }
  } catch (e) {}

  return snapshot;
}

function ensureEventsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAMES.EVENTS);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAMES.EVENTS);
    sheet.getRange(1, 1, 1, 8).setValues([[
      'ID', 'NgaySuKien', 'TenSuKien', 'Loai', 'SoTienDuKien', 'TrangThai', 'GhiChu', 'DanhMuc'
    ]]);
  } else if (sheet.getLastColumn() < 8) {
    const h8 = String(sheet.getRange(1, 8).getValue() || '').trim();
    if (!h8) sheet.getRange(1, 8).setValue('DanhMuc');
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
    const dateVal = fastDateVN_(r[1]);
    const name = String(r[2] || '');
    const type = String(r[3] || 'Sự kiện chung');
    const note = String(r[6] || '');
    const category = String(r[7] || '').trim() || inferEventCategory_(name, type, note);
    list.push({
      id: String(r[0] || ('SK-' + (i + 1))),
      date: dateVal,
      name: name,
      type: type,
      amount: Number(r[4] || 0),
      status: String(r[5] || 'Sắp diễn ra'),
      note: note,
      category: category
    });
  }
  return list;
}

function addEvent_(payload) {
  const sheet = ensureEventsSheet_();
  const dateStr = payload.date || formatDate_(new Date());
  const name = String(payload.name || '').trim();
  const type = payload.type || 'Sự kiện chung';
  const amount = Number(payload.amount || 0);
  const status = payload.status || 'Sắp diễn ra';
  let note = String(payload.note || '').trim();
  const category = String(payload.category || '').trim() || inferEventCategory_(name, type, note);

  let id = payload.id || '';
  let calendarCreated = false;
  let calendarWarn = '';

  const shouldPushCalendar =
    payload.syncToCalendar === true ||
    (payload.syncToCalendar !== false && (category === 'Đi hát' || category === 'Đi dạy') && !String(id).startsWith('CALSK-'));

  if (shouldPushCalendar && name) {
    const calRes = createCalendarEventForSchedule_({
      date: dateStr,
      startTime: payload.startTime || '',
      endTime: payload.endTime || '',
      name: name,
      category: category,
      amount: amount,
      note: note
    });
    if (calRes.created && calRes.hash) {
      id = 'CALSK-' + dateStr.replace(/-/g, '') + '-' + calRes.hash;
      calendarCreated = true;
      if (!note.includes('Google Calendar')) {
        note = note ? (note + ' • Đã tạo trên Google Calendar') : 'Đã tạo trên Google Calendar';
      }
    } else if (calRes.warn) {
      calendarWarn = calRes.warn;
    }
  }

  const nextRow = sheet.getLastRow() + 1;
  if (!id) {
    id = 'SK-' + dateStr.replace(/-/g, '') + '-' + String(nextRow - 1).padStart(3, '0');
  }

  sheet.getRange(nextRow, 1, 1, 8).setValues([[
    id,
    dateStr,
    name,
    type,
    amount,
    status,
    note,
    category
  ]]);
  invalidateDashboardCache_();

  return {
    id: id,
    date: dateStr,
    name: name,
    type: type,
    amount: amount,
    status: status,
    note: note,
    category: category,
    calendarCreated: calendarCreated,
    calendarWarn: calendarWarn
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
    if (String(values[i][0]) === id) {
      foundRow = i + 1;
      const r = values[i];
      const dateVal = fastDateVN_(r[1]);
      const name = String(r[2] || '');
      const type = String(r[3] || 'Sự kiện chung');
      const note = String(r[6] || '');
      ev = {
        id: id,
        date: dateVal,
        name: name,
        type: type,
        amount: Number(r[4] || 0),
        status: 'Đã hoàn thành',
        note: note,
        category: String(r[7] || '').trim() || inferEventCategory_(name, type, note)
      };
      break;
    }
  }

  if (foundRow === -1 || !ev) return { ok: false };
  sheet.getRange(foundRow, 6).setValue('Đã hoàn thành');
  invalidateDashboardCache_();

  let txResult = null;
  const isIncomeCat = ['Đi hát', 'Đi dạy', 'Lương', 'Thưởng', 'Thu nhập khác'].indexOf(ev.category) !== -1;
  if (ev.amount > 0 && (ev.type !== 'Sự kiện chung' || isIncomeCat)) {
    /* Mã giao dịch cố định theo lịch => bấm "Chốt vào Sổ" nhiều lần cũng chỉ ghi 1 dòng */
    const fromCal = id.indexOf('CALSK-') === 0;
    const txId = fromCal ? id.replace(/^CALSK-/, 'CAL-') : 'CHOT-' + id;
    const existingIds = getExistingTransactionIds_();
    if (!existingIds[txId]) {
      const isInc = ev.type.indexOf('Thu') !== -1 || (ev.type.indexOf('Chi') === -1 && isIncomeCat);
      const cat = ev.category || (isInc ? 'Thu nhập khác' : 'Khác');
      txResult = addTransaction_({
        id: txId,
        date: ev.date,
        type: isInc ? 'Thu nhập' : 'Chi tiêu',
        category: cat,
        amount: ev.amount,
        note: 'Chốt sổ: ' + ev.name,
        source: cat === 'Đi dạy' ? 'Chốt sổ dạy nhạc'
              : cat === 'Đi hát' ? 'Chốt sổ đi hát'
              : (fromCal ? 'Google Calendar' : 'Kế hoạch tháng')
      });
    }
  }

  return {
    ok: true,
    event: ev,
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

/* ===== TÍCH LUỸ & ĐẦU TƯ (tab TichLuy_DauTu) ===== */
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
    const existing = getExistingTransactionIds_();
    if (!existing['INV-' + id]) {
      transaction = addTransaction_({
        id: 'INV-' + id, date: date, type: 'Chi tiêu', category: 'Đầu tư', amount: amount,
        note: ('Tích luỹ: ' + (payload.assetType || '') + ' ' + (payload.name || '')).trim(),
        source: 'Tích luỹ & Đầu tư'
      }).transaction;
    }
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
    if (payload.date) sheet.getRange(i + 1, 2).setValue(String(payload.date));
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

function deleteInvestments_(ids) {
  const list = Array.isArray(ids) ? ids.map(String) : [];
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.INVEST);
  if (!sheet || !list.length) return 0;
  const idSet = {};
  list.forEach(x => { idSet[x] = true; });
  const values = sheet.getDataRange().getValues();
  let count = 0;
  for (let i = values.length - 1; i >= 1; i--) {
    if (idSet[String(values[i][0])]) {
      sheet.deleteRow(i + 1);
      count++;
    }
  }
  if (count > 0) invalidateDashboardCache_();
  return count;
}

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

function getUpcomingEvents_(fromDateStr, toDateStr) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.EVENTS);
  if (!sheet) return [];
  const values = sheet.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (!r[1] && !r[2]) continue;
    const dateVal = fastDateVN_(r[1]);
    const status = String(r[5] || 'Sắp diễn ra');
    if (status === 'Đã hủy') continue;
    if (dateVal >= fromDateStr && dateVal <= toDateStr) {
      const name = String(r[2] || '');
      const type = String(r[3] || 'Sự kiện chung');
      const note = String(r[6] || '');
      list.push({
        id: String(r[0] || ''),
        date: dateVal,
        name: name,
        type: type,
        amount: Number(r[4] || 0),
        status: status,
        note: note,
        category: String(r[7] || '').trim() || inferEventCategory_(name, type, note)
      });
    }
  }
  return list.sort((a, b) => a.date.localeCompare(b.date));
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
    const r = values[i];
    const cat = String(r[0] || '').trim();
    if (!cat || cat.toUpperCase().includes('TỔNG')) continue;
    list.push({
      category: cat,
      limit: Number(r[1] || 0),
      warnRatio: Number(r[2] || 0.8)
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

function ensureMonthRowExists_(monthKey) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.MONTHLY);
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim() === monthKey) return;
  }
  const lastRow = sheet.getLastRow();
  const isSummary = String(values[lastRow - 1][0]).toUpperCase().includes('TỔNG');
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

function verifyApiKey_(providedKey) {
  const cfg = getConfig_();
  const configured = String(cfg.ApiSecretKey || '').trim();
  if (!configured || configured === 'THAY_MA_BI_MAT_CUA_BAN') return true;
  return String(providedKey || '').trim() === configured;
}

function formatDate_(d) {
  return Utilities.formatDate(d, TIMEZONE, 'yyyy-MM-dd');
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
  if (n >= 1000) {
    return Math.round(n / 1000) + 'k';
  }
  return String(n);
}

/**
 * ============================================================================
 * 6. HÀM PUBLIC CHO GOOGLE.SCRIPT.RUN (KẾT NỐI TRỰC TIẾP Index.html)
 * ============================================================================
 */
function apiGetDashboardData() {
  const t0 = Date.now();
  const data = getFullDashboardData_({ skipCache: false });
  return { status: 'ok', elapsedMs: Date.now() - t0, serverTime: fastDateTimeVN_(new Date()), data: data };
}

function apiQuickReload(options) {
  const t0 = Date.now();
  const opts = options || {};
  let sync = null;
  if (opts.syncCalendar === true) {
    sync = syncCalendarIncome_(opts);
  }
  const data = getFullDashboardData_({ skipCache: true });
  return {
    status: 'ok',
    elapsedMs: Date.now() - t0,
    serverTime: fastDateTimeVN_(new Date()),
    sync: sync,
    data: data
  };
}

function apiAddTransaction(payload) {
  return { status: 'ok', ...addTransaction_(payload), data: getFullDashboardData_({ skipCache: true }) };
}

function apiUpdateTransaction(payload) {
  const res = updateTransaction_(payload || {});
  return { status: res.ok ? 'ok' : 'not_found', ...res, data: getFullDashboardData_({ skipCache: true }) };
}

function apiDeleteTransaction(id, fallbackTx) {
  const ok = deleteTransaction_(id, fallbackTx);
  return { status: ok ? 'ok' : 'not_found', id: id, data: ok ? getFullDashboardData_({ skipCache: true }) : null };
}

function apiAddEvent(payload) {
  return { status: 'ok', event: addEvent_(payload) };
}

function apiCompleteEvent(id) {
  const res = completeEventAndRecord_({ id: id });
  return { status: res.ok ? 'ok' : 'not_found', ...res, data: getFullDashboardData_({ skipCache: true }) };
}

function apiUpdateEventStatus(id, status) {
  return { status: updateEventStatus_(id, status) ? 'ok' : 'not_found', id: id };
}

function apiDeleteEvent(id) {
  return { status: deleteEvent_(id) ? 'ok' : 'not_found', id: id };
}

function apiUpdateBudgets(budgets, totalLimit) {
  updateBudgets_(budgets || [], totalLimit);
  invalidateDashboardCache_();
  return { status: 'ok', message: 'Đã cập nhật hạn mức.' };
}

function apiUpdateLuongPhanBo(payload) {
  const luongPhanBo = updateLuongPhanBo_(payload || {});
  return {
    status: 'ok',
    luongPhanBo: luongPhanBo,
    message: 'Đã lưu cấu hình Luong_PhanBo & Lương dự kiến.'
  };
}

function apiAddInvestment(payload) {
  try {
    return { status: 'ok', investment: addInvestment_(payload || {}), data: getFullDashboardData_({ skipCache: true }) };
  } catch (err) {
    return { status: 'error', message: err.toString() };
  }
}

function apiUpdateInvestment(payload) {
  return { status: updateInvestment_(payload || {}) ? 'ok' : 'not_found' };
}

function apiDeleteInvestment(id) {
  return { status: deleteInvestment_(id) ? 'ok' : 'not_found', id: id };
}

function apiSendWeeklyReport() {
  sendWeeklyReport();
  return { status: 'ok', message: 'Đã gửi báo cáo tuần.' };
}

function apiSyncCalendar(options) {
  const sync = syncCalendarIncome_(options || {});
  return { status: sync.ok ? 'ok' : 'error', sync: sync, data: getFullDashboardData_({ skipCache: true }) };
}

/**
 * ============================================================================
 * 7. ĐỒNG BỘ GOOGLE CALENDAR NGUYÊN 1 THÁNG (GIỮ KẾ HOẠCH THÁNG + TỰ CHUYỂN THỰC THU)
 * ============================================================================
 */

function getTargetCalendar_() {
  const cfg = getConfig_();
  const calId = String(cfg.CalendarId || '').trim();
  if (calId) {
    const customCal = CalendarApp.getCalendarById(calId);
    if (customCal) return customCal;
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
    if (info.category === 'Đi dạy' && !isTeachText_(calTitle)) {
      calTitle = 'Dạy ' + calTitle;
    } else if (info.category === 'Đi hát' && !isSingText_(calTitle) && !/\([^)]+\)/.test(calTitle)) {
      calTitle = 'Đi hát ' + calTitle;
    }

    const parenMatches = calTitle.match(/\(([^)]+)\)/g) || [];
    const hasAmountInParens = parenMatches.some(p => parseAmountToken_(p.slice(1, -1)) > 0);
    if (info.amount > 0 && !hasAmountInParens) {
      calTitle = calTitle + ' (' + formatShortVND_(info.amount) + ')';
    }

    const desc = [
      'Danh mục: ' + (info.category || ''),
      info.amount > 0 ? ('Số tiền dự kiến: ' + formatVND_(info.amount)) : '',
      info.note || ''
    ].filter(Boolean).join('\n');

    let calEv = null;
    let startSlot = '';

    if (info.startTime && /^\d{1,2}:\d{2}$/.test(String(info.startTime).trim())) {
      const stParts = String(info.startTime).trim().split(':').map(Number);
      const startDt = parseLocalDate_(info.date, stParts[0], stParts[1], 0);
      let endDt;
      if (info.endTime && /^\d{1,2}:\d{2}$/.test(String(info.endTime).trim())) {
        const etParts = String(info.endTime).trim().split(':').map(Number);
        endDt = parseLocalDate_(info.date, etParts[0], etParts[1], 0);
        if (endDt <= startDt) endDt = new Date(startDt.getTime() + 2 * 3600000);
      } else {
        const durationHours = info.category === 'Đi dạy' ? 1.5 : 2;
        endDt = new Date(startDt.getTime() + durationHours * 3600000);
      }
      calEv = cal.createEvent(calTitle, startDt, endDt, { description: desc });
      startSlot = Utilities.formatDate(startDt, TIMEZONE, 'yyyyMMdd_HHmm');
    } else {
      const dayDt = parseLocalDate_(info.date, 0, 0, 0);
      calEv = cal.createAllDayEvent(calTitle, dayDt, { description: desc });
      startSlot = info.date.replace(/-/g, '') + '_ALLDAY';
    }

    return {
      created: true,
      calTitle: calTitle,
      hash: makeCalSyncHash_(calEv.getId(), startSlot)
    };
  } catch (err) {
    return {
      created: false,
      warn: 'Chưa thể ghi lên Google Calendar (' + err.toString() + ')'
    };
  }
}

function parseCalendarIncomeEvent_(ev) {
  const title = String(ev.getTitle() || '').trim();
  if (!title) return { matched: false };
  const desc = String(ev.getDescription() || '').trim();
  const lowerTitle = title.toLowerCase();
  const combinedLower = (title + ' ' + desc).toLowerCase();

  if (lowerTitle.indexOf('nhắc gia hạn') !== -1) return { matched: false };

  const isExplicitExpense =
    /(?:^|[\s,.;:()\-])(chi|chi tiêu|đóng tiền|trả tiền|mua sắm|mừng cưới|tiền nhà|tiền điện|khám bệnh|karaoke)(?=$|[\s,.;:()\-])/.test(lowerTitle) &&
    !/(cát xê|cát-xê|catxe|học phí|đi dạy|đi hát show)/.test(lowerTitle);

  if (isExplicitExpense) return { matched: false };

  let amount = 0;
  let foundInTitleParens = false;

  const parenMatches = title.match(/\(([^)]+)\)/g) || [];
  for (let i = parenMatches.length - 1; i >= 0; i--) {
    const inside = parenMatches[i].slice(1, -1);
    const parsedAmt = parseAmountToken_(inside);
    if (parsedAmt > 0) {
      amount = parsedAmt;
      foundInTitleParens = true;
      break;
    }
  }

  const teachMatched = isTeachText_(combinedLower);
  let evColor = '';
  try {
    evColor = String(ev.getColor() || '');
  } catch (e) {}
  const isRedCalendarColor =
    evColor === '11' ||
    evColor === '4' ||
    (CalendarApp.EventColor && (
      evColor === String(CalendarApp.EventColor.RED) ||
      evColor === String(CalendarApp.EventColor.FLAMINGO)
    ));
  const singMatched = isSingText_(combinedLower) || (isRedCalendarColor && !teachMatched);

  if (amount <= 0 && (teachMatched || singMatched)) {
    amount = parseExplicitCurrencyAmount_(title);
    if (amount <= 0 && desc) {
      const descParens = desc.match(/\(([^)]+)\)/g) || [];
      for (let j = descParens.length - 1; j >= 0; j--) {
        const pAmt = parseAmountToken_(descParens[j].slice(1, -1));
        if (pAmt > 0) { amount = pAmt; break; }
      }
      if (amount <= 0) amount = parseExplicitCurrencyAmount_(desc);
    }
  }

  if (amount <= 0) return { matched: false };

  let category = '';
  if (teachMatched) {
    category = 'Đi dạy';
  } else if (singMatched || foundInTitleParens) {
    category = 'Đi hát';
  } else {
    return { matched: false };
  }

  const isAllDay = ev.isAllDayEvent();
  const startTime = ev.getStartTime();
  const endTime = ev.getEndTime();
  const dateStr = formatDate_(startTime);
  const timeLabel = isAllDay ? '' : Utilities.formatDate(startTime, TIMEZONE, 'HH:mm');
  const startSlot = isAllDay
    ? (dateStr.replace(/-/g, '') + '_ALLDAY')
    : Utilities.formatDate(startTime, TIMEZONE, 'yyyyMMdd_HHmm');

  return {
    matched: true,
    calEventId: ev.getId(),
    hash: makeCalSyncHash_(ev.getId(), startSlot),
    title: title,
    category: category,
    amount: amount,
    isAllDay: isAllDay,
    startTime: startTime,
    endTime: endTime,
    date: dateStr,
    timeLabel: timeLabel
  };
}

function parseExplicitCurrencyAmount_(text) {
  const s = String(text || '').toLowerCase();
  const trShort = s.match(/(\d+)\s*(?:tr|triệu)\s*(\d+)/);
  const trDec = s.match(/(\d+(?:[.,]\d+)?)\s*(?:tr|triệu)(?=$|[\s,.;:()\-])/);
  const kMatch = s.match(/(\d+(?:[.,]\d+)?)\s*(?:k|nghìn|ngàn)(?=$|[\s,.;:()\-])/);
  const dotVnd = s.match(/(\d{1,3}(?:[.,]\d{3})+)\s*(?:đ|vnd|vnđ|đồng)?/);
  const explicitVnd = s.match(/(\d{4,})\s*(?:đ|vnd|vnđ|đồng)(?=$|[\s,.;:()\-])/);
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

/**
 * Đồng bộ Google Calendar NGUYÊN 1 THÁNG:
 * - Mặc định quét từ ngày 01 đến ngày cuối của tháng đang chọn (hoặc tháng hiện tại).
 * - Không khóa giới hạn 1 tuần; chống trùng tuyệt đối bằng mã hash CAL- / CALSK-.
 * - Luôn giữ nguyên số kế hoạch Đi hát của cả tháng trong KeHoach_SuKien để làm báo cáo tháng.
 * - Khi qua ngày/giờ đi hát, tự động chuyển sang thực tế thu trong GiaoDich.
 */
function syncCalendarIncome_(options) {
  const opts = options || {};
  const autoMode = Boolean(opts.autoMode);
  const recordPast = opts.recordPast !== false;
  const syncUpcoming = opts.syncUpcoming !== false;
  const forceIncludeToday = Boolean(opts.forceIncludeToday);

  const summary = {
    ok: false,
    alreadySynced: false,
    monthKey: '',
    calendarName: '',
    rangeFrom: '',
    rangeTo: '',
    scannedCount: 0,
    matchedCount: 0,
    addedCount: 0,
    addedSingCount: 0,
    addedSingAmount: 0,
    addedTeachCount: 0,
    addedTeachAmount: 0,
    addedTotalAmount: 0,
    upcomingSyncedCount: 0,
    upcomingSingCount: 0,
    upcomingSingAmount: 0,
    plannedSingMonthCount: 0,
    plannedSingMonthAmount: 0,
    removedPastCount: 0,
    upcomingTeachCount: 0,
    upcomingTeachAmount: 0,
    addedTransactions: []
  };

  try {
    const now = new Date();
    const todayStr = formatDate_(now);
    const curMonthStr = Utilities.formatDate(now, TIMEZONE, 'yyyy-MM');
    const currentHour = Number(Utilities.formatDate(now, TIMEZONE, 'H'));
    const props = PropertiesService.getScriptProperties();

    let rangeStart;
    let rangeEnd;
    if (opts.fromDate && opts.toDate) {
      rangeStart = parseLocalDate_(opts.fromDate, 0, 0, 0);
      rangeEnd = parseLocalDate_(opts.toDate, 23, 59, 59);
      summary.monthKey = String(opts.fromDate).substring(0, 7);
    } else if (opts.month && /^\d{4}-\d{2}$/.test(String(opts.month).trim())) {
      const mStr = String(opts.month).trim();
      const mp = mStr.split('-').map(Number);
      rangeStart = new Date(mp[0], mp[1] - 1, 1, 0, 0, 0);
      rangeEnd = new Date(mp[0], mp[1], 0, 23, 59, 59);
      summary.monthKey = mStr;
    } else {
      rangeStart = new Date(now.getFullYear(), now.getMonth(), 1, 0, 0, 0);
      rangeEnd = new Date(now.getFullYear(), now.getMonth() + 1, 0, 23, 59, 59);
      summary.monthKey = curMonthStr;
    }

    const cfg = getConfig_();
    const explicitCalId = String(cfg.CalendarId || '').trim();
    let calendarsToScan = [];
    if (explicitCalId) {
      calendarsToScan = [getTargetCalendar_()];
    } else {
      try {
        calendarsToScan = CalendarApp.getAllOwnedCalendars() || [];
      } catch (e) {
        calendarsToScan = [];
      }
      if (!calendarsToScan.length) {
        calendarsToScan = [getTargetCalendar_()];
      }
    }

    summary.calendarName = calendarsToScan.map(c => c.getName()).join(', ');
    summary.rangeFrom = formatDate_(rangeStart);
    summary.rangeTo = formatDate_(rangeEnd);

    const calEvents = [];
    calendarsToScan.forEach(c => {
      try {
        calEvents.push.apply(calEvents, c.getEvents(rangeStart, rangeEnd) || []);
      } catch (e) {}
    });
    summary.scannedCount = calEvents.length;

    const existingTxIds = getExistingTransactionIds_();
    const evSheet = ensureEventsSheet_();
    let evValues = evSheet.getDataRange().getValues();

    const skRowMap = {};
    for (let i = 1; i < evValues.length; i++) {
      const sid = String(evValues[i][0] || '').trim();
      if (sid) {
        skRowMap[sid] = {
          rowIndex: i + 1,
          status: String(evValues[i][5] || 'Sắp diễn ra')
        };
      }
    }

    let syncedHistory = [];
    try {
      syncedHistory = JSON.parse(props.getProperty('CAL_AUTO_SYNCED_V1') || '[]');
      if (!Array.isArray(syncedHistory)) syncedHistory = [];
    } catch (e) {
      syncedHistory = [];
    }
    const syncedHistorySet = {};
    syncedHistory.forEach(k => { syncedHistorySet[k] = true; });
    let historyChanged = false;

    calEvents.forEach(ev => {
      const parsed = parseCalendarIncomeEvent_(ev);
      if (!parsed.matched) return;
      summary.matchedCount++;

      // Chỉ đồng bộ lịch Đi hát từ Calendar (lịch Đi dạy quản lý riêng theo khóa & xác nhận đóng tiền)
      if (parsed.category !== 'Đi hát') return;

      const dateCompact = parsed.date.replace(/-/g, '');
      const txId = 'CAL-' + dateCompact + '-' + parsed.hash;
      const skId = 'CALSK-' + dateCompact + '-' + parsed.hash;
      const existingSk = skRowMap[skId];

      if (existingSk && existingSk.status === 'Đã hủy') {
        return;
      }

      // Chỉ đánh dấu Đã hoàn thành nếu người dùng đã tự Chốt vào Sổ (có txId trong GiaoDich hoặc đã lưu Đã hoàn thành)
      const isAlreadySettled = Boolean(existingTxIds[txId]) || Boolean(existingSk && existingSk.status === 'Đã hoàn thành');
      const targetStatus = isAlreadySettled ? 'Đã hoàn thành' : 'Sắp diễn ra';
      const skNote = parsed.timeLabel ? ('Google Calendar • ' + parsed.timeLabel) : 'Google Calendar';

      // 1. Lưu/cập nhật toàn bộ lịch dự kiến từ ngày 1 đến cuối tháng trong KeHoach_SuKien
      //    Giữ riêng lịch dự kiến để người dùng tự bấm "+ Chốt vào Sổ" khi nhận tiền hoặc "Huỷ show".
      const keepInSchedule = Boolean(syncUpcoming || isAlreadySettled || parsed.date);
      if (keepInSchedule) {
        if (existingSk) {
          evSheet.getRange(existingSk.rowIndex, 2, 1, 7).setValues([[
            parsed.date,
            parsed.title,
            'Thu dự kiến',
            parsed.amount,
            targetStatus,
            skNote,
            parsed.category
          ]]);
          existingSk.status = targetStatus;
        } else {
          const nextSkRow = evSheet.getLastRow() + 1;
          evSheet.getRange(nextSkRow, 1, 1, 8).setValues([[
            skId,
            parsed.date,
            parsed.title,
            'Thu dự kiến',
            parsed.amount,
            targetStatus,
            skNote,
            parsed.category
          ]]);
          skRowMap[skId] = { rowIndex: nextSkRow, status: targetStatus };
        }

        summary.plannedSingMonthCount++;
        if (targetStatus === 'Sắp diễn ra') {
          summary.plannedSingMonthAmount += parsed.amount;
          summary.upcomingSyncedCount++;
          summary.upcomingSingCount++;
          summary.upcomingSingAmount += parsed.amount;
        }
      }
    });

    if (historyChanged) {
      if (syncedHistory.length > 500) {
        syncedHistory = syncedHistory.slice(-500);
      }
      props.setProperty('CAL_AUTO_SYNCED_V1', JSON.stringify(syncedHistory));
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
    const daysToNextMon = dow === 0 ? 1 : (8 - dow);
    const nextMon = new Date(base.getTime() + daysToNextMon * 86400000);
    const nextSunEnd = new Date(nextMon.getTime() + 6 * 86400000);
    nextSunEnd.setHours(23, 59, 59, 999);

    result.rangeLabel = formatDateDDMMYYYY_(nextMon) + ' đến ' + formatDateDDMMYYYY_(nextSunEnd);
    const events = getTargetCalendar_().getEvents(nextMon, nextSunEnd);

    events.forEach(ev => {
      const parsed = parseCalendarIncomeEvent_(ev);
      if (!parsed.matched) return;

      if (parsed.category === 'Đi dạy') result.teachTotal += parsed.amount;
      else result.singTotal += parsed.amount;
      result.grandTotal += parsed.amount;

      result.items.push({
        date: formatDateDDMMYYYY_(parsed.date) + (parsed.timeLabel ? (' ' + parsed.timeLabel) : ''),
        title: parsed.title,
        group: parsed.category,
        amount: parsed.amount
      });
    });

    result.rowsHtml = result.items.length
      ? result.items.map(it =>
          '<tr><td style="padding:8px;border-bottom:1px solid #eee;white-space:nowrap;">' + it.date + '</td>' +
          '<td style="padding:8px;border-bottom:1px solid #eee;">' + it.title + '</td>' +
          '<td style="padding:8px;border-bottom:1px solid #eee;">' + it.group + '</td>' +
          '<td style="padding:8px;border-bottom:1px solid #eee;text-align:right;font-weight:bold;color:#059669;">' + formatVND_(it.amount) + '</td></tr>'
        ).join('')
      : '<tr><td colspan="4" style="padding:10px;text-align:center;color:#6b7280;">Không tìm thấy lịch Đi hát / Đi dạy có số tiền trong tuần tới.</td></tr>';
  } catch (err) {
    result.rowsHtml = '<tr><td colspan="4" style="padding:10px;text-align:center;color:#d97706;">Chưa cấp quyền đọc Google Calendar (hãy chạy lại setupTriggers() trong Apps Script).</td></tr>';
  }
  return result;
}

function parseAmountToken_(raw) {
  const s = String(raw || '').toLowerCase().trim();
  const trShort = s.match(/(\d+)\s*(?:tr|triệu)\s*(\d+)/);
  const trDec = s.match(/(\d+(?:[.,]\d+)?)\s*(?:tr|triệu)/);
  const kMatch = s.match(/(\d+(?:[.,]\d+)?)\s*(?:k|nghìn|ngàn)/);
  const rawMatch = s.match(/(\d{1,3}(?:[.,]\d{3})+|\d{5,})/);
  const shortKMatch = s.match(/^(\d{2,4})$/);
  if (trShort) {
    const whole = parseInt(trShort[1], 10);
    const frac = parseInt(trShort[2], 10) / Math.pow(10, trShort[2].length);
    return Math.round((whole + frac) * 1000000);
  }
  if (trDec) return Math.round(parseFloat(trDec[1].replace(',', '.')) * 1000000);
  if (kMatch) return Math.round(parseFloat(kMatch[1].replace(',', '.')) * 1000);
  if (rawMatch) return parseInt(rawMatch[1].replace(/[.,]/g, ''), 10);
  if (shortKMatch) {
    const num = parseInt(shortKMatch[1], 10);
    if (num >= 50 && !(num >= 2020 && num <= 2035)) {
      return num * 1000;
    }
  }
  return 0;
}