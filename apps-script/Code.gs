/**
 * ============================================================================
 * QUẢN LÝ CHI TIÊU CÁ NHÂN - GOOGLE APPS SCRIPT BACKEND (Code.gs)
 * ============================================================================
 * Tính năng:
 * 1. API RESTful (doGet / doPost) kết nối WebApp cá nhân.
 * 2. Bộ phân tích ngôn ngữ tự nhiên tiếng Việt (hiểu "ngày hôm qua ăn 210k", "1tr5"...).
 * 3. Tự động gửi email cảnh báo khi chi tiêu vượt hạn mức danh mục hoặc tổng tháng
 *    (hỗ trợ cả khi ghi qua WebApp lẫn khi Gemini Voice ghi thẳng vào Google Sheet).
 * 4. Tự động gửi báo cáo tổng kết hằng tuần qua Gmail kèm:
 *    - Tổng kết 7 ngày qua
 *    - So sánh thu chi hằng tháng
 *    - Tình hình hạn mức tháng hiện tại
 *    - Lịch sự kiện & dự kiến thu chi tuần tới (từ tab KeHoach_SuKien)
 * ============================================================================
 */

const SHEET_NAMES = {
  TRANSACTIONS: 'GiaoDich',
  BUDGETS: 'HanMuc',
  MONTHLY: 'TongHop_Thang',
  CONFIG: 'CauHinh',
  EVENTS: 'KeHoach_SuKien'
};

const TIMEZONE = 'Asia/Ho_Chi_Minh';

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('💰 Quản Lý Chi Tiêu')
    .addItem('⚙️ Cài đặt lịch tự động (Cảnh báo 15 phút + Báo cáo tuần)', 'setupTriggers')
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
      '- Tự động rà soát hạn mức mỗi 15 phút và gửi email cảnh báo nếu vượt mức.\n' +
      '- Tự động gửi Báo cáo tuần + So sánh tháng + Sự kiện tuần tới vào 20:00 Chủ Nhật.'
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

  if (action === 'data' || action === 'get_all') {
    if (!verifyApiKey_(params.key)) {
      return jsonResponse_({ status: 'error', message: 'Sai mã bảo mật API (ApiSecretKey).' });
    }
    return jsonResponse_({
      status: 'ok',
      data: getFullDashboardData_()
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
      .setTitle('Quản Lý Chi Tiêu Cá Nhân')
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
      const result = addTransaction_(payload);
      return jsonResponse_({ status: 'ok', ...result });
    }

    if (action === 'delete_transaction') {
      const deleted = deleteTransaction_(payload.id);
      return jsonResponse_({ status: deleted ? 'ok' : 'not_found', id: payload.id });
    }

    if (action === 'update_budgets') {
      updateBudgets_(payload.budgets || [], payload.totalLimit);
      return jsonResponse_({ status: 'ok', message: 'Đã cập nhật hạn mức.' });
    }

    if (action === 'add_event') {
      const ev = addEvent_(payload);
      return jsonResponse_({ status: 'ok', event: ev });
    }

    if (action === 'update_event_status') {
      const ok = updateEventStatus_(payload.id, payload.status);
      return jsonResponse_({ status: ok ? 'ok' : 'not_found', id: payload.id });
    }

    if (action === 'delete_event') {
      const ok = deleteEvent_(payload.id);
      return jsonResponse_({ status: ok ? 'ok' : 'not_found', id: payload.id });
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
 * 2. NGHIỆP VỤ GHI / ĐỌC / XÓA GIAO DỊCH & PHÂN TÍCH GIỌNG NÓI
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

function deleteTransaction_(id) {
  if (!id) return false;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.TRANSACTIONS);
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      return true;
    }
  }
  return false;
}

function updateBudgets_(budgets, totalLimit) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const budgetSheet = ss.getSheetByName(SHEET_NAMES.BUDGETS);
  const data = budgetSheet.getDataRange().getValues();

  budgets.forEach(item => {
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === String(item.category).trim()) {
        if (item.limit !== undefined) {
          budgetSheet.getRange(i + 1, 2).setValue(Number(item.limit));
        }
        if (item.warnRatio !== undefined) {
          budgetSheet.getRange(i + 1, 3).setValue(Number(item.warnRatio));
        }
        break;
      }
    }
  });

  if (totalLimit !== undefined && Number(totalLimit) > 0) {
    const cfgSheet = ss.getSheetByName(SHEET_NAMES.CONFIG);
    const cfgData = cfgSheet.getDataRange().getValues();
    for (let i = 1; i < cfgData.length; i++) {
      if (cfgData[i][0] === 'HanMucTongThang') {
        cfgSheet.getRange(i + 1, 2).setValue(Number(totalLimit));
        break;
      }
    }
  }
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
  let category = 'Khác';

  if (/(đi hát|hát ở|show|biểu diễn|đi dạy|học phí|lương|nhận lương|thưởng|hoa hồng|thu nhập|bán hàng|được cho|hoàn tiền|lãi)/.test(lower)) {
    type = 'Thu nhập';
    if (/đi hát|hát ở|show|biểu diễn/.test(lower)) category = 'Đi hát';
    else if (/đi dạy|học phí/.test(lower)) category = 'Đi dạy';
    else if (/lương/.test(lower)) category = 'Lương';
    else if (/thưởng|hoa hồng/.test(lower)) category = 'Thưởng';
    else category = 'Thu nhập khác';
  } else {
    if (/(ăn|uống|cơm|phở|bún|trà sữa|cà phê|cafe|nhậu|tiệc|siêu thị|chợ|bánh|nước)/.test(lower)) {
      category = 'Ăn uống';
    } else if (/(xăng|grab|taxi|be|xe|gửi xe|vé máy bay|vé tàu|đi lại|bảo dưỡng xe|rửa xe)/.test(lower)) {
      category = 'Di chuyển';
    } else if (/(nhà|trọ|điện|nước|wifi|internet|mạng|rác|hóa đơn|chung cư|điện thoại)/.test(lower)) {
      category = 'Nhà cửa & Hóa đơn';
    } else if (/(mua|quần|áo|giày|dép|shopee|lazada|tiki|mỹ phẩm|đồ dùng|điện tử)/.test(lower)) {
      category = 'Mua sắm';
    } else if (/(phim|xem phim|game|du lịch|karaoke|nhạc|sách|giải trí|netflix|spotify)/.test(lower)) {
      category = 'Giải trí';
    } else if (/(thuốc|khám|bệnh viện|bác sĩ|nha khoa|gym|thể thao|sức khỏe|bảo hiểm)/.test(lower)) {
      category = 'Sức khỏe';
    }
  }

  return {
    date: formatDate_(targetDate),
    type,
    category,
    amount
  };
}

/**
 * ============================================================================
 * 3. CẢNH BÁO TỰ ĐỘNG QUA EMAIL KHI VƯỢT HẠN MỨC
 * ============================================================================
 */

function checkBudgetsScheduled() {
  const monthKey = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM');
  ensureMonthRowExists_(monthKey);
  checkBudgetAndAlert_(null, monthKey, null, false);
}

function onSheetChangeTrigger() {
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
  if (config.CanhBaoVuotHanMuc !== 'BAT') {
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
  const nextWeekEndStr = formatDate_(nextWeekEnd);

  const curMonth = Utilities.formatDate(now, TIMEZONE, 'yyyy-MM');
  const prevDate = new Date(now.getFullYear(), now.getMonth() - 1, 1);
  const prevMonth = Utilities.formatDate(prevDate, TIMEZONE, 'yyyy-MM');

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
    return '<tr><td style="padding:8px;border-bottom:1px solid #eee;white-space:nowrap;">' + ev.date + '</td>' +
      '<td style="padding:8px;border-bottom:1px solid #eee;"><strong>' + ev.name + '</strong>' + (ev.note ? '<br/><span style="color:#6b7280;font-size:12px;">' + ev.note + '</span>' : '') + '</td>' +
      '<td style="padding:8px;border-bottom:1px solid #eee;">' + ev.type + '</td>' +
      '<td style="padding:8px;border-bottom:1px solid #eee;text-align:right;font-weight:bold;color:' + color + ';">' + amtStr + '</td></tr>';
  }).join('') || '<tr><td colspan="4" style="padding:10px;text-align:center;color:#6b7280;">Chưa có sự kiện nào được ghi nhận cho tuần tới.</td></tr>';

  const htmlBody =
    '<div style="font-family:Arial,sans-serif;max-width:660px;margin:auto;color:#1f2937;">' +
    '<div style="background:#0f766e;color:#fff;padding:20px 24px;border-radius:10px 10px 0 0;">' +
    '<h2 style="margin:0;font-size:20px;">📊 Báo Cáo Chi Tiêu Tuần, So Sánh Tháng & Sự Kiện Tuần Tới</h2>' +
    '<p style="margin:4px 0 0;opacity:0.9;font-size:13px;">Kỳ báo cáo tuần: ' + startStr + ' đến ' + endStr + '</p>' +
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

    '<h3 style="color:#0f766e;">2. So sánh Thu - Chi hằng tháng (' + curMonth + ' vs ' + prevMonth + ')</h3>' +
    '<table style="width:100%;border-collapse:collapse;font-size:13px;margin-bottom:20px;">' +
    '<thead><tr style="background:#f9fafb;">' +
    '<th style="padding:8px;text-align:left;">Chỉ tiêu</th>' +
    '<th style="padding:8px;text-align:right;">Tháng ' + prevMonth + '</th>' +
    '<th style="padding:8px;text-align:right;">Tháng ' + curMonth + '</th></tr></thead><tbody>' +
    '<tr><td style="padding:8px;border-bottom:1px solid #eee;">Tổng Thu</td><td style="padding:8px;border-bottom:1px solid #eee;text-align:right;">' + formatVND_(prevInc) + '</td><td style="padding:8px;border-bottom:1px solid #eee;text-align:right;color:#059669;font-weight:bold;">' + formatVND_(curInc) + '</td></tr>' +
    '<tr><td style="padding:8px;border-bottom:1px solid #eee;">Tổng Chi</td><td style="padding:8px;border-bottom:1px solid #eee;text-align:right;">' + formatVND_(prevExp) + '</td><td style="padding:8px;border-bottom:1px solid #eee;text-align:right;color:#dc2626;font-weight:bold;">' + formatVND_(curExp) + '</td></tr>' +
    '<tr><td style="padding:8px;border-bottom:1px solid #eee;"><strong>Chênh lệch (Tiết kiệm)</strong></td><td style="padding:8px;border-bottom:1px solid #eee;text-align:right;">' + formatVND_(prevNet) + '</td><td style="padding:8px;border-bottom:1px solid #eee;text-align:right;font-weight:bold;">' + formatVND_(curNet) + '</td></tr>' +
    '<tr><td style="padding:8px;">Biến động chi so với tháng trước</td><td colspan="2" style="padding:8px;text-align:right;font-weight:bold;">' + expDiffPct + '</td></tr>' +
    '</tbody></table>' +

    '<h3 style="color:#0f766e;">3. Tình hình hạn mức tháng ' + curMonth + '</h3>' +
    '<table style="width:100%;border-collapse:collapse;font-size:13px;margin-bottom:20px;">' +
    '<thead><tr style="background:#f9fafb;"><th style="padding:8px;text-align:left;">Danh mục</th>' +
    '<th style="padding:8px;text-align:right;">Đã chi</th><th style="padding:8px;text-align:right;">Hạn mức</th>' +
    '<th style="padding:8px;text-align:right;">Tỷ lệ</th></tr></thead><tbody>' + budgetRows + '</tbody></table>' +

    '<h3 style="color:#0f766e;">4. Dự báo Thu nhập Đi hát & Đi dạy tuần tới (Quét từ Google Calendar: ' + calForecast.rangeLabel + ')</h3>' +
    '<table style="width:100%;border-collapse:collapse;margin-bottom:12px;"><tr>' +
    '<td style="width:33%;padding:10px;background:#ecfdf5;border-radius:8px;text-align:center;"><div style="font-size:11px;color:#047857;">DỰ KIẾN ĐI HÁT</div><div style="font-size:16px;font-weight:bold;color:#059669;margin-top:3px;">' + formatVND_(calForecast.singTotal) + '</div></td>' +
    '<td style="width:6px;"></td>' +
    '<td style="width:33%;padding:10px;background:#eff6ff;border-radius:8px;text-align:center;"><div style="font-size:11px;color:#1d4ed8;">DỰ KIẾN ĐI DẠY</div><div style="font-size:16px;font-weight:bold;color:#2563eb;margin-top:3px;">' + formatVND_(calForecast.teachTotal) + '</div></td>' +
    '<td style="width:6px;"></td>' +
    '<td style="width:33%;padding:10px;background:#f0fdfa;border-radius:8px;text-align:center;"><div style="font-size:11px;color:#0f766e;">TỔNG DỰ KIẾN TUẦN SAU</div><div style="font-size:16px;font-weight:bold;color:#0f766e;margin-top:3px;">' + formatVND_(calForecast.grandTotal) + '</div></td>' +
    '</tr></table>' +
    '<p style="font-size:12px;color:#4b5563;margin:0 0 10px;">Thực thu 7 ngày qua: Đi hát <strong>' + formatVND_(weekSingIncome) + '</strong> • Đi dạy <strong>' + formatVND_(weekTeachIncome) + '</strong></p>' +
    '<table style="width:100%;border-collapse:collapse;font-size:13px;margin-bottom:20px;">' +
    '<thead><tr style="background:#f9fafb;"><th style="padding:8px;text-align:left;">Ngày</th><th style="padding:8px;text-align:left;">Lịch trên Calendar</th><th style="padding:8px;text-align:left;">Nhóm</th><th style="padding:8px;text-align:right;">Số tiền</th></tr></thead>' +
    '<tbody>' + calForecast.rowsHtml + '</tbody></table>' +

    '<h3 style="color:#0f766e;">5. Sự kiện & Dự kiến Thu - Chi tuần tới (Tab KeHoach_SuKien)</h3>' +
    '<table style="width:100%;border-collapse:collapse;font-size:13px;">' +
    '<thead><tr style="background:#f9fafb;"><th style="padding:8px;text-align:left;">Ngày</th>' +
    '<th style="padding:8px;text-align:left;">Sự kiện</th><th style="padding:8px;text-align:left;">Loại</th>' +
    '<th style="padding:8px;text-align:right;">Dự kiến</th></tr></thead><tbody>' + eventRows + '</tbody></table>' +

    '<p style="margin-top:20px;font-size:12px;color:#6b7280;">' +
    'Xem chi tiết tại <a href="' + SpreadsheetApp.getActiveSpreadsheet().getUrl() + '">Google Sheet Quản Lý Chi Tiêu</a>.</p>' +
    '</div></div>';

  MailApp.sendEmail({
    to: email,
    subject: '📊 Báo cáo chi tiêu tuần (' + startStr + ' - ' + endStr + ') & Kế hoạch tuần tới',
    htmlBody: htmlBody
  });
}

/**
 * ============================================================================
 * 5. HÀM HỖ TRỢ ĐỌC DỮ LIỆU & ĐỊNH DẠNG
 * ============================================================================
 */

function getFullDashboardData_() {
  return {
    transactions: getTransactions_(),
    events: getAllEvents_(),
    budgets: getBudgets_(),
    config: getConfig_()
  };
}

function getAllEvents_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.EVENTS);
  if (!sheet) return [];
  const values = sheet.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (!r[1] && !r[2]) continue;
    const dateVal = r[1] instanceof Date ? formatDate_(r[1]) : String(r[1]).substring(0, 10);
    list.push({
      id: String(r[0] || ('SK-' + i)),
      date: dateVal,
      name: String(r[2] || ''),
      type: String(r[3] || 'Sự kiện chung'),
      amount: Number(r[4] || 0),
      status: String(r[5] || 'Sắp diễn ra'),
      note: String(r[6] || '')
    });
  }
  return list;
}

function addEvent_(payload) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.EVENTS);
  if (!sheet) throw new Error('Chưa có tab KeHoach_SuKien trong Google Sheet.');
  const dateStr = payload.date || formatDate_(new Date());
  const nextRow = sheet.getLastRow() + 1;
  const id = payload.id || ('SK-' + dateStr.replace(/-/g, '') + '-' + String(nextRow - 1).padStart(3, '0'));
  sheet.getRange(nextRow, 1, 1, 7).setValues([[
    id,
    dateStr,
    payload.name || '',
    payload.type || 'Sự kiện chung',
    Number(payload.amount || 0),
    payload.status || 'Sắp diễn ra',
    payload.note || ''
  ]]);
  return { id, date: dateStr, name: payload.name, type: payload.type, amount: Number(payload.amount || 0), status: payload.status || 'Sắp diễn ra', note: payload.note || '' };
}

function updateEventStatus_(id, status) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.EVENTS);
  if (!sheet || !id) return false;
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) {
      sheet.getRange(i + 1, 6).setValue(status || 'Đã hoàn thành');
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
      return true;
    }
  }
  return false;
}

function getTransactions_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.TRANSACTIONS);
  const values = sheet.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (!r[0] && !r[6]) continue;
    const dateVal = r[1] instanceof Date ? formatDate_(r[1]) : String(r[1]).substring(0, 10);
    const monthVal = r[3] ? String(r[3]) : dateVal.substring(0, 7);
    list.push({
      id: String(r[0]),
      date: dateVal,
      recordedAt: r[2] instanceof Date ? Utilities.formatDate(r[2], TIMEZONE, 'yyyy-MM-dd HH:mm:ss') : String(r[2]),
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

function getUpcomingEvents_(fromDateStr, toDateStr) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.EVENTS);
  if (!sheet) return [];
  const values = sheet.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (!r[1] && !r[2]) continue;
    const dateVal = r[1] instanceof Date ? formatDate_(r[1]) : String(r[1]).substring(0, 10);
    const status = String(r[5] || 'Sắp diễn ra');
    if (status === 'Đã hủy') continue;
    if (dateVal >= fromDateStr && dateVal <= toDateStr) {
      list.push({
        id: String(r[0] || ''),
        date: dateVal,
        name: String(r[2] || ''),
        type: String(r[3] || 'Sự kiện chung'),
        amount: Number(r[4] || 0),
        status,
        note: String(r[6] || '')
      });
    }
  }
  return list.sort((a, b) => a.date.localeCompare(b.date));
}

function getBudgets_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.BUDGETS);
  const values = sheet.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < values.length; i++) {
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

function getConfig_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAMES.CONFIG);
  const values = sheet.getDataRange().getValues();
  const cfg = {};
  for (let i = 1; i < values.length; i++) {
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

/**
 * ============================================================================
 * 6. HÀM PUBLIC CHO GOOGLE.SCRIPT.RUN (KHI DÁN Index.html TRỰC TIẾP VÀO APPS SCRIPT)
 * ============================================================================
 */
function apiGetDashboardData() {
  return { status: 'ok', data: getFullDashboardData_() };
}
function apiAddTransaction(payload) {
  return { status: 'ok', ...addTransaction_(payload) };
}
function apiDeleteTransaction(id) {
  return { status: deleteTransaction_(id) ? 'ok' : 'not_found', id: id };
}
function apiAddEvent(payload) {
  return { status: 'ok', event: addEvent_(payload) };
}
function apiUpdateEventStatus(id, status) {
  return { status: updateEventStatus_(id, status) ? 'ok' : 'not_found', id: id };
}
function apiDeleteEvent(id) {
  return { status: deleteEvent_(id) ? 'ok' : 'not_found', id: id };
}
function apiUpdateBudgets(budgets, totalLimit) {
  updateBudgets_(budgets || [], totalLimit);
  return { status: 'ok', message: 'Đã cập nhật hạn mức.' };
}
function apiSendWeeklyReport() {
  sendWeeklyReport();
  return { status: 'ok', message: 'Đã gửi báo cáo tuần.' };
}

/**
 * Quét Google Calendar tuần tới (Thứ 2 -> Chủ Nhật tuần sau) theo cú pháp: Tên quán (số tiền)
 */
function scanNextWeekCalendarIncome_(refDate) {
  const result = { singTotal: 0, teachTotal: 0, grandTotal: 0, items: [], rangeLabel: '', rowsHtml: '' };
  try {
    const base = new Date(refDate.getFullYear(), refDate.getMonth(), refDate.getDate());
    const dow = base.getDay(); // 0=CN, 1=T2 ... 6=T7
    const daysToNextMon = dow === 0 ? 1 : (8 - dow);
    const nextMon = new Date(base.getTime() + daysToNextMon * 86400000);
    const nextSunEnd = new Date(nextMon.getTime() + 6 * 86400000);
    nextSunEnd.setHours(23, 59, 59, 999);

    result.rangeLabel = formatDate_(nextMon) + ' đến ' + formatDate_(nextSunEnd);
    const events = CalendarApp.getDefaultCalendar().getEvents(nextMon, nextSunEnd);

    events.forEach(ev => {
      const title = String(ev.getTitle() || '').trim();
      const parenMatch = title.match(/\(([^)]+)\)/);
      if (!parenMatch) return;
      const amount = parseAmountToken_(parenMatch[1]);
      if (amount <= 0) return;

      const lower = title.toLowerCase();
      const group = /(dạy|học phí|lớp|học viên|gia sư)/.test(lower) ? 'Đi dạy' : 'Đi hát';
      if (group === 'Đi dạy') result.teachTotal += amount;
      else result.singTotal += amount;
      result.grandTotal += amount;

      result.items.push({
        date: formatDate_(ev.getStartTime()),
        title: title,
        group: group,
        amount: amount
      });
    });

    result.rowsHtml = result.items.length
      ? result.items.map(it =>
          '<tr><td style="padding:8px;border-bottom:1px solid #eee;white-space:nowrap;">' + it.date + '</td>' +
          '<td style="padding:8px;border-bottom:1px solid #eee;">' + it.title + '</td>' +
          '<td style="padding:8px;border-bottom:1px solid #eee;">' + it.group + '</td>' +
          '<td style="padding:8px;border-bottom:1px solid #eee;text-align:right;font-weight:bold;color:#059669;">' + formatVND_(it.amount) + '</td></tr>'
        ).join('')
      : '<tr><td colspan="4" style="padding:10px;text-align:center;color:#6b7280;">Không tìm thấy lịch có cú pháp Tên quán (số tiền) trong tuần tới.</td></tr>';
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
  const rawMatch = s.match(/(\d{1,3}(?:[.,]\d{3})+|\d{4,})/);
  if (trShort) {
    const whole = parseInt(trShort[1], 10);
    const frac = parseInt(trShort[2], 10) / Math.pow(10, trShort[2].length);
    return Math.round((whole + frac) * 1000000);
  }
  if (trDec) return Math.round(parseFloat(trDec[1].replace(',', '.')) * 1000000);
  if (kMatch) return Math.round(parseFloat(kMatch[1].replace(',', '.')) * 1000);
  if (rawMatch) return parseInt(rawMatch[1].replace(/[.,]/g, ''), 10);
  return 0;
}
