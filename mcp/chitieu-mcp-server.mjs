#!/usr/bin/env node
/**
 * ============================================================================
 * MCP SERVER CHO WEBAPP QUẢN LÝ CHI TIÊU CÁ NHÂN (Google Apps Script Backend)
 * ============================================================================
 * Giao thức: Model Context Protocol (MCP) — JSON-RPC 2.0 over stdio
 * Không cần cài đặt thư viện ngoài (chỉ cần Node.js >= 18).
 *
 * Biến môi trường cần thiết:
 *   APPS_SCRIPT_URL  (Bắt buộc) URL Web App sau khi Deploy Code.gs
 *   APPS_SCRIPT_KEY  (Tùy chọn) ApiSecretKey nếu bạn đã đổi trong tab CauHinh
 * ============================================================================
 */

import readline from 'node:readline';

const APPS_SCRIPT_URL = (process.env.APPS_SCRIPT_URL || '').trim();
const APPS_SCRIPT_KEY = (process.env.APPS_SCRIPT_KEY || '').trim();

const SERVER_INFO = {
  name: 'chitieu-ai-mcp',
  version: '1.0.0'
};

const TOOLS = [
  {
    name: 'add_expense_voice',
    description:
      'Ghi nhận một khoản chi tiêu hoặc thu nhập vào Google Sheet từ lệnh tự nhiên tiếng Việt (ví dụ: "Sáng nay 7h ngày hôm qua ăn 210k") hoặc từ các trường chi tiết. Tự động phân tích ngày tương đối, phân loại danh mục và kích hoạt email cảnh báo nếu vượt hạn mức.',
    inputSchema: {
      type: 'object',
      properties: {
        voiceText: {
          type: 'string',
          description: 'Câu lệnh gốc tiếng Việt, VD: "ngày hôm qua ăn 210k" hoặc "hôm nay nhận lương 18tr"'
        },
        date: {
          type: 'string',
          description: 'Ngày giao dịch định dạng YYYY-MM-DD (tùy chọn, bỏ trống để tự phân tích từ voiceText)'
        },
        type: {
          type: 'string',
          enum: ['Chi tiêu', 'Thu nhập'],
          description: 'Loại giao dịch (tùy chọn)'
        },
        category: {
          type: 'string',
          description: 'Danh mục: Ăn uống, Di chuyển, Nhà cửa & Hóa đơn, Mua sắm, Giải trí, Sức khỏe, Khác, Đi hát, Đi dạy, Lương, Thưởng, Thu nhập khác'
        },
        amount: {
          type: 'number',
          description: 'Số tiền VNĐ (tùy chọn nếu đã có trong voiceText)'
        },
        note: {
          type: 'string',
          description: 'Ghi chú bổ sung'
        }
      },
      required: ['voiceText']
    }
  },
  {
    name: 'get_expense_dashboard',
    description:
      'Lấy toàn bộ dữ liệu giao dịch, hạn mức chi tiêu theo danh mục và cấu hình hiện tại từ Google Sheet để tổng hợp hoặc so sánh thu chi hằng tháng.',
    inputSchema: {
      type: 'object',
      properties: {
        month: {
          type: 'string',
          description: 'Lọc theo tháng định dạng YYYY-MM (tùy chọn, bỏ trống để lấy tất cả)'
        }
      }
    }
  },
  {
    name: 'delete_expense',
    description: 'Xóa một giao dịch khỏi Google Sheet theo mã ID (ví dụ: GD-20261128-001).',
    inputSchema: {
      type: 'object',
      properties: {
        id: {
          type: 'string',
          description: 'Mã ID giao dịch cần xóa'
        }
      },
      required: ['id']
    }
  },
  {
    name: 'update_budget_limits',
    description: 'Cập nhật hạn mức chi tiêu tháng cho từng danh mục và/hoặc tổng hạn mức tháng.',
    inputSchema: {
      type: 'object',
      properties: {
        totalLimit: {
          type: 'number',
          description: 'Tổng hạn mức chi tiêu tối đa mỗi tháng (VNĐ)'
        },
        budgets: {
          type: 'array',
          description: 'Danh sách hạn mức theo từng danh mục',
          items: {
            type: 'object',
            properties: {
              category: { type: 'string' },
              limit: { type: 'number' },
              warnRatio: { type: 'number' }
            },
            required: ['category', 'limit']
          }
        }
      }
    }
  },
  {
    name: 'sync_calendar_income',
    description:
      'Đồng bộ Google Calendar với sổ thu chi: tự động cộng (+ Thu nhập) các buổi Đi hát và Đi dạy đã diễn ra vào tab GiaoDich (chống trùng lặp) và cập nhật các buổi sắp tới vào tab KeHoach_SuKien.',
    inputSchema: {
      type: 'object',
      properties: {
        fromDate: {
          type: 'string',
          description: 'Quét từ ngày YYYY-MM-DD (tùy chọn, mặc định từ đầu tháng hiện tại)'
        },
        toDate: {
          type: 'string',
          description: 'Quét đến ngày YYYY-MM-DD (tùy chọn, mặc định 21 ngày tới)'
        },
        forceIncludeToday: {
          type: 'boolean',
          description: 'Cộng luôn các lịch trong ngày hôm nay vào GiaoDich (mặc định: false)'
        }
      }
    }
  },
  {
    name: 'add_schedule_event',
    description:
      'Thêm lịch Đi hát, Đi dạy hoặc sự kiện sắp tới vào tab KeHoach_SuKien và tự động tạo sự kiện tương ứng trên Google Calendar theo cú pháp Tên (số tiền).',
    inputSchema: {
      type: 'object',
      properties: {
        date: {
          type: 'string',
          description: 'Ngày diễn ra YYYY-MM-DD'
        },
        startTime: {
          type: 'string',
          description: 'Giờ bắt đầu HH:mm (tùy chọn, VD: "20:30" hoặc "18:00")'
        },
        name: {
          type: 'string',
          description: 'Tên quán hát / lớp dạy / sự kiện, VD: "Phòng trà Trixie" hoặc "Dạy thanh nhạc HV Minh"'
        },
        category: {
          type: 'string',
          description: 'Danh mục: Đi hát, Đi dạy, Lương, Thu nhập khác, Giải trí, Khác'
        },
        type: {
          type: 'string',
          enum: ['Thu dự kiến', 'Chi dự kiến', 'Sự kiện chung'],
          description: 'Loại sự kiện (mặc định: Thu dự kiến cho Đi hát / Đi dạy)'
        },
        amount: {
          type: 'number',
          description: 'Cát-xê / học phí / số tiền dự kiến VNĐ'
        },
        note: {
          type: 'string',
          description: 'Ghi chú bổ sung'
        },
        syncToCalendar: {
          type: 'boolean',
          description: 'Tạo sự kiện trên Google Calendar (mặc định: true)'
        }
      },
      required: ['date', 'name']
    }
  },
  {
    name: 'send_weekly_report',
    description: 'Kích hoạt Google Apps Script gửi ngay email báo cáo chi tiêu tuần kèm bảng so sánh thu chi hằng tháng.',
    inputSchema: {
      type: 'object',
      properties: {}
    }
  }
];

function sendMessage(msg) {
  process.stdout.write(JSON.stringify(msg) + '\n');
}

function assertApiUrl() {
  if (!APPS_SCRIPT_URL) {
    throw new Error(
      'Thiếu biến môi trường APPS_SCRIPT_URL. Hãy cấu hình đường dẫn Web App URL của Google Apps Script trong settings.json.'
    );
  }
}

async function callAppsScriptGet(action) {
  assertApiUrl();
  const url = new URL(APPS_SCRIPT_URL);
  url.searchParams.set('action', action);
  if (APPS_SCRIPT_KEY) url.searchParams.set('key', APPS_SCRIPT_KEY);

  const res = await fetch(url.toString(), { redirect: 'follow' });
  const text = await res.text();
  try {
    return JSON.parse(text);
  } catch {
    throw new Error('Apps Script trả về dữ liệu không phải JSON: ' + text.slice(0, 200));
  }
}

async function callAppsScriptPost(payload) {
  assertApiUrl();
  const body = { ...payload };
  if (APPS_SCRIPT_KEY) body.key = APPS_SCRIPT_KEY;

  const res = await fetch(APPS_SCRIPT_URL, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    body: JSON.stringify(body),
    redirect: 'follow'
  });
  const text = await res.text();
  try {
    return JSON.parse(text);
  } catch {
    throw new Error('Apps Script trả về dữ liệu không phải JSON: ' + text.slice(0, 200));
  }
}

async function handleToolCall(name, args = {}) {
  if (name === 'add_expense_voice') {
    const result = await callAppsScriptPost({
      action: 'add_transaction',
      voiceText: args.voiceText,
      date: args.date,
      type: args.type,
      category: args.category,
      amount: args.amount,
      note: args.note || args.voiceText,
      source: 'Voice Gemini (MCP)'
    });
    return result;
  }

  if (name === 'get_expense_dashboard') {
    const result = await callAppsScriptGet('data');
    if (args.month && result && result.data && Array.isArray(result.data.transactions)) {
      result.data.transactions = result.data.transactions.filter(t => t.month === args.month);
    }
    return result;
  }

  if (name === 'delete_expense') {
    return await callAppsScriptPost({
      action: 'delete_transaction',
      id: args.id
    });
  }

  if (name === 'update_budget_limits') {
    return await callAppsScriptPost({
      action: 'update_budgets',
      budgets: args.budgets || [],
      totalLimit: args.totalLimit
    });
  }

  if (name === 'sync_calendar_income') {
    return await callAppsScriptPost({
      action: 'sync_calendar',
      fromDate: args.fromDate,
      toDate: args.toDate,
      forceIncludeToday: Boolean(args.forceIncludeToday)
    });
  }

  if (name === 'add_schedule_event') {
    return await callAppsScriptPost({
      action: 'add_event',
      date: args.date,
      startTime: args.startTime || '',
      name: args.name,
      category: args.category || '',
      type: args.type || 'Thu dự kiến',
      amount: Number(args.amount || 0),
      note: args.note || 'Tạo từ Gemini MCP',
      syncToCalendar: args.syncToCalendar !== false
    });
  }

  if (name === 'send_weekly_report') {
    return await callAppsScriptPost({
      action: 'send_weekly_report'
    });
  }

  throw new Error('Không tìm thấy công cụ MCP: ' + name);
}

async function handleRequest(req) {
  const { id, method, params } = req;

  if (method === 'initialize') {
    return sendMessage({
      jsonrpc: '2.0',
      id,
      result: {
        protocolVersion: (params && params.protocolVersion) || '2024-11-05',
        capabilities: { tools: {} },
        serverInfo: SERVER_INFO
      }
    });
  }

  if (method === 'notifications/initialized') {
    return;
  }

  if (method === 'ping') {
    return sendMessage({ jsonrpc: '2.0', id, result: {} });
  }

  if (method === 'tools/list') {
    return sendMessage({
      jsonrpc: '2.0',
      id,
      result: { tools: TOOLS }
    });
  }

  if (method === 'tools/call') {
    try {
      const data = await handleToolCall(params.name, params.arguments || {});
      return sendMessage({
        jsonrpc: '2.0',
        id,
        result: {
          content: [{ type: 'text', text: JSON.stringify(data, null, 2) }]
        }
      });
    } catch (err) {
      return sendMessage({
        jsonrpc: '2.0',
        id,
        result: {
          isError: true,
          content: [{ type: 'text', text: 'Lỗi: ' + err.message }]
        }
      });
    }
  }

  if (id !== undefined) {
    sendMessage({
      jsonrpc: '2.0',
      id,
      error: { code: -32601, message: 'Method not found: ' + method }
    });
  }
}

const rl = readline.createInterface({ input: process.stdin, terminal: false });
rl.on('line', async (line) => {
  const trimmed = line.trim();
  if (!trimmed) return;
  try {
    const req = JSON.parse(trimmed);
    await handleRequest(req);
  } catch (err) {
    sendMessage({
      jsonrpc: '2.0',
      id: null,
      error: { code: -32700, message: 'Parse error: ' + err.message }
    });
  }
});
