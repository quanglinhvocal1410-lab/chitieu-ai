# ChiTiêu AI — Quản Lý Chi Tiêu Cá Nhân (Google Sheets + Apps Script + Voice Gemini)

Hệ thống quản lý thu chi cá nhân kết hợp **Google Sheets**, **Google Apps Script Web App**, **Voice Gemini** và **Google Calendar**.

## Tính năng chính
- **Nhập liệu giọng nói tiếng Việt**: Tự động phân tích ngày tương đối (`hôm qua`, `hôm kia`, `tuần tới`), tách số tiền (`50k`, `210k`, `1.5tr`) và phân loại danh mục.
- **Cơ sở dữ liệu Google Sheets (6 tab)**:
  - `GiaoDich`: Nhật ký thu chi (Chi tiêu, Lương, Đi hát, Đi dạy...).
  - `HanMuc`: Hạn mức chi tiêu tháng theo từng danh mục.
  - `Luong_PhanBo`: Quản lý nguồn thu (Việc chính, Đi hát, Đi dạy), cấu hình `%` hạn mức, so sánh với hạn mức tự đặt và biểu đồ cột nhóm.
  - `TongHop_Thang`: So sánh thu chi và biến động hằng tháng.
  - `KeHoach_SuKien`: Lịch sự kiện và dự kiến thu chi tuần tới.
  - `CauHinh`: Email nhận thông báo và cấu hình cảnh báo.
- **Đồng bộ Google Calendar 2 chiều & Tự động + Thu nhập Đi hát / Đi dạy**:
  - Quét toàn bộ lịch sở hữu (`getAllOwnedCalendars`), nhận diện sự kiện tô **màu Đỏ / Hồng đỏ** là lịch **Đi hát**, hiểu cú pháp `Tên quán (2tr)`, `A2 (400)` / `A2 400` (`= 400k`), `Dạy bé Minh (400k)` hoặc tự nhiên như `Đi dạy thanh nhạc 500k`, `Show cưới 3tr`.
  - **Tự động cộng thu nhập (`+ Thu nhập`)** vào danh mục `Đi hát` / `Đi dạy` trong tab `GiaoDich` ngay khi buổi diễn / buổi dạy kết thúc (quét định kỳ mỗi 15 phút, hoặc bấm nút **Đồng bộ Lịch** với khóa chống đồng bộ lặp lại theo chu kỳ tuần).
  - **Đồng bộ lịch sắp tới** vào tab `KeHoach_SuKien` và hỗ trợ tạo lịch ngược từ WebApp / Voice / MCP lên thẳng Google Calendar.
- **Tự động gửi Gmail**:
  - Cảnh báo vượt hạn mức (kiểm tra định kỳ mỗi 15 phút).
  - Báo cáo Chủ Nhật 20:00 gồm tổng kết 7 ngày, so sánh tháng, hạn mức và dự báo thu nhập **Đi hát / Đi dạy** tuần tới quét từ Google Calendar theo cú pháp `Tên quán (số tiền)`.

## Cấu trúc thư mục
```text
├── apps-script/
│   ├── Code.gs                  # Backend Apps Script, API, cảnh báo mail & quét Calendar
│   └── Index.html               # Giao diện WebApp thuần HTML/CSS/JS (nối trực tiếp google.script.run)
├── mcp/
│   ├── chitieu-mcp-server.mjs   # MCP Server Node.js (không cần npm install) cho Gemini CLI
│   └── gemini-mcp-settings.json # Cấu hình mẫu ~/.gemini/settings.json
└── README.md
```

## Hướng dẫn cài đặt nhanh (Google Apps Script)
1. Mở Google Sheet của bạn > **Tiện ích mở rộng > Apps Script**.
2. Dán nội dung `apps-script/Code.gs` vào file `Code.gs`.
3. Tạo file HTML tên **`Index`** và dán toàn bộ nội dung `apps-script/Index.html`.
4. Lưu lại (`Ctrl+S`), chạy hàm `setupTriggers()` một lần để cấp quyền Gmail & Google Calendar.
5. Chọn **Triển khai > Tùy chọn triển khai mới > Ứng dụng web** để lấy link mở trên điện thoại và máy tính.
