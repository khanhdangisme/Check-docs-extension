# CheckDocs DATN — Kiểm tra & Tự động Chuẩn hóa Báo cáo Đồ án

Bộ công cụ kiểm tra và tự động chuẩn hóa định dạng báo cáo đồ án tốt nghiệp, SRS, SDD theo quy chuẩn trong `checkdocreport.md` — **không cần API key, không tốn chi phí**, gồm **3 phiên bản dùng chung lõi quy chuẩn**:

1. **Chrome / Edge Side Panel Extension (`chrome-extension/`)** *(Khuyên dùng cho Google Docs)* — Cài 1 lần dùng cho **MỌI file Google Docs cũ lẫn mới** không cần dán script vào từng file! Tự quét trực tiếp tài liệu đang mở, đi tới lỗi, gộp lỗi theo đoạn, bỏ trang bìa, kết hợp 1 Apps Script Bridge duy nhất để **sửa trực tiếp lên Google Docs**. Xem hướng dẫn cài 30 giây tại [`chrome-extension/README.md`](./chrome-extension/README.md).
2. **Google Docs Sidebar Add-on (`apps-script/`)** — Nhúng gốc bên trong file Google Docs (không cần cài Extension trên trình duyệt), hỗ trợ bôi đen native & Undo `Ctrl/Cmd + Z`. Xem [`apps-script/README.md`](./apps-script/README.md).
3. **Web App Next.js (`.docx`)** — Chạy 100% trên trình duyệt, sẵn sàng deploy Vercel cho việc kiểm tra & chuẩn hóa file Microsoft Word (`.docx`) trước khi nộp.

## Tính năng chính

- **Xử lý trực tiếp file `.docx` (từ Microsoft Word hoặc Google Docs → Tải xuống `.docx`)**: Chỉnh sửa trực tiếp ở tầng XML (OOXML) nên bảo toàn nguyên vẹn hình ảnh, bảng biểu, công thức và các phần mở rộng.
- **7 Lỗi Thực Tế Ưu Tiên (Auto-Fix 1-click):**
  1. Thiếu format loại văn bản (`1. System Overview` đang để Normal thay vì Heading 1).
  2. Dấu gạch dài `—` / `–` do AI sinh ra → tự động đổi sang `-`.
  3. Ảnh bị dán nhầm vào dòng Heading (gây nhảy ảnh vào Mục lục) → chuyển về Normal + căn giữa.
  4. Sai thứ tự hoặc định dạng đánh số `Figure X.Y.` / `Table X.Y.` → tự động đánh lại số đúng theo Chương và tách đậm phần số + thường phần mô tả.
  5. Sai cấp độ Heading (`1.1.` bị gán Heading 1 thay vì Heading 2).
  6. Sai font chữ (`Times New Roman` / `Consolas` / `Cambria Math`).
  7. Sai kích thước chữ (pt) theo từng thành phần.
- **Đầy đủ 47 thành phần, Spacing, Bố cục trang A4 & Thiết lập Word:**
  - Khổ giấy A4 (`21 × 29.7 cm`), Lề `3 - 2 - 2 - 2 cm`, Header/Footer `1.25 cm`.
  - Line spacing (`1.0 / 1.15 / 1.5`), Space Before/After, First Line Indent (`1.27 cm`), Reference Hanging Indent (`1.27 cm`).
  - `Keep with next`, `Keep lines together`, `Page Break Before` cho Chapter Title, `Widow/Orphan Control`, `Repeat Header Rows` & tắt ngắt hàng qua trang cho bảng, phát hiện căn lề thủ công bằng nhiều dấu cách.
- **Quét linh hoạt:** Quét **Full tài liệu**, quét theo **Chương / Mục** (tick Outline), hoặc **Quét khối đoạn** (chọn điểm đầu–cuối trên Preview hoặc dán đoạn copy từ Docs/Word để khoanh vùng).
- **Sửa linh hoạt & An toàn:** Fix từng lỗi, Fix theo từng nhóm lỗi, Fix tất cả, có **Hoàn tác (Undo)** từng bước, khôi phục bản gốc, xuất báo cáo lỗi `.md` và tải file `.docx` đã chuẩn hóa.
- **Preset Editor:** Tùy chỉnh quy chuẩn (VD: theo template FPT University), lưu cục bộ và Export/Import JSON chia sẻ cả nhóm.

## Chạy cục bộ (Local Development)

```bash
npm install
npm run dev
```

Mở [http://localhost:3000](http://localhost:3000) trên trình duyệt. Bạn có thể bấm **"Dùng thử file báo cáo mẫu (có sẵn lỗi)"** để trải nghiệm ngay mà chưa cần chuẩn bị file.

## Kiểm thử & Build

```bash
npm test
npm run build
```

## Deploy lên Vercel

Đẩy repo lên GitHub rồi import vào [Vercel](https://vercel.com) — Next.js App Router được nhận diện tự động, không cần cấu hình biến môi trường.
# Check-docs-extension
