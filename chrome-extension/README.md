# CheckDocs DATN — Chrome / Edge Side Panel Extension

Extension chạy **song song ngay bên phải Google Docs** — cài **1 lần duy nhất**, mở bất kỳ file Google Docs cũ hay mới nào cũng quét & sửa lỗi ngay mà **không cần dán Apps Script vào từng file**, **không cần API key / Google Cloud**.

---

## 1. Cài đặt Extension (30 giây)

### Google Chrome
1. Mở `chrome://extensions`
2. Bật **Developer mode** (Chế độ dành cho nhà phát triển) ở góc trên bên phải.
3. Bấm **Load unpacked** (Tải tiện ích đã giải nén) và chọn thư mục:
   `chrome-extension`
4. Ghim icon **CheckDocs DATN** lên thanh công cụ → mở bất kỳ file Google Docs nào → bấm icon để mở **Side Panel** song song!

### Microsoft Edge / Brave / Cốc Cốc / Opera
- Mở `edge://extensions` (hoặc `<browser>://extensions`) → bật **Developer mode** → **Load unpacked** → chọn thư mục `chrome-extension`.

---

## 2. Chế độ Quét lỗi (Chạy ngay — không cần cấu hình gì thêm!)

- Mở bất kỳ tab `docs.google.com/document/d/...` nào → mở Side Panel → bấm **Quét Full tài liệu** (hoặc bật **Bỏ trang bìa đầu**).
- Muốn quét riêng 1 đoạn/chương:
  - Bôi đen trên Docs → bấm **Quét khối bôi đen** (hoặc dán đoạn copy vào ô).
  - Hoặc mở tab **Cấu trúc** → bấm **Quét** vào từng Chương / Heading.
- Bấm **Đi tới** để tự cuộn & highlight đúng đoạn lỗi trên Google Docs.
- Có sẵn nút **⬇ Tải .docx đã sửa** và **📄 Xuất báo cáo .md**.

---

## 3. Kích hoạt Sửa Trực Tiếp lên mọi Google Docs (Cài 1 lần duy nhất!)

Nếu muốn bấm **Fix / Fix tất cả** từ Extension để **sửa thẳng lên file Google Docs đang mở** (áp dụng cho MỌI file Docs cũ & mới, không bao giờ phải dán script lại):

1. Mở [script.google.com](https://script.google.com) → bấm **Dự án mới (New project)**.
2. Dán toàn bộ nội dung file [`../apps-script/Code.gs`](../apps-script/Code.gs) vào `Code.gs` và lưu (`Cmd/Ctrl + S`).
   - *(Tùy chọn bảo mật)*: sửa dòng `var BRIDGE_SECRET_TOKEN = "";` thành mã bí mật riêng của nhóm (VD `"datn-2026"`).
3. Bấm **Triển khai (Deploy) → Tùy chọn triển khai mới (New deployment)** → chọn **Ứng dụng web (Web app)**:
   - **Thực thi dưới danh nghĩa (Execute as):** `Tôi (Me)`
   - **Ai có quyền truy cập (Who has access):** `Bất kỳ ai (Anyone)`
4. Copy URL có đuôi **`/exec`** → mở tab **Kết nối** trong Extension → dán vào ô URL (+ Secret Token nếu có) → bấm **Kiểm tra (Ping)** → thấy **Live Fix: Bật** là xong vĩnh viễn!

---

## Phát triển & Build lại bundle (khi sửa code TypeScript)

```bash
npm run build:ext
```
Sau đó bấm nút reload (`↻`) trên thẻ **CheckDocs DATN** tại `chrome://extensions`.
