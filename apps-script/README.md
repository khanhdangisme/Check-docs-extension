# CheckDocs DATN — Google Docs Sidebar Add-on (Apps Script)

Nhúng công cụ kiểm tra & tự động chuẩn hóa báo cáo đồ án chạy **song song trực tiếp bên trong Google Docs** — **không cần API key, không cần Google Cloud, không tốn chi phí**.

## Ưu điểm khi chạy nhúng trực tiếp trong Google Docs

- **Chạy song song ngay bên phải trang Google Docs** trong lúc cả nhóm đang cùng viết báo cáo.
- **Quét khối bôi đen trực tiếp:** Bôi đen bất kỳ đoạn/chương/bảng nào trên Docs → bấm **"Quét khối bôi đen"**.
- **Nhảy tới & bôi đen đúng lỗi:** Bấm **"Đi tới lỗi"** trong Sidebar → Google Docs tự cuộn tới và highlight chính xác đoạn bị lỗi.
- **Fix trực tiếp & Undo bằng `Ctrl/Cmd + Z`:** Sửa từng lỗi, sửa nhanh từng nhóm trong 7 lỗi ưu tiên, hoặc **Fix tất cả** trực tiếp trên file Docs đang mở.
- **Chia sẻ 1 lần cho cả nhóm:** Gắn vào file Google Docs chung của nhóm → mọi thành viên mở file lên đều thấy sẵn menu **`CheckDocs DATN`** trên thanh công cụ.

---

## Hướng dẫn gắn vào Google Docs (chỉ mất 60 giây)

1. Mở file Google Docs báo cáo đồ án của nhóm (hoặc tạo 1 file Google Docs trống để demo cho Leader).
2. Trên thanh menu Google Docs, chọn **Tiện ích mở rộng (Extensions) → Apps Script**.
3. Trong trình soạn thảo Apps Script vừa mở ra:
   - Mở file mặc định `Code.gs`, xóa hết nội dung cũ và **dán toàn bộ nội dung** của file [`Code.gs`](./Code.gs).
   - Bấm dấu **`+`** cạnh mục **Tệp (Files)** → chọn **HTML** → đặt tên chính xác là **`Sidebar`** (phải viết hoa chữ `S`, không cần gõ `.html`) → **dán toàn bộ nội dung** của file [`Sidebar.html`](./Sidebar.html).
   - *(Khuyên dùng)* Vào **Cài đặt dự án (biểu tượng bánh răng bên trái)** → tick chọn **"Hiển thị tệp kê khai 'appsscript.json' trong trình chỉnh sửa"** → quay lại mục Trình chỉnh sửa, mở `appsscript.json` và dán nội dung từ [`appsscript.json`](./appsscript.json) (giới hạn quyền chỉ đọc/sửa đúng tài liệu hiện tại).
4. Bấm **Lưu (Ctrl/Cmd + S)**.
5. Quay lại tab Google Docs và **tải lại trang (F5 / Cmd + R)**.
6. Sau 2–3 giây sẽ thấy menu **`CheckDocs DATN`** xuất hiện trên thanh công cụ Google Docs!

### Lưu ý lần đầu cấp quyền (chỉ làm 1 lần cho mỗi tài khoản):
- Khi bấm **CheckDocs DATN → Mở bảng kiểm tra (Sidebar)** lần đầu, Google sẽ hiện hộp thoại xác nhận quyền (vì script nội bộ chưa publish lên Marketplace).
- Bấm **Tiếp tục (Continue)** → chọn tài khoản Google của bạn → bấm **Nâng cao (Advanced)** → **Đi tới dự án không an toàn (Go to ... unsafe)** → **Cho phép (Allow)**.
- Từ lần sau mở lên dùng bình thường, không hỏi lại nữa.

---

## Cách Demo nhanh cho Leader trong 30 giây

1. Tạo 1 file Google Docs trắng đã gắn script ở trên.
2. Vào menu **CheckDocs DATN → Chèn văn bản mẫu có sẵn lỗi (Demo)** (hoặc mở Sidebar → tab **Quy chuẩn** → bấm **"Chèn nội dung mẫu có sẵn lỗi"**).
3. Mở Sidebar: xem danh sách đầy đủ 7 lỗi thực tế (thiếu style Heading, gạch dài `—` của AI, ảnh dán nhầm vào Heading 2, đánh số Figure/Table sai thứ tự, sai cấp Heading, sai Font/Size, sai lề A4).
4. Thử bấm **"Đi tới lỗi"** để nhảy thẳng tới đoạn lỗi trên Docs, thử bôi đen 1 đoạn rồi bấm **"Quét khối bôi đen"**, và bấm **"Fix tất cả"** để thấy toàn bộ tài liệu tự động chuẩn hóa live ngay trước mắt!

---

## Muốn dùng chung cho MỌI file Google Docs (không phải dán từng file)?

Có 2 cách cực nhanh:
- **Cách 1 (Template file):** Tạo 1 file Google Docs mẫu đã gắn sẵn script này → mỗi khi làm báo cáo mới chỉ cần **Tệp → Tạo bản sao (Make a copy)** là script đi kèm luôn.
- **Cách 2 (Test Deployment / Private Add-on trong tổ chức):** Nếu dùng Google Workspace của trường/công ty, có thể bấm **Triển khai (Deploy) → Thử nghiệm triển khai (Test deployments)** hoặc xuất bản nội bộ (Internal Editor Add-on) cho toàn bộ domain.
