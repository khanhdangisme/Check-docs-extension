import type { Metadata } from "next";
import "./globals.css";

export const metadata: Metadata = {
  title: "CheckDocs DATN — Kiểm tra & Chuẩn hóa Định dạng Báo cáo Đồ án (.docx)",
  description:
    "Công cụ web kiểm tra và tự động chuẩn hóa định dạng báo cáo đồ án tốt nghiệp (.docx) theo quy chuẩn học thuật: Font, Size, Heading, Figure/Table, Lề trang A4 và sửa lỗi AI em-dash.",
};

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="vi">
      <body className="bg-slate-50 text-slate-900 antialiased selection:bg-indigo-100 selection:text-indigo-900">
        {children}
      </body>
    </html>
  );
}
