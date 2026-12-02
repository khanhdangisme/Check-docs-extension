import { AnalysisResult, FormatPreset, ParsedDocument } from "../types";

export function exportReportAsMarkdown(
  doc: ParsedDocument,
  analysis: AnalysisResult,
  preset: FormatPreset
): string {
  const lines: string[] = [];
  lines.push(`# Báo cáo kiểm tra định dạng tài liệu: ${doc.fileName}`);
  lines.push("");
  lines.push(`- **Bộ quy chuẩn:** ${preset.name}`);
  lines.push(`- **Điểm chuẩn hóa:** **${analysis.score}/100**`);
  lines.push(
    `- **Tổng số lỗi phát hiện:** ${analysis.summary.total} (${analysis.summary.errors} Lỗi nghiêm trọng, ${analysis.summary.warnings} Cảnh báo, ${analysis.summary.info} Gợi ý)`
  );
  lines.push(
    `- **Thống kê tài liệu:** ${doc.stats.wordCount} từ, ${doc.stats.paragraphCount} đoạn, ${doc.stats.headingCount} tiêu đề, ${doc.stats.imageCount} hình ảnh, ${doc.stats.tableCount} bảng`
  );
  lines.push("");

  if (analysis.issues.length === 0) {
    lines.push("## Kết quả: Tài liệu đã đạt chuẩn 100%!");
    return lines.join("\n");
  }

  lines.push("## Danh sách lỗi chi tiết");
  lines.push("");
  lines.push(
    "| STT | Mức độ | Vị trí | Lỗi phát hiện | Hiện tại | Quy chuẩn |"
  );
  lines.push("| --- | --- | --- | --- | --- | --- |");

  analysis.issues.forEach((iss, idx) => {
    const sev =
      iss.severity === "error"
        ? "Lỗi"
        : iss.severity === "warning"
        ? "Cảnh báo"
        : "Gợi ý";
    const esc = (s: string) => s.replace(/\|/g, "\\|").replace(/\n/g, " ");
    lines.push(
      `| ${idx + 1} | ${sev} | ${esc(iss.locationLabel)} | ${esc(iss.title)} | ${esc(iss.currentValue)} | ${esc(iss.expectedValue)} |`
    );
  });

  lines.push("");
  return lines.join("\n");
}
