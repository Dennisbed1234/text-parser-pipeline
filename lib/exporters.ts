export function downloadBlob(blob: Blob, filename: string): void {
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = filename;
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export function downloadText(lines: string[], filename: string): void {
  const body = lines.join("\n") + (lines.length ? "\n" : "");
  downloadBlob(new Blob([body], { type: "text/plain;charset=utf-8" }), filename);
}

export function downloadCsv(
  headers: string[],
  rows: string[][],
  filename: string
): void {
  const escape = (v: string) => `"${String(v ?? "").replace(/"/g, '""')}"`;
  const lines = [
    headers.map(escape).join(","),
    ...rows.map((r) => r.map((c) => escape(String(c ?? ""))).join(",")),
  ];
  downloadBlob(
    new Blob([lines.join("\n")], { type: "text/csv;charset=utf-8" }),
    filename
  );
}

export function downloadJson(data: unknown, filename: string): void {
  downloadBlob(
    new Blob([JSON.stringify(data, null, 2)], {
      type: "application/json;charset=utf-8",
    }),
    filename
  );
}

/** Minimal PDF with plain text lines (no external PDF lib). */
export function downloadPdf(lines: string[], filename: string): void {
  const escaped = lines
    .map((line) =>
      String(line)
        .replace(/\\/g, "\\\\")
        .replace(/\(/g, "\\(")
        .replace(/\)/g, "\\)")
    )
    .slice(0, 5000);

  const contentLines: string[] = ["BT", "/F1 10 Tf", "40 800 Td", "14 TL"];
  escaped.forEach((line, i) => {
    if (i === 0) contentLines.push(`(${line}) Tj`);
    else contentLines.push(`T* (${line}) Tj`);
  });
  contentLines.push("ET");
  const stream = contentLines.join("\n");

  const objects: string[] = [];
  objects.push("1 0 obj<< /Type /Catalog /Pages 2 0 R >>endobj");
  objects.push("2 0 obj<< /Type /Pages /Kids [3 0 R] /Count 1 >>endobj");
  objects.push(
    "3 0 obj<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>endobj"
  );
  objects.push(
    `4 0 obj<< /Length ${stream.length} >>stream\n${stream}\nendstream endobj`
  );
  objects.push(
    "5 0 obj<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>endobj"
  );

  let pdf = "%PDF-1.4\n";
  const offsets: number[] = [0];
  for (const obj of objects) {
    offsets.push(pdf.length);
    pdf += obj + "\n";
  }
  const xrefPos = pdf.length;
  pdf += `xref\n0 ${objects.length + 1}\n`;
  pdf += "0000000000 65535 f \n";
  for (let i = 1; i < offsets.length; i++) {
    pdf += `${String(offsets[i]).padStart(10, "0")} 00000 n \n`;
  }
  pdf += `trailer<< /Size ${objects.length + 1} /Root 1 0 R >>\n`;
  pdf += `startxref\n${xrefPos}\n%%EOF`;

  downloadBlob(new Blob([pdf], { type: "application/pdf" }), filename);
}

export async function downloadXlsx(
  headers: string[],
  rows: string[][],
  filename: string
): Promise<void> {
  const XLSX = await import("xlsx");
  const aoa = [headers, ...rows.map((r) => r.map((c) => String(c ?? "")))];
  const sheet = XLSX.utils.aoa_to_sheet(aoa);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, sheet, "Extracted");
  XLSX.writeFile(workbook, filename);
}

export async function downloadXls(
  headers: string[],
  rows: string[][],
  filename: string
): Promise<void> {
  const XLSX = await import("xlsx");
  const aoa = [headers, ...rows.map((r) => r.map((c) => String(c ?? "")))];
  const sheet = XLSX.utils.aoa_to_sheet(aoa);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, sheet, "Extracted");
  XLSX.writeFile(workbook, filename, { bookType: "biff8" });
}

/** Open mail client with a sample of addresses (mailto has size limits). */
export function openEmailDraft(emails: string[]): void {
  const sample = emails.slice(0, 40).join(",");
  const subject = encodeURIComponent("Extracted contacts");
  const body = encodeURIComponent(
    emails.length > 40
      ? `First 40 of ${emails.length} addresses:\n\n${emails.slice(0, 40).join("\n")}\n\n(Export full list as TXT/CSV for bulk use.)`
      : emails.join("\n")
  );
  window.location.href = `mailto:?bcc=${encodeURIComponent(sample)}&subject=${subject}&body=${body}`;
}
