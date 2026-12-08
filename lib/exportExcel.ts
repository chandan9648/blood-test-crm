/** Professional .xlsx export: green bold header, frozen header row, filters, sized columns, light borders. */
export type SheetSpec = { name: string; rows: Record<string, string | number>[]; columns: string[]; wrap?: string[] };

const HEADER_GREEN = "FF1E7B45";
const BORDER = { style: "thin" as const, color: { argb: "FFD9DEE5" } };

export async function downloadStyledExcel(sheets: SheetSpec[], filename: string) {
  const ExcelJS = (await import("exceljs")).default;
  const wb = new ExcelJS.Workbook();
  wb.creator = "CareTrack CRM";
  wb.created = new Date();

  for (const spec of sheets) {
    const ws = wb.addWorksheet(spec.name, { views: [{ state: "frozen", ySplit: 1 }] });
    ws.columns = spec.columns.map(key => {
      const longest = Math.max(key.length, ...spec.rows.map(r => String(r[key] ?? "").length));
      const wrap = spec.wrap?.includes(key);
      return { header: key, key, width: Math.min(Math.max(longest + 3, 10), wrap ? 60 : 40) };
    });
    spec.rows.forEach(r => ws.addRow(r));

    const header = ws.getRow(1);
    header.height = 22;
    header.eachCell(cell => {
      cell.font = { bold: true, color: { argb: "FFFFFFFF" }, size: 11 };
      cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: HEADER_GREEN } };
      cell.alignment = { vertical: "middle", horizontal: "center", wrapText: true };
      cell.border = { top: BORDER, left: BORDER, bottom: BORDER, right: BORDER };
    });
    ws.eachRow((row, n) => {
      if (n === 1) return;
      row.eachCell({ includeEmpty: true }, (cell, col) => {
        const key = spec.columns[col - 1];
        cell.border = { top: BORDER, left: BORDER, bottom: BORDER, right: BORDER };
        cell.alignment = { vertical: "top", wrapText: !!spec.wrap?.includes(key), horizontal: typeof cell.value === "number" ? "center" : "left" };
        if (n % 2 === 1) cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF4F8F5" } };
      });
    });
    if (spec.columns.length) ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: spec.columns.length } };
  }

  const buf = await wb.xlsx.writeBuffer();
  const url = URL.createObjectURL(new Blob([buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
  const a = document.createElement("a");
  a.href = url; a.download = filename; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
