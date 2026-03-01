import * as XLSX from "xlsx";

export type SheetData = (string | number | boolean | null)[][];

export function readExcelFile(buffer: ArrayBuffer): {
  workbook: XLSX.WorkBook;
  sheets: Record<string, SheetData>;
} {
  const workbook = XLSX.read(buffer, { type: "array" });

  const sheets: Record<string, SheetData> = {};
  workbook.SheetNames.forEach((name) => {
    const ws = workbook.Sheets[name];
    sheets[name] = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });
  });

  return { workbook, sheets };
}

export function writeExcelFile(
  sheets: Record<string, SheetData>,
  sheetOrder?: string[]
): Blob {
  const workbook = XLSX.utils.book_new();

  const names = sheetOrder ?? Object.keys(sheets);
  names.forEach((name) => {
    const ws = XLSX.utils.aoa_to_sheet(sheets[name]);
    XLSX.utils.book_append_sheet(workbook, ws, name);
  });

  const buffer = XLSX.write(workbook, { type: "array", bookType: "xlsx" });
  return new Blob([buffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
}
