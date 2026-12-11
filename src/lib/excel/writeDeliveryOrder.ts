import ExcelJS from "exceljs";
import { saveAs } from "file-saver";
import { formatKstDateTime } from "@/lib/utils/datetime";
import type { TDeliveryRow } from "./deliveryOrder";

const firstDataRow = 5;
const colors: Record<string, string> = {
  레드향: "FFFADBD8",
  한라봉: "FFD9EAD3",
  황금향: "FFFFF2CC",
  천혜향: "FFFCE5CD",
};
const fill = (argb: string): ExcelJS.Fill => ({
  type: "pattern", pattern: "solid", fgColor: { argb },
});

export const downloadDeliveryOrder = async (rows: TDeliveryRow[], now = new Date()) => {
  const date = formatKstDateTime(now).slice(0, 10);
  const excelDate = (Date.parse(`${date}T00:00:00Z`) - Date.UTC(1899, 11, 30)) / 86_400_000;
  const workbook = new ExcelJS.Workbook();
  workbook.calcProperties.fullCalcOnLoad = true;
  const sheet = workbook.addWorksheet("전체", { views: [{ showGridLines: false }] });
  sheet.columns = [32, 16, 17, 12, 12, 12, 10].map((width) => ({ width }));
  sheet.getColumn("G").hidden = true;

  const dateCell = sheet.getCell("A1");
  dateCell.value = { formula: "TODAY()", result: excelDate };
  dateCell.numFmt = "yyyy-mm-dd";
  dateCell.font = { name: "Helvetica Neue", size: 10 };
  sheet.mergeCells("A2:F2");
  const title = sheet.getCell("A2");
  title.value = " 택  배  발  주(전체)";
  title.alignment = { horizontal: "center", vertical: "middle" };
  title.font = { name: "Helvetica Neue", size: 14, bold: true };
  sheet.getRow(2).height = 26;

  sheet.getRow(4).values = ["품종", "구분", "중량(kg)", "계", "카카오", "어드민", "기타"];
  const totals = { kakao: 0, admin: 0 };
  const groups = new Map<string, { start: number; end: number }>();
  for (const [index, row] of rows.entries()) {
    const line = firstDataRow + index;
    sheet.getRow(line).values = [
      row.variety, row.kind, row.weight,
      { formula: `E${line}+F${line}`, result: row.kakao + row.admin }, row.kakao, row.admin,
    ];
    totals.kakao += row.kakao;
    totals.admin += row.admin;
    const color = row.newItem ? "FFFFF3CD" : colors[row.variety];
    if (color) for (let column = 1; column <= 6; column += 1) sheet.getCell(line, column).fill = fill(color);
    if (row.newItem) {
      sheet.getRow(line).height = Math.max(17, Math.ceil(row.variety.length / 16) * 15);
    } else {
      const group = groups.get(row.variety) ?? { start: line, end: line };
      group.end = line;
      groups.set(row.variety, group);
    }
  }
  if (!Number.isSafeInteger(totals.kakao + totals.admin)) {
    throw new Error("택배 발주양식의 총 박스 수가 정확하게 저장할 수 있는 정수 범위를 넘었어요.");
  }
  for (const { start, end } of groups.values()) {
    if (end > start) sheet.mergeCells(start, 1, end, 1);
  }

  const totalLine = firstDataRow + rows.length;
  sheet.mergeCells(`A${totalLine}:C${totalLine}`);
  sheet.getCell(`A${totalLine}`).value = "총계";
  sheet.getCell(`D${totalLine}`).value = { formula: `SUM(D${firstDataRow}:D${totalLine - 1})`, result: totals.kakao + totals.admin };
  sheet.getCell(`E${totalLine}`).value = { formula: `SUM(E${firstDataRow}:E${totalLine - 1})`, result: totals.kakao };
  sheet.getCell(`F${totalLine}`).value = { formula: `SUM(F${firstDataRow}:F${totalLine - 1})`, result: totals.admin };

  const border: Partial<ExcelJS.Border> = { style: "thin", color: { argb: "FFD1D5DB" } };
  for (let line = 4; line <= totalLine; line += 1) {
    const isBand = line === 4 || line === totalLine;
    const row = sheet.getRow(line);
    row.height ??= isBand ? 20 : 16;
    for (let column = 1; column <= 6; column += 1) {
      const cell = row.getCell(column);
      cell.font = { name: "Helvetica Neue", size: 10, bold: isBand || column === 1, color: { argb: "FF202B37" } };
      cell.alignment = { horizontal: !isBand && column >= 4 ? "right" : "center", vertical: "middle", wrapText: column === 1 };
      cell.border = { top: border, left: border, bottom: border, right: border };
      if (column >= 4 && line > 4) cell.numFmt = "#,##0";
      if (isBand) cell.fill = fill(line === 4 ? "FFE8EDF2" : "FFDFEAF3");
    }
  }

  const buffer = await workbook.xlsx.writeBuffer();
  saveAs(new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }),
    `${date}_한섬누리_택배발주_전체.xlsx`);
};
