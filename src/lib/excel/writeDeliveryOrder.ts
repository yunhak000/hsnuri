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

const weightColors: Record<string, string> = {
  "1.5(S~M)": "FF7030A0", "1.5kg(S~M)": "FF7030A0", "5kg(S~M)": "FF7030A0",
  "2kg(2S)": "FFFFFF00", "2kg(S~M)": "FFFFFF00", "2kg(2L)": "FFFFFF00",
  "3kg(S~M)": "FFFFFF00", "3kg(2L)": "FFFFFF00", "4.5kg(2L)": "FFFFFF00",
  "4.5kg(3S)": "FF00B0F0",
};

const getWeightColor = (row: TDeliveryRow) => {
  if (row.newItem) return undefined;
  if (row.variety === "고당") return "FF00B0F0";
  if (row.variety !== "타이벡감귤") return undefined;
  if (row.kind === "세트" && row.weight === "3kg(S~M)") return "FF7030A0";
  return weightColors[row.weight];
};

export const downloadDeliveryOrder = async (rows: TDeliveryRow[], now = new Date()) => {
  const date = formatKstDateTime(now).slice(0, 10);
  const excelDate = (Date.parse(`${date}T00:00:00Z`) - Date.UTC(1899, 11, 30)) / 86_400_000;
  const workbook = new ExcelJS.Workbook();
  workbook.calcProperties.fullCalcOnLoad = true;
  const sheet = workbook.addWorksheet("전체", { views: [{ showGridLines: false }] });
  sheet.columns = [24, 12, 21, 10, 12, 12, 12].map((width) => ({ width }));

  sheet.mergeCells("A1:G1");
  const dateCell = sheet.getCell("A1");
  dateCell.value = { formula: "TODAY()", result: excelDate };
  dateCell.numFmt = "yyyy-mm-dd";
  dateCell.font = { name: "Helvetica Neue", size: 12 };
  dateCell.alignment = { horizontal: "center", vertical: "middle" };
  sheet.getRow(1).height = 21;
  sheet.mergeCells("A2:G2");
  const title = sheet.getCell("A2");
  title.value = "택 배 발 주(전체)";
  title.alignment = { horizontal: "center", vertical: "middle" };
  title.font = { name: "Helvetica Neue", size: 14, bold: true };
  sheet.getRow(2).height = 26;

  sheet.getRow(4).values = ["품종", "구분", "중량(kg)", "계", "카카오", "톡딜", "어드민"];
  const totals = { kakao: 0, talkDeal: 0, admin: 0 };
  const varieties = new Map<string, { start: number; end: number }>();
  const kinds = new Map<string, { start: number; end: number }>();
  const extend = (groups: typeof varieties, key: string, line: number) => {
    const group = groups.get(key) ?? { start: line, end: line };
    group.end = line;
    groups.set(key, group);
  };
  for (const [index, row] of rows.entries()) {
    const line = firstDataRow + index;
    const result = row.kakao + row.talkDeal + row.admin;
    sheet.getRow(line).values = [
      row.variety, row.kind, row.weight,
      { formula: `SUM(E${line}:G${line})`, result }, row.kakao, row.talkDeal, row.admin,
    ];
    totals.kakao += row.kakao;
    totals.talkDeal += row.talkDeal;
    totals.admin += row.admin;
    const color = row.newItem ? "FFFFF3CD" : colors[row.variety];
    if (color) for (let column = 1; column <= 7; column += 1) sheet.getCell(line, column).fill = fill(color);
    if (row.newItem) {
      sheet.getRow(line).height = Math.max(18, Math.ceil(row.variety.length / 13) * 15);
    } else {
      extend(varieties, row.variety, line);
      extend(kinds, `${row.variety}/${row.kind}`, line);
    }
  }
  const totalBoxes = totals.kakao + totals.talkDeal + totals.admin;
  if (!Number.isSafeInteger(totalBoxes)) {
    throw new Error("택배 발주양식의 총 박스 수가 정확하게 저장할 수 있는 정수 범위를 넘었어요.");
  }
  for (const { start, end } of varieties.values()) {
    if (end > start) sheet.mergeCells(start, 1, end, 1);
  }
  for (const { start, end } of kinds.values()) {
    if (end > start) sheet.mergeCells(start, 2, end, 2);
  }

  const totalLine = firstDataRow + rows.length;
  sheet.mergeCells(`A${totalLine}:C${totalLine}`);
  sheet.getCell(`A${totalLine}`).value = "총계";
  for (const [column, result] of [["D", totalBoxes], ["E", totals.kakao], ["F", totals.talkDeal], ["G", totals.admin]] as const) {
    sheet.getCell(`${column}${totalLine}`).value = { formula: `SUM(${column}${firstDataRow}:${column}${totalLine - 1})`, result };
  }

  const border: Partial<ExcelJS.Border> = { style: "thin", color: { argb: "FFD1D5DB" } };
  for (let line = 4; line <= totalLine; line += 1) {
    const isBand = line === 4 || line === totalLine;
    const row = sheet.getRow(line);
    row.height ??= isBand ? 20 : 16;
    for (let column = 1; column <= 7; column += 1) {
      const cell = row.getCell(column);
      cell.font = { name: "Helvetica Neue", size: 10, bold: isBand || column === 1 || column === 3, color: { argb: "FF202B37" } };
      cell.alignment = { horizontal: !isBand && column >= 4 ? "right" : "center", vertical: "middle", wrapText: column === 1 };
      cell.border = { top: border, left: border, bottom: border, right: border };
      if (column >= 4 && line > 4) cell.numFmt = column >= 5 && !isBand ? "#,##0;-#,##0;;@" : "#,##0";
      if (isBand) cell.fill = fill(line === 4 ? "FFF5F5F5" : "FFFFEAA7");
    }
  }
  for (const [index, row] of rows.entries()) {
    const accent = getWeightColor(row);
    if (!accent) continue;
    const cell = sheet.getCell(firstDataRow + index, 3);
    cell.fill = fill(accent);
    cell.font = { ...cell.font, bold: true, color: { argb: accent === "FF7030A0" ? "FFFFFFFF" : "FF202B37" } };
  }

  const buffer = await workbook.xlsx.writeBuffer();
  saveAs(new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }),
    `${date}_한섬누리_택배발주_전체.xlsx`);
};
