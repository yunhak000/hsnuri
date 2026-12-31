import ExcelJS from "exceljs";
import { saveAs } from "file-saver";
import { formatKstDateTime } from "@/lib/utils/datetime";
import type { TDeliveryRow } from "./deliveryOrder";

const firstDataRow = 5;
const fontName = "Malgun Gothic";
const black = "FF000000";
const purple = "FFBD9ED9";
const quantityFormat = "#,##0;-#,##0;;@";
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
  "1.5(S~M)": purple, "1.5kg(S~M)": purple, "5kg(S~M)": purple,
  "2kg(2S)": "FFFFFF00", "2kg(S~M)": "FFFFFF00", "2kg(2L)": "FFFFFF00",
  "3kg(S~M)": "FFFFFF00", "3kg(2L)": "FFFFFF00", "4.5kg(2L)": "FFFFFF00",
  "4.5kg(3S)": "FF00B0F0",
};

const varietyLabel = (row: TDeliveryRow) => {
  if (row.variety !== "고당" || row.newItem) return row.variety;
  if (row.kind === "벌크") return "12↑ 고당";
  if (row.kind === "세트") return "13↑ 고당";
  return row.variety;
};

const getWeightColor = (row: TDeliveryRow) => {
  if (row.newItem) return undefined;
  if (row.variety === "고당") return "FF00B0F0";
  if (row.variety !== "타이벡감귤") return undefined;
  if (row.kind === "세트" && row.weight === "3kg(S~M)") return purple;
  return weightColors[row.weight];
};

export const downloadDeliveryOrder = async (rows: TDeliveryRow[], now = new Date()) => {
  const date = formatKstDateTime(now).slice(0, 10);
  const excelDate = (Date.parse(`${date}T00:00:00Z`) - Date.UTC(1899, 11, 30)) / 86_400_000;
  const workbook = new ExcelJS.Workbook();
  workbook.calcProperties.fullCalcOnLoad = true;
  const sheet = workbook.addWorksheet("전체", { views: [{ showGridLines: false }] });
  const quantityWidth = 8.57; // Excel 기본 글꼴 기준 약 60px
  sheet.columns = [24, 12, 21, quantityWidth, quantityWidth, quantityWidth, quantityWidth, 12].map((width) => ({ width }));

  const hidePersonal = !rows.some(row => row.personal > 0);
  sheet.getColumn("H").hidden = hidePersonal;
  const lastVisibleColumn = hidePersonal ? 7 : 8;
  sheet.mergeCells("A1:H1");
  const dateCell = sheet.getCell("A1");
  dateCell.value = { formula: "TODAY()", result: excelDate };
  dateCell.numFmt = "yyyy-mm-dd";
  dateCell.font = { name: fontName, size: 12, color: { argb: black } };
  dateCell.alignment = { horizontal: "center", vertical: "middle" };
  sheet.getRow(1).height = 17;
  sheet.mergeCells("A2:H2");
  const title = sheet.getCell("A2");
  title.value = "택 배 발 주(전체)";
  title.alignment = { horizontal: "center", vertical: "middle" };
  title.font = { name: fontName, size: 14, bold: true, color: { argb: black } };
  sheet.getRow(2).height = 22;
  sheet.getRow(3).height = 5;

  sheet.getRow(4).values = ["품종", "구분", "중량(kg)", "계", "카카오", "톡딜", "어드민", "개인발주"];
  const totals = { kakao: 0, talkDeal: 0, admin: 0, personal: 0 };
  const varieties = new Map<string, { start: number; end: number }>();
  const kinds = new Map<string, { start: number; end: number }>();
  const extend = (groups: typeof varieties, key: string, line: number) => {
    const group = groups.get(key) ?? { start: line, end: line };
    group.end = line;
    groups.set(key, group);
  };
  for (const [index, row] of rows.entries()) {
    const line = firstDataRow + index;
    const result = row.kakao + row.talkDeal + row.admin + row.personal;
    sheet.getRow(line).values = [
      varietyLabel(row), row.kind, row.weight,
      { formula: `SUM(E${line}:H${line})`, result }, row.kakao, row.talkDeal, row.admin, row.personal,
    ];
    totals.kakao += row.kakao;
    totals.talkDeal += row.talkDeal;
    totals.admin += row.admin;
    totals.personal += row.personal;
    const color = row.newItem ? "FFFFF3CD" : colors[row.variety];
    if (color) {
      for (let column = 1; column <= 3; column += 1) sheet.getCell(line, column).fill = fill(color);
      for (let column = 4; column <= 8; column += 1) sheet.getCell(line, column).fill = fill("FFFFFFFF");
    }
    if (row.admin > 0) sheet.getCell(line, 7).fill = fill("FFDDEBF7");
    if (row.newItem) {
      // 이 폭에서는 한글 약 16자가 한 줄에 들어간다. 영문·숫자·공백은 폭이 더 좁다.
      const displayWidth = Array.from(row.variety).reduce((width, char) =>
        width + (char === " " ? 0.35 : char.charCodeAt(0) < 128 ? 0.6 : 1), 0);
      const wrappedLines = Math.ceil(displayWidth / 16);
      sheet.getRow(line).height = Math.max(15.5, wrappedLines * 14.5);
    } else {
      extend(varieties, varietyLabel(row), line);
      extend(kinds, `${row.variety}/${row.kind}`, line);
    }
  }
  const totalBoxes = totals.kakao + totals.talkDeal + totals.admin + totals.personal;
  if (!Number.isSafeInteger(totalBoxes)) {
    throw new Error("택배 발주양식의 총 박스 수가 정확하게 저장할 수 있는 정수 범위를 넘었어요.");
  }
  for (const { start, end } of varieties.values()) {
    if (end > start) sheet.mergeCellsWithoutStyle(start, 1, end, 1);
  }
  for (const { start, end } of kinds.values()) {
    if (end > start) sheet.mergeCellsWithoutStyle(start, 2, end, 2);
  }

  const totalLine = firstDataRow + rows.length;
  sheet.mergeCellsWithoutStyle(`A${totalLine}:C${totalLine}`);
  sheet.getCell(`A${totalLine}`).value = "총계";
  for (const [column, result] of [["D", totalBoxes], ["E", totals.kakao], ["F", totals.talkDeal], ["G", totals.admin], ["H", totals.personal]] as const) {
    sheet.getCell(`${column}${totalLine}`).value = { formula: `SUM(${column}${firstDataRow}:${column}${totalLine - 1})`, result };
  }

  const grid: Partial<ExcelJS.Border> = { style: "thin", color: { argb: black } };
  const divider: Partial<ExcelJS.Border> = { style: "double", color: { argb: black } };
  const startsVariety = (line: number) =>
    line > firstDataRow && line < totalLine
    && varietyLabel(rows[line - firstDataRow - 1]) !== varietyLabel(rows[line - firstDataRow]);
  const frame: Partial<ExcelJS.Border> = { style: "thick", color: { argb: black } };
  for (let line = 4; line <= totalLine; line += 1) {
    const isTotal = line === totalLine;
    const isBand = line === 4 || isTotal;
    const item = rows[line - firstDataRow];
    const row = sheet.getRow(line);
    row.height ??= isBand ? 17 : 15.5;
    for (let column = 1; column <= 8; column += 1) {
      const cell = row.getCell(column);
      const isItemLabel = !isBand && column <= 3;
      cell.font = { name: fontName, size: isItemLabel ? 11 : 10, bold: isBand || isItemLabel || column === 4, color: { argb: black } };
      cell.alignment = { horizontal: "center", vertical: "middle", wrapText: column === 1 };
      const mergedGroup = item && !item.newItem
        ? column === 1 ? varieties.get(varietyLabel(item)) : column === 2 ? kinds.get(`${item.variety}/${item.kind}`) : undefined
        : undefined;
      // The merged cell anchor also carries the border of the range's last row.
      const bottomLine = mergedGroup && line === mergedGroup.start ? mergedGroup.end : line;
      cell.border = {
        top: line === 4 ? frame : startsVariety(line) ? divider : !mergedGroup || line === mergedGroup.start ? grid : undefined,
        bottom: isTotal ? frame : startsVariety(bottomLine + 1) ? divider : !mergedGroup || line === mergedGroup.start || line === mergedGroup.end ? grid : undefined,
        left: column === 1 ? frame : isTotal && column <= 3 ? undefined : grid,
        right: column >= lastVisibleColumn ? frame : isTotal && column === 2 ? undefined : grid,
      };
      if (column >= 4 && line > 4) cell.numFmt = quantityFormat;
      if (isBand) cell.fill = fill(line === 4 ? "FFF5F5F5" : "FFFFEAA7");
    }
  }
  for (const [index, row] of rows.entries()) {
    const accent = getWeightColor(row);
    if (!accent) continue;
    const cell = sheet.getCell(firstDataRow + index, 3);
    cell.fill = fill(accent);
  }

  const buffer = await workbook.xlsx.writeBuffer();
  saveAs(new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }),
    `${date}_한섬누리_택배발주_전체.xlsx`);
};
