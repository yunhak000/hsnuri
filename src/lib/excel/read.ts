import ExcelJS from "exceljs";
import {
  ORIGINAL_ITEM_COL,
  ORIGINAL_ORDER_KEY_COLS,
} from "@/lib/constants/excel";
import { normalizeHeader } from "@/lib/utils/normalize";
import { getOriginalOrderKey } from "@/lib/utils/orderKey";

export type TExcelRow = Record<string, unknown>;

export type TReadExcelResult = {
  headers: string[];
  rows: TExcelRow[];
  rowNumbers: number[];
  originalWorkbookBuffer?: ArrayBuffer;
  suplinSheetName?: string;
  autoCancelledOrderCount: number;
};

export const readHeaders = (worksheet: ExcelJS.Worksheet) => {
  const headers: string[] = [];

  worksheet.getRow(1).eachCell((cell, colNumber) => {
    headers[colNumber - 1] = String(cell.value ?? "").trim();
  });

  return headers;
};

const hasAnyHeader = (headers: string[], candidates: string[]) => {
  const set = new Set(headers.map((h) => normalizeHeader(h)));
  return candidates.some((c) => set.has(normalizeHeader(c)));
};

export const pickWorksheet = (workbook: ExcelJS.Workbook) => {
  const worksheets = workbook.worksheets;
  if (worksheets.length === 0) return null;

  for (const ws of worksheets) {
    const headers = readHeaders(ws);
    const hasItem = hasAnyHeader(headers, [ORIGINAL_ITEM_COL, "상품명", "품목명"]);
    const hasOrderKey = hasAnyHeader(headers, [...ORIGINAL_ORDER_KEY_COLS]);

    if (hasItem && hasOrderKey) return ws;
  }

  return worksheets[0] ?? null;
};

export const findSuplinWorksheet = (workbook: ExcelJS.Workbook) =>
  workbook.getWorksheet("수플린")
  ?? workbook.worksheets.find((sheet) => sheet.name.includes("수플린"));

export const isTalkDealFile = (fileName: string) => /_톡딜\.xlsx$/iu.test(fileName.normalize("NFC"));

export const findTalkDealWorksheet = (workbook: ExcelJS.Workbook, fileName: string) => {
  const sheet = workbook.worksheets.find((item) =>
    item.name.normalize("NFC").includes("주문서확인처리_원우_발주양식"));
  if (!sheet) {
    throw new Error(`${fileName}: 이름에 '주문서확인처리_원우_발주양식'이 들어간 시트를 찾지 못했습니다.`);
  }
  return sheet;
};

export const readWorksheetRows = (worksheet: ExcelJS.Worksheet, headers: string[], excludedKeys?: Set<string>) => {
  const rows: TExcelRow[] = [];
  const rowNumbers: number[] = [];
  const cancelledKeys = new Set<string>();

  worksheet.eachRow((row, rowNumber) => {
    if (rowNumber === 1) return;

    const rowData: TExcelRow = {};

    headers.forEach((header, index) => {
      const cellValue = row.getCell(index + 1).value;
      rowData[header] = cellValue ?? "";
    });

    if (excludedKeys?.size) {
      const key = getOriginalOrderKey(rowData);
      if (excludedKeys.has(key)) {
        cancelledKeys.add(key);
        return;
      }
    }
    rows.push(rowData);
    rowNumbers.push(rowNumber);
  });
  return { rows, rowNumbers, autoCancelledOrderCount: cancelledKeys.size };
};

export const findCancellationWorksheet = (workbook: ExcelJS.Workbook) =>
  workbook.worksheets.find((item) => item.name.normalize("NFC") === "취소");

export const getTalkDealCancelledKeys = (workbook: ExcelJS.Workbook) => {
  const sheet = findCancellationWorksheet(workbook);
  if (!sheet) return new Set<string>();
  const { rows } = readWorksheetRows(sheet, readHeaders(sheet));
  return new Set(rows.map(getOriginalOrderKey).filter(Boolean));
};

export const readOriginalWorkbook = async (fileName: string, buffer: ArrayBuffer): Promise<TReadExcelResult> => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer);

  const isTalkDeal = isTalkDealFile(fileName);
  const suplinSheet = isTalkDeal ? undefined : findSuplinWorksheet(workbook);
  if (!isTalkDeal && !suplinSheet && fileName.includes("수플린")) {
    throw new Error(`${fileName}: 이름에 '수플린'이 들어간 시트를 찾지 못했습니다.`);
  }
  const worksheet = isTalkDeal ? findTalkDealWorksheet(workbook, fileName) : suplinSheet ?? pickWorksheet(workbook);
  if (!worksheet) {
    throw new Error("엑셀 시트를 찾을 수 없습니다.");
  }

  const headers = readHeaders(worksheet);
  const excludedKeys = isTalkDeal ? getTalkDealCancelledKeys(workbook) : undefined;
  return {
    headers,
    ...readWorksheetRows(worksheet, headers, excludedKeys),
    originalWorkbookBuffer: buffer,
    suplinSheetName: suplinSheet?.name,
  };
};

export const readExcelFile = async (file: File): Promise<TReadExcelResult> =>
  readOriginalWorkbook(file.name, await file.arrayBuffer());
