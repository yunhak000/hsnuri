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
  talkDeal?: boolean;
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
  const isOrderSheet = (ws: ExcelJS.Worksheet) => {
    const headers = readHeaders(ws);
    return hasAnyHeader(headers, [ORIGINAL_ITEM_COL, "상품명", "품목명"])
      && hasAnyHeader(headers, [...ORIGINAL_ORDER_KEY_COLS]);
  };
  // 품목별로 나눈 시트도 같은 헤더를 쓰므로, 위치와 관계없이 원본 주문 시트 이름을 먼저 찾는다.
  const named = worksheets.find((ws) => /주문서확인처리|발주양식/.test(ws.name.normalize("NFC")) && isOrderSheet(ws));
  return named ?? worksheets.find(isOrderSheet) ?? worksheets[0] ?? null;
};

export const findSuplinWorksheet = (workbook: ExcelJS.Workbook) =>
  workbook.getWorksheet("수플린")
  ?? workbook.worksheets.find((sheet) => sheet.name.includes("수플린"));

// 엑셀명에 '톡딜' 또는 '원우'가 있으면 톡딜이다. 어드민(주문서_)은 제외한다.
export const isTalkDealFile = (fileName: string) => {
  const name = fileName.normalize("NFC");
  return !name.startsWith("주문서_") && /톡딜|원우/.test(name);
};
// 엑셀명 외에 시트 이름의 '원우', 주문 시트 상품약어의 '톡딜'로도 판별한다. 취소 시트 유무는 보지 않는다.
export const detectTalkDeal = (fileName: string, workbook: ExcelJS.Workbook) => {
  if (fileName.normalize("NFC").startsWith("주문서_")) return false;
  if (isTalkDealFile(fileName)) return true;
  if (workbook.worksheets.some((sheet) => sheet.name.normalize("NFC").includes("원우"))) return true;
  const sheet = pickWorksheet(workbook);
  if (!sheet) return false;
  const column = readHeaders(sheet).findIndex((header) => normalizeHeader(header) === normalizeHeader("상품약어")) + 1;
  if (!column) return false;
  let found = false;
  sheet.eachRow((row, rowNumber) => {
    if (!found && rowNumber > 1 && String(row.getCell(column).text ?? "").normalize("NFC").includes("톡딜")) found = true;
  });
  return found;
};

const talkDealSheetKeywords = ["주문서확인처리_원우_발주양식", "주문서확인처리", "발주양식", "수플린", "원우"];
const orderHeaders = ["상품약어", "쇼핑몰명", "★쇼핑몰 주문번호★"];
// 시트 위치와 상관없이 주문 시트를 찾는다. 양식이 바뀌어 이름이 달라져도 읽을 수 있도록
// 이름 키워드를 우선순위대로 보고, 없으면 주문 헤더가 있는 시트 중 행이 가장 많은 시트를 쓴다.
export const findTalkDealWorksheet = (workbook: ExcelJS.Workbook, fileName: string) => {
  const sheets = workbook.worksheets.filter((item) => item.name.normalize("NFC") !== "취소");
  for (const keyword of talkDealSheetKeywords) {
    const sheet = sheets.find((item) => item.name.normalize("NFC").includes(keyword));
    if (sheet) return sheet;
  }
  const withHeaders = sheets.filter((item) => {
    const names = new Set(readHeaders(item).map(normalizeHeader));
    return orderHeaders.every((header) => names.has(normalizeHeader(header)));
  });
  const sheet = withHeaders.sort((a, b) => b.actualRowCount - a.actualRowCount)[0];
  if (!sheet) {
    throw new Error(`${fileName}: 주문 시트를 찾지 못했습니다. 이름에 '주문서확인처리'가 들어가거나 '상품약어', '쇼핑몰명', '★쇼핑몰 주문번호★' 헤더가 있는 시트가 필요합니다.`);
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

  const isTalkDeal = detectTalkDeal(fileName, workbook);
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
    talkDeal: isTalkDeal,
  };
};

export const readExcelFile = async (file: File): Promise<TReadExcelResult> =>
  readOriginalWorkbook(file.name, await file.arrayBuffer());
