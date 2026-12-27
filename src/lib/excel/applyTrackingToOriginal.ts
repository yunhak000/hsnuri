import ExcelJS from "exceljs";
import { combineOrderDetails, displayItem, readOrderDetails, type TUnmatchedRow } from "./unmatched";
import { saveAs } from "file-saver";
import {
  ORIGINAL_ORDER_KEY_COLS,
  ORIGINAL_TRACKING_COL, // "운송장번호"
} from "@/lib/constants/excel";
import { makeDatedFileName } from "@/lib/utils/filename";
import { normalizeHeader, toText } from "@/lib/utils/normalize";
import { patchOriginalWorkbook, type TCellPatch, type TSheetPatch } from "@/lib/excel/patchOriginalWorkbook";
import { isSabangnetHeaders } from "@/lib/excel/orderFormat";
import { detectTalkDeal, findSuplinWorksheet, findTalkDealWorksheet, getTalkDealCancelledKeys, pickWorksheet } from "@/lib/excel/read";
import { addCancellationPatches } from "./cancellationWorkbook";

import { getOriginalOrderKey } from "@/lib/utils/orderKey";

type TRow = Record<string, unknown>;

export type TApplyResult = {
  updatedHeaders: string[];
  updatedRows: TRow[];
  unmatched: TUnmatchedRow[];
  duplicates: Array<{ key: string; count: number }>;
};

const ALT_TRACKING_COL = "송장번호";

const getHeader = (originalHeaders: string[], wanted: string) => {
  const headerMap = new Map<string, string>();
  for (const h of originalHeaders) headerMap.set(normalizeHeader(h), h);
  return headerMap.get(normalizeHeader(wanted)) ?? wanted;
};

const hasHeader = (originalHeaders: string[], wanted: string) =>
  originalHeaders.some((h) => normalizeHeader(h) === normalizeHeader(wanted));

// 운송장번호(2) / 송장번호(2) 같은 컬럼명 생성
const trackingNthHeader = (baseTrackingHeader: string, n: number) =>
  `${baseTrackingHeader}(${n})`;

export const applyTracking = (
  originalHeaders: string[],
  originalRows: TRow[],
  replyMap: Map<string, string[]>, // 고객주문번호 -> 운송장번호[]
  source: { fileName?: string; rowNumbers?: number[] } = {},
): TApplyResult => {
  replyMap = new Map(Array.from(replyMap, ([key, values]) => [
    key, Array.from(new Set(values.map((value) => value.trim()).filter(Boolean))),
  ]));
  // ✅ tracking 컬럼 선택 규칙
  // - 원본에 "송장번호"가 있으면: "송장번호" 기반으로 넣고 확장도 "송장번호(2..)"
  // - 아니면: 기존대로 "운송장번호" 기반
  const trackingBaseWanted = hasHeader(originalHeaders, ALT_TRACKING_COL)
    ? ALT_TRACKING_COL
    : ORIGINAL_TRACKING_COL;

  const trackingHeader = getHeader(originalHeaders, trackingBaseWanted);

  // duplicate keys in original (실제 사용 키 기준)
  const counts = new Map<string, number>();
  for (const r of originalRows) {
    const k = getOriginalOrderKey(r);
    if (!k) continue;
    counts.set(k, (counts.get(k) ?? 0) + 1);
  }
  const duplicates = Array.from(counts.entries())
    .filter(([, c]) => c > 1)
    .map(([key, count]) => ({ key, count }));

  // apply (immutable clone)
  const updated: TRow[] = originalRows.map((r) => ({ ...r }));
  const unmatched: TUnmatchedRow[] = [];

  // index: key -> row indexes
  const index = new Map<string, number[]>();
  updated.forEach((r, i) => {
    const k = getOriginalOrderKey(r);
    if (!k) {
      unmatched.push({
        customerOrderNo: "",
        ...readOrderDetails(r),
        tracking: toText(r[trackingHeader]).trim(),
        source: "원본",
        sourceFileName: source.fileName,
        rowNumber: source.rowNumbers?.[i],
        reason: "원본 주문번호 비어있음 (상품주문번호 / ★쇼핑몰 주문번호★ / 고객주문번호)",
      });
      return;
    }
    const arr = index.get(k) ?? [];
    arr.push(i);
    index.set(k, arr);
  });

  // replyMap에서 최대 운송장 개수(= 필요한 추가 컬럼 수)
  let maxTrackingCount = 1;
  for (const list of replyMap.values()) {
    if (list.length > maxTrackingCount) maxTrackingCount = list.length;
  }

  // ✅ 최종 헤더 구성
  const updatedHeaders = [...originalHeaders];

  const hasTrackingBase = updatedHeaders.some(
    (h) => normalizeHeader(h) === normalizeHeader(trackingHeader),
  );
  if (!hasTrackingBase) updatedHeaders.push(trackingHeader);

  for (let n = 2; n <= maxTrackingCount; n += 1) {
    const h = trackingNthHeader(trackingHeader, n);
    if (
      !updatedHeaders.some((x) => normalizeHeader(x) === normalizeHeader(h))
    ) {
      updatedHeaders.push(h);
    }
  }

  // ✅ 매핑 적용
  // - 1) 회신에는 있지만 원본에 없는 주문번호 → unmatched (회신 기준)
  // - 2) 원본에는 있지만 회신에 없는 주문번호 → unmatched (원본 기준)
  const originalKeys = new Set(index.keys());

  for (const [customerOrderNo, trackingList] of replyMap.entries()) {
    const idxs = index.get(customerOrderNo);

    if (!idxs || idxs.length === 0) {
      // 회신에 운송장이 여러 개면 모두 unmatched로 기록 (원본에 없는 주문번호)
      for (const t of trackingList) {
        unmatched.push({ customerOrderNo, tracking: t, source: "회신", reason: "원본에 없는 주문번호" });
      }
      continue;
    }

    // replyMap에 등장한 키는 "원본에도 회신도 있는 키"로 간주
    originalKeys.delete(customerOrderNo);

    for (const idx of idxs) {
      // 1번째는 base 컬럼
      const setTracking = (header: string, value: string) => {
        const existing = toText(updated[idx][header]).trim();
        if (existing && value && existing !== value) {
          throw new Error("원본 운송장 값과 회신이 다릅니다. 기존 값은 변경하지 않았습니다.");
        }
        if (!existing && value) updated[idx][header] = value;
      };
      setTracking(trackingHeader, trackingList[0] ?? "");

      // 2번째부터는 확장 컬럼
      for (let n = 2; n <= trackingList.length; n += 1) {
        const h = trackingNthHeader(trackingHeader, n);
        setTracking(h, trackingList[n - 1] ?? "");
      }

      // 나머지 확장 컬럼 빈값 보장
      for (let n = trackingList.length + 1; n <= maxTrackingCount; n += 1) {
        const h = trackingNthHeader(trackingHeader, n);
        if (!(h in updated[idx])) updated[idx][h] = "";
      }
    }
  }

  // ✅ 원본에는 있지만 회신에 없는 주문번호를 unmatched에 추가
  for (const key of originalKeys) {
    const indexes = index.get(key) ?? [];
    unmatched.push({
      customerOrderNo: key, tracking: "", source: "원본", sourceFileName: source.fileName,
      ...combineOrderDetails(indexes.map((i) => readOrderDetails(originalRows[i]))),
      rowNumber: indexes.length === 1 ? source.rowNumbers?.[indexes[0]] : undefined,
      reason: "회신에 유효한 운송장번호 없음",
    });
  }

  // ✅ 모든 row에 tracking 컬럼 빈값 보장
  for (const r of updated) {
    if (!(trackingHeader in r)) r[trackingHeader] = "";
    for (let n = 2; n <= maxTrackingCount; n += 1) {
      const h = trackingNthHeader(trackingHeader, n);
      if (!(h in r)) r[h] = "";
    }
  }

  return { updatedHeaders, updatedRows: updated, unmatched, duplicates };
};

const isTrackingCol = (header: string) => {
  const n = normalizeHeader(header);
  return (
    n.startsWith(normalizeHeader("운송장번호")) ||
    n.startsWith(normalizeHeader("송장번호"))
  );
};

const countNonEmptyTrackingCells = (headers: string[], rows: TRow[]) => {
  const trackingHeaders = headers.filter(isTrackingCol);
  let n = 0;
  for (const row of rows) {
    for (const h of trackingHeaders) {
      if (String(toText(row[h] ?? "")).trim() !== "") n += 1;
    }
  }
  return n;
};

const stripXlsx = (name: string) => name.replace(/\.xlsx$/i, "").trim();

const sanitizeDownloadBaseName = (name: string) => {
  const cleaned = String(name ?? "")
    .replace(/[\u0000-\u001f\u007f]/g, "")
    .replace(/[\\/:*?"<>|]/g, "_")
    .replace(/\s+/g, " ")
    .trim();
  const safe = cleaned.length > 200 ? cleaned.slice(0, 200).trim() : cleaned;
  return safe || "한섬누리";
};

const makeFinalOriginalFileName = (
  originalFileName: string,
  headers: string[],
  rows: TRow[],
) => {
  const base = sanitizeDownloadBaseName(stripXlsx(originalFileName));
  const count = countNonEmptyTrackingCells(headers, rows);
  return `${base}_운송장번호_반영완료_${count}건.xlsx`;
};

const fillTrackingInWorksheets = (
  worksheets: ExcelJS.Worksheet[],
  headers: string[],
  rows: TRow[],
  replyTrackingByOrder: Record<string, string[]> = {},
) => {
  const trackingHeaders = headers.filter(isTrackingCol);
  const trackingByKey = new Map<string, string[]>();
  const uniqueTracking = (values: string[]) => Array.from(new Set(values.map((value) => value.trim()).filter(Boolean)));
  for (const row of rows) {
    const key = getOriginalOrderKey(row);
    if (key) trackingByKey.set(key, uniqueTracking(trackingHeaders.map((header) => toText(row[header]))));
  }
  for (const [key, values] of Object.entries(replyTrackingByOrder)) {
    trackingByKey.set(key, uniqueTracking(values));
  }

  const patches: TSheetPatch[] = [];
  for (const worksheet of worksheets) {
    const cells = new Map<string, TCellPatch>();
    const columns = new Map<string, number>();
    let lastHeaderColumn = 0;
    worksheet.getRow(1).eachCell((cell, column) => {
      const header = normalizeHeader(toText(cell.value));
      if (!header) return;
      columns.set(header, column);
      lastHeaderColumn = Math.max(lastHeaderColumn, column);
    });
    const keyColumns = ORIGINAL_ORDER_KEY_COLS.map((header) => columns.get(normalizeHeader(header)));
    const trackingBase = columns.has(normalizeHeader(ALT_TRACKING_COL)) ? ALT_TRACKING_COL : ORIGINAL_TRACKING_COL;
    const baseColumn = columns.get(normalizeHeader(trackingBase));
    if (!keyColumns.some(Boolean) || !baseColumn) continue;

    // 서식만 남은 빈 열은 무시하고, 실제 제목 바로 다음 열부터 추가한다.
    let nextColumn = lastHeaderColumn + 1;
    const occupiedColumns = new Set<number>();
    worksheet.eachRow((row) => row.eachCell((cell, column) => {
      if (cell.value !== null && cell.value !== undefined && cell.value !== "") occupiedColumns.add(column);
    }));

    worksheet.eachRow((row, rowNumber) => {
      if (rowNumber === 1) return;
      const key = keyColumns.map((column) => column ? toText(row.getCell(column).value).trim() : "").find(Boolean) ?? "";
      const source = trackingByKey.get(key);
      if (!source) return;

      source.forEach((value, index) => {
        const targetHeader = index === 0 ? trackingBase : trackingNthHeader(trackingBase, index + 1);
        let column = columns.get(normalizeHeader(targetHeader));
        if (!column) {
          while (occupiedColumns.has(nextColumn)) nextColumn += 1;
          column = nextColumn++;
          occupiedColumns.add(column);
          columns.set(normalizeHeader(targetHeader), column);
          const headerAddress = worksheet.getRow(1).getCell(column).address;
          cells.set(headerAddress, {
            address: headerAddress, value: targetHeader,
            styleFrom: worksheet.getRow(1).getCell(baseColumn).address,
          });
        }
        const cell = row.getCell(column);
        const current = toText(cell.value).trim();
        const hasFormula = typeof cell.value === "object" && cell.value !== null
          && ("formula" in cell.value || "sharedFormula" in cell.value);
        if (hasFormula || (current && current !== value)) {
          throw new Error(`원본 운송장 값과 회신이 다릅니다. 기존 값은 변경하지 않았습니다. (${worksheet.name}, ${cell.address})`);
        }
        if (current === value) return;
        cells.set(cell.address, {
          address: cell.address, value, highlight: true,
          styleFrom: column === baseColumn ? undefined : row.getCell(baseColumn).address,
        });
      });
    });
    if (cells.size > 0) patches.push({ name: worksheet.name, cells: Array.from(cells.values()) });
  }
  return patches;
};

export const downloadOriginalWithTracking = async (
  headers: string[],
  rows: TRow[],
  originalFileName: string,
  originalWorkbookBuffer?: ArrayBuffer,
  replyTrackingByOrder?: Record<string, string[]>,
  suplinSheetName?: string,
  manualCancelledOrderKeys: string[] = [],
  manualCancelledRowNumbers: number[] = [],
) => {
  if (!originalWorkbookBuffer) {
    throw new Error("원본 파일이 저장되어 있지 않습니다. 원본 서식을 보존하려면 1단계에서 파일을 다시 업로드해 주세요.");
  }
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(originalWorkbookBuffer);
  const isTalkDeal = detectTalkDeal(originalFileName, workbook);
  const isSuplinFile = !isTalkDeal && originalFileName.includes("수플린");
  const suplinSheet = isSuplinFile ? findSuplinWorksheet(workbook) : undefined;
  if (isSuplinFile && !suplinSheet) {
    throw new Error(`${originalFileName}: 이름에 '수플린'이 들어간 시트를 찾지 못했습니다.`);
  }
  const headerSheet = isTalkDeal ? findTalkDealWorksheet(workbook, originalFileName) : suplinSheet;
  const legacySheet = !headerSheet && suplinSheetName ? workbook.getWorksheet(suplinSheetName) : undefined;
  if (!headerSheet && suplinSheetName && !legacySheet) {
    throw new Error(`${originalFileName}: '${suplinSheetName}' 시트를 찾지 못했습니다.`);
  }
  const worksheets = legacySheet ? [legacySheet] : workbook.worksheets;
  let shipmentRows = rows;
  let shipmentReplies = replyTrackingByOrder;
  const cancelledKeys = isTalkDeal ? getTalkDealCancelledKeys(workbook) : new Set<string>();
  for (const key of manualCancelledOrderKeys) cancelledKeys.add(key);
  if (isTalkDeal || cancelledKeys.size > 0) {
    shipmentRows = rows.filter((row) => !cancelledKeys.has(getOriginalOrderKey(row)));
    const shipmentKeys = new Set(shipmentRows.map(getOriginalOrderKey).filter(Boolean));
    shipmentReplies = Object.fromEntries(Object.entries(replyTrackingByOrder ?? {})
      .filter(([key]) => shipmentKeys.has(key)));
  }
  const patches = fillTrackingInWorksheets(worksheets, headers, shipmentRows, shipmentReplies);
  let addSheetName: string | undefined;
  if (cancelledKeys.size || manualCancelledRowNumbers.length) {
    const orderSheet = headerSheet ?? legacySheet ?? findSuplinWorksheet(workbook) ?? pickWorksheet(workbook);
    if (orderSheet) addSheetName = addCancellationPatches(workbook, orderSheet, cancelledKeys, new Set(manualCancelledRowNumbers), patches);
  }
  const firstHeaders: string[] = [];
  const firstSheet = workbook.worksheets[0];
  if (!headerSheet && worksheets[0] === firstSheet) {
    firstSheet?.getRow(1).eachCell((cell) => firstHeaders.push(toText(cell.value)));
  }
  const buffer = await patchOriginalWorkbook(originalWorkbookBuffer, patches, {
    headerSheetName: headerSheet?.name ?? (isSabangnetHeaders(firstHeaders) ? firstSheet?.name : undefined),
    moveHeaderSheetToFront: Boolean(headerSheet),
    addSheetName,
  });
  saveAs(new Blob([buffer]), makeFinalOriginalFileName(originalFileName, headers, shipmentRows));
};

export const downloadUnmatchedExcel = async (
  unmatched: TUnmatchedRow[],
) => {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("미매칭");

  ws.columns = [
    { header: "품목명", key: "itemName", width: 48, style: { alignment: { wrapText: true } } },
    { header: "수량", key: "quantity", width: 10 },
    { header: "성명", key: "recipient", width: 18 },
    { header: "주소", key: "address", width: 55, style: { alignment: { wrapText: true } } },
    { header: "주문번호", key: "customerOrderNo", width: 24 },
    { header: "운송장번호", key: "tracking", width: 20 },
    { header: "구분", key: "source", width: 10 },
    { header: "파일명", key: "sourceFileName", width: 30 },
    { header: "엑셀 행 번호", key: "rowNumber", width: 15 },
    { header: "미매칭 사유", key: "reason", width: 60 },
  ];

  unmatched.forEach((u) => ws.addRow({ ...u, itemName: displayItem(u) }));

  ws.getRow(1).font = { bold: true };

  // ✅ 필터 기능 제거(요청사항)
  // ws.autoFilter = { ... }  // <- 없음

  const buf = await wb.xlsx.writeBuffer();
  saveAs(new Blob([buf]), makeDatedFileName("한섬누리_미매칭_주문목록.xlsx"));
};
