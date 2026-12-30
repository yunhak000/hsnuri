import { shipmentPriority } from "@/lib/utils/jejuDelivery";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { saveAs } from "file-saver";
import { CJ_UPLOAD_HEADERS, ORIGINAL_ITEM_COL, ORIGINAL_ORDER_KEY_COLS, RECIPIENT_ADDRESS_HEADERS, RECIPIENT_NAME_HEADERS } from "@/lib/constants/excel";
import { formatExcelDateTime, normalizeDateTimeText } from "@/lib/utils/datetime";
import { makeDatedFileName, todayKst } from "@/lib/utils/filename";
import { normalizeHeader, pickColumnText, toText } from "@/lib/utils/normalize";

import { getOriginalOrderKey } from "@/lib/utils/orderKey";
import { getProductMismatch } from "./productMismatch";
import { groupShipmentRows } from "./deliveryOrder";
import { getProductGroupName, isTalkDeal, readTalkDealOption, type ProductSource } from "./productGroup";
import { isSabangnetHeaders } from "./orderFormat";
import { isTalkDealFile } from "./read";


type TRow = Record<string, unknown>;
// 제출 열에 없는 상품약어도 원본에서 판별한다.
const priorities = new WeakMap<TRow, number>();
type TCjGroups = Map<string, TRow[]> & { suplinLayout?: boolean; smallRows?: Set<TRow>; includeDeliveryRequest?: boolean };

const deliveryRequestHeader = "★카카오선물하기배송요청일★";

const deliveryRequestValue = (row: TRow) => {
  const value = pickColumnText(row, [deliveryRequestHeader]);
  if (/^\d{8}$/.test(value)) {
    const date = normalizeDateTimeText(`${value.slice(0, 4)}-${value.slice(4, 6)}-${value.slice(6)}`);
    return deliveryRequestSortKey(date) ? date : value;
  }
  // ExcelJS reads unformatted Excel dates as serial numbers.
  if (/^\d{5}(?:\.\d+)?$/.test(value)) {
    const serial = Number(value);
    const date = new Date(Date.UTC(1899, 11, 30) + Math.round(serial * 86_400_000));
    const formatted = formatExcelDateTime(date);
    return Number.isInteger(serial) ? formatted.slice(0, 10) : formatted;
  }
  return value;
};

const deliveryRequestSortKey = (value: unknown) => {
  const text = toText(value).trim();
  const shortDate = /^\d{1,2}[/.-]\d{1,2}(?:\s|$)/.test(text);
  const normalized = shortDate ? normalizeDateTimeText(`${todayKst().slice(0, 4)}-${text}`) : text;
  if (!/^\d{4}-\d{2}-\d{2}(?: \d{2}:\d{2}:\d{2})?$/.test(normalized)) return "";
  const timestamp = normalized.length === 10 ? `${normalized} 00:00:00` : normalized;
  const parsed = new Date(timestamp.replace(" ", "T") + "Z");
  return formatExcelDateTime(parsed) === timestamp ? timestamp : "";
};

const sortByDeliveryRequest = (rows: TRow[]) => rows.map(row => ({
  row, date: deliveryRequestSortKey(row[deliveryRequestHeader]) || "9999-99-99",
})).sort((a, b) => a.date.localeCompare(b.date)).map(({ row }) => row);

const usesSuplinLayout = ({ originalFileName, suplinSheetName, talkDeal }: ProductSource) => {
  const file = originalFileName.normalize("NFC");
  return !file.startsWith("주문서_") && (Boolean(suplinSheetName) || file.includes("수플린") || Boolean(talkDeal) || isTalkDealFile(file));
};

/**
 * ===============================
 * ✅ 기본 보내는분 fallback 값
 * ===============================
 */
const DEFAULT_SENDER_NAME = "한섬누리";
const DEFAULT_SENDER_TEL = "070-7107-3874";
const FIXED_ETC_VALUE = "검사원: 신종석 2-006-201";

// 택배사가 읽지 못하는 받는분 정보를 CJ 제출용 값으로 바꾼다.
// 받는분·보내는분 전화번호에 * 또는 +(+82, +86 등)가 있으면 기본 번호로 바꾸고, 한 글자 받는분·보내는분 이름은 뒤에 A를 붙인다.
const UNREADABLE_PHONE = /[*+]/;
export const sanitizeRecipientPhone = (phone: string) => UNREADABLE_PHONE.test(phone) ? DEFAULT_SENDER_TEL : phone;
export const sanitizeRecipientName = (name: string) => Array.from(name.trim()).length === 1 ? `${name.trim()}A` : name;
/**
 * ===============================
 * ✅ 파일명 안전화
 * - 제어문자 제거
 * - 예약문자 치환
 * - 길이 제한
 * - 빈값 fallback
 * ===============================
 */
const sanitizeFileName = (name: string, fallback: string) => {
  const cleaned = String(name ?? "")
    .replace(/[\u0000-\u001f\u007f]/g, "")
    .replace(/[\\/:*?"<>|]/g, "_")
    .replace(/\s+/g, " ")
    .trim();

  const safe = cleaned.length > 80 ? cleaned.slice(0, 80).trim() : cleaned;
  return safe || fallback;
};

/**
 * ===============================
 * ✅ CJ 컬럼 매핑 테이블
 * ===============================
 */
const suplinOther2Headers = ["사방넷 주문번호", "사방넷주문번호", "주문번호"] as const;

const CJ_VALUE_MAP: Record<string, readonly string[]> = {
  // ===== 받는분(수취인) =====
  받는분성명: RECIPIENT_NAME_HEADERS,
  받는분전화번호: ["받는분전화번호", "수취인전화번호1", "수취인전화번호2", "수취인휴대폰", "수취인연락처"],
  받는분우편번호: ["받는분우편번호", "수취인우편번호(2)", "수취인우편번호"],
  받는분주소: RECIPIENT_ADDRESS_HEADERS,
  배송메세지: ["배송메세지", "배송메시지", "배송요청사항", "요청사항"],

  // ===== 품목 / 수량 =====
  품목명: ["원본엑셀상품명", ORIGINAL_ITEM_COL, "상품명"],
  어드민품목명: [ORIGINAL_ITEM_COL, "상품약어"],
  매출처: ["매출처"],
  박스수량: ["박스수량", "수량"],

  // ===== 주문번호 =====
  거래처주문번호: [
    "거래처주문번호", "거래처 주문번호", "고객주문번호", "고객 주문번호",
    ...suplinOther2Headers,
  ],
  상품주문번호: [...ORIGINAL_ORDER_KEY_COLS],

  // ===== 보내는분(주문자 매핑) =====
  보내는분성명: ["보내는분성명", "주문자", "주문자명", "주문자성명", "구매자", "구매자명"],
  보내는분전화번호: [
    // ✅ 사방넷 양식 우선순위: 1 → 2 → (기타 후보들)
    "주문자전화번호1",
    "주문자전화번호2",

    // 기존 후보들
    "주문자전화번호",
    "주문자연락처",
    "주문자휴대폰",
    "구매자전화번호",
    "구매자연락처",
    "구매자휴대폰",
  ],
  보내는분우편번호: ["주문자우편번호", "구매자우편번호"],
  보내는분주소: ["주문자주소", "구매자주소"],
};

// 공백만 다른 열이 함께 있으면 정규화로 값이 덮이지 않도록 후보 순서를 유지한다.
const pickClientOrderNumber = (row: TRow, candidates: readonly string[]) => {
  for (const key of candidates) {
    const value = toText(row[key]).trim();
    if (value) return value;
  }
  return pickColumnText(row, candidates);
};

/**
 * ===============================
 * ✅ CJ 업로드용 그룹 생성
 * ===============================
 */
export const buildCjGroupedRows = (
  originalHeaders: string[],
  originalRows: TRow[],
  source?: ProductSource,
  output: "zip" | "single" = "zip",
) => {
  const groups: TCjGroups = new Map();
  const withOption = source && usesSuplinLayout(source);
  if (withOption) groups.suplinLayout = true;
  const file = source?.originalFileName.normalize("NFC") ?? "";
  if (!/^(주문서_|개인발주_)/.test(file)
    && originalHeaders.some(header => normalizeHeader(header) === deliveryRequestHeader)) {
    groups.includeDeliveryRequest = true;
  }
  if (source?.talkDeal || isTalkDealFile(file) || isSabangnetHeaders(originalHeaders)) {
    groups.smallRows = new Set();
  }

  const append = (row: TRow, itemName: string) => {
    if (!itemName) return;
    const orderKey = getOriginalOrderKey(row);
    if (!orderKey) return;

    const arr = groups.get(itemName) ?? [];
    const out: TRow = {};

    for (const cjHeader of CJ_UPLOAD_HEADERS) {
      const normalized = normalizeHeader(cjHeader);

      // "기타"는 항상 고정값 강제 입력
      if (normalized === normalizeHeader("기타")) {
        out[cjHeader] = FIXED_ETC_VALUE;
        continue;
      }

      // 고객주문번호는 강제 주입
      if (normalized === normalizeHeader("고객주문번호")) {
        out[cjHeader] = orderKey;
        continue;
      }

      if (normalized === normalizeHeader("품목명")) {
        const standardName = pickColumnText(row, CJ_VALUE_MAP["품목명"]);
        const optionText = pickColumnText(row, ["옵션", "상품옵션", "옵션명"]);
        // 톡딜 행은 어떤 양식의 파일이든 상품명과 옵션을 함께 적는다.
        const merge = withOption || isTalkDeal(row, readTalkDealOption(pickColumnText(row, ["상품명"]), optionText));
        const product = merge ? pickColumnText(row, ["상품명"]) || standardName : standardName;
        const option = merge ? optionText : "";
        out[cjHeader] = [product, option].filter(Boolean).join(" / ");
        continue;
      }

      const candidates = CJ_VALUE_MAP[cjHeader] ?? [cjHeader];
      if (cjHeader === "거래처주문번호") {
        // 수플린·톡딜에서는 M열이 주소이고 Q열(기타2)은 기존 사방넷 번호를 유지한다.
        out[cjHeader] = groups.suplinLayout
          ? pickColumnText(row, suplinOther2Headers)
          : pickClientOrderNumber(row, candidates);
        continue;
      }
      let value = pickColumnText(row, candidates);

      if (normalized === normalizeHeader("매출처") && !value) {
        const mallName = pickColumnText(row, ["쇼핑몰명"]);
        if (mallName) value = `사방넷-(${mallName})`;
      }

      // ===== 보내는분 기본값 처리 =====
      if (!value) {
        if (normalized === normalizeHeader("보내는분성명")) {
          value = DEFAULT_SENDER_NAME;
        }
        if (normalized === normalizeHeader("보내는분전화번호")) {
          value = DEFAULT_SENDER_TEL;
        }
      }

      if (normalized === normalizeHeader("받는분전화번호") || normalized === normalizeHeader("보내는분전화번호")) {
        value = sanitizeRecipientPhone(value);
      }
      if (normalized === normalizeHeader("받는분성명") || normalized === normalizeHeader("보내는분성명")) {
        value = sanitizeRecipientName(value);
      }
      out[cjHeader] = value;
    }

    if (groups.includeDeliveryRequest) {
      out[deliveryRequestHeader] = deliveryRequestValue(row);
    }
    if (groups.smallRows && belongsOnSmallSheet(shippingSpec(row))) groups.smallRows.add(out);
    priorities.set(out, shipmentPriority(row));
    arr.push(out);
    groups.set(itemName, arr);
  };

  if (output === "single" && !groups.includeDeliveryRequest) {
    for (const row of originalRows) append(row, getProductGroupName(row, source));
  } else {
    for (const [name, rows] of groupShipmentRows(originalRows, source)) {
      for (const row of rows) append(row, name);
    }
  }

  // 품목별로 정렬한 뒤 합치면 시트를 나눌 때도 같은 품목이 붙어 있다.
  if (groups.includeDeliveryRequest) {
    for (const [name, rows] of groups) groups.set(name, sortByDeliveryRequest(rows));
  }
  return groups;
};

/**
 * ===============================
 * ✅ 엑셀 워크북 생성
 * ===============================
 */
const suplinHeaders = [
  "기타1", "기타1", "보내는분성명", "보내는분전화번호", "보내는분우편번호", "보내는분주소(전체, 분할)",
  "품목명", "사용안함", "박스수량", "받는분성명", "받는분전화번호", "받는분우편번호",
  "받는분주소(전체, 분할)", "배송메세지1", "고객주문번호", "운송장번호", "기타2",
] as const;

const addSuplinRows = (ws: ExcelJS.Worksheet, rows: TRow[], includeDeliveryRequest: boolean) => {
  const origin = "원산지:제주도, 판매원: 주식회사 수플린";
  const producer = "생산지: 한섬누리농업회사법인, \n포장일: ";
  const [year, month, day] = todayKst().split("-").map(Number);
  const packed = producer + `${year}년 ${month}월 ${day}일`;
  ws.getColumn(1).width = 42;
  ws.getColumn(2).width = 42;
  ws.getColumn(2).alignment = { wrapText: true };
  // A와 B는 제목이 같으므로 헤더를 키로 사용하지 않고 열 순서로 기록한다.
  for (const row of rows) {
    ws.addRow([
      { formula: `"${origin}"`, result: origin },
      { formula: `"${producer}" & TEXT(TODAY(), "yyyy년 m월 d일")`, result: packed },
      row.보내는분성명, row.보내는분전화번호, row.보내는분우편번호, row.보내는분주소,
      row.품목명, null, row.박스수량, row.받는분성명, row.받는분전화번호, row.받는분우편번호,
      row.받는분주소, row.배송메세지, row.상품주문번호, row.운송장번호, row.거래처주문번호,
      ...(includeDeliveryRequest ? [row[deliveryRequestHeader]] : []),
    ]).height = 32;
  }
};

const addCjWorksheet = (
  workbook: ExcelJS.Workbook, name: string, rows: TRow[], suplinLayout = false, includeDeliveryRequest = false,
) => {
  rows = [...rows].sort((a, b) => (priorities.get(a) ?? 2) - (priorities.get(b) ?? 2));
  const ws = workbook.addWorksheet(name);
  const headers: string[] = [...(suplinLayout ? suplinHeaders : CJ_UPLOAD_HEADERS)];
  if (includeDeliveryRequest) headers.push(deliveryRequestHeader);
  ws.columns = headers.map((header) => ({
    header, width: header === deliveryRequestHeader ? 32 : header.length > 8 ? 18 : 14,
  }));
  if (suplinLayout) {
    addSuplinRows(ws, rows, includeDeliveryRequest);
  } else {
    for (const row of rows) ws.addRow(headers.map((header) => toText(row[header])));
  }

  ws.getRow(1).font = { bold: true };
};

/**
 * ===============================
 * ✅ ZIP 다운로드
 * ===============================
 */
export const downloadCjUploadsZip = async (groups: TCjGroups, onProgress?: (done: number, total: number) => void, originalLabel = "") => {
  const zip = new JSZip();
  const entries = Array.from(groups.entries());
  const total = entries.length;

  let done = 0;

  for (const [itemName, rows] of entries) {
    const workbook = new ExcelJS.Workbook();
    addCjWorksheet(workbook, "Sheet1", rows, groups.suplinLayout, Boolean(groups.includeDeliveryRequest));
    const buf = await workbook.xlsx.writeBuffer();

    const baseSafe = sanitizeFileName(itemName, "품목");
    const boxes = rows.reduce((sum, row) => {
      const raw = toText(row.박스수량).trim();
      const count = Number(raw.replace(/,/g, ""));
      if (!/^(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.0+)?$/.test(raw) || !Number.isSafeInteger(sum + count)) {
        throw new Error(`${itemName}: 박스수량 또는 수량을 확인해 주세요.`);
      }
      return sum + count;
    }, 0);
    zip.file(`${done + 1}. ${baseSafe}_${boxes}건.xlsx`, buf);

    done += 1;
    onProgress?.(done, total);
  }

  const zipBlob = await zip.generateAsync({ type: "blob" });
  saveAs(zipBlob, makeDatedFileName(`한섬누리_${originalLabel ? originalLabel.replace(/\s/g, "") + "_" : ""}CJ제출용_품목별엑셀.zip`));
};

// 제출용 품목명은 변경하지 않고 실제 선택한 규격으로 분류한다.
const shippingSpec = (row: TRow) => {
  const product = pickColumnText(row, ["상품명", "원본엑셀상품명"]);
  const option = pickColumnText(row, ["옵션", "상품옵션", "옵션명"]);
  const alias = pickColumnText(row, ["상품약어"]);
  const item = pickColumnText(row, [ORIGINAL_ITEM_COL]);
  const selected = readTalkDealOption(product, option) || option;
  const mismatch = getProductMismatch(row);
  const specs = [selected, alias, item, product];
  const weight = mismatch?.kg !== undefined ? `${mismatch.kg}kg`
    : specs.find(value => /[0-9]\s*kg/i.test(value)) ?? "";
  const form = mismatch?.kind ?? specs.find(value => /세트|벌크/.test(value));
  return weight.replaceAll("세트", "") + (form?.includes("세트") ? " 세트" : "");
};

const belongsOnSmallSheet = (itemName: string) => {
  for (const [, weight] of itemName.matchAll(/(\d+(?:\.\d+)?)\s*kg/gi)) {
    const kg = Number(weight);
    if (kg === 9 || (kg === 4.5 && itemName.includes("세트"))) return true;
  }
  return false;
};

export const downloadCjUploadsSingle = async (groups: TCjGroups, originalFileName = "", originalLabel = "") => {
  const rows = Array.from(groups.values()).flat();
  const includeDeliveryRequest = Boolean(groups.includeDeliveryRequest);
  const workbook = new ExcelJS.Workbook();
  const suplin = groups.suplinLayout || usesSuplinLayout({ originalFileName });
  if (originalFileName.normalize("NFC").startsWith("주문서_")) {
    const extraSmall: TRow[] = [];
    const small: TRow[] = [];
    const sorted = rows.map((row) => ({ row, itemName: toText(row.어드민품목명) }));
    sorted.sort((a, b) => a.itemName.localeCompare(b.itemName, "ko"));
    for (const { row, itemName } of sorted) {
      const destination = belongsOnSmallSheet(itemName) ? small : extraSmall;
      destination.push(row);
    }
    addCjWorksheet(workbook, "극소", extraSmall);
    addCjWorksheet(workbook, "소", small);
  } else if (groups.smallRows || isTalkDealFile(originalFileName)) {
    const small = groups.smallRows ?? new Set(rows.filter(row => belongsOnSmallSheet(toText(row.품목명))));
    addCjWorksheet(workbook, "극소", rows.filter(row => !small.has(row)), suplin, includeDeliveryRequest);
    addCjWorksheet(workbook, "소", rows.filter(row => small.has(row)), suplin, includeDeliveryRequest);
  } else {
    addCjWorksheet(workbook, "Sheet1", rows, suplin, includeDeliveryRequest);
  }

  const buffer = await workbook.xlsx.writeBuffer();
  saveAs(new Blob([buffer]), makeDatedFileName(`한섬누리_${originalLabel ? originalLabel.replace(/\s/g, "") + "_" : ""}CJ제출용_통합엑셀.xlsx`));
};
