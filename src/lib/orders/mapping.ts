import { pickColumnText } from "@/lib/utils/normalize";
import { getOriginalOrderKey } from "@/lib/utils/orderKey";
import { OrderApiMappingError } from "./errors";
import type { TOrderRecord, TOrderSheet, TSiteFieldMap } from "./types";

/**
 * 한프가 쓰는 열 이름 → 사이트 응답 필드.
 * 사이트 어댑터는 TSiteFieldMap의 후보 키만 채우면 되고,
 * 행 구조는 항상 이 표를 통해 만들어진다.
 */
export const ORDER_HEADER_FIELDS: Record<string, keyof TSiteFieldMap> = {
  상품주문번호: "orderNo",
  "★쇼핑몰 주문번호★": "mallOrderNo",
  고객주문번호: "customerOrderNo",
  "사방넷 주문번호": "sabangnetOrderNo",
  주문일시: "orderedAt",
  품목명: "itemName",
  상품명: "productName",
  상품약어: "productAbbr",
  박스수량: "boxQuantity",
  수량: "quantity",
  쇼핑몰명: "mallName",
  받는분성명: "recipientName",
  받는분전화번호: "recipientPhone",
  받는분우편번호: "recipientZipCode",
  받는분주소: "recipientAddress",
  배송메세지: "deliveryMessage",
  주문자: "senderName",
  주문자전화번호1: "senderPhone",
  주문자우편번호: "senderZipCode",
  주문자주소: "senderAddress",
};

export const ITEM_COLUMN_CANDIDATES = ["상품약어", "품목명", "상품명"] as const;

const toMappedRow = (
  record: TOrderRecord,
  headers: readonly string[],
  fields: TSiteFieldMap,
): TOrderRecord => {
  const row: TOrderRecord = {};
  for (const header of headers) {
    const field = ORDER_HEADER_FIELDS[header];
    row[header] = field ? pickColumnText(record, fields[field]) : "";
  }
  return row;
};

export type TMapRecordsInput = {
  /** 화면에 표시할 사이트 이름 (오류 메시지에 반드시 포함) */
  siteLabel: string;
  headers: readonly string[];
  records: readonly TOrderRecord[];
  fields: TSiteFieldMap;
};

/**
 * 사이트 응답 레코드를 원본 엑셀과 같은 행 구조로 바꾼다.
 * - 주문번호(상품주문번호 → ★쇼핑몰 주문번호★ → 고객주문번호)가 없는 행은 제외하고 사유를 남긴다.
 * - 품목명/상품명/상품약어가 모두 없는 행도 제외하고 사유를 남긴다.
 * - 쓸 수 있는 행이 하나도 없으면 사이트명을 포함한 오류를 던진다.
 */
export const mapRecordsToSheet = ({
  siteLabel,
  headers,
  records,
  fields,
}: TMapRecordsInput): TOrderSheet => {
  if (!headers.length) {
    throw new OrderApiMappingError(`${siteLabel}: 주문 열 구성이 비어 있어 가져올 수 없습니다.`);
  }

  const rows: TOrderRecord[] = [];
  const rowNumbers: number[] = [];
  const warnings: string[] = [];

  records.forEach((record, index) => {
    const row = toMappedRow(record, headers, fields);
    const orderKey = getOriginalOrderKey(row);
    const itemName = pickColumnText(row, ITEM_COLUMN_CANDIDATES);

    if (!orderKey) {
      warnings.push(
        `${siteLabel} ${index + 1}번째 주문: 주문번호(상품주문번호/★쇼핑몰 주문번호★/고객주문번호)가 없어 제외했습니다.`,
      );
      return;
    }
    if (!itemName) {
      warnings.push(
        `${siteLabel}: 주문번호 ${orderKey}의 품목명·상품명·상품약어가 모두 없어 제외했습니다.`,
      );
      return;
    }

    rows.push(row);
    // 원본 엑셀처럼 1행은 헤더이므로 데이터는 2행부터 센다.
    rowNumbers.push(index + 2);
  });

  if (records.length > 0 && rows.length === 0) {
    throw new OrderApiMappingError(
      `${siteLabel}: 받은 주문 ${records.length}건에서 한프가 쓸 수 있는 행을 찾지 못했습니다. ${
        warnings[0] ?? "주문번호와 품목명 열을 확인해 주세요."
      }`,
    );
  }

  if (records.length === 0) {
    warnings.push(`${siteLabel}: 조회 기간 내 주문이 없습니다.`);
  }

  return { headers: [...headers], rows, rowNumbers, warnings };
};

export type TPageResult<T> = { records: T[]; hasNext: boolean };

/**
 * 페이지네이션을 끝까지 따라가며 레코드를 모은다.
 * - 실제 사이트 응답 형태가 확정되기 전에도 쓸 수 있도록 콜백만 받는다.
 * - maxPages를 넘으면 무한 루프로 보지 않고 잘라서 알린다.
 */
export const collectAllPages = async <T>(
  fetchPage: (page: number) => Promise<TPageResult<T>>,
  options: { maxPages?: number } = {},
): Promise<{ records: T[]; pages: number; truncated: boolean }> => {
  const maxPages = options.maxPages ?? 200;
  const records: T[] = [];
  let page = 1;
  let pages = 0;

  while (pages < maxPages) {
    const result = await fetchPage(page);
    records.push(...result.records);
    pages += 1;
    if (!result.hasNext) return { records, pages, truncated: false };
    page += 1;
  }

  return { records, pages, truncated: true };
};
