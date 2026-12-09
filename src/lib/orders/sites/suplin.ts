import { ApiNotConfiguredError, OrderApiMappingError } from "../errors";
import { collectAllPages, mapRecordsToSheet } from "../mapping";
import type { TOrderQuery, TOrderRecord, TSiteFetchResult, TSiteFieldMap } from "../types";
import { getSiteCatalogItem } from "./catalog";

const SITE = "suplin" as const;

export const SUPLIN_ENV_KEYS = getSiteCatalogItem(SITE)!.envKeys;

const envValue = (key: string) => process.env[key]?.trim() ?? "";

export const isSuplinConfigured = () => SUPLIN_ENV_KEYS.every((key) => envValue(key));

/**
 * 수플린 응답 키 → 한프 열 후보.
 * ⚠️ 미확인 스펙: 실제 API 응답 키를 받기 전까지의 추정값이다. 이 목록만 고치면 된다.
 */
export const SUPLIN_FIELDS: TSiteFieldMap = {
  orderNo: ["상품주문번호", "orderNo", "order_no", "productOrderNo"],
  mallOrderNo: ["★쇼핑몰 주문번호★", "mallOrderNo", "mall_order_no"],
  customerOrderNo: ["고객주문번호", "customerOrderNo", "customer_order_no"],
  sabangnetOrderNo: ["사방넷 주문번호", "sabangnetOrderNo"],
  orderedAt: ["주문일시", "orderedAt", "orderDate", "order_date"],
  itemName: ["품목명", "itemName", "item_name"],
  productName: ["상품명", "productName", "product_name"],
  productAbbr: ["상품약어", "productAbbr", "product_abbr"],
  boxQuantity: ["박스수량", "boxQuantity", "box_qty"],
  quantity: ["수량", "quantity", "qty"],
  mallName: ["쇼핑몰명", "mallName", "shopName"],
  recipientName: ["받는분성명", "recipientName", "receiverName", "수취인명"],
  recipientPhone: ["받는분전화번호", "recipientPhone", "receiverPhone", "수취인전화번호1"],
  recipientZipCode: ["받는분우편번호", "recipientZipCode", "receiverZipCode"],
  recipientAddress: ["받는분주소", "recipientAddress", "receiverAddress", "주소"],
  deliveryMessage: ["배송메세지", "deliveryMessage", "deliveryMessage1"],
  senderName: ["주문자", "senderName", "ordererName"],
  senderPhone: ["주문자전화번호1", "senderPhone", "ordererPhone"],
  senderZipCode: ["주문자우편번호", "senderZipCode"],
  senderAddress: ["주문자주소", "senderAddress"],
};

type TSuplinPage = { orders?: TOrderRecord[]; items?: TOrderRecord[]; data?: TOrderRecord[]; totalPages?: number };

const pickPageRows = (body: TSuplinPage): TOrderRecord[] => body.orders ?? body.items ?? body.data ?? [];

/**
 * 수플린 주문 조회 (JSON 페이지 API).
 * ⚠️ 미확인 스펙: 엔드포인트 경로·인증 헤더·페이지 필드를 확인하기 전에는 실제 호출을 하지 않는다.
 * 확인되면 SUPLIN_ADAPTER_CONFIRMED=true 로 켜고 아래 요청 형태를 실제 스펙에 맞춘다.
 */
export const fetchSuplinOrders = async (query: TOrderQuery): Promise<TSiteFetchResult> => {
  const catalog = getSiteCatalogItem(SITE)!;
  if (!isSuplinConfigured()) {
    throw new ApiNotConfiguredError(catalog.label, SUPLIN_ENV_KEYS);
  }
  if (envValue("SUPLIN_ADAPTER_CONFIRMED") !== "true") {
    throw new OrderApiMappingError(
      `${catalog.label}: API 응답 스펙을 아직 확인하지 못해 실제 조회는 꺼져 있습니다. 스펙 확인 후 SUPLIN_ADAPTER_CONFIRMED=true 로 켜 주세요.`,
    );
  }

  const baseUrl = envValue("SUPLIN_API_URL").replace(/\/+$/, "");
  const pageSize = 100;

  const collected = await collectAllPages<TOrderRecord>(async (page) => {
    const params = new URLSearchParams({
      from: query.from,
      to: query.to,
      page: String(page),
      size: String(pageSize),
    });
    const response = await fetch(`${baseUrl}/orders?${params.toString()}`, {
      method: "GET",
      cache: "no-store",
      headers: {
        accept: "application/json",
        authorization: `Bearer ${envValue("SUPLIN_API_KEY")}`,
      },
    });
    if (!response.ok) {
      throw new OrderApiMappingError(
        `${catalog.label}: 주문 조회 요청이 실패했습니다. (HTTP ${response.status})`,
      );
    }
    const body = (await response.json()) as TSuplinPage;
    const rows = pickPageRows(body);
    const totalPages = Number(body.totalPages ?? 0);
    const hasNext = totalPages > 0 ? page < totalPages : rows.length >= pageSize;
    return { records: rows, hasNext };
  });

  const sheet = mapRecordsToSheet({
    siteLabel: catalog.label,
    headers: catalog.headers,
    records: collected.records,
    fields: SUPLIN_FIELDS,
  });

  const warnings = [...sheet.warnings];
  if (collected.truncated) {
    warnings.push(`${catalog.label}: 조회 페이지 상한(${collected.pages}페이지)에 걸려 일부 주문만 가져왔습니다.`);
  }
  if (collected.pages > 1) warnings.push(`${catalog.label}: ${collected.pages}페이지를 모두 조회했습니다.`);

  return {
    site: SITE,
    fileName: `${catalog.filePrefix}_${query.to.replace(/[^0-9]/g, "")}.xlsx`,
    ...sheet,
    warnings,
  };
};
