import { ApiNotConfiguredError, OrderApiMappingError } from "../errors";
import { collectAllPages, mapRecordsToSheet } from "../mapping";
import type { TOrderQuery, TOrderRecord, TSiteFetchResult, TSiteFieldMap } from "../types";
import { getSiteCatalogItem } from "./catalog";

const SITE = "sabangnet" as const;

export const SABANGNET_ENV_KEYS = getSiteCatalogItem(SITE)!.envKeys;

const envValue = (key: string) => process.env[key]?.trim() ?? "";

export const isSabangnetConfigured = () => SABANGNET_ENV_KEYS.every((key) => envValue(key));

/**
 * 사방넷 응답 필드 → 한프 열 후보.
 * ⚠️ 미확인 스펙: 실제 API 3.0 응답 필드 이름을 받기 전까지의 추정값이다.
 * 필드 이름이 확정되면 이 목록만 실제 값으로 바꾸면 된다.
 */
export const SABANGNET_FIELDS: TSiteFieldMap = {
  orderNo: ["상품주문번호", "productOrderNo", "orderItemNo", "ordItemNo"],
  mallOrderNo: ["★쇼핑몰 주문번호★", "mallOrderNo", "shopOrderNo", "marketOrderNo"],
  customerOrderNo: ["고객주문번호", "customerOrderNo", "orderNo", "ordNo"],
  sabangnetOrderNo: ["사방넷 주문번호", "sabangnetOrderNo", "svcOrderNo"],
  orderedAt: ["주문일시", "orderedAt", "orderDate", "ordDate"],
  itemName: ["품목명", "itemName", "productName"],
  productName: ["상품명", "productName", "goodsName"],
  productAbbr: ["상품약어", "productAbbr", "abbrName"],
  boxQuantity: ["박스수량", "boxQty", "boxQuantity"],
  quantity: ["수량", "qty", "quantity", "orderQty"],
  mallName: ["쇼핑몰명", "mallName", "shopName", "marketName"],
  recipientName: ["받는분성명", "수취인명", "receiverName", "recipientName"],
  recipientPhone: ["받는분전화번호", "수취인전화번호1", "receiverPhone", "receiverTel"],
  recipientZipCode: ["받는분우편번호", "수취인우편번호", "receiverZipCode", "zipCode"],
  recipientAddress: ["받는분주소", "수취인주소", "receiverAddress", "address"],
  deliveryMessage: ["배송메세지", "배송메시지", "deliveryMessage", "deliveryMsg"],
  senderName: ["주문자", "주문자명", "ordererName", "orderName"],
  senderPhone: ["주문자전화번호1", "주문자전화번호", "ordererPhone", "ordererTel"],
  senderZipCode: ["주문자우편번호", "ordererZipCode"],
  senderAddress: ["주문자주소", "ordererAddress"],
};

type TSabangnetPage = {
  data?: TOrderRecord[];
  orders?: TOrderRecord[];
  content?: TOrderRecord[];
  totalPages?: number;
  hasNext?: boolean;
};

const pickPageRows = (body: TSabangnetPage): TOrderRecord[] =>
  body.data ?? body.orders ?? body.content ?? [];

/**
 * 사방넷 주문 조회 — 사방넷 연동개발자센터 API 3.0 기준.
 *
 * 2026-12 기준 사방넷은 API 3.0(developer.sabangnet.co.kr)을 쓰고, 예전 1.0의
 * "요청 XML을 공개 URL에 올리고 /RTL_API/xml_order_info.html 로 조회" 방식은 3.0에서 쓸 수 없다.
 * 3.0 흐름(공식 안내 확인):
 *   1) 사방넷 API 서비스 신청 → 마이페이지 연동관리에서 앱 등록/개발자 초대
 *   2) 개발자센터에서 허용 IP 등록 후 Client ID / Client Secret 발급 (앱당 고정 IPv4 최대 5개)
 *   3) 샌드박스에서 호출 검증 → 운영 인증정보로 전환
 *   4) OAuth 2.0으로 액세스 토큰 발급 → 주문 조회 REST 호출 (페이지네이션 끝까지)
 *
 * ⚠️ 미확인 스펙: 실제 토큰 발급 경로·주문 조회 경로·응답 필드는 아직 문서로 확정하지 못했다.
 * 아래 경로/헤더는 자리표시자이며, 스펙을 받으면 이 파일의 요청 부분만 고치면 된다.
 *
 * ⚠️ 운영 주의: 사방넷은 "호출 서버의 고정 IPv4"만 허용한다. Vercel 같은 동적 egress 환경이나
 * 사무실/집의 유동 IP에서는 호출이 거절될 수 있으므로, 고정 IP가 붙은 서버에서 호출해야 한다.
 */
export const fetchSabangnetOrders = async (query: TOrderQuery): Promise<TSiteFetchResult> => {
  const catalog = getSiteCatalogItem(SITE)!;
  if (!isSabangnetConfigured()) {
    throw new ApiNotConfiguredError(catalog.label, SABANGNET_ENV_KEYS);
  }
  if (envValue("SABANGNET_ADAPTER_CONFIRMED") !== "true") {
    throw new OrderApiMappingError(
      `${catalog.label}: API 3.0 인증정보는 있지만 토큰 발급·주문 조회 스펙을 아직 확정하지 못해 실제 조회는 꺼져 있습니다. 스펙 확인 후 SABANGNET_ADAPTER_CONFIRMED=true 로 켜 주세요.`,
    );
  }

  const baseUrl = envValue("SABANGNET_API_BASE_URL").replace(/\/+$/, "");
  if (!baseUrl) {
    throw new OrderApiMappingError(
      `${catalog.label}: API 주소(SABANGNET_API_BASE_URL)가 없어 조회할 수 없습니다. 샌드박스/운영 주소를 설정해 주세요.`,
    );
  }

  // 1) OAuth 토큰 발급 (경로·본문은 미확인 스펙)
  const tokenResponse = await fetch(`${baseUrl}/oauth/token`, {
    method: "POST",
    cache: "no-store",
    headers: { "content-type": "application/x-www-form-urlencoded", accept: "application/json" },
    body: new URLSearchParams({
      grant_type: "client_credentials",
      client_id: envValue("SABANGNET_CLIENT_ID"),
      client_secret: envValue("SABANGNET_CLIENT_SECRET"),
    }).toString(),
  });
  if (!tokenResponse.ok) {
    throw new OrderApiMappingError(
      `${catalog.label}: 액세스 토큰 발급이 실패했습니다. (HTTP ${tokenResponse.status}) 허용 IP 등록과 인증정보를 확인해 주세요.`,
    );
  }
  const tokenBody = (await tokenResponse.json()) as { access_token?: string };
  const accessToken = String(tokenBody.access_token ?? "").trim();
  if (!accessToken) {
    throw new OrderApiMappingError(`${catalog.label}: 토큰 응답에 access_token이 없습니다.`);
  }

  // 2) 주문 조회 (경로·쿼리·페이지 필드는 미확인 스펙)
  const pageSize = 100;
  const collected = await collectAllPages<TOrderRecord>(async (page) => {
    const params = new URLSearchParams({
      from: query.from,
      to: query.to,
      page: String(page),
      size: String(pageSize),
    });
    const response = await fetch(`${baseUrl}/api/v3/orders?${params.toString()}`, {
      method: "GET",
      cache: "no-store",
      headers: {
        accept: "application/json",
        authorization: `Bearer ${accessToken}`,
        // 사방넷 고객사(서비스) 구분 값 — 헤더 이름은 미확인 스펙
        "x-svc-acnt-id": envValue("SABANGNET_SERVICE_CODE"),
      },
    });
    if (!response.ok) {
      throw new OrderApiMappingError(
        `${catalog.label}: 주문 조회가 실패했습니다. (HTTP ${response.status})`,
      );
    }
    const body = (await response.json()) as TSabangnetPage;
    const rows = pickPageRows(body);
    const totalPages = Number(body.totalPages ?? 0);
    const hasNext = typeof body.hasNext === "boolean"
      ? body.hasNext
      : totalPages > 0
        ? page < totalPages
        : rows.length >= pageSize;
    return { records: rows, hasNext };
  });

  const sheet = mapRecordsToSheet({
    siteLabel: catalog.label,
    headers: catalog.headers,
    records: collected.records,
    fields: SABANGNET_FIELDS,
  });

  const warnings = [...sheet.warnings];
  if (collected.truncated) {
    warnings.push(`${catalog.label}: 조회 페이지 상한(${collected.pages}페이지)에 걸려 일부 주문만 가져왔습니다.`);
  }

  return {
    site: SITE,
    fileName: `${catalog.filePrefix}_${query.to.replace(/[^0-9]/g, "")}.xlsx`,
    ...sheet,
    warnings,
  };
};
