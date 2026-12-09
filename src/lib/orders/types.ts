/**
 * 주문 사이트 API 연동 타입.
 *
 * 이 파일은 브라우저(1단계 화면)와 서버(API 라우트)가 함께 사용하므로
 * process.env, node 전용 모듈, 비밀값을 절대 담지 않는다.
 */

export type TSiteId = "sabangnet" | "suplin";

export type TOrderRecord = Record<string, unknown>;

export type TOrderQuery = {
  site: TSiteId;
  /** 조회 시작일 (YYYY-MM-DD, 한국 시간 기준) */
  from: string;
  /** 조회 종료일 (YYYY-MM-DD, 포함) */
  to: string;
  /** 사방넷처럼 결과 XML을 공개 URL로 내려줘야 하는 사이트가 쓰는 공개 기준 주소 */
  baseUrl?: string;
};

/**
 * 사이트 응답(JSON/XML)에서 한프가 쓰는 열을 찾기 위한 후보 키 목록.
 * 실제 사이트 API 스펙이 확정되면 이 후보 목록만 채우면 된다.
 */
export type TSiteFieldMap = {
  orderNo: readonly string[];
  mallOrderNo: readonly string[];
  customerOrderNo: readonly string[];
  sabangnetOrderNo: readonly string[];
  orderedAt: readonly string[];
  itemName: readonly string[];
  productName: readonly string[];
  productAbbr: readonly string[];
  boxQuantity: readonly string[];
  quantity: readonly string[];
  mallName: readonly string[];
  recipientName: readonly string[];
  recipientPhone: readonly string[];
  recipientZipCode: readonly string[];
  recipientAddress: readonly string[];
  deliveryMessage: readonly string[];
  senderName: readonly string[];
  senderPhone: readonly string[];
  senderZipCode: readonly string[];
  senderAddress: readonly string[];
};

/** 원본 엑셀 업로드 결과(headers/rows/rowNumbers)와 같은 모양 */
export type TOrderSheet = {
  headers: string[];
  rows: TOrderRecord[];
  rowNumbers: number[];
  warnings: string[];
};

export type TSiteFetchResult = TOrderSheet & {
  site: TSiteId;
  /** 원본 파일명처럼 화면에 표시할 이름 (예: 사방넷_API주문_2026-12-09.xlsx) */
  fileName: string;
};

export type TOrderFetchStatus = "ok" | "not_configured" | "error";

export type TOrderFetchSiteResponse = {
  site: TSiteId;
  label: string;
  status: TOrderFetchStatus;
  /** 변환에 성공한 주문 행 수 */
  count: number;
  fileName?: string;
  headers?: string[];
  rows?: TOrderRecord[];
  rowNumbers?: number[];
  warnings?: string[];
  error?: string;
};

export type TSiteCatalogEntry = {
  id: TSiteId;
  label: string;
  /** 화면 안내 문구 */
  description: string;
  /** 연동에 필요한 서버 환경변수 이름 (값이 아니라 이름만 노출) */
  envKeys: readonly string[];
  configured: boolean;
};

export type TOrderApiStatusResponse = {
  ok: boolean;
  sites: TSiteCatalogEntry[];
  cj: { configured: boolean; envKeys: readonly string[] };
  manualGuide: string;
};

/** 원본 작업이 어느 사이트 API에서 만들어졌는지 남기는 메타데이터 */
export type TOrderApiJobMeta = {
  site: TSiteId;
  from: string;
  to: string;
  importedAt: string;
  /** CJ 회신 대기 / 회신 반영 완료 */
  replyStatus: "waiting" | "replied";
};

export type TCjReplyRecord = {
  /** 고객주문번호 (readCJReply가 만드는 것과 동일한 키) */
  key: string;
  tracking: string;
};

export type TCjReplyFetchResponse = {
  status: TOrderFetchStatus;
  replies: TCjReplyRecord[];
  error?: string;
};
