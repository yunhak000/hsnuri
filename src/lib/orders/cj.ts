import { ApiNotConfiguredError, OrderApiMappingError } from "./errors";
import type { TCjReplyRecord, TOrderRecord } from "./types";

/**
 * CJ 대한통운 회신(운송장) 조회.
 *
 * 공식 API가 설정되어 있으면 기존 회신 매칭 로직과 똑같은 모양
 * (고객주문번호 key, 운송장번호 tracking)으로만 변환해 넘긴다.
 * 설정이 없으면 호출하지 않고 ApiNotConfiguredError를 던져 화면이 "CJ 회신 대기"를 유지한다.
 *
 * ⚠️ 미확인 스펙: 응답 필드 이름은 확정 전 추정값이다. 실제 스펙을 받으면
 * CJ_REPLY_KEY_FIELDS / CJ_REPLY_TRACKING_FIELDS만 맞추면 된다.
 */
export const CJ_ENV_KEYS = ["CJ_API_URL", "CJ_API_KEY"] as const;

export const CJ_REPLY_KEY_FIELDS = ["고객주문번호", "customerOrderNo", "orderNo", "ORD_NO"];
export const CJ_REPLY_TRACKING_FIELDS = ["운송장번호", "invoiceNo", "trackingNumber", "INVOICE_NO"];

const envValue = (key: string) => process.env[key]?.trim() ?? "";

export const isCjConfigured = () => CJ_ENV_KEYS.every((key) => envValue(key));

const pickField = (record: TOrderRecord, candidates: readonly string[]) => {
  const keys = new Map(Object.keys(record).map((key) => [key.replace(/\s+/g, "").toLowerCase(), key]));
  for (const candidate of candidates) {
    const key = keys.get(candidate.replace(/\s+/g, "").toLowerCase());
    const value = key ? record[key] : undefined;
    const text = value == null ? "" : String(value).trim();
    if (text) return text;
  }
  return "";
};

/** CJ API 응답(JSON) → 회신 레코드. 빈 값은 readCJReply와 같은 방식으로 버린다. */
export const parseCjReplyRecords = (body: unknown): TCjReplyRecord[] => {
  const list = Array.isArray(body)
    ? body
    : Array.isArray((body as { replies?: unknown })?.replies)
      ? (body as { replies: unknown[] }).replies
      : Array.isArray((body as { data?: unknown })?.data)
        ? (body as { data: unknown[] }).data
        : [];

  const records: TCjReplyRecord[] = [];
  for (const item of list) {
    if (!item || typeof item !== "object") continue;
    const record = item as TOrderRecord;
    const key = pickField(record, CJ_REPLY_KEY_FIELDS);
    const tracking = pickField(record, CJ_REPLY_TRACKING_FIELDS);
    if (!key || !tracking) continue;
    records.push({ key, tracking });
  }
  return records;
};

export const fetchTrackingReplies = async (query: {
  from: string;
  to: string;
}): Promise<TCjReplyRecord[]> => {
  if (!isCjConfigured()) {
    throw new ApiNotConfiguredError("CJ 대한통운", CJ_ENV_KEYS);
  }
  if (envValue("CJ_ADAPTER_CONFIRMED") !== "true") {
    throw new OrderApiMappingError(
      "CJ 대한통운: 회신 API 스펙을 아직 확인하지 못해 실제 조회는 꺼져 있습니다. 스펙 확인 후 CJ_ADAPTER_CONFIRMED=true 로 켜 주세요.",
    );
  }

  const baseUrl = envValue("CJ_API_URL").replace(/\/+$/, "");
  const params = new URLSearchParams({ from: query.from, to: query.to });
  const response = await fetch(`${baseUrl}/tracking/replies?${params.toString()}`, {
    method: "GET",
    cache: "no-store",
    headers: { accept: "application/json", authorization: `Bearer ${envValue("CJ_API_KEY")}` },
  });
  if (!response.ok) {
    throw new OrderApiMappingError(`CJ 대한통운: 회신 조회가 실패했습니다. (HTTP ${response.status})`);
  }
  return parseCjReplyRecords(await response.json());
};
