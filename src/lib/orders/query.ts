import type { TSiteId } from "./types";
import { isKnownSiteId } from "./sites/catalog";

const ISO_DATE = /^\d{4}-\d{2}-\d{2}$/;

/** YYYY-MM-DD 형식이면서 실제 달력에 있는 날짜인지 확인 */
export const isIsoDate = (value: unknown): value is string => {
  if (typeof value !== "string" || !ISO_DATE.test(value)) return false;
  const parsed = new Date(`${value}T00:00:00Z`);
  return !Number.isNaN(parsed.getTime()) && parsed.toISOString().slice(0, 10) === value;
};

export type TValidatedOrderQuery =
  | { ok: true; sites: TSiteId[]; from: string; to: string }
  | { ok: false; error: string };

/** POST /api/orders/fetch 본문 검증 */
export const validateOrderQuery = (body: unknown): TValidatedOrderQuery => {
  if (!body || typeof body !== "object") {
    return { ok: false, error: "요청 본문이 올바르지 않습니다." };
  }
  const { sites, from, to } = body as { sites?: unknown; from?: unknown; to?: unknown };

  if (!Array.isArray(sites) || sites.length === 0) {
    return { ok: false, error: "가져올 사이트를 하나 이상 선택해 주세요." };
  }
  const unknownSite = sites.find((site) => !isKnownSiteId(site));
  if (unknownSite !== undefined) {
    return { ok: false, error: `알 수 없는 사이트입니다: ${String(unknownSite)}` };
  }
  if (!isIsoDate(from) || !isIsoDate(to)) {
    return { ok: false, error: "조회 기간은 YYYY-MM-DD 형식이어야 합니다." };
  }
  if (from > to) {
    return { ok: false, error: "조회 시작일이 종료일보다 늦습니다." };
  }

  return { ok: true, sites: Array.from(new Set(sites as TSiteId[])), from, to };
};
