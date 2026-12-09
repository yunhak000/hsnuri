import { ApiNotConfiguredError, getSafeErrorMessage } from "../errors";
import type {
  TOrderFetchSiteResponse,
  TOrderQuery,
  TSiteCatalogEntry,
  TSiteFetchResult,
  TSiteId,
} from "../types";
import { SITE_CATALOG, getSiteCatalogItem, isKnownSiteId } from "./catalog";
import { fetchSabangnetOrders, isSabangnetConfigured, SABANGNET_ENV_KEYS } from "./sabangnet";
import { fetchSuplinOrders, isSuplinConfigured, SUPLIN_ENV_KEYS } from "./suplin";

export type TSiteAdapter = {
  envKeys: readonly string[];
  isConfigured: () => boolean;
  fetchOrders: (query: TOrderQuery) => Promise<TSiteFetchResult>;
};

/**
 * 사이트별 어댑터 등록표. 새 사이트를 붙일 때는
 * 1) types.ts의 TSiteId 2) catalog.ts 항목 3) 이 표의 어댑터 순으로 추가한다.
 * 화면과 API는 이 표만 보므로 다른 코드는 고칠 필요가 없다.
 */
export const SITE_ADAPTERS: Record<TSiteId, TSiteAdapter> = {
  sabangnet: {
    envKeys: SABANGNET_ENV_KEYS,
    isConfigured: isSabangnetConfigured,
    fetchOrders: fetchSabangnetOrders,
  },
  suplin: {
    envKeys: SUPLIN_ENV_KEYS,
    isConfigured: isSuplinConfigured,
    fetchOrders: fetchSuplinOrders,
  },
};

export const listSiteEntries = (): TSiteCatalogEntry[] =>
  SITE_CATALOG.map((item) => ({
    id: item.id,
    label: item.label,
    description: item.description,
    envKeys: item.envKeys,
    configured: SITE_ADAPTERS[item.id].isConfigured(),
  }));

const secretValues = () =>
  Array.from(new Set(Object.values(SITE_ADAPTERS).flatMap((adapter) =>
    adapter.envKeys
      .filter((key) => /(KEY|SECRET|TOKEN|PASSWORD)/.test(key))
      .map((key) => process.env[key]?.trim())
      .filter((value): value is string => Boolean(value)),
  )));

/**
 * 요청한 사이트들을 각각 독립적으로 조회한다.
 * 한 사이트가 실패해도 다른 사이트 결과는 그대로 살아 있고, 실패한 사이트만 다시 시도할 수 있다.
 */
export const fetchOrdersForSites = async (
  request: {
    sites: readonly TSiteId[];
    from: string;
    to: string;
    baseUrl?: string;
  },
  // 테스트/향후 사이트 추가를 위해 어댑터 표를 주입할 수 있다.
  adapters: Record<string, TSiteAdapter> = SITE_ADAPTERS,
): Promise<TOrderFetchSiteResponse[]> => {
  const secrets = secretValues();
  return Promise.all(request.sites.map(async (site) => {
    const catalog = getSiteCatalogItem(site);
    const adapter = adapters[site];
    if (!catalog || !isKnownSiteId(site) || !adapter) {
      return {
        site,
        label: catalog?.label ?? String(site),
        status: "error" as const,
        count: 0,
        error: `알 수 없는 사이트입니다: ${String(site)}`,
      };
    }

    try {
      const result = await adapter.fetchOrders({
        site,
        from: request.from,
        to: request.to,
        baseUrl: request.baseUrl,
      });
      return {
        site,
        label: catalog.label,
        status: "ok" as const,
        count: result.rows.length,
        fileName: result.fileName,
        headers: result.headers,
        rows: result.rows,
        rowNumbers: result.rowNumbers,
        warnings: result.warnings,
      };
    } catch (error) {
      const status = error instanceof ApiNotConfiguredError ? "not_configured" as const : "error" as const;
      return {
        site,
        label: catalog.label,
        status,
        count: 0,
        error: getSafeErrorMessage(error, secrets),
      };
    }
  }));
};
