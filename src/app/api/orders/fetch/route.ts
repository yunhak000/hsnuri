import { NextResponse } from "next/server";
import { isCjConfigured } from "@/lib/orders/cj";
import { validateOrderQuery } from "@/lib/orders/query";
import { MANUAL_UPLOAD_GUIDE } from "@/lib/orders/sites/catalog";
import { fetchOrdersForSites, listSiteEntries } from "@/lib/orders/sites/registry";

// 엑셀/암호화 모듈과 환경변수를 쓰므로 Node 런타임 고정
export const runtime = "nodejs";
export const dynamic = "force-dynamic";

/** 1단계 화면이 사이트 목록과 연동 여부를 확인할 때 쓴다. 비밀값은 내려주지 않는다. */
export async function GET() {
  return NextResponse.json(
    {
      ok: true,
      sites: listSiteEntries(),
      cj: { configured: isCjConfigured(), envKeys: ["CJ_API_URL", "CJ_API_KEY"] },
      manualGuide: MANUAL_UPLOAD_GUIDE,
    },
    { headers: { "cache-control": "no-store" } },
  );
}

/**
 * POST { sites: string[], from, to }
 * 사이트별로 독립적으로 주문을 가져와 한프 행 구조(headers/rows/rowNumbers)로 돌려준다.
 * 한 사이트가 실패해도 다른 사이트 결과는 그대로 담긴다.
 */
export async function POST(request: Request) {
  let body: unknown;
  try {
    body = await request.json();
  } catch {
    return NextResponse.json(
      { ok: false, error: "요청 본문을 읽지 못했습니다.", sites: [] },
      { status: 400, headers: { "cache-control": "no-store" } },
    );
  }

  const validated = validateOrderQuery(body);
  if (!validated.ok) {
    return NextResponse.json(
      { ok: false, error: validated.error, sites: [] },
      { status: 400, headers: { "cache-control": "no-store" } },
    );
  }

  let baseUrl: string | undefined;
  try {
    baseUrl = new URL(request.url).origin;
  } catch {
    baseUrl = undefined;
  }

  const sites = await fetchOrdersForSites({
    sites: validated.sites,
    from: validated.from,
    to: validated.to,
    baseUrl,
  });

  return NextResponse.json(
    { ok: true, sites },
    { headers: { "cache-control": "no-store" } },
  );
}
