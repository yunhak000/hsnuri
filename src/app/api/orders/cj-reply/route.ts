import { NextResponse } from "next/server";
import { ApiNotConfiguredError, redactSecrets } from "@/lib/orders/errors";
import { fetchTrackingReplies, isCjConfigured, CJ_ENV_KEYS } from "@/lib/orders/cj";

export const runtime = "nodejs";
export const dynamic = "force-dynamic";

/**
 * POST { from, to }
 * CJ 회신 API가 설정되어 있으면 운송장을 받아, readCJReply와 같은
 * (고객주문번호, 운송장번호) 레코드로 돌려준다. 미설정이면 화면은 "회신 대기"를 유지한다.
 */
export async function POST(request: Request) {
  if (!isCjConfigured()) {
    return NextResponse.json(
      {
        status: "not_configured",
        replies: [],
        error: `CJ 회신 API가 설정되지 않았습니다. 서버 환경변수(${CJ_ENV_KEYS.join(", ")})를 설정하거나 회신 엑셀을 올려 주세요.`,
      },
      { headers: { "cache-control": "no-store" } },
    );
  }

  let body: { from?: unknown; to?: unknown } = {};
  try {
    body = (await request.json()) as { from?: unknown; to?: unknown };
  } catch {
    body = {};
  }
  const from = typeof body.from === "string" ? body.from : "";
  const to = typeof body.to === "string" ? body.to : "";

  try {
    const replies = await fetchTrackingReplies({ from, to });
    return NextResponse.json(
      { status: "ok", replies },
      { headers: { "cache-control": "no-store" } },
    );
  } catch (error) {
    const secrets = [process.env.CJ_API_KEY, process.env.CJ_API_URL];
    const message = error instanceof Error ? error.message : "CJ 회신 조회 중 오류가 발생했습니다.";
    return NextResponse.json(
      {
        status: error instanceof ApiNotConfiguredError ? "not_configured" : "error",
        replies: [],
        error: redactSecrets(message, secrets),
      },
      { headers: { "cache-control": "no-store" } },
    );
  }
}
