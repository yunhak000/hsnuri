import type { TWorkspace } from "@/lib/db";
import { matchWorkspace } from "@/lib/excel/matchWorkspace";
import type { TCjReplyRecord } from "./types";

/**
 * CJ 회신 API 결과를 기존 회신 업로드 경로와 완전히 같은 방식으로 반영한다.
 * readCJReplyFiles가 만드는 것과 동일한 (고객주문번호 → 운송장번호[]) 맵을 만들어
 * matchWorkspace에 그대로 넘기므로, 매칭·미매칭·최종 엑셀 결과가 달라지지 않는다.
 */
export const toReplyMap = (replies: readonly TCjReplyRecord[]) => {
  const map = new Map<string, string[]>();
  for (const reply of replies) {
    const key = String(reply.key ?? "").trim();
    const tracking = String(reply.tracking ?? "").trim();
    if (!key || !tracking) continue;
    const list = map.get(key) ?? [];
    if (!list.includes(tracking)) list.push(tracking);
    map.set(key, list);
  }
  return map;
};

export const applyCjReplies = (workspace: TWorkspace, replies: readonly TCjReplyRecord[]): TWorkspace => {
  const next = matchWorkspace(workspace, toReplyMap(replies));
  const jobs = { ...next.jobs };
  for (const [source, job] of Object.entries(jobs)) {
    if (!job.orderApi) continue;
    jobs[source] = { ...job, orderApi: { ...job.orderApi, replyStatus: "replied" } };
  }
  return { ...next, jobs };
};
