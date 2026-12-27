import type { TWorkspace } from "@/lib/db";
import { getOriginalLabel } from "@/lib/utils/originalLabel";
import { getOriginalOrderKey } from "@/lib/utils/orderKey";
import { applyTracking } from "./applyTrackingToOriginal";
import { combineOrderDetails, readOrderDetails, type TUnmatchedRow } from "./unmatched";

// Only route a reply when exactly one source owns the order number.
export const matchWorkspace = (
  workspace: TWorkspace,
  replies: Map<string, string[]>,
  invalidReplies: TUnmatchedRow[] = [],
  replyRows: TUnmatchedRow[] = [],
): TWorkspace => {
  const replyIssues = [...(workspace.replyIssues ?? []), ...invalidReplies];
  const missing = new Set(replyIssues.map((row) => row.customerOrderNo));
  const originals = new Map<string, ReturnType<typeof readOrderDetails>[]>();
  const owners = new Map<string, Set<string>>();
  const entries = Object.entries(workspace.jobs);
  for (const [source, job] of entries) {
    for (const row of job.originalRows) {
      const key = getOriginalOrderKey(row);
      if (!key) continue;
      const sources = owners.get(key) ?? new Set<string>();
      sources.add(source);
      owners.set(key, sources);
      if (missing.has(key)) {
        const items = originals.get(key) ?? [];
        items.push(readOrderDetails(row));
        originals.set(key, items);
      }
    }
  }

  const combined = new Map(Object.entries(workspace.replyTrackingByOrder));
  for (const [key, values] of replies) {
    combined.set(key, [...new Set([...(combined.get(key) ?? []), ...values])]);
  }
  const unmatched: TUnmatchedRow[] = replyIssues.map((row) => {
    if (owners.get(row.customerOrderNo)?.size !== 1) return row;
    const original = combineOrderDetails(originals.get(row.customerOrderNo) ?? []);
    return {
      ...row,
      itemName: row.itemName || original.itemName,
      quantity: row.quantity ?? original.quantity,
      recipient: row.recipient || original.recipient,
      address: row.address || original.address,
    };
  });
  const duplicates: Array<{ key: string; count: number }> = [];
  const jobs = { ...workspace.jobs };
  const sources: NonNullable<TWorkspace["result"]>["sources"] = {};
  let matchedCount = 0;

  for (const [index, [source, job]] of entries.entries()) {
    const label = getOriginalLabel(index);
    const routed = new Map([...combined].filter(([key]) => owners.get(key)?.size === 1 && owners.get(key)?.has(source)));
    const applied = applyTracking(job.originalHeaders, job.originalRows, routed, {
      fileName: `${label} / ${job.originalFileName}`,
      rowNumbers: job.originalRowNumbers,
    });
    const sourceUnmatched = applied.unmatched.map((row) => (owners.get(row.customerOrderNo)?.size ?? 0) > 1
      ? { ...row, reason: "여러 원본에 같은 주문번호가 있어 자동 반영 보류" }
      : row);
    unmatched.push(...sourceUnmatched);
    duplicates.push(...applied.duplicates.map((item) => ({ ...item, key: `${label} / ${item.key}` })));
    jobs[source] = { ...job, originalHeaders: applied.updatedHeaders, originalRows: applied.updatedRows, replyTrackingByOrder: Object.fromEntries(routed) };
    sources[source] = { matchedCount: routed.size, unmatchedCount: sourceUnmatched.length };
    matchedCount += routed.size;
  }

  // Restore only unresolved reply details when reloading or adding another file.
  const details = new Map<string, TUnmatchedRow>();
  for (const row of [...(workspace.result?.unmatched ?? []), ...replyRows]) {
    if (row.source !== "회신" || !row.customerOrderNo || !row.tracking || owners.get(row.customerOrderNo)?.size === 1) continue;
    const id = JSON.stringify([row.customerOrderNo, row.tracking]);
    const previous = details.get(id);
    details.set(id, previous ? {
      ...previous, ...combineOrderDetails([previous, row]),
    } : row);
  }

  for (const [key, values] of combined) {
    if (owners.get(key)?.size === 1) continue;
    for (const tracking of values) unmatched.push({
      ...details.get(JSON.stringify([key, tracking])),
      customerOrderNo: key, tracking, source: "회신",
      reason: owners.has(key) ? "여러 원본에 같은 주문번호가 있어 자동 반영 보류" : "원본에 없는 주문번호",
    });
  }
  return {
    ...workspace, jobs, replyIssues, replyTrackingByOrder: Object.fromEntries(combined),
    result: { unmatched, duplicates, sources, matchedCount, totalReplyCount: combined.size },
  };
};
