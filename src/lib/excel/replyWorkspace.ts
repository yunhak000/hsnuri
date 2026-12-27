import type { TWorkspace } from "@/lib/db";
import { fingerprintFile, isSameFingerprint } from "@/lib/utils/hash";
import { excludeManualCancelledRows } from "./manualCancellation";
import { matchWorkspace } from "./matchWorkspace";
import { readOriginalWorkbook } from "./read";
import { readCjReplyFiles } from "./readCJReply";

export const appendCjReplies = async (workspace: TWorkspace, files: File[]) => {
  const uploaded = [...workspace.uploadedReplyFiles];
  const warnings: string[] = [];
  const map = new Map<string, string[]>();
  const invalid = [];
  const details = [];
  for (const file of files) {
    const fingerprint = fingerprintFile(file);
    if (uploaded.some(saved => isSameFingerprint(saved, fingerprint))) {
      warnings.push(`${file.name}: 이미 업로드한 회신 파일입니다.`);
      continue;
    }
    const reply = await readCjReplyFiles([file]);
    if (reply.skipped.length) {
      warnings.push(...reply.skipped.map(item => `${file.name}: ${item.reason}`));
      continue;
    }
    uploaded.push(fingerprint);
    for (const [key, values] of reply.map) {
      map.set(key, [...new Set([...(map.get(key) ?? []), ...values])]);
    }
    for (const row of reply.unmatched) invalid.push(row);
    for (const row of reply.replyRows) details.push(row);
  }
  if (uploaded.length === workspace.uploadedReplyFiles.length) return { warnings };
  const next = matchWorkspace(workspace, map, invalid, details);
  next.uploadedReplyFiles = uploaded;
  return { next, warnings };
};

export const resetCjReplies = async (workspace: TWorkspace): Promise<TWorkspace> => {
  const jobs: TWorkspace["jobs"] = {};
  for (const [source, job] of Object.entries(workspace.jobs)) {
    if (!job.originalWorkbookBuffer) {
      throw new Error(`${job.originalFileName}: 저장된 원본이 없어 회신을 초기화하지 않았습니다.`);
    }
    const original = await readOriginalWorkbook(job.originalFileName, job.originalWorkbookBuffer);
    jobs[source] = excludeManualCancelledRows({
      ...job,
      originalHeaders: original.headers,
      originalRows: original.rows,
      originalRowNumbers: original.rowNumbers,
      autoCancelledOrderCount: original.autoCancelledOrderCount,
      suplinSheetName: original.suplinSheetName,
      talkDeal: original.talkDeal,
      uploadedReplyFiles: [],
      replyTrackingByOrder: {},
    });
  }
  return { id: workspace.id, jobs, uploadedReplyFiles: [], replyTrackingByOrder: {} };
};
