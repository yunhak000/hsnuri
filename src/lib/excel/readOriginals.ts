import type { TJobState, TWorkspace } from "@/lib/db";
import { getOriginalOrderKey } from "@/lib/utils/orderKey";
import { normalizeHeader } from "@/lib/utils/normalize";
import { fingerprintFile, isSameFingerprint } from "@/lib/utils/hash";
import { isTalkDealFile, readExcelFile, readOriginalWorkbook } from "./read";
import { type TCancellationSelection, countManualCancellations, excludeManualCancelledRows } from "./manualCancellation";

export const restoreTalkDealOriginals = async (workspace: TWorkspace): Promise<TWorkspace> => {
  const jobs = { ...workspace.jobs };
  for (const [source, job] of Object.entries(jobs)) {
    const needsHistory = countManualCancellations(job) > (job.manualCancellationHistory?.length ?? 0);
    const refreshOrders = job.talkDeal ?? isTalkDealFile(job.originalFileName);
    if (!refreshOrders && !(needsHistory && job.originalWorkbookBuffer)) continue;
    if (!job.originalWorkbookBuffer) {
      throw new Error(`${job.originalFileName}: 저장된 원본 파일이 없습니다. 1단계에서 다시 업로드해 주세요.`);
    }
    const { headers, rows, rowNumbers, autoCancelledOrderCount, talkDeal } = await readOriginalWorkbook(job.originalFileName, job.originalWorkbookBuffer);
    const restored = excludeManualCancelledRows({
      ...job, originalHeaders: headers, originalRows: rows, originalRowNumbers: rowNumbers, autoCancelledOrderCount, talkDeal,
    });
    jobs[source] = refreshOrders ? restored : { ...job, manualCancellationHistory: restored.manualCancellationHistory };
  }
  return { ...workspace, jobs };
};

// Validate all files before appending them in selection order. Originals of the
// same format are independent jobs, and any number of originals is supported.
export const readOriginalFiles = async (files: File[], existing: Record<string, TJobState> = {}) => {
  if (!files.length) throw new Error("원본 엑셀을 선택해주세요.");
  const jobs: Record<string, TJobState> = {};
  let sequence = Object.keys(existing).length + 1;
  for (const file of files) {
    const fingerprint = fingerprintFile(file);
    if ([...Object.values(existing), ...Object.values(jobs)].some((job) =>
      job.originalFingerprint && isSameFingerprint(job.originalFingerprint, fingerprint))) {
      throw new Error(`${file.name}: 이미 선택하거나 업로드한 원본 파일입니다. 중복 파일을 제외하고 다시 선택해주세요.`);
    }
    const { headers, rows, rowNumbers, originalWorkbookBuffer, suplinSheetName, autoCancelledOrderCount, talkDeal } = await readExcelFile(file);
    const names = new Set(headers.map(normalizeHeader));
    if (!["품목명", "상품명", "상품약어"].some((header) => names.has(normalizeHeader(header)))) {
      throw new Error(`${file.name}: 품목명 또는 상품명 열을 찾지 못했습니다. 주문 원본 엑셀을 확인해주세요.`);
    }
    if (!rows.length || rows.every((row) => !getOriginalOrderKey(row))) {
      throw new Error(`${file.name}: 주문번호를 찾지 못했습니다. 원본 엑셀을 확인해주세요.`);
    }
    while (existing[`original-${sequence}`] || jobs[`original-${sequence}`]) sequence += 1;
    jobs[`original-${sequence++}`] = {
      createdAt: new Date().toISOString(), originalFileName: file.name,
      originalFingerprint: fingerprint,
      originalHeaders: headers, originalRowNumbers: rowNumbers,
      originalRows: rows, originalWorkbookBuffer, suplinSheetName, talkDeal, autoCancelledOrderCount, uploadedReplyFiles: [],
    };
  }
  return jobs;
};

export async function undoCancellation(workspace: TWorkspace, { source, orderKey, rowNumber }: TCancellationSelection): Promise<TWorkspace> {
  if (workspace.result || workspace.uploadedReplyFiles.length || Object.keys(workspace.replyTrackingByOrder).length) {
    throw new Error("CJ 회신을 초기화한 뒤 복구해 주세요.");
  }
  const job = workspace.jobs[source];
  if (!job?.originalWorkbookBuffer) throw new Error("복구할 원본 엑셀이 없습니다.");
  const byKey = Boolean(orderKey);
  const keys = job.manualCancelledOrderKeys ?? [];
  const numbers = job.manualCancelledRowNumbers ?? [];
  if (byKey ? !keys.includes(orderKey) : rowNumber === undefined || !numbers.includes(rowNumber)) {
    throw new Error("수동 출고 취소 내역을 확인해 주세요.");
  }
  // 저장된 원본에서 자동 취소를 먼저 적용한 뒤 나머지 수동 취소를 다시 적용한다.
  const original = await readOriginalWorkbook(job.originalFileName, job.originalWorkbookBuffer);
  const restored = excludeManualCancelledRows({
    ...job, originalHeaders: original.headers, originalRows: original.rows, originalRowNumbers: original.rowNumbers,
    autoCancelledOrderCount: original.autoCancelledOrderCount,
    manualCancelledOrderKeys: keys.filter(key => !byKey || key !== orderKey),
    manualCancelledRowNumbers: numbers.filter(n => byKey || n !== rowNumber),
    manualCancellationHistory: [],
  });
  if (restored.originalRows.length <= job.originalRows.length) throw new Error("원본에서 복구할 주문을 찾지 못했습니다.");
  return { ...workspace, jobs: { ...workspace.jobs, [source]: restored } };
}
