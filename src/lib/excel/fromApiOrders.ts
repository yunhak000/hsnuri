import ExcelJS from "exceljs";
import type { TJobState } from "@/lib/db";
import { mergeApiRows } from "@/lib/orders/dedupe";
import type {
  TOrderApiJobMeta,
  TOrderFetchSiteResponse,
  TOrderRecord,
  TSiteId,
} from "@/lib/orders/types";
import { getApiRowSignature } from "@/lib/orders/dedupe";

export const API_JOB_PREFIX = "api-";
export const apiJobId = (site: TSiteId) => `${API_JOB_PREFIX}${site}`;

export type TApiImportReport = {
  site: TSiteId;
  label: string;
  status: TOrderFetchSiteResponse["status"];
  /** 변환된 주문 행 수(조회 결과) */
  count: number;
  added: number;
  updated: number;
  warnings: string[];
  error?: string;
};

export type TBuildApiJobsResult = {
  jobs: Record<string, TJobState>;
  reports: TApiImportReport[];
};

/** API 결과에는 원본 파일이 없으므로, 같은 열/행으로 엑셀을 만들어 원본과 똑같이 다룬다. */
const buildWorkbookBuffer = async (headers: string[], rows: TOrderRecord[]) => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("주문");
  sheet.addRow(headers);
  for (const row of rows) {
    sheet.addRow(headers.map((header) => String(row[header] ?? "")));
  }
  const written = await workbook.xlsx.writeBuffer();
  return written instanceof ArrayBuffer ? written : new Uint8Array(written as ArrayBuffer).buffer;
};

const overlapCounts = (
  rows: readonly TOrderRecord[],
  jobs: Record<string, TJobState>,
  targetJobId: string,
) => {
  const counts = new Map<string, number>();
  const signatures = new Set(rows.map(getApiRowSignature).filter(Boolean));
  for (const [jobId, job] of Object.entries(jobs)) {
    if (jobId === targetJobId) continue;
    let overlap = 0;
    for (const row of job.originalRows) {
      if (signatures.has(getApiRowSignature(row as TOrderRecord))) overlap += 1;
    }
    if (overlap > 0) counts.set(job.originalFileName, overlap);
  }
  return counts;
};

/**
 * API 응답을 1~4단계가 그대로 탈 수 있는 원본 작업으로 만든다.
 * - 사이트마다 작업 하나(api-{site})를 유지하고, 같은 기간을 다시 조회하면 행을 병합한다.
 * - 주문번호+품목 기준으로 중복을 제거하며, 한 주문의 여러 상품 행은 각각 유지한다.
 * - 다른 원본(수동 업로드 등)과 겹치는 주문은 지우지 않고 경고만 남긴다.
 *   (수동 업로드 원본 일부만 지우면 그 원본이 불완전해지기 때문)
 */
export const buildApiJobs = async (
  responses: readonly TOrderFetchSiteResponse[],
  existingJobs: Record<string, TJobState>,
  query: { from: string; to: string },
): Promise<TBuildApiJobsResult> => {
  const jobs = { ...existingJobs };
  const reports: TApiImportReport[] = [];

  for (const response of responses) {
    if (response.status !== "ok") {
      reports.push({
        site: response.site,
        label: response.label,
        status: response.status,
        count: 0,
        added: 0,
        updated: 0,
        warnings: [],
        error: response.error,
      });
      continue;
    }

    const incoming = (response.rows ?? []) as TOrderRecord[];
    const jobId = apiJobId(response.site);

    if (incoming.length === 0) {
      reports.push({
        site: response.site,
        label: response.label,
        status: "ok",
        count: 0,
        added: 0,
        updated: 0,
        warnings: response.warnings ?? [`${response.label}: 조회 기간 내 주문이 없습니다.`],
      });
      continue;
    }

    if (!response.headers?.length) {
      reports.push({
        site: response.site,
        label: response.label,
        status: "error",
        count: 0,
        added: 0,
        updated: 0,
        warnings: [],
        error: `${response.label}: 주문 열(headers)이 비어 있어 원본을 만들 수 없습니다.`,
      });
      continue;
    }

    const previous = jobs[jobId];
    const headers = previous?.originalHeaders ?? response.headers;
    const merged = mergeApiRows(previous?.originalRows ?? [], incoming);
    const buffer = await buildWorkbookBuffer(headers, merged.rows);
    const now = new Date().toISOString();
    const meta: TOrderApiJobMeta = {
      site: response.site,
      from: previous?.orderApi?.from ?? query.from,
      to: previous?.orderApi?.to ?? query.to,
      importedAt: now,
      replyStatus: previous?.orderApi?.replyStatus ?? "waiting",
    };

    jobs[jobId] = {
      createdAt: previous?.createdAt ?? now,
      originalFileName: response.fileName ?? previous?.originalFileName ?? `${response.site}_주문.xlsx`,
      originalHeaders: headers,
      originalRows: merged.rows,
      originalRowNumbers: merged.rows.map((_, index) => index + 2),
      originalWorkbookBuffer: buffer,
      uploadedReplyFiles: previous?.uploadedReplyFiles ?? [],
      replyTrackingByOrder: previous?.replyTrackingByOrder,
      orderApi: meta,
    };

    const warnings = [...(response.warnings ?? [])];
    if (merged.updated > 0) {
      warnings.push(`${response.label}: 이미 가져온 주문 ${merged.updated}건은 중복으로 추가하지 않고 갱신했습니다.`);
    }
    for (const [fileName, overlap] of overlapCounts(merged.rows, jobs, jobId)) {
      warnings.push(`${response.label}: 다른 원본(${fileName})에도 같은 주문 ${overlap}건이 있습니다. 중복 출고되지 않게 확인해 주세요.`);
    }

    reports.push({
      site: response.site,
      label: response.label,
      status: "ok",
      count: merged.rows.length,
      added: merged.added,
      updated: merged.updated,
      warnings,
    });
  }

  return { jobs, reports };
};
