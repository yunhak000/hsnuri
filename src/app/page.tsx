"use client";

import { useEffect, useMemo, useRef, useState } from "react";
import Image from "next/image";
import { readOriginalFiles, restoreTalkDealOriginals, undoCancellation } from "@/lib/excel/readOriginals";
import {
  buildAggregateRows,
  type TAggregateRow,
} from "@/lib/excel/writeAggregate";
import {
  buildCjGroupedRows,
  downloadCjUploadsZip,
  downloadCjUploadsSingle,
} from "@/lib/excel/writeCJUploads";
import { appendCjReplies, resetCjReplies } from "@/lib/excel/replyWorkspace";
import {
  downloadOriginalWithTracking,
  downloadUnmatchedExcel,
} from "@/lib/excel/applyTrackingToOriginal";
import { clearWorkspace, loadWorkspace, saveWorkspace, type TWorkspace } from "@/lib/db";
import { ProductMismatchNotice } from "./ProductMismatchNotice";
import { OriginalSelector } from "./OriginalSelector";
import { getOriginalLabel } from "@/lib/utils/originalLabel";
import { displayItem } from "@/lib/excel/unmatched";
import { matchWorkspace } from "@/lib/excel/matchWorkspace";
import { getShipmentSummary } from "@/lib/excel/shipmentSummary";
import { collectProductMismatches } from "@/lib/excel/productMismatch";
import { buildDeliveryOrder } from "@/lib/excel/deliveryOrder";
import { downloadOrderSheets, supportsOrderSheets } from "@/lib/excel/writeOrderSheets";
import { downloadDeliveryOrder } from "@/lib/excel/writeDeliveryOrder";
import { getJejuDeliverySummary } from "@/lib/utils/jejuDelivery";
import { OrderCancellation } from "./OrderCancellation";
import { cancelOriginalOrders, countManualCancellations, type TCancellationSelection } from "@/lib/excel/manualCancellation";

// 재배포

/**
 * ✅ Row 타입 (any 금지)
 * - 엑셀은 셀 타입이 다양해서 unknown 기반으로 두고,
 *   필요한 시점에 toText / String(...) 등으로 안전 변환하는 방식이 가장 안전함.
 */
type TRow = Record<string, unknown>;

type TStep = 1 | 2 | 3 | 4;

const getErrorMessage = (e: unknown) => {
  if (e instanceof Error) return e.message;
  if (typeof e === "string") return e;
  try {
    return JSON.stringify(e);
  } catch {
    return "알 수 없는 오류가 발생했습니다.";
  }
};

const STEP_META: Array<{ n: TStep; label: string; desc: string }> = [
  { n: 1, label: "원본 업로드", desc: "당일 출고 원본 엑셀을 올려주세요" },
  { n: 2, label: "산출물 생성", desc: "품목별 집계를 확인하고 CJ 파일과 택배 발주양식을 받아주세요" },
  { n: 3, label: "회신 업로드", desc: "CJ 운송장 회신 파일을 올려주세요" },
  { n: 4, label: "최종 다운로드", desc: "운송장이 반영된 결과를 받아주세요" },
];

/**
 * ✅ 공통 UI 클래스 — 한섬누리 스타일 (심플 / 밝은 배경 / 로고 초록 포인트)
 */
const ui = {
  page: "min-h-screen bg-[#f2f4f6] text-[#191f28]",
  container: "mx-auto flex min-h-screen max-w-md flex-col px-5 pt-8 pb-28",
  title: "text-[26px] font-bold leading-snug tracking-tight text-[#191f28]",
  subtitle: "mt-1.5 text-[15px] text-[#8b95a1]",
  cardTitle: "text-[22px] font-bold leading-snug tracking-tight text-[#191f28]",
  cardDesc: "mt-1 text-[15px] text-[#8b95a1]",
  hint: "text-[13px] leading-relaxed text-[#8b95a1]",
  divider: "h-px bg-[#f2f4f6]",
  alertError:
    "whitespace-pre-line rounded-2xl bg-[#fff0f0] px-4 py-3.5 text-[14px] font-medium leading-relaxed text-[#f04452]",
  // Step2 다운로드: 리스트형 카드 버튼
  btnRow: "flex flex-col gap-3",
  listBtn:
    "group flex w-full items-center gap-3.5 rounded-2xl bg-white p-4 text-left shadow-[0_1px_2px_rgba(0,0,0,0.04)] transition-all duration-200 hover:bg-[#f9fafb] active:scale-[0.99] disabled:opacity-40 disabled:cursor-not-allowed disabled:active:scale-100",
  listIcon:
    "flex h-11 w-11 shrink-0 items-center justify-center rounded-xl bg-primary-soft text-xl",
  listTitle: "block text-[15px] font-bold text-[#191f28]",
  listDesc: "mt-1 block text-[13px] text-[#8b95a1]",
  // 결과(step4) 보조 버튼
  btnPrimary:
    "inline-flex w-full items-center justify-center gap-2 rounded-2xl bg-primary px-5 py-4 text-[16px] font-bold text-white transition-all duration-200 hover:bg-primary-hover active:scale-[0.98] disabled:bg-primary-muted disabled:text-primary-muted-foreground disabled:cursor-not-allowed disabled:active:scale-100",
  btnSecondary:
    "inline-flex w-full items-center justify-center gap-2 rounded-2xl bg-[#f2f4f6] px-5 py-4 text-[16px] font-bold text-[#4e5968] transition-all duration-200 hover:bg-[#e5e8eb] active:scale-[0.98] disabled:opacity-40 disabled:cursor-not-allowed disabled:active:scale-100",
  // 하단 고정 CTA: flex-1로 두어 1개일 땐 100%, 2개일 땐 50:50
  ctaPrimary:
    "flex flex-1 items-center justify-center rounded-2xl bg-primary px-5 py-4 text-[17px] font-bold text-white transition-all duration-200 hover:bg-primary-hover active:scale-[0.98] disabled:bg-primary-muted disabled:text-primary-muted-foreground disabled:cursor-not-allowed disabled:active:scale-100",
  ctaSecondary:
    "flex flex-1 items-center justify-center rounded-2xl bg-[#f2f4f6] px-5 py-4 text-[17px] font-bold text-[#4e5968] transition-all duration-200 hover:bg-[#e5e8eb] active:scale-[0.98] disabled:opacity-40 disabled:cursor-not-allowed disabled:active:scale-100",
  // 드롭존
  dropzone:
    "flex flex-col items-center justify-center gap-2 rounded-2xl border-2 border-dashed border-[#d1d6db] bg-white px-5 py-9 text-center transition-colors duration-200 hover:border-primary hover:bg-primary-wash",
  statsGrid: "grid grid-cols-2 gap-2.5",
  stat: "rounded-2xl bg-white p-4",
  statKey: "text-[13px] font-medium text-[#8b95a1]",
  statVal: "mt-1 text-[20px] font-bold text-[#191f28]",
  tableWrap: "max-h-56 overflow-auto rounded-2xl bg-white",
  table: "w-full text-[13px]",
  thead: "sticky top-0 bg-[#f9fafb]",
  th: "p-2.5 text-left font-semibold text-[#6b7684]",
  td: "border-t border-[#f2f4f6] p-2.5 text-[#4e5968]",
  successTag:
    "pop-in flex items-center gap-1.5 text-[14px] font-semibold text-primary",
};

export default function HomePage() {
  const [step, setStep] = useState<TStep>(1);
  // ✅ 2단계: CJ 산출물 다운로드 완료 안내
  const [step2Done, setStep2Done] = useState<boolean>(false);
  const [aggregateCopied, setAggregateCopied] = useState(false);
  const [newDeliveryItems, setNewDeliveryItems] = useState<string[]>([]);
  const deliveryNoticeRef = useRef<HTMLDivElement | null>(null);
  const [loading, setLoading] = useState<{ on: boolean; text: string }>({
    on: false,
    text: "",
  });
  const [error, setError] = useState<string>("");

  const [workspace, setWorkspace] = useState<TWorkspace>({ id: "current", jobs: {}, uploadedReplyFiles: [], replyTrackingByOrder: {} });
  const [activeSource, setActiveSource] = useState<string>("");
  const [restoring, setRestoring] = useState(true);
  const [pendingCancellation, setPendingCancellation] = useState(false);
  const job = workspace.jobs[activeSource] ?? null;
  const localResult = workspace.result ?? null;
  const sourceEntries = Object.entries(workspace.jobs);
  const originalLabel = (id: string) => getOriginalLabel(sourceEntries.findIndex(([key]) => key === id));
  const hasReplies = !!localResult || workspace.uploadedReplyFiles.length > 0 || Object.keys(workspace.replyTrackingByOrder).length > 0;
  const replyInputRef = useRef<HTMLInputElement | null>(null);

  // derived
  const aggregateRows: TAggregateRow[] = useMemo(() => {
    if (!job?.originalRows) return [];
    // job.originalRows는 TJobState 타입 상 unknown row일 수 있으니 여기서만 캐스팅
    return buildAggregateRows(job.originalRows as TRow[], job);
  }, [job]);

  const mismatches = useMemo(() => collectProductMismatches(workspace.jobs), [workspace.jobs]);

  const jejuDelivery = useMemo(
    () => getJejuDeliverySummary(job?.originalRows ?? []),
    [job?.originalRows],
  );

  const shipmentSummaries = useMemo(
    () => Object.fromEntries(Object.entries(workspace.jobs).map(([source, item]) => [source, getShipmentSummary(item)])),
    [workspace.jobs],
  );
  const totalQuantity = shipmentSummaries[activeSource]?.boxes ?? 0;
  const shipmentTotals = Object.values(shipmentSummaries).reduce((total, item) => ({
    boxes: total.boxes + item.boxes,
    cancelled: total.cancelled + item.cancelled,
  }), { boxes: 0, cancelled: 0 });

  useEffect(() => {
    (async () => {
      try {
        let saved = await restoreTalkDealOriginals(await loadWorkspace());
        if (saved.result || Object.keys(saved.replyTrackingByOrder).length > 0) {
          saved = matchWorkspace(saved, new Map());
          await saveWorkspace(saved);
        }
        setWorkspace(saved);
        if (saved.result || saved.uploadedReplyFiles.length) setStep(3);
        setActiveSource(Object.keys(saved.jobs)[0] ?? "");
      } catch (e) {
        setError(getErrorMessage(e));
      } finally {
        setRestoring(false);
      }
    })();
  }, []);

  const setBusy = (on: boolean, text = "") => setLoading({ on, text });

  useEffect(() => {
    if (newDeliveryItems.length && step === 2) deliveryNoticeRef.current?.scrollIntoView({ block: "nearest" });
  }, [newDeliveryItems, step]);

  // ✅ 각 단계 완료 여부 (= 다음 단계로 넘어갈 수 있는 조건)
  const hasShipmentRows = sourceEntries.some(([, item]) => item.originalRows.length > 0);
  const allOrdersCancelled = !hasShipmentRows && sourceEntries.some(([, item]) => countManualCancellations(item) > 0);
  const step1Done = hasShipmentRows || allOrdersCancelled;
  const step3Done = !!localResult;

  const goNext = () => setStep((s) => s === 2 && allOrdersCancelled ? 4 : s < 4 ? ((s + 1) as TStep) : s);
  const goPrev = () => setStep((s) => s === 4 && allOrdersCancelled ? 2 : s > 1 ? ((s - 1) as TStep) : s);

  // 현재 단계에서 "다음" 버튼 활성화 조건
  const nextEnabled =
    (step === 1 && step1Done && !pendingCancellation) ||
    (step === 2 && step1Done) ||
    (step === 3 && step3Done);

  /**
   * ✅ 전체 리셋
   * - DB 초기화
   * - React state 초기화
   * - file input value 강제 초기화 (파일명 남는 문제 해결)
   */
  const onReset = async () => {
    if (loading.on) return;
    if (!confirm("모든 작업을 초기화하고 처음부터 시작할까요?")) return;

    try {
      setBusy(true, "작업 초기화 중...");
      await clearWorkspace();

      setWorkspace({ id: "current", jobs: {}, uploadedReplyFiles: [], replyTrackingByOrder: {} });
      setStep2Done(false);
      setAggregateCopied(false);
      setNewDeliveryItems([]);
      setPendingCancellation(false);
      setStep(1);
      setError("");

      // ✅ input에 남아있는 "선택된 파일명" 제거
      if (replyInputRef.current) replyInputRef.current.value = "";
    } catch (e: unknown) {
      setError(getErrorMessage(e) || "작업 초기화 중 오류가 발생했습니다.");
    } finally {
      setBusy(false);
    }
  };

  const onUploadOriginals = async (files: File[]) => {
    if (!files.length || hasReplies || loading.on || restoring) return;
    try {
      setError("");
      setBusy(true, "원본 엑셀 읽는 중...");
      const incoming = await readOriginalFiles(files, workspace.jobs);
      const sources = Object.keys(incoming);
      const next: TWorkspace = {
        ...workspace,
        jobs: { ...workspace.jobs, ...incoming },
        result: undefined,
      };
      await saveWorkspace(next);
      setWorkspace(next);
      setActiveSource(sources[0]);
      setNewDeliveryItems([]);
      setStep2Done(false);
      setAggregateCopied(false);
    } catch (e: unknown) {
      setError(getErrorMessage(e));
    } finally {
      setBusy(false);
    }
  };

  const onCopyAggregate = async () => {
    try {
      setError("");
      setAggregateCopied(false);
      const text = [
        ["상품분류", "총 박스수량"],
        ...aggregateRows.map((row) => [
          row.itemName.replace(/[\t\r\n]+/g, " "),
          String(row.totalBox),
        ]),
        ["합계", String(aggregateRows.reduce((sum, row) => sum + row.totalBox, 0))],
      ].map((row) => row.join("\t")).join("\n");
      await navigator.clipboard.writeText(text);
      setAggregateCopied(true);
    } catch {
      setError("복사하지 못했어요. 아래 집계 표를 직접 선택해서 복사해 주세요.");
    }
  };

  const onConfirmCancellation = async (orders: TCancellationSelection[], restore?: TCancellationSelection) => {
    if (hasReplies || loading.on || restoring) return false;
    try {
      setError("");
      setBusy(true, restore ? "출고 주문 복구 중..." : "출고 취소 저장 중...");
      const next = restore ? await undoCancellation(workspace, restore) : cancelOriginalOrders(workspace, orders);
      await saveWorkspace(next);
      setWorkspace(next);
      setStep2Done(false);
      setAggregateCopied(false);
      setNewDeliveryItems([]);
      return true;
    } catch (e) {
      setError(getErrorMessage(e));
      return false;
    } finally {
      setBusy(false);
    }
  };

  const onDownloadCjZip = async () => {
    if (!job) return;

    try {
      setError("");
      setBusy(true, "CJ 업로드용 품목별 파일 생성(Zip) 중...");

      const groups = buildCjGroupedRows(
        job.originalHeaders,
        job.originalRows as TRow[],
        job,
      );

      await downloadCjUploadsZip(groups, undefined, originalLabel(activeSource));

      setStep2Done(true);
    } catch (e: unknown) {
      setError(
        getErrorMessage(e) || "CJ 업로드용 파일 생성 중 오류가 발생했습니다.",
      );
    } finally {
      setBusy(false);
    }
  };

  const onDownloadCjSingle = async () => {
    if (!job) return;

    try {
      setError("");
      setBusy(true, "CJ 업로드용 통합 엑셀 생성 중...");

      const groups = buildCjGroupedRows(
        job.originalHeaders,
        job.originalRows as TRow[],
        job,
        "single",
      );

      await downloadCjUploadsSingle(groups, job.originalFileName, originalLabel(activeSource));

      setStep2Done(true);
    } catch (e: unknown) {
      setError(
        getErrorMessage(e) || "CJ 통합 엑셀 생성 중 오류가 발생했습니다.",
      );
    } finally {
      setBusy(false);
    }
  };

  const onDownloadOrderSheets = async (source: string) => {
    try {
      setError("");
      setBusy(true, "피벗과 품목별 주문 시트를 만드는 중...");
      await downloadOrderSheets(workspace.jobs[source], originalLabel(source), step === 4);
      if (step === 2) setStep2Done(true);
    } catch (e) {
      setError(getErrorMessage(e));
    } finally {
      setBusy(false);
    }
  };

  const onDownloadDeliveryOrder = async () => {
    try {
      setError("");
      setNewDeliveryItems([]);
      setBusy(true, "택배 발주양식 생성 중...");
      const rows = await buildDeliveryOrder(workspace.jobs);
      await downloadDeliveryOrder(rows);
      setNewDeliveryItems(rows.flatMap((row) => row.newItem ? [row.newItem] : []));
      setStep2Done(true);
    } catch (e) {
      setError(getErrorMessage(e));
    } finally {
      setBusy(false);
    }
  };

  const onResetReplies = async () => {
    if (!hasReplies || loading.on || restoring) return;
    if (!confirm("CJ 회신 전체와 운송장 매칭 결과를 지울까요? 원본 엑셀과 출고 취소 내역은 유지됩니다.")) return;
    try {
      setBusy(true, "CJ 회신 초기화 중...");
      setError("");
      const next = await resetCjReplies(workspace);
      await saveWorkspace(next);
      setWorkspace(next);
      if (replyInputRef.current) replyInputRef.current.value = "";
      setStep(3);
    } catch (e) {
      setError(getErrorMessage(e) || "CJ 회신 초기화에 실패했습니다.");
    } finally {
      setBusy(false);
    }
  };

  const onUploadReplies = async (files: FileList | null) => {
    if (!step1Done || loading.on) return;
    if (!files || files.length === 0) return;

    try {
      setError("");

      setBusy(true, "CJ 회신을 읽고 운송장 매칭 중...");
      const { next, warnings } = await appendCjReplies(workspace, Array.from(files));
      setError(warnings.join("\n"));
      if (!next) return;
      await saveWorkspace(next);
      setWorkspace(next);

      setStep(4);
    } catch (e: unknown) {
      setError(getErrorMessage(e) || "회신 처리 중 오류가 발생했습니다.");
    } finally {
      setBusy(false);
    }
  };

  const onDownloadFinal = async (source: string) => {
    const job = workspace.jobs[source];
    if (!job) return;

    try {
      setError("");
      setBusy(true, "최종 원본 엑셀 생성 중...");

      await downloadOriginalWithTracking(
        job.originalHeaders,
        job.originalRows as TRow[],
        job.originalFileName,
        job.originalWorkbookBuffer,
        job.replyTrackingByOrder,
        job.suplinSheetName,
        job.manualCancelledOrderKeys,
        job.manualCancelledRowNumbers,
      );
    } catch (e: unknown) {
      setError(getErrorMessage(e) || "최종 엑셀 생성 중 오류가 발생했습니다.");
    } finally {
      setBusy(false);
    }
  };

  const onDownloadUnmatched = async () => {
    if (!localResult) return;

    try {
      setError("");
      setBusy(true, "미매칭 목록 엑셀 생성 중...");

      await downloadUnmatchedExcel(localResult.unmatched);
    } catch (e: unknown) {
      setError(
        getErrorMessage(e) || "미매칭 엑셀 생성 중 오류가 발생했습니다.",
      );
    } finally {
      setBusy(false);
    }
  };

  const currentMeta = STEP_META[step - 1];
  const progressPct = ((step - 1) / (STEP_META.length - 1)) * 100;

  return (
    <div className={ui.page}>
      <main aria-busy={restoring} className={`${ui.container} ${step === 4 ? "md:max-w-6xl" : ""}`}>
        <header className="mb-6 flex items-center gap-3 border-b border-[#e5e8eb] pb-5">
          <div className="relative h-14 w-14 shrink-0 overflow-hidden mix-blend-multiply">
            <Image
              src="/logo.png"
              alt="한섬누리"
              width={300}
              height={105}
              priority
              className="absolute left-1/2 top-0 h-14 w-40 max-w-none -translate-x-1/2"
            />
          </div>
          <div className="min-w-0 flex-1">
            <p className="text-[15px] font-bold tracking-tight text-[#191f28]">
              한섬누리 출고관리
            </p>
            <p className="mt-1 text-[12px] text-[#6b7684]">
              주문부터 운송장까지, 간편하게
            </p>
          </div>
          <button
            type="button"
            onClick={onReset}
            disabled={loading.on || restoring}
            aria-label="모든 작업 초기화하고 처음부터 다시 시작"
            title="처음부터 다시"
            className="flex h-11 w-11 shrink-0 items-center justify-center rounded-xl bg-primary text-white shadow-sm transition-colors hover:bg-primary-hover focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-primary disabled:cursor-not-allowed disabled:bg-primary-muted disabled:text-primary-muted-foreground"
          >
            <svg
              width="22"
              height="22"
              viewBox="0 0 24 24"
              fill="none"
              stroke="currentColor"
              strokeWidth="2"
              strokeLinecap="round"
              strokeLinejoin="round"
              aria-hidden="true"
            >
              <path d="M3 10a9 9 0 1 1 2.6 8.4" />
              <path d="M3 4v6h6" />
            </svg>
          </button>
        </header>
        {/* ===== 상단: 진행 게이지 ===== */}
        <div className="mb-7">
          <div className="mb-2 flex items-center justify-between">
            <button
              type="button"
              onClick={goPrev}
              disabled={step === 1 || loading.on}
              className="-ml-1 flex h-8 w-8 items-center justify-center rounded-full text-xl text-[#4e5968] transition-colors hover:bg-[#e5e8eb] disabled:opacity-0"
              aria-label="이전"
            >
              ‹
            </button>
            <span className="text-[13px] font-semibold text-[#8b95a1]">
              {step} / {STEP_META.length}
            </span>
          </div>
          <div className="h-1.5 w-full overflow-hidden rounded-full bg-[#e5e8eb]">
            <div
              className="h-full rounded-full bg-primary transition-all duration-500 ease-out"
              style={{ width: `${progressPct}%` }}
            />
          </div>
        </div>

        {/* ===== 단계 헤더 (토스식 큰 타이틀) ===== */}
        <div key={`h-${step}`} className="step-anim mb-6">
          <h1 className={ui.cardTitle}>{currentMeta.label}</h1>
          <p className={ui.cardDesc}>{currentMeta.desc}</p>
        </div>

        {/* ===== Error ===== */}
        {error && <div className={`${ui.alertError} pop-in mb-4`}>{error}</div>}

        {/* ===== Loading Overlay ===== */}
        {loading.on && (
          <div className="fixed inset-0 z-50 flex items-center justify-center bg-[#191f28]/25 backdrop-blur-[2px]">
            <div className="flex items-center gap-3 rounded-2xl bg-white px-6 py-5 shadow-xl">
              <div className="h-5 w-5 animate-spin rounded-full border-[2.5px] border-[#e5e8eb] border-t-primary" />
              <div className="text-[15px] font-bold text-[#191f28]">
                {loading.text}
              </div>
            </div>
          </div>
        )}

        {/* ===== 단계 본문 (한 번에 한 단계) ===== */}
        <div key={`b-${step}`} className="step-anim flex-1 space-y-5">
          {/* Step 1 */}
          {step === 1 && (
            <>
              <p className={ui.hint}>원본 엑셀을 여러 개 선택하세요. 올린 순서대로 첫 번째·두 번째·세 번째 엑셀로 관리해요. 한 개만 올려도 돼요.</p>
              <label className={`${ui.dropzone} ${hasReplies ? "opacity-60" : ""}`}>
                <span className={ui.listTitle}>원본 엑셀 올리기</span>
                <span className={ui.hint}>.xlsx 파일을 함께 선택하거나 나중에 추가하세요</span>
                <input type="file" accept=".xlsx" multiple className="hidden" disabled={loading.on || restoring || hasReplies}
                  onChange={(e) => { const files = Array.from(e.target.files ?? []); e.target.value = ""; void onUploadOriginals(files); }} />
              </label>
              {sourceEntries.map(([source, sourceJob]) => (
                <div key={source} className="space-y-1 rounded-2xl bg-white p-4" role="status">
                  <p className={ui.listTitle}>{originalLabel(source)}</p>
                  <p className="break-all text-[13px] text-[#6b7684]">{sourceJob.originalFileName}</p>
                  <p className={ui.hint}>{sourceJob.originalRows.length.toLocaleString("ko-KR")}행({shipmentSummaries[source].boxes.toLocaleString("ko-KR")}박스) · 업로드 완료
                    {countManualCancellations(sourceJob) > 0 && ` · 출고 취소 ${countManualCancellations(sourceJob)}건`}
                  </p>
                </div>
              ))}
              {sourceEntries.length > 0 && !hasReplies && (
                <OrderCancellation jobs={workspace.jobs} disabled={loading.on || restoring} sourceLabel={originalLabel}
                  onPendingChange={setPendingCancellation} onConfirm={onConfirmCancellation} onUndo={order => onConfirmCancellation([], order)} />
              )}
              {hasReplies && <p className={ui.hint}>회신을 반영한 뒤에는 원본을 추가할 수 없어요. 3단계에서 CJ 회신을 초기화하면 원본을 다시 추가할 수 있어요.</p>}
            </>
          )}

          {/* Step 2 */}
          {step === 2 && (
            <>
              <ProductMismatchNotice mismatches={mismatches} />
              {newDeliveryItems.length > 0 && (
                <div ref={deliveryNoticeRef} role="status"
                  className="rounded-2xl border border-amber-200 bg-amber-50 p-4 text-sm text-amber-900">
                  <p className="font-bold">⚠️ 기본 양식에 없는 신규 품목 {newDeliveryItems.length.toLocaleString("ko-KR")}건이 총계 위에 자동 추가되었습니다.</p>
                  <p className="mt-1 break-words">{newDeliveryItems.join(", ")}</p>
                </div>
              )}
              <OriginalSelector sources={sourceEntries.map(([source]) => source)} activeSource={activeSource}
                onSelect={(source) => { setActiveSource(source); setAggregateCopied(false); setStep2Done(false); }} />
              <p className={ui.hint}>{originalLabel(activeSource)} · {job?.originalFileName} · 총 수량 {totalQuantity.toLocaleString()}개</p>
              {jejuDelivery.hasJejuDelivery && (
                <div role="alert" className="rounded-2xl border border-amber-200 bg-amber-50 px-4 py-3.5 text-[15px] font-bold leading-relaxed text-amber-900">
                  ★ 주의하세요. 제주도 배송이 &apos;{jejuDelivery.totalBox.toLocaleString("ko-KR") }건&apos; 있습니다.
                </div>
              )}
              <section className="overflow-hidden rounded-2xl bg-white shadow-[0_1px_2px_rgba(0,0,0,0.04)]" aria-labelledby="aggregate-title">
                <div className="flex items-center justify-between gap-3 p-4">
                  <div>
                    <h2 id="aggregate-title" className={ui.listTitle}>품목별 집계</h2>
                    <p className={ui.listDesc}>복사해서 필요한 곳에 붙여넣으세요.</p>
                  </div>
                  <button
                    type="button"
                    className="shrink-0 rounded-xl bg-primary-soft px-3 py-2 text-[13px] font-bold text-primary disabled:opacity-40"
                    disabled={loading.on || aggregateRows.length === 0}
                    onClick={onCopyAggregate}
                  >
                    전체 복사
                  </button>
                </div>
                {aggregateRows.length > 0 ? (
                  <div className="max-h-96 overflow-auto">
                    <table className={`${ui.table} select-text`}>
                      <thead className={ui.thead}>
                        <tr>
                          <th scope="col" className={ui.th}>상품분류</th>
                          <th scope="col" className={`${ui.th} whitespace-nowrap text-right`}>총 박스수량</th>
                        </tr>
                      </thead>
                      <tbody>
                        {aggregateRows.map((row) => (
                          <tr key={row.itemName}>
                            <td className={`${ui.td} break-words`}>{row.itemName}</td>
                            <td className={`${ui.td} text-right tabular-nums`}>{row.totalBox}</td>
                          </tr>
                        ))}
                      </tbody>
                      <tfoot>
                        <tr className="bg-[#f9fafb] font-bold">
                          <th scope="row" className={ui.td}>합계</th>
                          <td className={`${ui.td} text-right tabular-nums`}>{aggregateRows.reduce((sum, row) => sum + row.totalBox, 0)}</td>
                        </tr>
                      </tfoot>
                    </table>
                  </div>
                ) : (
                  <p className="px-4 pb-4 text-[13px] text-[#8b95a1]">집계할 품목이 없습니다.</p>
                )}
                <p role="status" className="px-4 pb-3 text-[13px] text-primary">
                  {aggregateCopied ? "복사했어요. 원하는 곳에 붙여넣으세요." : ""}
                </p>
              </section>

              <div className={ui.btnRow}>
                <button
                  className={ui.listBtn}
                  disabled={loading.on || restoring || !hasShipmentRows}
                  onClick={onDownloadDeliveryOrder}
                >
                  <span className={ui.listIcon} aria-hidden="true">📦</span>
                  <span className="flex-1">
                    <span className={ui.listTitle}>택배 발주양식 (전체) 다운로드</span>
                  </span>
                  <span className="text-[#c4cad1]" aria-hidden="true">›</span>
                </button>
                {job && supportsOrderSheets(job) && (
                  <button className={ui.listBtn} disabled={loading.on || restoring || !job.originalRows.length}
                    onClick={() => onDownloadOrderSheets(activeSource)}>
                    <span className={ui.listIcon} aria-hidden="true">📊</span>
                    <span className="flex-1">
                      <span className={ui.listTitle}>{originalLabel(activeSource)} 피벗·품목별 주문서</span>
                      <span className={ui.listDesc}>출고 박스 집계와 전체 주문, 품목별 시트를 한 파일로 받아요. 재출고는 상품명별로 나눠요.</span>
                    </span>
                    <span className="text-[#c4cad1]" aria-hidden="true">›</span>
                  </button>
                )}
                <button
                  className={ui.listBtn}
                  disabled={loading.on || restoring || !job?.originalRows.length}
                  onClick={onDownloadCjZip}
                >
                  <span className={ui.listIcon}>🗂️</span>
                  <span className="flex-1">
                    <span className={ui.listTitle}>{originalLabel(activeSource)} CJ 품목별 ZIP</span>
                    <span className={ui.listDesc}>선택한 원본에서 택배 발주양식의 같은 행에 해당하는 주문을 한 파일로 묶어요.</span>
                  </span>
                  <span className="text-[#c4cad1]">›</span>
                </button>

                <button
                  className={ui.listBtn}
                  disabled={loading.on || restoring || !job?.originalRows.length}
                  onClick={onDownloadCjSingle}
                >
                  <span className={ui.listIcon}>📄</span>
                  <span className="flex-1">
                    <span className={ui.listTitle}>{originalLabel(activeSource)} CJ 통합 엑셀</span>
                    <span className={ui.listDesc}>하나의 파일로 합쳐짐</span>
                  </span>
                  <span className="text-[#c4cad1]">›</span>
                </button>
              </div>

              {allOrdersCancelled ? <p className={ui.hint}>모든 주문이 취소됐어요. 다음 단계에서 취소 시트가 포함된 엑셀을 받을 수 있어요.</p> : <p className={ui.hint}>
                집계를 확인한 뒤 다음 단계로 넘어갈 수 있어요. 집계와 CJ 품목별 ZIP은 같은 기준으로 분류해요.
              </p>}

              {step2Done && (
                <div className={ui.successTag}>
                  <span className="flex h-5 w-5 items-center justify-center rounded-full bg-primary text-[11px] text-white">
                    ✓
                  </span>
                  산출물을 받았어요. 다음으로 진행하세요.
                </div>
              )}
            </>
          )}

          {(step === 3 || step === 4) && hasReplies && (
            <section className="space-y-3 rounded-2xl bg-white p-4">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <h2 className="font-bold text-[#191f28]">누적 CJ 회신 {workspace.uploadedReplyFiles.length}개</h2>
                <button type="button" disabled={loading.on || restoring} onClick={onResetReplies}
                  className="rounded-lg bg-[#fff0f0] px-3 py-2 text-sm font-semibold text-[#b3261e]">
                  CJ 회신 초기화
                </button>
              </div>
              <ul className="max-h-36 divide-y divide-[#f2f4f6] overflow-y-auto text-sm text-[#4e5968]">
                {workspace.uploadedReplyFiles.map((file, index) => (
                  <li key={index} className="break-all py-1.5">{index + 1}. {file.name}</li>
                ))}
              </ul>
              <p className={ui.hint}>이 브라우저에 저장된 운송장에 새 회신을 누적합니다. 같은 운송장은 중복 반영하지 않아요.</p>
              {step === 4 && (
                <button type="button" disabled={loading.on || restoring} onClick={() => setStep(3)}
                  className="w-full rounded-xl bg-primary-soft py-3 text-sm font-bold text-primary">
                  CJ 회신 추가하기
                </button>
              )}
            </section>
          )}

          {/* Step 3 */}
          {step === 3 && (
            <>
              <label className={ui.dropzone}>
                <div className="flex h-14 w-14 items-center justify-center rounded-2xl bg-primary-soft text-3xl">
                  📦
                </div>
                <div className="text-[15px] font-bold text-[#191f28]">
                  CJ 회신 엑셀 올리기
                </div>
                <div className="text-[13px] text-[#8b95a1]">
                  회신 파일을 한 번에 또는 나눠서 올릴 수 있어요
                </div>
                <input
                  ref={replyInputRef}
                  type="file"
                  accept=".xlsx"
                  multiple
                  disabled={loading.on || restoring}
                  className="hidden"
                  onChange={(e) => { void onUploadReplies(e.target.files); e.target.value = ""; }}
                />
              </label>

              <div className="rounded-2xl bg-white p-4">
                <p className={ui.hint}>
                  • 같은 파일을 다시 올리면 경고 후 제외돼요.
                  <br />• 같은 주문번호의 운송장은 중복을 제외하고 모아 반영해요.
                  <br />• 여러 원본에 겹치는 주문번호는 자동 반영을 보류하고 미매칭 목록에 표시해요.
                </p>
              </div>

              {step3Done && (
                <div className={ui.successTag}>
                  <span className="flex h-5 w-5 items-center justify-center rounded-full bg-primary text-[11px] text-white">
                    ✓
                  </span>
                  회신이 반영됐어요. 다음으로 진행하세요.
                </div>
              )}
            </>
          )}

          {/* Step 4 */}
          {step === 4 && (
            <>
              <div className={ui.statsGrid}>
                {localResult && (
                  <>
                    <div className={ui.stat}>
                      <div className={ui.statKey}>원본 총 행 수</div>
                      <div className={ui.statVal}>{sourceEntries.reduce((sum, [, item]) => sum + item.originalRows.length, 0)}</div>
                    </div>
                    <div className={ui.stat}>
                      <div className={ui.statKey}>회신 키 수</div>
                      <div className={ui.statVal}>{localResult.totalReplyCount}</div>
                    </div>
                    <div className={ui.stat}>
                      <div className={ui.statKey}>매칭 주문번호</div>
                      <div className={`${ui.statVal} text-primary`}>{localResult.matchedCount}</div>
                    </div>
                    <div className={ui.stat}>
                      <div className={ui.statKey}>미매칭</div>
                      <div className={`${ui.statVal} ${localResult.unmatched.length > 0 ? "text-[#f04452]" : ""}`}>
                        {localResult.unmatched.length}
                      </div>
                    </div>
                  </>
                )}
                <div className={ui.stat}>
                  <div className={ui.statKey}>출고 박스 수</div>
                  <div className={ui.statVal}>{shipmentTotals.boxes.toLocaleString("ko-KR")}개</div>
                </div>
                <div className={ui.stat}>
                  <div className={ui.statKey}>취소 건수</div>
                  <div className={ui.statVal}>{shipmentTotals.cancelled.toLocaleString("ko-KR")}건</div>
                </div>
                {localResult && (
                  <div className={`${ui.stat} col-span-2`}>
                    <div className={ui.statKey}>원본 중복키</div>
                    <div className={ui.statVal}>{localResult.duplicates.length}</div>
                  </div>
                )}
              </div>
              {!localResult && (
                <div className="rounded-2xl bg-white p-5 text-center text-[14px] text-[#8b95a1]">
                  {allOrdersCancelled ? "출고 대상이 없어 CJ 회신 없이 최종 엑셀을 받을 수 있어요." : "회신 업로드 후 결과가 표시됩니다."}
                </div>
              )}

              <div className={ui.btnRow}>
                {sourceEntries.map(([source, sourceJob]) => (
                  <div key={source} className="space-y-2 rounded-2xl bg-white p-4">
                    <p className={ui.listTitle}>{originalLabel(source)}</p>
                    <p className={ui.hint}>{sourceJob.originalFileName}</p>
                    <p className={ui.hint}>매칭 {localResult?.sources[source]?.matchedCount ?? 0}건 · 미매칭 {localResult?.sources[source]?.unmatchedCount ?? 0}건</p>
                    <p className={ui.hint}>
                      출고 박스 {shipmentSummaries[source].boxes.toLocaleString("ko-KR")}개 · 취소 {shipmentSummaries[source].cancelled.toLocaleString("ko-KR")}건
                    </p>
                    <button className={ui.btnPrimary} disabled={loading.on || (!step3Done && !allOrdersCancelled)}
                      onClick={() => onDownloadFinal(source)}>{originalLabel(source)} {allOrdersCancelled ? "취소 반영본" : "운송장 반영본"} 다운로드</button>
                    {supportsOrderSheets(sourceJob) && sourceJob.originalRows.length > 0 && (
                      <button className={ui.btnSecondary} disabled={loading.on || restoring || !step3Done}
                        onClick={() => onDownloadOrderSheets(source)}>
                        피벗·품목별 주문서 다운로드 (운송장 반영)
                      </button>
                    )}
                  </div>
                ))}

                <button
                  className={ui.btnSecondary}
                  disabled={
                    !localResult ||
                    localResult.unmatched.length === 0 ||
                    loading.on
                  }
                  onClick={onDownloadUnmatched}
                  title={
                    !localResult || localResult.unmatched.length === 0
                      ? "미매칭이 없습니다"
                      : ""
                  }
                >
                  미매칭 목록 다운로드
                </button>
              </div>

              {/* Unmatched preview */}
              {localResult?.unmatched?.length ? (
                <div className="space-y-2">
                  <div className="px-1 text-[14px] font-bold text-[#191f28]">
                    미매칭 리스트{" "}
                    <span className="text-[#8b95a1]">(전체 {localResult.unmatched.length.toLocaleString("ko-KR")}건)</span>
                  </div>
                  <div className="max-h-[32rem] overflow-auto rounded-2xl md:border md:border-[#e5e8eb] md:bg-white">
                    <table className="block w-full text-sm md:table md:min-w-[1240px] md:table-fixed">
                      <thead className={`${ui.thead} z-10 hidden md:table-header-group`}>
                        <tr>
                          <th className={`${ui.th} w-[18%]`}>품목명</th>
                          <th className={`${ui.th} w-[6%]`}>수량</th>
                          <th className={`${ui.th} w-[8%]`}>성명</th>
                          <th className={`${ui.th} w-[18%]`}>주소</th>
                          <th className={`${ui.th} w-[12%]`}>주문번호</th>
                          <th className={`${ui.th} w-[11%]`}>운송장번호</th>
                          <th className={`${ui.th} w-[14%]`}>파일 / 행</th>
                          <th className={ui.th}>미매칭 사유</th>
                        </tr>
                      </thead>
                      <tbody className="block space-y-3 md:table-row-group md:space-y-0">
                        {localResult.unmatched.map((u, index) => (
                          <tr key={index} className="block rounded-2xl bg-white p-4 align-top [content-visibility:auto] [contain-intrinsic-size:auto_320px] md:table-row md:p-0 md:even:bg-[#f9fafb]">
                            {[
                              ["품목명", displayItem(u)],
                              ["수량", u.quantity],
                              ["성명", u.recipient],
                              ["주소", u.address],
                              ["주문번호", u.customerOrderNo],
                              ["운송장번호", u.tracking],
                              ["파일 / 행", [u.source, u.sourceFileName, u.rowNumber != null ? `/ ${u.rowNumber}행` : ""].filter(Boolean).join(" ")],
                              ["미매칭 사유", u.reason],
                            ].map(([label, value]) => (
                              <td key={label} className={`block py-1.5 leading-relaxed [overflow-wrap:anywhere] md:table-cell md:border-b md:border-[#f2f4f6] md:px-3 md:py-3 ${label === "미매칭 사유" ? "font-medium text-[#b3261e]" : "text-[#191f28]"}`}>
                                <span className="mr-2 inline-block min-w-16 text-xs font-semibold text-[#6b7684] md:hidden">{label}</span>
                                {value === "" || value == null ? "(없음)" : value}
                              </td>
                            ))}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              ) : null}

              {/* Duplicate key preview */}
              {localResult?.duplicates?.length ? (
                <div className="space-y-2">
                  <div className="px-1 text-[14px] font-bold text-[#191f28]">
                    원본 중복키{" "}
                    <span className="text-[#8b95a1]">(상위 20개)</span>
                  </div>
                  <div className={ui.tableWrap}>
                    <table className={ui.table}>
                      <thead className={ui.thead}>
                        <tr>
                          <th className={ui.th}>상품주문번호</th>
                          <th className={ui.th}>중복 개수</th>
                        </tr>
                      </thead>
                      <tbody>
                        {localResult.duplicates.slice(0, 20).map((d) => (
                          <tr key={d.key}>
                            <td className={ui.td}>{d.key}</td>
                            <td className={ui.td}>{d.count}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              ) : null}
            </>
          )}
        </div>

        <footer className="mt-8 space-y-2 border-t border-[#e5e8eb] pt-5 text-center text-[12px] leading-relaxed text-[#6b7684]">
          <p>한섬누리에서 운영하는 출고관리 서비스입니다.</p>
          <p>
            파일은 서버로 전송되지 않으며,
            <br />
            모든 처리는 브라우저에서 이루어집니다.
          </p>
        </footer>
      </main>

      {/* ===== 하단 고정 CTA 바 ===== */}
      <div className="fixed inset-x-0 bottom-0 z-40 bg-gradient-to-t from-[#f2f4f6] via-[#f2f4f6] to-transparent pt-5">
        <div className="mx-auto max-w-md px-5 pb-5">
          <div className="flex gap-2.5">
            {step > 1 && (
              <button
                type="button"
                className={ui.ctaSecondary}
                disabled={loading.on || restoring}
                onClick={goPrev}
              >
                이전
              </button>
            )}

            {step < 4 && (
              <button
                type="button"
                className={ui.ctaPrimary}
                disabled={!nextEnabled || loading.on}
                onClick={goNext}
                title={!nextEnabled ? "이 단계를 먼저 완료해주세요" : ""}
              >
                다음
              </button>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}
