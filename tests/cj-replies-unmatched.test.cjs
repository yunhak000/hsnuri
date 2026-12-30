/* eslint-disable @typescript-eslint/no-require-imports -- 2026-12-28 by yunhak */
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const test = require("node:test");
const ts = require("typescript");
const ExcelJS = require("exceljs");

let downloads = [];
const cache = new Map();
function load(relativePath) {
  const filename = path.resolve(__dirname, "..", relativePath);
  if (cache.has(filename)) return cache.get(filename).exports;
  const loaded = { exports: {} };
  cache.set(filename, loaded);
  const code = ts.transpileModule(fs.readFileSync(filename, "utf8"), {
    compilerOptions: { target: ts.ScriptTarget.ES2017, module: ts.ModuleKind.CommonJS, esModuleInterop: true },
  }).outputText;
  const localRequire = (id) => {
    if (id === "file-saver") return { saveAs: (blob, name) => downloads.push({ blob, name }) };
    if (id.startsWith("@/")) return load(`src/${id.slice(2)}.ts`);
    if (id.startsWith(".")) return load(path.relative(path.resolve(__dirname, ".."), path.resolve(path.dirname(filename), `${id}.ts`)));
    return require(id);
  };
  new Function("require", "module", "exports", code)(localRequire, loaded, loaded.exports);
  return loaded.exports;
}

const { matchWorkspace } = load("src/lib/excel/matchWorkspace.ts");
const { downloadUnmatchedExcel } = load("src/lib/excel/applyTrackingToOriginal.ts");
const { readOriginalFiles, restoreTalkDealOriginals } = load("src/lib/excel/readOriginals.ts");
const { cancelOriginalOrders } = load("src/lib/excel/manualCancellation.ts");
const { downloadCjUploadsSingle, downloadCjUploadsZip } = load("src/lib/excel/writeCJUploads.ts");
const { getOriginalLabel } = load("src/lib/utils/originalLabel.ts");
const { appendCjReplies, resetCjReplies } = load("src/lib/excel/replyWorkspace.ts");

async function excelFile(name, rows) {
  const book = new ExcelJS.Workbook();
  book.addWorksheet("주문서확인처리").addRows(rows);
  return new File([await book.xlsx.writeBuffer()], name);
}

async function appendReply(workspace, file) {
  const { next, warnings } = await appendCjReplies(workspace, [file]);
  assert.deepEqual(warnings, []);
  return next;
}

test("회신 누적 후 초기화는 기존 운송장과 수동 취소를 보존하고 잘못된 운송장과 추가 열을 제거한다", async () => {
  const file = await excelFile("주문서_샘플.xlsx", [
    ["상품주문번호", "품목명", "운송장번호", "수량"],
    ["A", "레드향", "", 1], ["B", "귤", "", 2], ["C", "귤", "", 1], ["D", "귤", "기존", 1],
  ]);
  const jobs = await readOriginalFiles([file]);
  const original = cancelOriginalOrders({ id: "current", jobs, uploadedReplyFiles: [], replyTrackingByOrder: {} },
    [{ source: "original-1", orderKey: "C", rowNumber: 4 }]);
  const headers = ["고객주문번호", "운송장번호"];
  const firstFile = await excelFile("1.xlsx", [headers, ["A","001"], ["A","002"]]);
  const first = await appendReply(original, firstFile);
  assert.equal((await appendCjReplies(first, [firstFile])).next, undefined);
  const restored = matchWorkspace(await restoreTalkDealOriginals(structuredClone(first)), new Map());
  const second = await appendReply(restored, await excelFile("2.xlsx", [headers, ["A","001"], ["B","003"], ["","004"]]));
  assert.deepEqual(second.uploadedReplyFiles.map(f => f.name), ["1.xlsx","2.xlsx"]);
  assert.deepEqual(second.replyTrackingByOrder, { A: ["001","002"], B: ["003"] });
  assert.equal(second.result.matchedCount, 2);
  const reset = await resetCjReplies(second);
  assert.equal(reset.result, undefined);
  assert.equal(reset.replyIssues, undefined);
  assert.deepEqual(reset.uploadedReplyFiles, []);
  assert.deepEqual(reset.replyTrackingByOrder, {});
  const job = reset.jobs["original-1"];
  assert.deepEqual(job.originalRows, original.jobs["original-1"].originalRows);
  assert.deepEqual(job.originalHeaders, original.jobs["original-1"].originalHeaders);
  assert.deepEqual(job.manualCancelledOrderKeys, ["C"]);
  assert.equal(job.manualCancellationHistory.length, 1);
  assert.deepEqual(job.replyTrackingByOrder, {});
  const corrected = await appendReply(reset, await excelFile("1.xlsx", [headers, ["A","005"]]));
  assert.equal(corrected.jobs["original-1"].originalRows[0].운송장번호, "005");
  assert.equal(second.jobs["original-1"].originalRows[0].운송장번호, "001");
});

test("미매칭 엑셀과 회신은 수량과 받는 분을 보존하고 한 원본에서만 누락 정보를 채운다", async () => {
  const rows = [
    { 상품주문번호: "A", 품목명: "한라봉", 박스수량: 2, 수량: 8, 수취인명: "홍길동", 수취인주소: "제주시" },
    { 상품주문번호: "A", 품목명: "귤", 수량: 3, 수취인명: "홍길동", 수취인주소: "제주시" },
  ];
  const workspace = { jobs: { first: { originalRows: rows, originalHeaders: Object.keys(rows[0]) } },
    replyTrackingByOrder: {}, uploadedReplyFiles: [] };
  const reply = await excelFile("회신.xlsx", [
    ["고객주문번호","운송장번호","품목명","박스 수량","받는분성명","받는분주소(전체, 분할)"],
    ["A","","한라봉"], ["Z","008","레드향",4,"김하나","서귀포시"],
  ]);
  const result = await appendReply(workspace, reply);
  const unmatched = matchWorkspace(structuredClone(result), new Map()).result.unmatched;
  assert.deepEqual(unmatched.map(r => [r.itemName,r.quantity,r.recipient,r.address,r.customerOrderNo]), [
    ["한라봉",5,"홍길동","제주시","A"], ["한라봉 · 귤",5,"홍길동","제주시","A"],
    ["레드향",4,"김하나","서귀포시","Z"],
  ]);
  await downloadUnmatchedExcel(unmatched);
  const book = new ExcelJS.Workbook();
  await book.xlsx.load(await downloads.pop().blob.arrayBuffer());
  assert.deepEqual(book.worksheets[0].getRow(4).values.slice(1,6), ["레드향",4,"김하나","서귀포시","Z"]);
  workspace.jobs.second = workspace.jobs.first;
  const ambiguous = await appendReply(workspace, reply);
  assert.ok(!ambiguous.result.unmatched[0].recipient && !ambiguous.result.unmatched[0].address);
});

test("CJ 파일명은 선택 원본을 구분하고 ZIP 안의 품목명은 유지한다", async () => {
  const groups = new Map([["감귤", []]]);
  await downloadCjUploadsSingle(groups, "수플린.xlsx", getOriginalLabel(1));
  assert.match(downloads.pop().name, /_두번째엑셀_CJ제출용_통합엑셀\.xlsx$/);
  await downloadCjUploadsZip(groups, undefined, getOriginalLabel(10));
  const zip = downloads.pop();
  assert.match(zip.name, /_11번째엑셀_CJ제출용_품목별엑셀\.zip$/);
  assert.deepEqual(Object.keys((await require("jszip").loadAsync(await zip.blob.arrayBuffer())).files), ["1. 감귤_0건.xlsx"]);
});

test("여러 원본에서 회신만 초기화할 때 톡딜 자동 취소와 수동 취소 및 업로드 순서를 유지한다", async () => {
  const book = new ExcelJS.Workbook();
  const headers = ["상품주문번호", "품목명", "수량"];
  book.addWorksheet("주문서확인처리_원우_발주양식").addRows([
    headers, ["A", "감귤", 1], ["B", "감귤", 1], ["C", "감귤", 1],
  ]);
  book.addWorksheet("취소").addRows([headers, ["B", "감귤", 1]]);
  const jobs = await readOriginalFiles([
    new File([await book.xlsx.writeBuffer()], "원우.xlsx"),
    await excelFile("주문서_2.xlsx", [headers, ["D","레드향",1]]),
  ]);
  const before = cancelOriginalOrders({ id: "current", jobs, uploadedReplyFiles: [], replyTrackingByOrder: {} },
    [{ source: "original-1", orderKey: "C", rowNumber: 4 }]);
  const after = await appendReply(before, await excelFile("송장.xlsx", [
    ["고객주문번호","운송장번호"], ["A","001"], ["D","002"],
  ]));
  const reset = await resetCjReplies(structuredClone(after));
  assert.deepEqual(Object.values(reset.jobs).map(job => job.originalFileName), ["원우.xlsx", "주문서_2.xlsx"]);
  assert.equal(reset.jobs["original-1"].autoCancelledOrderCount, 1);
  assert.equal(reset.jobs["original-1"].manualCancellationHistory.length, 1);
  assert.deepEqual(reset.jobs["original-1"].originalRows.map(r => r.상품주문번호), ["A"]);
  assert.deepEqual(reset.jobs["original-2"].originalRows, before.jobs["original-2"].originalRows);
  delete after.jobs["original-2"].originalWorkbookBuffer;
  await assert.rejects(resetCjReplies(after), /저장된 원본/);
  assert.equal(after.result.matchedCount, 2);
});
