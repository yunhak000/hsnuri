/* eslint-disable @typescript-eslint/no-require-imports */
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const test = require("node:test");
const ts = require("typescript");
const ExcelJS = require("exceljs");

// Load the project's TypeScript without adding a test runtime dependency.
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

const { readOriginalFiles, restoreTalkDealOriginals } = load("src/lib/excel/readOriginals.ts");
const { cancelOriginalOrders } = load("src/lib/excel/manualCancellation.ts");
const { getShipmentSummary } = load("src/lib/excel/shipmentSummary.ts");
const { downloadOriginalWithTracking } = load("src/lib/excel/applyTrackingToOriginal.ts");

test("final shipment totals count boxes and unique automatic or manual cancellations, even after an older job is restored", async () => {
  const source = new ExcelJS.Workbook();
  source.addWorksheet("주문서확인처리_원우_발주양식").addRows([
    ["상품주문번호", "상품명", "박스 수량", "수량"],
    ["A", "품목1", "1,002", 1],
    ["B", "자동 취소", 4, 1],
    ["B", "자동 취소", 7, 1],
    ["C", "수동 취소", 2, 1],
    ["D", "품목2", 3, 1],
  ]);
  source.addWorksheet("취소").addRows([
    ["상품주문번호", "상품명"], ["B", "자동 취소"], ["외부", "원본에 없는 건"], ["B", "자동 취소"],
  ]);
  const file = new File([await source.xlsx.writeBuffer()], "샘플_톡딜.xlsx");
  const jobs = await readOriginalFiles([file]);
  assert.deepEqual(getShipmentSummary(jobs["original-1"]), { boxes: 1007, cancelled: 1 });

  delete jobs["original-1"].autoCancelledOrderCount;
  const initial = { id: "current", jobs, uploadedReplyFiles: [], replyTrackingByOrder: {} };
  const cancelled = cancelOriginalOrders(initial, [{ source: "original-1", orderKey: "C" }]);
  const restored = await restoreTalkDealOriginals(cancelled);
  assert.deepEqual(getShipmentSummary(restored.jobs["original-1"]), { boxes: 1005, cancelled: 2 });

  assert.deepEqual(getShipmentSummary({ originalHeaders: ["수량"], originalRows: [{ 수량: 12 }], manualCancelledRowNumbers: [4] }),
    { boxes: 12, cancelled: 1 });
});

test("final export closes multiple cancellation gaps and keeps tracking, formatting and table bounds on the surviving rows", async () => {
  const source = new ExcelJS.Workbook();
  const sheet = source.addWorksheet("주문");
  sheet.addTable({
    name: "Orders", ref: "A1", headerRow: true,
    columns: ["상품주문번호", "상품명", "수량", "송장번호"].map((name) => ({ name, filterButton: true })),
    rows: [["A", "취소1", 1, ""], ["B", "정상1", 2, ""], ["C", "취소2", 1, ""], ["D", "정상2", 3, ""]],
  });
  sheet.getRow(5).height = 34;
  sheet.getCell("B5").font = { bold: true };
  const mirror = source.addWorksheet("품목별");
  mirror.addRows([
    ["상품주문번호", "상품명", "수량", "송장번호"],
    ["C", "취소2", 1, ""], ["B", "정상1", 2, ""], ["A", "취소1", 1, ""], ["D", "정상2", 3, ""],
  ]);
  mirror.autoFilter = "A1:D5";
  const jobs = await readOriginalFiles([new File([await source.xlsx.writeBuffer()], "일반.xlsx")]);
  const { jobs: cancelled } = cancelOriginalOrders({ jobs }, [
    { source: "original-1", orderKey: "A" }, { source: "original-1", orderKey: "C" },
  ]);
  const job = cancelled["original-1"];
  await downloadOriginalWithTracking(job.originalHeaders, job.originalRows, job.originalFileName, job.originalWorkbookBuffer,
    { B: ["000123"], D: ["000456"] }, job.suplinSheetName, job.manualCancelledOrderKeys);
  const result = new ExcelJS.Workbook();
  await result.xlsx.load(await downloads.pop().blob.arrayBuffer());

  for (const name of ["주문", "품목별"]) {
    const final = result.getWorksheet(name);
    assert.deepEqual([2, 3].map((row) => final.getCell(`A${row}`).text), ["B", "D"]);
    assert.deepEqual([2, 3].map((row) => final.getCell(`D${row}`).text), ["000123", "000456"]);
    assert.equal(final.rowCount, 3);
  }
  const final = result.getWorksheet("주문");
  assert.equal(final.getRow(3).height, 34);
  assert.equal(final.getCell("B3").font.bold, true);
  assert.equal(final.getTable("Orders").table.tableRef, "A1:D3");
  assert.equal(result.getWorksheet("품목별").autoFilter, "A1:D3");
  assert.deepEqual([2, 3].map((row) => result.getWorksheet("취소").getCell(`A${row}`).text), ["A", "C"]);
});
