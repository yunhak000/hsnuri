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

const { readExcelFile } = load("src/lib/excel/read.ts");
const { readOriginalFiles, restoreTalkDealOriginals } = load("src/lib/excel/readOriginals.ts");
const { matchWorkspace } = load("src/lib/excel/matchWorkspace.ts");
const { buildCjGroupedRows } = load("src/lib/excel/writeCJUploads.ts");
const { downloadOriginalWithTracking } = load("src/lib/excel/applyTrackingToOriginal.ts");
const { getOriginalOrderKey } = load("src/lib/utils/orderKey.ts");

const fileName = "20261212_주문서확인처리_원우_발주양식2.2_한섬_톡딜.xlsx";
const orderSheetName = "20261212_주문서확인처리_원우_발주양식";
const headers = ["상품주문번호", "★쇼핑몰 주문번호★", "상품약어", "송장번호"];
const orders = [["A", "MALL-A", "품목1", ""], ["", "B", "품목2", ""], ["C", "MALL-C", "품목3", ""]];

const makeWorkbook = () => {
  const workbook = new ExcelJS.Workbook();
  const detail = workbook.addWorksheet("품목별");
  detail.addRow(headers);
  detail.addRows([...orders, ["D", "", "품목별 탭에만 있는 주문", ""]]);
  const cancelled = workbook.addWorksheet("취소");
  cancelled.addRow([headers[1], headers[2], headers[3]]);
  cancelled.addRow(["B", "품목2", ""]);
  workbook.addWorksheet("메모").getCell("A2").value = "출고 메모";
  const main = workbook.addWorksheet(orderSheetName);
  main.addRow(headers);
  main.addRows(orders);
  return workbook;
};

test("Talk Deal reads its order sheet and excludes cancelled orders from CJ and reply matching", async () => {
  const source = makeWorkbook();
  const jobs = await readOriginalFiles([new File([await source.xlsx.writeBuffer()], fileName)]);
  const job = jobs["original-1"];
  assert.deepEqual(job.originalRows.map(getOriginalOrderKey), ["A", "C"]);
  assert.deepEqual(job.originalRowNumbers, [2, 4]);
  const groups = buildCjGroupedRows(job.originalHeaders, job.originalRows);
  assert.deepEqual([...groups.values()].flat().map((row) => row.상품주문번호), ["A", "C"]);

  const workspace = { id: "current", jobs, uploadedReplyFiles: [], replyTrackingByOrder: {} };
  const matched = matchWorkspace(workspace, new Map([["A", ["000123"]], ["B", ["000999"]]]));
  assert.deepEqual(matched.jobs["original-1"].replyTrackingByOrder, { A: ["000123"] });
  assert.equal(matched.result.matchedCount, 1);
});

test("Talk Deal final download moves the order sheet, fills active orders across tabs and skips cancelled orders", async () => {
  const source = makeWorkbook();
  const buffer = await new File([await source.xlsx.writeBuffer()], fileName).arrayBuffer();
  const staleRows = orders.map((row) => Object.fromEntries(headers.map((header, index) => [header, row[index]])));
  await downloadOriginalWithTracking(headers, staleRows, fileName, buffer, {
    A: ["000123"], B: ["000999"], D: ["000456"],
  });
  const { blob } = downloads.pop();
  const final = new ExcelJS.Workbook();
  await final.xlsx.load(await blob.arrayBuffer());
  assert.deepEqual(final.worksheets.map((sheet) => sheet.name), [orderSheetName, "품목별", "취소", "메모"]);
  const main = final.getWorksheet(orderSheetName);
  assert.deepEqual(main.getRow(1).values.slice(1), ["A", "MALL-A", "품목1", "000123"]);
  assert.equal(main.getCell("B2").value, "MALL-C");
  assert.equal(main.getCell("D2").value, "");
  assert.equal(main.rowCount, 2);
  const detail = final.getWorksheet("품목별");
  assert.equal(detail.getCell("D1").value, "송장번호");
  assert.equal(detail.getCell("D2").value, "000123");
  assert.equal(detail.getCell("D3").value, "");
  assert.equal(detail.getCell("D4").value, "");
  assert.equal(detail.rowCount, 4);
  assert.equal(final.getWorksheet("취소").getCell("C2").value, "");
  assert.equal(final.getWorksheet("메모").getCell("A2").value, "출고 메모");
});

test("Talk Deal restores saved originals using their workbook instead of old parsed rows", async () => {
  const source = makeWorkbook();
  const buffer = await new File([await source.xlsx.writeBuffer()], fileName).arrayBuffer();
  const legacy = {
    originalFileName: fileName,
    originalWorkbookBuffer: buffer,
    originalRows: [{ 상품주문번호: "D" }, { 고객주문번호: "B" }],
  };
  const restored = await restoreTalkDealOriginals({ jobs: { older: legacy } });
  assert.deepEqual(restored.jobs.older.originalRows.map(getOriginalOrderKey), ["A", "C"]);
  assert.deepEqual(restored.jobs.older.originalRowNumbers, [2, 4]);
});

test("Talk Deal requires the order sheet and accepts a workbook without a cancellation tab", async () => {
  const source = makeWorkbook();
  source.removeWorksheet("취소");
  const withoutCancelledTab = new File([await source.xlsx.writeBuffer()], fileName.normalize("NFD"));
  const result = await readExcelFile(withoutCancelledTab);
  assert.deepEqual(result.rows.map(getOriginalOrderKey), ["A", "B", "C"]);

  source.removeWorksheet(orderSheetName);
  const missingOrderSheet = new File([await source.xlsx.writeBuffer()], fileName);
  await assert.rejects(readExcelFile(missingOrderSheet), /주문서확인처리_원우_발주양식.*시트를 찾지 못했습니다/);
});
