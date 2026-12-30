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

const JSZip = require("jszip");
const { readOriginalFiles, restoreTalkDealOriginals } = load("src/lib/excel/readOriginals.ts");
const { matchWorkspace } = load("src/lib/excel/matchWorkspace.ts");
const { buildCjGroupedRows, downloadCjUploadsSingle, downloadCjUploadsZip } = load("src/lib/excel/writeCJUploads.ts");
const { downloadOriginalWithTracking } = load("src/lib/excel/applyTrackingToOriginal.ts");
const { getOriginalOrderKey } = load("src/lib/utils/orderKey.ts");
const { findCancellationOrders, cancelOriginalOrders } = load("src/lib/excel/manualCancellation.ts");

const headers = [
  "상품주문번호", "상품명", "옵션", "받는분성명", "받는분주소", "송장번호", "주문자명", "사방넷 주문번호",
];
const active = ["A", "감귤", "5kg", "김받는", "제주시 해안로 12", "", "정주문", "S-A"];
const cancelled = ["B", "배", "3kg", "김받는", "서울시 달빛길 34", "", "김주문", "S-B"];

const makeOriginal = (sheetName, withCancelledTab = false) => {
  const workbook = new ExcelJS.Workbook();
  const orderSheet = workbook.addWorksheet(sheetName);
  orderSheet.addRows([headers, active, cancelled, cancelled]);
  const detail = workbook.addWorksheet("품목별");
  detail.addRows([headers, cancelled, active]);
  const notes = workbook.addWorksheet("메모");
  notes.getCell("A1").value = "유지할 메모";
  if (withCancelledTab) {
    const cancelTab = workbook.addWorksheet("취소");
    cancelTab.addRows([
      ["상품명", "상품주문번호", "송장번호"],
      ["기존 취소 상품", "OLD", ""],
    ]);
  }
  return workbook;
};

const makeWorkspace = async (books) => {
  const files = await Promise.all(books.map(async ([book, name]) => new File([await book.xlsx.writeBuffer()], name)));
  const jobs = await readOriginalFiles(files);
  return { id: "current", jobs, uploadedReplyFiles: [], replyTrackingByOrder: {} };
};

const readDownload = async (buffer) => {
  const result = new ExcelJS.Workbook();
  await result.xlsx.load(buffer);
  return result;
};

const downloadFinal = async (job, replies = job.replyTrackingByOrder) => {
  await downloadOriginalWithTracking(
    job.originalHeaders, job.originalRows, job.originalFileName, job.originalWorkbookBuffer,
    replies, job.suplinSheetName, job.manualCancelledOrderKeys, job.manualCancelledRowNumbers,
  );
  return readDownload(await downloads.pop().blob.arrayBuffer());
};

test("only confirmed orders are cancelled, with other lines and uploaded files kept in scope", async () => {
  const workspace = await makeWorkspace([
    [makeOriginal("전체 주문"), "일반.xlsx"],
    [makeOriginal("전체 주문"), "다른 원본.xlsx"],
  ]);
  const find = (query) => findCancellationOrders(workspace.jobs, query);
  assert.equal(find("김받는").length, 4);
  assert.equal(find("달빛 길 34").length, 2);
  assert.equal(find("김주문")[0].rows.length, 2);
  assert.equal(find("S-B")[0].orderKey, "B");
  assert.equal(find("B")[0].orderKey, "B");
  assert.equal(find("검색 결과 없음").length, 0);
  assert.deepEqual(workspace.jobs["original-1"].originalRows.map(getOriginalOrderKey), ["A", "B", "B"]);

  const next = cancelOriginalOrders(workspace, [find("달빛 길 34")[0]]);
  const first = next.jobs["original-1"];
  assert.deepEqual(first.manualCancelledOrderKeys, ["B"]);
  assert.deepEqual(first.originalRowNumbers, [2]);
  assert.deepEqual(first.originalRows.map(getOriginalOrderKey), ["A"]);
  assert.deepEqual(next.jobs["original-2"].originalRows.map(getOriginalOrderKey), ["A", "B", "B"]);
  const cj = buildCjGroupedRows(first.originalHeaders, first.originalRows, first);
  assert.deepEqual([...cj.values()].flat().map((row) => row.상품주문번호), ["A"]);
  assert.equal(findCancellationOrders({ "original-1": first }, "B").length, 0);

  const matched = matchWorkspace({ ...next, jobs: { "original-1": first } }, new Map([["A", ["000123"]], ["B", ["000999"]]]));
  assert.equal(matched.result.matchedCount, 1);
  assert.deepEqual(matched.jobs["original-1"].replyTrackingByOrder, { A: ["000123"] });
});

test("final download creates the cancellation worksheet and removes confirmed rows from all shipment sheets", async () => {
  const workspace = await makeWorkspace([[makeOriginal("전체 주문"), "일반.xlsx"]]);
  const next = cancelOriginalOrders(workspace, [{ source: "original-1", orderKey: "B" }]);
  const result = await downloadFinal(next.jobs["original-1"], { A: ["000123"], B: ["000999"] });
  assert.deepEqual(result.worksheets.map((sheet) => sheet.name), ["전체 주문", "품목별", "메모", "취소"]);
  assert.equal(result.getWorksheet("전체 주문").getCell("F2").text, "000123");
  assert.equal(result.getWorksheet("전체 주문").getCell("A3").text, "");
  assert.equal(result.getWorksheet("품목별").getCell("A2").text, "A");
  assert.equal(result.getWorksheet("품목별").getCell("F2").text, "000123");
  assert.equal(result.getWorksheet("품목별").rowCount, 2);
  assert.equal(result.getWorksheet("메모").getCell("A1").text, "유지할 메모");
  const sheet = result.getWorksheet("취소");
  assert.deepEqual(sheet.getRow(1).values.slice(1), headers);
  assert.deepEqual([sheet.getCell("A2").text, sheet.getCell("A3").text], ["B", "B"]);
  assert.equal(sheet.getCell("F2").text, "");
});

test("a row without an order key can be cancelled by name without removing other keyless rows", async () => {
  const original = makeOriginal("전체 주문");
  const keyless = ["", "주문번호 없는 상품", "", "키없음", "서울시 확인길", ""];
  original.getWorksheet("전체 주문").addRows([keyless, ["", "다른 상품", "", "다른이름", "서울시 확인길", ""]]);
  original.getWorksheet("품목별").addRow(keyless);
  const workspace = await makeWorkspace([[original, "일반.xlsx"]]);
  const [selection] = findCancellationOrders(workspace.jobs, "키없음");
  assert.equal(selection.orderKey, "");
  assert.equal(selection.rowNumber, 5);
  const job = cancelOriginalOrders(workspace, [selection]).jobs["original-1"];
  assert.deepEqual(job.originalRowNumbers, [2, 3, 4, 6]);
  const result = await downloadFinal(job);
  assert.equal(result.getWorksheet("전체 주문").getCell("B5").text, "다른 상품");
  assert.equal(result.getWorksheet("전체 주문").rowCount, 5);
  assert.equal(result.getWorksheet("품목별").getCell("B4").text, keyless[1]);
  assert.equal(result.getWorksheet("취소").getCell("B2").text, keyless[1]);
});

test("Talk Deal restoration preserves manual cancellations and final export appends to the existing cancellation sheet", async () => {
  const name = "새_주문서확인처리_원우_발주양식";
  const workspace = await makeWorkspace([[makeOriginal(name, true), "샘플_톡딜.xlsx"]]);
  const next = cancelOriginalOrders(workspace, [
    { source: "original-1", orderKey: "A" }, { source: "original-1", orderKey: "B" },
  ]);
  const restored = await restoreTalkDealOriginals(next);
  const job = restored.jobs["original-1"];
  assert.deepEqual(job.originalRows, []);
  const result = await downloadFinal(job);
  assert.equal(result.worksheets[0].name, name);
  assert.equal(result.worksheets[0].actualRowCount, 0);
  const cancelTab = result.getWorksheet("취소");
  assert.deepEqual([1, 2, 3, 4, 5].map((row) => cancelTab.getRow(row).getCell(2).text),
    ["상품주문번호", "OLD", "A", "B", "B"]);
  assert.equal(cancelTab.getCell("A2").text, "기존 취소 상품");
  assert.equal(cancelTab.getCell("A3").text, "감귤");
});

test("both CJ download formats include product options for Suplin and Talk Deal only", async () => {
  const rowsWithoutOptions = [...active];
  rowsWithoutOptions[2] = "";
  rowsWithoutOptions[0] = "C";
  const rows = [active, rowsWithoutOptions].map((row) =>
    ({ 수량: 1, ...Object.fromEntries(headers.map((header, index) => [header, row[index]])) }));
  const cases = [
    [{ originalFileName: "수플린 원본.xlsx" }, "감귤 / 5kg"],
    [{ originalFileName: "원본.xlsx", suplinSheetName: "수플린" }, "감귤 / 5kg"],
    [{ originalFileName: "원본_톡딜.xlsx" }, "감귤 / 5kg"],
    [{ originalFileName: "일반.xlsx" }, "감귤"],
  ];
  for (const [source, expectedProduct] of cases) {
    const col = source.originalFileName === "일반.xlsx" ? "F" : "G";
    const groups = buildCjGroupedRows(headers, rows, source);
    await downloadCjUploadsSingle(buildCjGroupedRows(headers, rows, source, "single"), source.originalFileName);
    const single = await readDownload(await downloads.pop().blob.arrayBuffer());
    assert.deepEqual([2, 3].map((row) => single.worksheets[0].getCell(`${col}${row}`).text), [expectedProduct, "감귤"]);
    await downloadCjUploadsZip(groups);
    const zip = await JSZip.loadAsync(await downloads.pop().blob.arrayBuffer());
    const products = [];
    for (const file of Object.values(zip.files)) {
      const zipped = await readDownload(await file.async("arraybuffer"));
      products.push(...zipped.worksheets[0].getColumn(col).values.slice(2));
    }
    assert.deepEqual(products, [expectedProduct, "감귤"]);
  }
});

test("쇼핑몰 주문번호가 비면 사방넷 번호별로 취소하고 남은 주문에만 운송장을 반영한다", async () => {
  const book = new ExcelJS.Workbook();
  book.addWorksheet("전체 주문").addRows([
    ["★쇼핑몰 주문번호★", "상품명", "사방넷 주문번호", "송장번호"],
    ["", "감귤", "0011", ""],
    ["", "감귤", "0012", ""],
  ]);
  const workspace = await makeWorkspace([[book, "일반.xlsx"]]);
  const [selection] = findCancellationOrders(workspace.jobs, "0011");
  assert.equal(selection.orderKey, "0011");
  const next = cancelOriginalOrders(workspace, [selection]);
  const job = next.jobs["original-1"];
  const cj = buildCjGroupedRows(job.originalHeaders, job.originalRows, job);
  assert.deepEqual([...cj.values()].flat().map(row => row.상품주문번호), ["0012"]);
  const matched = matchWorkspace(next, new Map([["0012", ["000123"]]]));
  const result = await downloadFinal(matched.jobs["original-1"]);
  assert.equal(result.getWorksheet("취소").getCell("C2").text, "0011");
  assert.equal(result.getWorksheet("전체 주문").getCell("C2").text, "0012");
  assert.equal(result.getWorksheet("전체 주문").getCell("D2").text, "000123");
});
