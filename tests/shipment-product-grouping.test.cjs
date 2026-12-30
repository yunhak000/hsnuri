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
const { buildAggregateRows } = load("src/lib/excel/writeAggregate.ts");
const { buildCjGroupedRows, downloadCjUploadsZip } = load("src/lib/excel/writeCJUploads.ts");
const { readOriginalFiles } = load("src/lib/excel/readOriginals.ts");
const { getShipmentSummary } = load("src/lib/excel/shipmentSummary.ts");

test("aggregate and CJ ZIP use the same real product when a Sabangnet alias is just a resend tag or lacks its weight", async () => {
  const product = "타이벡감귤 1.5kg";
  const rows = [
    { 상품약어: "[재출고] ", 상품명: product, 상품주문번호: "1", 수량: 2 },
    { 상품약어: "[재출고] [수플린] 타이벡감귤", 상품명: product, 상품주문번호: "2", 수량: 3 },
    { 상품약어: `[재출고] ${product}`, 상품명: "타이벡감귤 더 많은 규격 3kg 외", 상품주문번호: "3", 수량: 4 },
    { 상품약어: "[재출고]", 상품주문번호: "4", 수량: 1 },
  ];
  const aggregate = buildAggregateRows(rows);
  assert.deepEqual(aggregate.map(({ itemName, totalBox }) => [itemName, totalBox]), [[product, 9], ["품목명 없음", 1]]);
  const groups = buildCjGroupedRows([], rows);
  assert.deepEqual([...groups.keys()], aggregate.map((row) => row.itemName));
  await downloadCjUploadsZip(groups);

  const zip = await JSZip.loadAsync(await downloads.pop().blob.arrayBuffer());
  assert.deepEqual(Object.keys(zip.files), [`1. ${product}_9건.xlsx`, "2. 품목명 없음_1건.xlsx"]);
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(await zip.file(`1. ${product}_9건.xlsx`).async("arraybuffer"));
  const sheet = workbook.worksheets[0];
  assert.deepEqual([2, 3, 4].map((row) => sheet.getCell(`O${row}`).text), ["1", "2", "3"]);
  assert.deepEqual([2, 3, 4].map((row) => sheet.getCell(`G${row}`).text), ["2", "3", "4"]);
});

test("the upload summary counts order rows separately from boxes for each uploaded workbook", async () => {
  const makeFile = async (name, quantityHeader, quantities) => {
    const book = new ExcelJS.Workbook();
    const sheet = book.addWorksheet("주문");
    sheet.addRow(["상품주문번호", "상품명", quantityHeader]);
    quantities.forEach((quantity, index) => sheet.addRow([String(index + 1), "타이벡감귤 1.5kg", quantity]));
    return new File([await book.xlsx.writeBuffer()], name);
  };
  const jobs = await readOriginalFiles([
    await makeFile("사방넷.xlsx", "박스 수량", [2, ...Array(30).fill(1)]),
    await makeFile("다른 원본.xlsx", "수량", [3, 2]),
  ]);
  assert.deepEqual(Object.values(jobs).map((job) => [job.originalRows.length, getShipmentSummary(job).boxes]), [[31, 32], [2, 5]]);
});
