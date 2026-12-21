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
const { buildCjGroupedRows, downloadCjUploadsSingle, downloadCjUploadsZip } = load("src/lib/excel/writeCJUploads.ts");


const dateHeader = "★카카오선물하기배송요청일★";
const inputHeader = " ★카카오선물하기 배송요청일★ ";
const read = async buffer => new ExcelJS.Workbook().xlsx.load(buffer);
const row = (id, date, product = "황금향 벌크 2kg") => ({
  상품명: product, 품목명: product, 상품주문번호: id, 수량: 1, [inputHeader]: date,
});
const asTable = sheet => {
  const headers = sheet.getRow(1).values;
  assert.equal(headers.at(-1), dateHeader);
  const orderColumn = headers.indexOf("고객주문번호") > 0 ? headers.indexOf("고객주문번호") : headers.indexOf("상품주문번호");
  assert.ok(orderColumn > 0);
  return sheet.getSheetValues().slice(2).map(cells => [cells[orderColumn], cells.at(-1)]);
};

test("수플린 통합 엑셀은 품목을 가로질러 날짜순으로 정렬하고 R열에 요청일을 저장한다", async () => {
  const rows = [
    row("late", "2027.1.2"),
    row("early-other-item", new Date("2026-12-22T00:00:00Z"), "레드향 벌크 2kg"),
    row("early-same-item", "20261222"),
    row("invalid", "미정"),
    row("blank", ""),
  ];
  const snapshot = structuredClone(rows);
  const source = { originalFileName: "수플린.xlsx" };
  const groups = buildCjGroupedRows([inputHeader], rows, source, "single");
  await downloadCjUploadsSingle(groups, source.originalFileName);
  const book = await read(await downloads.pop().blob.arrayBuffer());
  const sheet = book.worksheets[0];
  assert.equal(sheet.getCell("Q1").text, "기타2");
  assert.equal(sheet.getCell("R1").text, dateHeader);
  assert.deepEqual(asTable(sheet), [
    ["early-other-item", "2026-12-22 00:00:00"], ["early-same-item", "2026-12-22"],
    ["late", "2027-01-02"], ["invalid", "미정"], ["blank", ""],
  ]);
  assert.deepEqual(rows, snapshot);
});

test("카카오 품목별 ZIP의 각 파일에 요청일을 추가하고 날짜순으로 저장한다", async () => {
  const source = { originalFileName: "카카오톡.xlsx" };
  const serial = (Date.UTC(2026, 11, 22) - Date.UTC(1899, 11, 30)) / 86_400_000;
  const groups = buildCjGroupedRows([inputHeader], [
    row("late", "2026/12/30"), row("early", serial), row("blank", ""),
    row("other", "2026-12-23", "레드향 벌크 2kg"),
  ], source);
  await downloadCjUploadsZip(groups);
  const zip = await JSZip.loadAsync(await downloads.pop().blob.arrayBuffer());
  const tables = await Promise.all(Object.values(zip.files).map(async file => {
    const book = await read(await file.async("nodebuffer"));
    return asTable(book.worksheets[0]);
  }));
  assert.deepEqual(tables.flat().sort(), [
    ["blank", ""], ["early", "2026-12-22"], ["late", "2026-12-30"], ["other", "2026-12-23"],
  ]);
  assert.deepEqual(tables.find(table => table.length === 3).map(([id]) => id), ["early", "late", "blank"]);
});

test("사방넷 주문의 극소·소는 시트별로 정렬되고 빈 시트에도 요청일 헤더가 있다", async () => {
  const source = { originalFileName: "수플린.xlsx" };
  const headers = [inputHeader, "사방넷 주문번호", "쇼핑몰명", "상품약어", "★쇼핑몰 주문번호★"];
  const groups = buildCjGroupedRows(headers, [row("late", "2026-12-25"), row("early", "2026-12-22")], source, "single");
  await downloadCjUploadsSingle(groups, source.originalFileName);
  const book = await read(await downloads.pop().blob.arrayBuffer());
  assert.deepEqual(book.worksheets.map(sheet => sheet.name), ["극소", "소"]);
  assert.deepEqual(asTable(book.getWorksheet("극소")).map(([id]) => id), ["early", "late"]);
  assert.deepEqual(asTable(book.getWorksheet("소")), []);
});
