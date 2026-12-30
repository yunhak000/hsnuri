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

const source = { originalFileName: "수플린.xlsx" };
const headers = [inputHeader, "사방넷 주문번호", "쇼핑몰명", "상품약어", "★쇼핑몰 주문번호★"];
const ids = sheet => asTable(sheet).map(([id]) => id);

test("CJ 통합은 극소·소에서 품목을 먼저 묶고 품목 안에서만 요청일시를 정렬한다", async () => {
  const rows = [
    row("A", "12/21 08:00", "타이벡 2.5kg"),
    row("B", "12/21 09:00", "타이벡 4.5kg"),
    row("C", "12/20 11:00", "타이벡 2.5kg"),
    row("D", "12/20 10:00", "타이벡 4.5kg"),
    row("E", "12/21 07:00", "타이벡감귤 벌크 2.5kg"),
    row("F", "12/19 12:00", "한라봉 세트 4.5kg"),
    row("G", "12/21 08:00", "타이벡 9kg"),
    row("H", "12/21 07:00", "타이벡 9kg"),
  ];
  const original = structuredClone(rows);
  await downloadCjUploadsSingle(buildCjGroupedRows(headers, rows, source, "single"), source.originalFileName);
  const book = await read(await downloads.pop().blob.arrayBuffer());
  assert.deepEqual(ids(book.getWorksheet("극소")), ["C", "E", "A", "D", "B"]);
  assert.deepEqual(ids(book.getWorksheet("소")), ["H", "G", "F"]);
  assert.deepEqual(rows, original);
});

test("카카오 ZIP과 통합에서 엑셀 일련번호의 시간, 같은 시각, 미정·공백을 처리한다", async () => {
  const kakao = { originalFileName: "카카오톡.xlsx" };
  const serial = (Date.UTC(2026, 11, 21, 8) - Date.UTC(1899, 11, 30)) / 86400000;
  const rows = [
    row("blank", ""), row("late", "2026-12-21 08:00:01"), row("early", serial),
    row("tie", new Date("2026-12-21T08:00:00Z")), row("invalid", "미정"),
    row("other", "2027-01-01", "레드향 벌크 2kg"), row("first", "20261221"),
  ];
  const expected = ["first", "early", "tie", "late", "blank", "invalid"];
  await downloadCjUploadsSingle(buildCjGroupedRows(headers, rows, kakao, "single"), kakao.originalFileName);
  const book = await read(await downloads.pop().blob.arrayBuffer());
  assert.deepEqual(ids(book.getWorksheet("극소")), ["other", ...expected]);
  await downloadCjUploadsZip(buildCjGroupedRows(headers, rows, kakao));
  const zip = await JSZip.loadAsync(await downloads.pop().blob.arrayBuffer());
  const sheet = (await read(await zip.file("2. 황금향_벌크_2kg(10~15입)_6건.xlsx").async("nodebuffer"))).worksheets[0];
  assert.deepEqual(ids(sheet), expected);
  assert.equal(asTable(sheet)[1][1], "2026-12-21 08:00:00");
});
