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

async function readNames(buffer) {
  const book = await new ExcelJS.Workbook().xlsx.load(buffer);
  return book.worksheets.flatMap(sheet => {
    const headers = sheet.getRow(1).values;
    const sender = headers.indexOf("보내는분성명");
    const recipient = headers.indexOf("받는분성명");
    return sheet.getSheetValues().slice(2).map(row => [row[sender], row[recipient]]);
  });
}

for (const originalFileName of ["일반.xlsx", "주문서_오늘.xlsx", "수플린.xlsx", "톡딜.xlsx", "개인발주_오늘.xlsx"]) {
  test(originalFileName + " CJ 통합과 ZIP에서 한 글자 보내는분만 보정하고 원본을 유지한다", async () => {
    const source = { originalFileName };
    const rows = [
      { 보내는분성명: " 김 ", 주문자: "다른이름" },
      { 주문자명: "Lee" },
      { 보내는분성명: " ", 구매자명: "박" },
      { 주문자성명: "김민" },
      { 주문자: " " },
    ].map((fields, i) => ({
      상품주문번호: String(i + 1), 받는분성명: "집", 상품명: "레드향 2kg", 품목명: "레드향 2kg", 수량: 1, ...fields,
    }));
    const original = structuredClone(rows);
    const expected = ["김A", "Lee", "박A", "김민", "한섬누리"].map(name => [name, "집A"]);
    await downloadCjUploadsSingle(buildCjGroupedRows([], rows, source, "single"), originalFileName);
    assert.deepEqual(await readNames(await downloads.pop().blob.arrayBuffer()), expected);
    await downloadCjUploadsZip(buildCjGroupedRows([], rows, source));
    const zip = await JSZip.loadAsync(await downloads.pop().blob.arrayBuffer());
    const files = Object.values(zip.files);
    assert.equal(files.length, 1);
    assert.deepEqual(await readNames(await files[0].async("nodebuffer")), expected);
    assert.deepEqual(rows, original);
  });
}
