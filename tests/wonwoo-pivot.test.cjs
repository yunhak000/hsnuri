/* eslint-disable @typescript-eslint/no-require-imports */
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const test = require("node:test");
const ts = require("typescript");
const ExcelJS = require("exceljs");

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
    if (id.startsWith("@/")) return load(`src/${id.slice(2)}.ts`);
    if (id.startsWith(".")) return load(path.relative(path.resolve(__dirname, ".."), path.resolve(path.dirname(filename), `${id}.ts`)));
    return require(id);
  };
  new Function("require", "module", "exports", code)(localRequire, loaded, loaded.exports);
  return loaded.exports;
}

const JSZip = require("jszip");
const { buildOrderSheets } = load("src/lib/excel/writeOrderSheets.ts");

test("원우와 수플린은 첫 주문부터 동일한 순서와 박스 집계로 피벗을 만든다", async () => {
  const originalRows = ["서울", "부산", "제주시"].map((주소, i) => ({
    상품약어: (i === 1 ? "[재출고] " : "") + "레드향 벌크 4kg",
    상품명: "레드향 벌크 4kg", 주소, 상품주문번호: "A" + i, 수량: 99, 박스수량: i + 1,
  }));
  const layouts = [];
  for (const originalFileName of ["수플린.xlsx", "원우.xlsx"]) {
    const bytes = await buildOrderSheets({ originalFileName, originalRows, originalHeaders: Object.keys(originalRows[0]) });
    const book = await new ExcelJS.Workbook().xlsx.load(bytes);
    const [all, regular, resend, pivot, source] = book.worksheets;
    assert.deepEqual(all.getColumn(4).values.slice(1), ["A2", "A1", "A0"]);
    assert.equal(all.autoFilter, undefined);
    assert.equal(regular.name, "레4벌크_4");
    assert.equal(resend.name, "레4벌크_재출고_2");
    assert.equal(pivot.getCell(pivot.rowCount, 2).value, 6);
    assert.equal(source.state, "veryHidden");
    assert.equal(source.rowCount, 4);
    const zip = await JSZip.loadAsync(bytes);
    const cache = await zip.file("xl/pivotCache/pivotCacheDefinition1.xml").async("string");
    assert.match(cache, /ref="A1:C4" sheet="_피벗원본"/);
    layouts.push(book.worksheets.map(sheet => sheet.getSheetValues()));
  }
  assert.deepEqual(layouts[0], layouts[1]);
});
