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
const { CJ_UPLOAD_HEADERS } = load("src/lib/constants/excel.ts");
const rows = [
  ["A", "감귤 9kg 외", "중량: 타이벡감귤 3kg", "감귤"],
  ["B", "감귤", "중량: 타이벡감귤 9 KG", "감귤"],
  ["C", "레드향", "단품", "(세트) 레드향_4.5kg"],
  ["D", "감귤 4.5kg", "벌크", "[재출고]"],
  ["E", "감귤 19kg", "단품", "[재출고]"],
].map(([id, 상품명, 옵션, 상품약어]) => ({
  "★쇼핑몰 주문번호★": id, "사방넷 주문번호": "S" + id, 쇼핑몰명: "카카오톡스토어", 상품명, 옵션, 상품약어, 수량: 1,
}));
const read = async buffer => new ExcelJS.Workbook().xlsx.load(buffer);
for (const source of [{ originalFileName: "일반.xlsx" }, { originalFileName: "수플린.xlsx" }, { originalFileName: "원본.xlsx", talkDeal: true }]) {
  test(source.originalFileName + " CJ 통합에서 주문별 크기 분리와 두 시트 제출 양식을 검증한다", async () => {
    const headers = source.talkDeal ? [] : Object.keys(rows[0]);
    const groups = buildCjGroupedRows(headers, rows, source, "single");
    await downloadCjUploadsSingle(groups, source.originalFileName);
    const book = await read(await downloads.pop().blob.arrayBuffer());
    assert.deepEqual(book.worksheets.map(s => s.name), ["극소", "소"]);
    const [xs, sm] = book.worksheets;
    assert.deepEqual(xs.getRow(1).values, sm.getRow(1).values);
    const ids = sheet => sheet.getColumn(15).values.slice(2).sort();
    assert.deepEqual(ids(xs), ["A","D","E"]);
    assert.deepEqual(ids(sm), ["B","C"]);
    if (source.originalFileName === "일반.xlsx") {
      assert.deepEqual(sm.getRow(1).values.slice(1), CJ_UPLOAD_HEADERS);
      assert.equal(sm.getCell("P2").text, "감귤");
    } else {
      assert.equal(sm.columnCount, 17);
      assert.match(sm.getCell("B2").formula, /TODAY/);
      assert.equal(sm.getCell("G2").text, "감귤 / 중량: 타이벡감귤 9 KG");
      assert.equal(sm.getCell("Q2").text, "SB");
    }
  });
}
test("톡딜 소 시트가 비어도 헤더를 유지하며 ZIP은 단일 시트다", async () => {
  const source = { originalFileName: "톡딜.xlsx" };
  const groups = buildCjGroupedRows([], rows.slice(0,1), source);
  await downloadCjUploadsSingle(groups, source.originalFileName);
  const book = await read(await downloads.pop().blob.arrayBuffer());
  assert.equal(book.getWorksheet("소").rowCount, 1);
  await downloadCjUploadsZip(groups);
  const zip = await JSZip.loadAsync(await downloads.pop().blob.arrayBuffer());
  const zipped = await read(await Object.values(zip.files)[0].async("nodebuffer"));
  assert.deepEqual(zipped.worksheets.map(s => s.name), ["Sheet1"]);
});
