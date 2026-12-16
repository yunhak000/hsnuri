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
const { readOriginalWorkbook } = load("src/lib/excel/read.ts");
const { buildCjGroupedRows } = load("src/lib/excel/writeCJUploads.ts");
const headers = ["No.", "상품약어", "쇼핑몰명", "상품명", "옵션", "수량", "받는분성명", "주문자전화번호1", "수취인전화번호1", "★쇼핑몰 주문번호★"];
const build = async (order, alias = "(톡딜) 타이벡감귤") => {
  const workbook = new ExcelJS.Workbook();
  for (const [name, count] of order) {
    const sheet = workbook.addWorksheet(name);
    sheet.addRow(headers);
    for (let i = 0; i < count; i += 1) {
      sheet.addRow([i + 1, alias, "카카오톡스토어", "제주 감귤", "중량: 타이벡감귤 3kg", 1, "김톡딜", "010-4***-0***", "+82 10-1234-5678", `${name}-${i}`]);
    }
  }
  const buffer = Buffer.from(await workbook.xlsx.writeBuffer());
  return buffer.buffer.slice(buffer.byteOffset, buffer.byteOffset + buffer.byteLength);
};
const main = "20261216_주문서확인처리_원우_발주양식2.2_주문자";
test("파일명이 _톡딜.xlsx가 아니어도 가운데 있는 원본 주문 시트를 읽고 앞쪽 품목 시트를 읽지 않는다", async () => {
  const buffer = await build([["타2소과_18", 2], ["타2로얄_6", 3], [main, 7], ["취소", 1], ["Sheet1", 0]]);
  for (const fileName of ["톡딜 테스트.xlsx", "20261216_톡딜 (1).xlsx", `${main}(테스트).xlsx`]) {
    const result = await readOriginalWorkbook(fileName, buffer);
    assert.equal(result.rows.length, 7, fileName);
    assert.ok(String(result.rows[0]["★쇼핑몰 주문번호★"]).startsWith(main), fileName);
  }
});
test("원본 주문 시트 이름이 없으면 기존처럼 헤더가 맞는 첫 시트를 읽는다", async () => {
  const result = await readOriginalWorkbook("일반.xlsx", await build([["A", 2], ["B", 5]], "(벌크) 타이벡감귤_5kg"));
  assert.equal(result.rows.length, 2);
});
test("CJ 파일의 보내는분(주문자) 전화번호 마스킹(*)과 해외번호(+)도 070-7107-3874로 바꾼다", async () => {
  const result = await readOriginalWorkbook("톡딜 테스트.xlsx", await build([["타2소과_18", 1], [main, 2]]));
  const [row] = [...buildCjGroupedRows(result.headers, result.rows, { originalFileName: "톡딜 테스트.xlsx" }).values()].flat();
  assert.equal(row.보내는분전화번호, "070-7107-3874");
  assert.equal(row.받는분전화번호, "070-7107-3874");
});
