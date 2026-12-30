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

const { buildDeliveryOrder } = load("src/lib/excel/deliveryOrder.ts");
const { downloadDeliveryOrder } = load("src/lib/excel/writeDeliveryOrder.ts");

test("수플린 레드향 벌크 4kg은 입수 표기가 달라도 신규 품목 없이 기본 행에 합산된다", async () => {
  const order = {
    상품약어: "(벌크) 레드향_4kg (17~25입)",
    상품명: "[수플린] 고당도 제주직송 레드향 총 4kg 이상 (13brix/22~24입)",
    수량: 1,
  };
  const rows = await buildDeliveryOrder({
    suplin: { originalFileName: "수플린.xlsx", originalRows: [
      order, { 상품약어: "레드향 벌크 4kg (22~24입)", 수량: 2 },
    ] },
    talk: { originalFileName: "톡딜.xlsx", originalRows: [
      { 쇼핑몰명: "톡딜", 옵션: "중량: 레드향 벌크 4kg", 수량: 3 },
    ] },
    admin: { originalFileName: "주문서_테스트.xlsx", originalRows: [{ 품목명: "레드향 벌크 4kg", 박스수량: 4 }] },
  });
  assert.deepEqual(rows.filter((row) => row.newItem), []);
  assert.deepEqual(rows.filter((row) => row.variety === "레드향" && row.kind === "벌크").map((row) => row.weight),
    ["2kg(9~12입)", "2.5kg(10~14입)", "2.5kg(6~12입)", "4kg(17~25입)", "4kg(10~19입)", "9kg(24~42입)"]);
  await downloadDeliveryOrder(rows);
  const book = new ExcelJS.Workbook();
  await book.xlsx.load(await downloads.pop().blob.arrayBuffer());
  const sheet = book.getWorksheet("전체");
  assert.equal(sheet.getCell("A25").master.address, "A22");
  assert.equal(sheet.getCell("B25").master.address, "B22");
  assert.equal(sheet.getCell("C25").text, "4kg(17~25입)");
  assert.deepEqual(sheet.getCell("D25").value, { formula: "SUM(E25:H25)", result: 10 });
  assert.deepEqual(sheet.getRow(25).values.slice(5), [3, 3, 4, 0]);
  assert.deepEqual(sheet.getCell("D47").value, { formula: "SUM(D5:D46)", result: 10 });
});

test("레드향 세트 4kg과 다른 품종 벌크 4kg은 레드향 벌크에 포함하지 않는다", async () => {
  const rows = await buildDeliveryOrder({
    job: { originalFileName: "수플린.xlsx", originalRows: [
      { 상품명: "레드향 세트 4kg", 수량: 1 }, { 상품명: "황금향 벌크 4kg", 수량: 2 },
    ] },
  });
  assert.equal(rows.find((row) => row.weight === "4kg(17~25입)").kakao, 0);
  assert.deepEqual(rows.filter((row) => row.newItem).map((row) => row.kakao), [1, 2]);
});
