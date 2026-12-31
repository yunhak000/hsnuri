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


async function exportSheet(jobs) {
  await downloadDeliveryOrder(await buildDeliveryOrder(jobs));
  const book = new ExcelJS.Workbook();
  await book.xlsx.load(await downloads.pop().blob.arrayBuffer());
  return book.getWorksheet("전체");
}

const gift = (kg, boxes = 1) => ({
  상품주문번호: String(kg), 품목명: `제주 서귀포 타이벡감귤 선물세트 ${kg}kg (13brix 이상)`, 박스수량: boxes,
});
const admin = (...originalRows) => ({ originalFileName: "주문서_테스트.xlsx", originalRows });

test("택배발주 품종은 고당 벌크와 추가 중량을 포함한 세트를 분리하고 총계를 유지한다", async () => {
  const job = admin({ 품목명: "타이벡 벌크 2.5kg", 박스수량: 7 }, gift(1.5, 2), gift(2, 3), gift(3, 4));
  const sheet = await exportSheet({ job });
  assert.equal(sheet.getCell("A5").text, "12↑ 고당");
  assert.equal(sheet.getCell("A5").isMerged, false);
  assert.equal(sheet.getCell("A6").text, "13↑ 고당");
  assert.equal(sheet.getCell("A8").master.address, "A6");
  assert.equal(sheet.getCell("A9").text, "타이벡감귤");
  assert.deepEqual([5, 6, 7, 8].map(n => sheet.getCell(n, 4).result), [7, 2, 3, 4]);
  assert.equal(sheet.getCell(sheet.rowCount, 4).result, 16);
});
