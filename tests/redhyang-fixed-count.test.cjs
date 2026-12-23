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

test("개인발주 레드향 벌크 4kg은 원본 입수와 무관하게 17~25입 한 행으로 출력한다", async () => {
  const originalRows = ["(22~24입)", "(18~21입)", "", "(17~25입)"].map((count, index) => ({
    품목명: "레드향 벌크 4kg" + count, 박스수량: index + 1,
  }));
  const before = structuredClone(originalRows);
  const job = { originalFileName: "개인발주_테스트.xlsx", originalRows };
  const { groupShipmentRows } = load("src/lib/excel/deliveryOrder.ts");
  assert.deepEqual([...groupShipmentRows(originalRows, job).keys()], ["레드향_벌크_4kg(17~25입)"]);
  await downloadDeliveryOrder(await buildDeliveryOrder({ job }));
  const book = new ExcelJS.Workbook();
  await book.xlsx.load(await downloads.pop().blob.arrayBuffer());
  const sheet = book.getWorksheet("전체");
  const labels = sheet.getColumn("C").values;
  assert.equal(labels.includes("4kg(22~24입)"), false);
  assert.equal(labels.filter(label => label === "4kg(17~25입)").length, 1);
  const row = sheet.getRow(labels.indexOf("4kg(17~25입)"));
  assert.equal(row.getCell("H").value, 10);
  assert.equal(row.getCell("D").result, 10);
  assert.deepEqual(originalRows, before);
});
