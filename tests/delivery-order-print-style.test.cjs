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

test("delivery workbook applies compact black typography and borders while preserving cached zero totals", async () => {
  const rows = await buildDeliveryOrder({
    admin: {
      originalFileName: "주문서_테스트.xlsx",
      originalRows: [{ 품목명: "노지감귤 4.5kg 로얄과", 박스수량: 3 }],
    },
  });
  await downloadDeliveryOrder(rows, new Date("2026-12-11T01:00:00Z"));
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(await downloads.pop().blob.arrayBuffer());
  const sheet = workbook.getWorksheet("전체");

  for (const address of ["A1", "A2", "A4", "A5", "B5", "C7", "D15", "G15", "A33", "G33"]) {
    assert.equal(sheet.getCell(address).font.name, "Malgun Gothic", address);
    assert.equal(sheet.getCell(address).font.color.argb, "FF000000", address);
  }
  for (const address of ["A5", "B5", "C7", "A7", "B7"]) {
    assert.equal(sheet.getCell(address).font.size, 11, address);
    assert.equal(sheet.getCell(address).font.bold, true, address);
  }
  for (const address of ["D5", "D15", "E15", "F15", "G15", "D33", "F33"]) {
    assert.equal(sheet.getCell(address).alignment.horizontal, "center", address);
    assert.equal(sheet.getCell(address).numFmt, "#,##0;-#,##0;;@", address);
  }
  assert.equal(sheet.getCell("D5").formula, "SUM(E5:G5)");
  assert.equal(sheet.getCell("D5").result, 0);
  assert.equal(sheet.getCell("F33").formula, "SUM(F5:F32)");
  assert.equal(sheet.getCell("F33").result, 0);
  assert.deepEqual(sheet.getCell("G33").value, { formula: "SUM(G5:G32)", result: 3 });

  const expectBorder = (address, side, style) =>
    assert.deepEqual(sheet.getCell(address).border[side], { style, color: { argb: "FF000000" } }, `${address} ${side}`);
  expectBorder("A4", "top", "thick");
  expectBorder("A4", "left", "thick");
  expectBorder("E5", "bottom", "thin");
  expectBorder("F5", "right", "thin");
  expectBorder("G5", "right", "thick");
  expectBorder("A18", "left", "thick");
  expectBorder("A33", "bottom", "thick");
  expectBorder("C33", "bottom", "thick");
  expectBorder("G33", "bottom", "thick");
  expectBorder("G33", "right", "thick");

  assert.equal(sheet.getRow(3).height, 5);
  assert.equal(sheet.getRow(5).height, 15.5);
  assert.equal(sheet.getRow(33).height, 17);
});
