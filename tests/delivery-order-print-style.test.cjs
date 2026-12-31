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

  for (const address of ["A1", "A2", "A4", "A5", "B5", "C8", "D16", "G16", "A47", "G47"]) {
    assert.equal(sheet.getCell(address).font.name, "Malgun Gothic", address);
    assert.equal(sheet.getCell(address).font.color.argb, "FF000000", address);
  }
  for (const address of ["A5", "B5", "C8", "A8", "B8"]) {
    assert.equal(sheet.getCell(address).font.size, 11, address);
    assert.equal(sheet.getCell(address).font.bold, true, address);
  }
  for (const address of ["D5", "D16", "E16", "F16", "G16", "D47", "F47"]) {
    assert.equal(sheet.getCell(address).alignment.horizontal, "center", address);
    assert.equal(sheet.getCell(address).numFmt, "#,##0;-#,##0;;@", address);
  }
  assert.equal(sheet.getCell("D5").formula, "SUM(E5:H5)");
  assert.equal(sheet.getCell("D5").result, 0);
  assert.equal(sheet.getCell("F47").formula, "SUM(F5:F46)");
  assert.equal(sheet.getCell("F47").result, 0);
  assert.deepEqual(sheet.getCell("G47").value, { formula: "SUM(G5:G46)", result: 3 });

  const expectBorder = (address, side, style) =>
    assert.deepEqual(sheet.getCell(address).border[side], { style, color: { argb: "FF000000" } }, `${address} ${side}`);
  expectBorder("A4", "top", "thick");
  expectBorder("A4", "left", "thick");
  expectBorder("E5", "bottom", "double");
  expectBorder("E6", "bottom", "thin");
  expectBorder("F5", "right", "thin");
  expectBorder("H5", "right", "thick");
  expectBorder("A19", "left", "thick");
  expectBorder("A47", "bottom", "thick");
  expectBorder("C47", "bottom", "thick");
  expectBorder("G47", "bottom", "thick");
  expectBorder("H47", "right", "thick");

  assert.equal(sheet.getRow(3).height, 5);
  assert.equal(sheet.getRow(5).height, 15.5);
  assert.equal(sheet.getRow(47).height, 17);
});
