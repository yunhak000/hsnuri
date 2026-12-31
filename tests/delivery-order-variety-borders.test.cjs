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


test("품종 경계만 A~H열 전체에 검은 이중선으로 저장한다", async () => {
  const rows = await buildDeliveryOrder({});
  await downloadDeliveryOrder(rows);
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(await downloads.pop().blob.arrayBuffer());
  const sheet = workbook.getWorksheet("전체");
  const double = { style: "double", color: { argb: "FF000000" } };

  for (let index = 1; index < rows.length; index++) {
    const line = index + 5;
    for (let column = 1; column <= 8; column++) {
      const above = sheet.getCell(line - 1, column).border.bottom;
      const below = sheet.getCell(line, column).border.top;
      if (sheet.getCell(line - 1, 1).text !== sheet.getCell(line, 1).text) {
        assert.deepEqual(above, double, `row ${line - 1}, column ${column}: bottom`);
        assert.deepEqual(below, double, `row ${line}, column ${column}: top`);
      } else {
        assert.notEqual(below?.style, "double", `row ${line}, column ${column}: top`);
        if (column >= 3) assert.equal(above.style, "thin");
      }
    }
  }

  for (let column = 1; column <= 8; column++) {
    assert.equal(sheet.getCell(4, column).border.top.style, "thick");
    assert.equal(sheet.getCell(5, column).border.top.style, "thin");
    assert.equal(sheet.getCell(5 + rows.length, column).border.top.style, "thin");
    assert.equal(sheet.getCell(5 + rows.length, column).border.bottom.style, "thick");
  }
  assert.deepEqual(sheet.getCell("A5").border.bottom, double);
  assert.deepEqual(sheet.getCell("B8").border.bottom, { style: "thin", color: { argb: "FF000000" } });
  assert.deepEqual(sheet.getCell("A8").border.bottom, double);
});
