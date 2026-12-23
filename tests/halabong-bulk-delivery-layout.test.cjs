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

const { buildCjGroupedRows } = load("src/lib/excel/writeCJUploads.ts");

async function exportSheet(jobs) {
  await downloadDeliveryOrder(await buildDeliveryOrder(jobs));
  const book = new ExcelJS.Workbook();
  await book.xlsx.load(await downloads.pop().blob.arrayBuffer());
  return book.getWorksheet("전체");
}

test("selected Hanlabong bulk is separate from gift sets and hidden personal orders remain in formulas", async () => {
  const product = "새콤달콤 제주 고당도 한라봉 2kg / 2.5kg / 4.5kg";
  const option = "중량: 한라봉 2.5kg(9~13입)/벌크";
  const source = { originalFileName: "수플린.xlsx", suplinSheetName: "수플린" };
  const originalRows = [
    { 상품주문번호: "HB1", 상품명: product + " / " + option, 수량: 2 },
    { 상품주문번호: "HS1", 상품명: "한라봉 세트 2.5kg", 수량: 4 },
  ];
  assert.deepEqual([...buildCjGroupedRows([], originalRows, source).keys()],
    ["한라봉_벌크_2.5kg(9~13입)", "한라봉_세트_2.5kg(9~13입)"]);
  const sheet = await exportSheet({
    kakao: { ...source, originalRows },
    talk: { originalFileName: "톡딜.xlsx", originalRows: [{ 상품명: product, 옵션: option, 수량: 6 }] },
    admin: { originalFileName: "주문서_테스트.xlsx", originalRows: [
      { 품목명: "노지감귤 4.5kg 로얄과", 수량: 3 }, { 품목명: "레드향 벌크 2kg", 수량: 1 },
    ] },
  });
  assert.equal(sheet.getCell("C27").text, "2.5kg(9~13입)");
  assert.deepEqual(sheet.getCell("D27").value, { formula: "SUM(E27:H27)", result: 8 });
  assert.equal(sheet.getCell("D29").result, 4);
  assert.equal(sheet.getColumn("H").hidden, true);
  assert.equal(sheet.getCell("H37").formula, "SUM(H5:H36)");
  assert.equal(sheet.getCell("G16").fill.fgColor.argb, "FFDDEBF7");
  for (let row = 22; row <= 36; row++) {
    for (let col = 4; col <= 8; col++) {
      const cell = sheet.getCell(row, col);
      assert.equal(cell.fill.fgColor.argb, cell.address === "G22" ? "FFDDEBF7" : "FFFFFFFF");
    }
  }
  for (let row = 4; row <= 37; row++) assert.equal(sheet.getCell(row, 4).font.bold, true);
  for (const col of "DEFG") assert.ok(Math.abs(sheet.getColumn(col).width * 7 - 60) < 1);
});

test("personal orders show H and extend the white quantity area up to the total", async () => {
  const sheet = await exportSheet({
    personal: { originalFileName: "개인발주_테스트.xlsx", originalRows: [{ 품목명: "황금향 10kg", 수량: 2 }] },
  });
  assert.ok(!sheet.getColumn("H").hidden);
  assert.equal(sheet.getCell("A37").fill.fgColor.argb, "FFFFF3CD");
  assert.equal(sheet.getCell("H37").fill.fgColor.argb, "FFFFFFFF");
  assert.equal(sheet.getCell("H38").result, 2);
  assert.equal(sheet.getCell("D38").result, 2);
});
