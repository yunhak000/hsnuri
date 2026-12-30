/* eslint-disable @typescript-eslint/no-require-imports -- 2026-12-28 by yunhak */
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const test = require("node:test");
const ts = require("typescript");
const ExcelJS = require("exceljs");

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

const { groupShipmentRows } = load("src/lib/excel/deliveryOrder.ts");
const order = (spec, boxes) => ({
  상품명: "(농할) 제주 레드향 2kg / 2.5kg / 4kg",
  상품약어: "(톡딜) 레드향 " + spec,
  옵션: "중량: (농할) 제주 레드향 " + spec,
  박스수량: boxes,
});

test("톡딜 레드향 선택 옵션을 벌크 3개 행에 합산하고 2.5kg 세트는 분리한다", async () => {
  const originalRows = [
    order("4kg(17~23입)", 604), order("2kg (9~12입)", 1827),
    order("2.5kg(10~14입)", 571), order("2.5kg(7~11입)", 3),
    order("2.5kg(10~14입)/세트", 2), order("2.5kg", 1),
  ];
  const job = { originalFileName: "원우.xlsx", originalRows };
  const rows = await buildDeliveryOrder({ job });
  assert.equal(rows.some(row => row.newItem), false);
  assert.deepEqual([...groupShipmentRows(originalRows, job).keys()], [
    "레드향_벌크_2kg(9~12입)", "레드향_벌크_2.5kg(10~14입)",
    "레드향_벌크_4kg(17~25입)", "레드향_세트_2.5kg(7~11입)",
  ]);
  await downloadDeliveryOrder(rows);
  const book = new ExcelJS.Workbook();
  await book.xlsx.load(await downloads.pop().blob.arrayBuffer());
  const sheet = book.getWorksheet("전체");
  assert.deepEqual([22, 23, 25, 28].map(line => sheet.getCell(line, 6).value), [1827, 571, 604, 6]);
  assert.equal(sheet.getCell("D47").result, 3008);
});
