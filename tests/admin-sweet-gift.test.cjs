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

const gift = (kg, boxes = 1) => ({
  상품주문번호: String(kg), 품목명: `제주 서귀포 타이벡감귤 선물세트 ${kg}kg (13brix 이상)`, 박스수량: boxes,
});
const admin = (...originalRows) => ({ originalFileName: "주문서_테스트.xlsx", originalRows });

test("고당 1.5kg과 3kg 선물세트는 각각 기본 행과 CJ 품목으로 분리한다", async () => {
  const job = admin(gift(3, 15), gift(1.5));
  const sheet = await exportSheet({ job });
  assert.deepEqual(["A6","B6","C6","C7"].map(a => sheet.getCell(a).text), ["13↑ 고당","세트","1.5kg(S~M)","3kg(S~M)"]);
  assert.deepEqual(["G6","G7","G47"].map(a => sheet.getCell(a).result ?? sheet.getCell(a).value), [1,15,16]);
  assert.deepEqual([...buildCjGroupedRows([], job.originalRows, job).keys()], ["고당_세트_1.5kg(S~M)", "고당_세트_3kg(S~M)"]);
});

test("같은 선물세트의 새 중량만 해당 출력에 추가하고 복수 중량과 다른 등급은 구분한다", async () => {
  const job = admin(gift(4), gift(2), gift(2), gift("2kg / 3"), gift("소과 2"));
  const rows = await buildDeliveryOrder({ job });
  assert.deepEqual(rows.filter(r => r.variety === "고당" && r.kind === "세트").map(r => [r.weight,r.admin]),
    [["1.5kg(S~M)",0],["2kg(S~M)",2],["3kg(S~M)",0],["4kg(S~M)",1]]);
  assert.equal(rows.filter(r => r.newItem).length, 2);
  assert.equal((await buildDeliveryOrder({})).length, 42);
});
