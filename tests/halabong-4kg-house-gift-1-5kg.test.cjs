/* eslint-disable @typescript-eslint/no-require-imports */
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const test = require("node:test");
const ts = require("typescript");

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
const { buildCjGroupedRows } = load("src/lib/excel/writeCJUploads.ts");
const { buildAggregateRows } = load("src/lib/excel/writeAggregate.ts");
const { buildDeliveryOrder } = load("src/lib/excel/deliveryOrder.ts");
const source = { originalFileName: "수플린.xlsx", suplinSheetName: "수플린" };
const houseGift = {
  상품주문번호: "H1",
  품번코드: 101266, 상품약어: "(세트) 하우스 감귤_1.5kg",
  상품명: '"수플린" 고당도 제주직송 하우스 감귤 선물세트 총 1.5KG (로얄과/12brix이상)', 수량: 1,
};
const halabong = {
  상품주문번호: "H2",
  품번코드: 103260, 상품약어: "(벌크) 한라봉_4kg (16~22입)",
  상품명: "[수플린] 고당도 제주직송 한라봉 총 4kg 이상 (13brix/16~22입)", 수량: 2,
};
const tyvekGift = {
  상품주문번호: "H3",
  품번코드: 103212, 상품약어: "(세트) 타이벡 감귤_1.5kg",
  상품명: "[수플린] 고당도 제주직송 타이벡 감귤 선물세트 총 1.5KG (로얄과/12brix이상)", 수량: 3,
};
test("하우스 감귤 1.5kg 세트와 한라봉 벌크 4kg은 신규 품목 없이 기본 행에 합산된다", async () => {
  const rows = await buildDeliveryOrder({ suplin: { ...source, originalRows: [houseGift, halabong, tyvekGift] } });
  assert.deepEqual(rows.filter((row) => row.newItem), []);
  assert.equal(rows.find((row) => row.variety === "타이벡감귤" && row.kind === "세트" && row.weight === "1.5kg(S~M)").kakao, 4);
  const halabongRows = rows.filter((row) => row.variety === "한라봉" && row.kind === "벌크").map((row) => [row.weight, row.kakao]);
  assert.deepEqual(halabongRows, [["2kg(8~11입)", 0], ["2.5kg(9~13입)", 0], ["2.5kg(6~12입)", 0], ["4kg(16~22입)", 2], ["4kg(10~19입)", 0], ["9kg(24~42입)", 0]]);
});
test("하우스 감귤 1.5kg 세트는 집계와 CJ ZIP에서도 타이벡 세트 1.5kg과 같은 파일로 묶인다", () => {
  const groups = buildCjGroupedRows([], [houseGift, tyvekGift, halabong], source);
  assert.deepEqual([...groups.keys()], ["타이벡감귤_세트_1.5kg(S~M)", "한라봉_벌크_4kg(16~22입)"]);
  assert.equal(groups.get("타이벡감귤_세트_1.5kg(S~M)").length, 2);
  assert.equal(buildAggregateRows([houseGift, tyvekGift], source).length, 1);
});
