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
const { readOriginalWorkbook, isTalkDealFile, detectTalkDeal } = load("src/lib/excel/read.ts");
const { buildCjGroupedRows } = load("src/lib/excel/writeCJUploads.ts");
const { deliverySource } = load("src/lib/excel/deliveryOrder.ts");
const headers = ["상품약어", "상품명", "옵션", "수량", "받는분성명", "★쇼핑몰 주문번호★"];
const workbookOf = (sheets) => {
  const workbook = new ExcelJS.Workbook();
  for (const [name, rows] of sheets) {
    const sheet = workbook.addWorksheet(name);
    sheet.addRow(headers);
    for (const [index, alias] of rows.entries()) sheet.addRow([alias, "제주 감귤", "중량: 타이벡감귤 3kg", 1, "김손님", `${name}-${index}`]);
  }
  return workbook;
};
const toBuffer = async (workbook) => {
  const buffer = Buffer.from(await workbook.xlsx.writeBuffer());
  return buffer.buffer.slice(buffer.byteOffset, buffer.byteOffset + buffer.byteLength);
};
const plain = "(벌크) 타이벡감귤_5kg";
test("엑셀명에 톡딜이나 원우가 들어가면 위치와 관계없이 톡딜이다", () => {
  for (const name of ["20261211_톡딜.xlsx", "톡딜 테스트.xlsx", "20261216_톡딜 (1).xlsx", "20261216_주문서확인처리_원우_발주양식2.2.xlsx"]) {
    assert.equal(isTalkDealFile(name), true, name);
  }
  for (const name of ["20261216_주문서확인처리_수플린_발주양식2.2.xlsx", "일반.xlsx", "주문서_톡딜.xlsx"]) {
    assert.equal(isTalkDealFile(name), false, name);
  }
});
test("엑셀명에 없어도 시트 이름의 원우나 상품약어의 톡딜로 톡딜을 판별한다", () => {
  assert.equal(detectTalkDeal("주문.xlsx", workbookOf([["20261216_주문서확인처리_원우_발주양식2.2_주문자", [plain]]])), true);
  assert.equal(detectTalkDeal("주문.xlsx", workbookOf([["주문", [plain, "(톡딜) 타이벡감귤 3KG_로얄과/S-M"]]])), true);
  assert.equal(detectTalkDeal("주문.xlsx", workbookOf([["주문", [plain]]])), false);
});
test("취소 시트가 있다는 이유만으로 톡딜로 보지 않는다", async () => {
  const workbook = workbookOf([["주문", [plain, plain]], ["취소", [plain]]]);
  assert.equal(detectTalkDeal("주문.xlsx", workbook), false);
  const result = await readOriginalWorkbook("주문.xlsx", await toBuffer(workbook));
  assert.equal(result.talkDeal, false);
  assert.equal(result.rows.length, 2);
  assert.equal(result.autoCancelledOrderCount, 0);
});
test("상품약어로 판별한 톡딜은 취소 시트 주문을 제외하고 수플린·톡딜 CJ 양식을 쓴다", async () => {
  const workbook = workbookOf([["품목", ["(톡딜) 타이벡감귤"]], ["20261216_주문서확인처리_발주양식", ["(톡딜) 타이벡감귤", "(톡딜) 타이벡감귤"]], ["취소", []]]);
  workbook.getWorksheet("취소").addRow(["(톡딜) 타이벡감귤", "제주 감귤", "", 1, "취소손님", "20261216_주문서확인처리_발주양식-1"]);
  const result = await readOriginalWorkbook("주문.xlsx", await toBuffer(workbook));
  assert.equal(result.talkDeal, true);
  assert.equal(result.rows.length, 1);
  assert.equal(result.autoCancelledOrderCount, 1);
  const source = { originalFileName: "주문.xlsx", talkDeal: true };
  assert.equal(buildCjGroupedRows(result.headers, result.rows, source).suplinLayout, true);
  assert.equal(deliverySource(source), "talkDeal");
});
