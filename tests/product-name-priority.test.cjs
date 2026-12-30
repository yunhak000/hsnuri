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
    fileName: filename,
    compilerOptions: { jsx: ts.JsxEmit.ReactJSX, target: ts.ScriptTarget.ES2017, module: ts.ModuleKind.CommonJS, esModuleInterop: true },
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

const JSZip = require("jszip");
const { buildAggregateRows } = load("src/lib/excel/writeAggregate.ts");
const { buildCjGroupedRows, downloadCjUploadsZip, downloadCjUploadsSingle } = load("src/lib/excel/writeCJUploads.ts");
const { buildDeliveryOrder } = load("src/lib/excel/deliveryOrder.ts");
const { getProductMismatch, collectProductMismatches } = load("src/lib/excel/productMismatch.ts");
const source = { originalFileName: "주문서확인처리.xlsx" };
const row = {
  상품주문번호: "A", 상품명: "제주 새콤달콤 고당도 황금향 2kg (10~15과)",
  상품약어: "(벌크) 레드향_2kg (9~12입)", 수량: 3,
};

test("황금향과 레드향이 다르면 화면, 발주 전체, ZIP에 황금향만 남는다", async () => {
  const rows = [row, { ...row, 상품주문번호: "B", 상품약어: "황금향 벌크 2kg" }];
  const delivery = await buildDeliveryOrder({ a: { ...source, originalRows: rows } });
  assert.deepEqual(delivery.filter(r => r.kakao).map(r => [r.variety,r.kind,r.weight,r.kakao]), [["황금향","벌크","2kg(10~15입)",6]]);
  const name = "황금향_벌크_2kg(10~15입)";
  assert.deepEqual(buildAggregateRows(rows, source).map(r => [r.itemName, r.totalBox]), [[name, 6]]);
  const groups = buildCjGroupedRows([], rows, source);
  await downloadCjUploadsZip(groups);
  const zip = await JSZip.loadAsync(await downloads.pop().blob.arrayBuffer());
  assert.deepEqual(Object.keys(zip.files), ["1. " + name + "_6건.xlsx"]);
  assert.equal(groups.get(name)[0].품목명, row.상품명);
  assert.equal(row.상품약어, "(벌크) 레드향_2kg (9~12입)");
});

test("세 가지 차이를 원본 한 행으로 안내하고 다른 원본과 행 번호도 유지한다", () => {
  const mixed = { ...row, 상품명: "한라봉 선물세트 4.5kg" };
  const notice = collectProductMismatches({
    a: { ...source, originalRows: [row], originalRowNumbers: [9] },
    b: { originalFileName: "톡딜.xlsx", originalRows: [mixed], originalRowNumbers: [17] },
    c: { originalFileName: "주문서_오늘.xlsx", originalRows: [row] },
    d: { originalFileName: "개인발주_오늘.xlsx", originalRows: [row] },
  });
  assert.deepEqual(notice.map(n => [n.index,n.rowNumber,n.differences]), [
    [0,9,["품종 레드향 → 황금향"]],
    [1,17,["품종 레드향 → 한라봉","구분 벌크 → 세트","중량 2kg → 4.5kg"]],
  ]);
});

test("세트와 벌크 양방향, 중량 단독 불일치를 보정해 CJ 크기도 일치한다", async () => {
  const rows = [
    { ...row, 상품명: "한라봉 선물세트 4.5kg", 상품약어: "한라봉 벌크 4.5kg" },
    { ...row, 상품주문번호: "B", 상품명: "타이벡감귤 벌크 4.5kg", 상품약어: "타이벡감귤 세트 4.5kg" },
    { ...row, 상품주문번호: "C", 상품명: "타이벡감귤 9,000g", 상품약어: "타이벡감귤 벌크 3kg" },
  ];
  const job = { originalFileName: "톡딜.xlsx", originalRows: rows };
  const delivery = await buildDeliveryOrder({ job });
  assert.deepEqual(delivery.filter(r => r.talkDeal).map(r => [r.kind, r.weight]), [
    ["벌크","4.5kg(S~M)"], ["벌크","9kg(S~M)"], ["세트","4.5kg(12~16입)"],
  ]);
  await downloadCjUploadsSingle(buildCjGroupedRows([], rows, job, "single"), job.originalFileName);
  const book = new ExcelJS.Workbook();
  await book.xlsx.load(await downloads.pop().blob.arrayBuffer());
  assert.deepEqual(book.worksheets.map(sheet => sheet.getColumn(15).values.slice(2)), [["B"],["A","C"]]);
});

test("태그와 입수 차이, 동등한 단위, 미표기 및 모호한 규격은 경고하지 않는다", () => {
  for (const 상품명 of ["레드향 2,000g 10~15과", "레드향 3kg 외", "레드향 2kg / 4kg", "레드향", "[황금향] 레드향 2KG", ""]) {
    assert.equal(getProductMismatch({ ...row, 상품명 }), undefined);
  }
});

test("2단계 경고 아래에 상품명 기준 안내를 표시하고 정상 주문에서는 숨긴다", () => {
  const { ProductMismatchNotice } = load("src/app/ProductMismatchNotice.tsx");
  const { renderToStaticMarkup } = require("react-dom/server");
  const render = mismatches => renderToStaticMarkup(require("react").createElement(ProductMismatchNotice, { mismatches }));
  assert.equal(render([]), "");
  const html = render(collectProductMismatches({ a: { ...source, originalRows: [row], originalRowNumbers: [7] } }));
  assert.ok(html.includes("첫 번째 엑셀 7행"));
  assert.ok(html.includes("품종 레드향 → 황금향"));
  assert.ok(html.includes(row.상품명) && html.includes(row.상품약어));
  assert.ok(html.indexOf("*상품명을 기준으로 처리하였습니다*") > html.indexOf("</ul>"));
});
