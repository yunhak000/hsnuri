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

const JSZip = require("jszip");
const { buildOrderSheets, supportsOrderSheets, downloadOrderSheets } = load("src/lib/excel/writeOrderSheets.ts");
const { matchWorkspace } = load("src/lib/excel/matchWorkspace.ts");
const { readOriginalFiles } = load("src/lib/excel/readOriginals.ts");
const { cancelOriginalOrders } = load("src/lib/excel/manualCancellation.ts");
const headers = ["상품약어", "상품명", "수량", "박스수량", "★쇼핑몰 주문번호★", "송장번호", "옵션"];
const base = "(세트) 타이벡 감귤_1.5kg";
const job = {
  originalFileName: "수플린.xlsx", suplinSheetName: "수플린", originalHeaders: headers,
  originalRows: [
    ["(세트) 한라봉_2.5kg", "한라봉", 2],
    ["[재출고] " + base, "선물 B", 1],
    ["(벌크) 레드향_4kg", "레드향", 2],
    ["(벌크) 한라봉_4kg", "한라봉", 3],
    ["(벌크) 타이벡감귤_5kg", "감귤 5KG", 2],
    ["(벌크) 타이벡감귤_5kg", "감귤 5kg", 1],
    ["(세트) 레드향_2.5kg", "레드향", 4],
    [base, "선물 A", 3], [base, "선물 B", 2],
    ["[재출고] " + base, "선물 A", 1],
    ["[재출고] " + base, "선물 A", 0],
    ["(벌크) 타이벡감귤_2kg", "감귤 & 제주", "2"],
  ].map(([alias, name, qty], i) => ({
    상품약어: alias, 상품명: name, 수량: 99, 박스수량: qty, "★쇼핑몰 주문번호★": "A" + i,
  })),
};

test("약어별 상세, 재출고 상품별 인접 배치, 전체 범위와 실제 피벗 캐시", async () => {
  const bytes = await buildOrderSheets(job);
  const book = await new ExcelJS.Workbook().xlsx.load(bytes);
  assert.deepEqual(book.worksheets.map(s => s.name), [
    "수플린", "타1.5세트_5", "타1.5세트_재출고_1", "타1.5세트_재출고2_1",
    "타2벌크_2", "타5벌크_3", "레4벌크_2", "레2.5세트_4", "한4벌크_3", "한2.5세트_2", "Sheet1", "_피벗원본",
  ]);
  assert.equal(book.worksheets[2].getCell("B2").text, "선물 B");
  assert.equal(book.worksheets[3].rowCount, 3);
  assert.deepEqual(book.worksheets.slice(1,-2).flatMap(s => s.getColumn(5).values.slice(2)).sort(),
    job.originalRows.map(r => r["★쇼핑몰 주문번호★"]).sort());
  const pivot = book.getWorksheet("Sheet1");
  assert.equal(pivot.getCell(pivot.rowCount, 2).value, 23);
  assert.equal(pivot.getColumn(1).values.filter(x => /^감귤 5kg$/i.test(x)).length, 1);
  assert.equal(book.getWorksheet("수플린").getCell("B8").text, "감귤 5kg");
  const zip = await JSZip.loadAsync(bytes);
  const xml = key => zip.file("xl/" + key).async("string");
  assert.match(await xml("workbook.xml"), /<pivotCache cacheId="1" r:id="rIdPivot"/);
  assert.match(await xml("worksheets/_rels/sheet11.xml.rels"), /pivotTable1.xml/);
  assert.match(await xml("pivotCache/pivotCacheDefinition1.xml"), /ref="A1:C13" sheet="_피벗원본"/);
  const records = await xml("pivotCache/pivotCacheRecords1.xml");
  assert.equal(records.match(/<r>/g).length, 12);
  assert.match(records, /<n v="2"\/>/);
  const table = await xml("pivotTables/pivotTable1.xml");
  assert.match(table, /<rowFields count="2"><field x="0"\/><field x="1"\/>/);
  assert.match(table, /fld="2" subtotal="sum"/);
});

test("원우 원본의 주문 시트만 사용하고 취소 제외 및 매칭된 복수 송장을 상세와 전체에 반영한다", async () => {
  const book = new ExcelJS.Workbook();
  book.addWorksheet("기존상세").addRows([headers, ["중복","중복",100,1,"001"]]);
  book.addWorksheet("취소").addRows([headers, ["취소","취소",2,2,"002"]]);
  book.addWorksheet("주문서확인처리_원우").addRows([headers,
    ["(톡딜) 레드향 2.5kg_(10~14입)", "레드향 2kg / 2.5kg", 3,1,"001","","중량: 레드향 2.5kg(10~14입)"],
    ["취소","취소",2,2,"002"], ["수동","수동",1,1,"003"],
  ]);
  const jobs = await readOriginalFiles([new File([await book.xlsx.writeBuffer()], "원우.xlsx")]);
  const workspace = cancelOriginalOrders({ jobs, uploadedReplyFiles: [], replyTrackingByOrder: {} },
    [{source:"original-1", orderKey:"003", rowNumber:4}]);
  const final = matchWorkspace(workspace, new Map([["001",["00012","00013"]]]));
  await downloadOrderSheets(final.jobs["original-1"], "두 번째 엑셀", true);
  const file = downloads.pop();
  assert.match(file.name, /^원우_품목별주문서_운송장반영\.xlsx$/);
  const output = await new ExcelJS.Workbook().xlsx.load(await file.blob.arrayBuffer());
  assert.deepEqual(output.worksheets.map(s => s.name),
    ["주문서확인처리_원우_발주양식", "레2.5벌크_1", "Sheet1", "_피벗원본"]);
  for (const [sheet, line] of [[output.worksheets[0], 1], [output.worksheets[1], 2]]) {
    assert.equal(sheet.rowCount, line);
    assert.equal(sheet.getCell(line, 5).text, "001");
    assert.equal(sheet.getCell(line, 6).text, "00012");
    assert.equal(sheet.getCell(line, 8).text, "00013");
    for (const col of [6, 8]) assert.equal(sheet.getCell(line, col).fill.fgColor.argb, "FFFFFF00");
  }
});

test("어드민과 개인발주 제외 및 수량 오류 안내", async () => {
  for (const originalFileName of ["주문서_원우.xlsx","개인발주_수플린.xlsx"]) {
    assert.equal(supportsOrderSheets({...job, originalFileName}), false);
  }
  await assert.rejects(buildOrderSheets({...job, originalHeaders: ["상품약어","상품명"]}), /수량/);
  await assert.rejects(buildOrderSheets({...job, originalRows: [{수량:"오류"}]}), /2행/);
});
