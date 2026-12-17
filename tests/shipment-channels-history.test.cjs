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

const { cancelOriginalOrders, countManualCancellations } = load("src/lib/excel/manualCancellation.ts");
const { readOriginalFiles, restoreTalkDealOriginals } = load("src/lib/excel/readOriginals.ts");

test("재출고 단품을 포함한 톡딜 43박스와 개인발주 신규 1박스를 합산한다", async () => {
  const rows = await buildDeliveryOrder({
    talk: { originalFileName: "원우_톡딜.xlsx", originalRows: [
      { 상품약어: "[재출고]", 쇼핑몰명: "카카오톡스토어", 상품명: "[재출고](톡딜) 타이벡감귤 3KG_로얄과/S-M", 옵션: "단품", 수량: 1 },
      { 옵션: "중량: 타이벡감귤 3kg 로얄과", 수량: 26 },
      { 옵션: "중량: 타이벡감귤 2kg 소과", 수량: 4 },
      { 옵션: "중량: 타이벡감귤 3kg 중과", 수량: 3 },
      { 옵션: "중량: 타이벡감귤 4.5kg 로얄과", 수량: 9 },
    ] },
    personal: { originalFileName: "개인발주_1217.xlsx".normalize("NFD"), originalRows: [{ 품목명: "황금향 10kg", 박스수량: 1 }] },
  });
  assert.deepEqual(rows.filter(r => r.talkDeal).map(r => r.talkDeal), [4, 27, 3, 9]);
  assert.equal(rows.every(r => !r.kakao && !r.admin), true);
  assert.deepEqual(rows.filter(r => r.newItem).map(r => [r.newItem, r.personal]), [["황금향 10kg", 1]]);
  await downloadDeliveryOrder(rows);
  const book = new ExcelJS.Workbook();
  await book.xlsx.load(await downloads.pop().blob.arrayBuffer());
  const sheet = book.getWorksheet("전체");
  assert.equal(sheet.getCell("H35").fill.fgColor.argb, "FFFFF3CD");
  assert.deepEqual(sheet.getCell("H36").value, { formula: "SUM(H5:H35)", result: 1 });
  assert.equal(sheet.getCell("D36").result, 44);
  assert.equal(sheet.getCell("F36").result, 43);
});

test("행의 판매처와 옵션이 달라도 원본별 판매처를 유지한다", async () => {
  const originalRows = [{ 쇼핑몰명: "톡딜", 옵션: "중량: 타이벡감귤 2kg 소과", 수량: 1 }, { 품목명: "레드향 2kg", 수량: 2 }];
  for (const [originalFileName, channel] of [["카카오.xlsx","kakao"], ["수플린.xlsx","kakao"], ["주문서_톡딜.xlsx","admin"], ["개인발주_카카오.xlsx","personal"], ["원우.xlsx","talkDeal"]]) {
    const rows = await buildDeliveryOrder({ job: { originalFileName, originalRows } });
    assert.equal(rows.reduce((sum,r) => sum + r[channel], 0), 3);
    assert.equal(rows.find(r => r.weight === "2kg(9~12입)")[channel], 2);
  }
});

test("연속 취소 5건의 상세 내역을 유지하고 기존 저장 원본에서도 복원한다", async () => {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet("통합");
  sheet.addRow(["상품주문번호", "품목명", "받는분성명", "받는분주소"]);
  for (const key of ["1","1","2","3","4","","6"]) sheet.addRow([key, "황금향", "테스트", "제주시"]);
  const jobs = await readOriginalFiles([new File([await book.xlsx.writeBuffer()], "개인발주_테스트.xlsx")]);
  let workspace = { jobs };
  for (let i = 1; i <= 5; i++) {
    workspace = cancelOriginalOrders(workspace, [{ source: "original-1", orderKey: i === 5 ? "" : String(i), rowNumber: i + 2 }]);
    const job = workspace.jobs["original-1"];
    assert.equal(countManualCancellations(job), i);
    assert.equal(job.manualCancellationHistory.length, i);
  }
  const saved = structuredClone(workspace);
  const job = saved.jobs["original-1"];
  assert.equal(job.originalRows.length, 1);
  assert.equal(job.manualCancellationHistory[0].rows.length, 2);
  assert.equal(job.manualCancellationHistory[4].rows[0].address, "제주시");
  delete job.manualCancellationHistory;
  const restored = await restoreTalkDealOriginals(saved);
  assert.deepEqual(restored.jobs["original-1"].manualCancellationHistory, workspace.jobs["original-1"].manualCancellationHistory);
});
