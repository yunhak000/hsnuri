/* eslint-disable @typescript-eslint/no-require-imports */
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const test = require("node:test");
const ts = require("typescript");
const ExcelJS = require("exceljs");

const downloads = [];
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
const { buildDeliveryOrder, groupShipmentRows } = load("src/lib/excel/deliveryOrder.ts");
const { buildOrderSheets } = load("src/lib/excel/writeOrderSheets.ts");
const { buildCjGroupedRows, downloadCjUploadsSingle, downloadCjUploadsZip } = load("src/lib/excel/writeCJUploads.ts");
const { readOriginalFiles, undoCancellation } = load("src/lib/excel/readOriginals.ts");
const { cancelOriginalOrders } = load("src/lib/excel/manualCancellation.ts");
const { getShipmentSummary } = load("src/lib/excel/shipmentSummary.ts");
const read = bytes => new ExcelJS.Workbook().xlsx.load(bytes);

test("12개 상품을 기본 발주 규격에 넣고 같은 상품의 재출고를 합산한다", async () => {
  const gift = '"수플린" 고당도 제주직송 하우스 감귤 선물세트 총 1.5KG (로얄과/12brix이상)';
  const items = [gift, "[재출고] " + gift];
  const expected = ["타이벡감귤_세트_1.5kg(S~M)"];
  for (const fruit of ["레드향", "한라봉", "천혜향"]) {
    for (const spec of ["2.5kg (6~12입)", "4kg (10~19입)", "9kg (24~42입)"]) {
      items.push(`제주 서귀포 ${fruit} ${spec} 벌크`);
      expected.push(`${fruit}_벌크_${spec.replace(" ", "")}`);
    }
  }
  items.push("제주 서귀포 천혜향 중~대과 선물세트 2.5kg (7~12입)", "제주 서귀포 천혜향 중~대과 선물세트 4.5kg (12~22입");
  expected.push("천혜향_세트_2.5kg(7~12입)", "천혜향_세트_4.5kg(12~22입)");
  const originalRows = items.map(상품명 => ({ 상품명, 수량: 1 }));
  const job = { originalFileName: "수플린.xlsx", originalRows };
  const rows = await buildDeliveryOrder({ job });
  assert.equal(rows.some(row => row.newItem), false);
  assert.deepEqual(rows.filter(row => row.kakao).map(row => row.kakao), [2, ...Array(11).fill(1)]);
  assert.deepEqual([...groupShipmentRows(originalRows, job).keys()], expected);
});

test("CJ 통합·ZIP 및 수플린 피벗 첫 행은 제주 우선, 다음 재출고이고 박스만 한 번 합산한다", async () => {
  const originalRows = ["서울", "부산", "제주특별자치도 제주시", "서귀포시", "제주 제주시"].map((받는분주소, i) => ({
    상품약어: (i === 1 || i === 3 ? "[재출고] " : "") + "타이벡감귤 벌크 2.5kg",
    상품명: "제주 타이벡감귤 벌크 2.5kg", 상품주문번호: "A"+i, 받는분주소,
    박스수량: i ? i : "", 수량: i ? 99 : 170, 송장번호: i === 2 ? "00023" : "",
  }));
  const headers = Object.keys(originalRows[0]);
  const job = { originalFileName: "수플린.xlsx", originalHeaders: headers, originalRows };
  const expected = ["A2","A3","A4","A1","A0"];
  await downloadCjUploadsSingle(buildCjGroupedRows(headers, originalRows, job, "single"));
  await downloadCjUploadsZip(buildCjGroupedRows(headers, originalRows, job));
  const zip = await JSZip.loadAsync(await downloads.pop().blob.arrayBuffer());
  assert.deepEqual(Object.keys(zip.files), ["1. 타이벡감귤_벌크_2.5kg(S~M)_180건.xlsx"]);
  for (const bytes of [await downloads.pop().blob.arrayBuffer(), await Object.values(zip.files)[0].async("arraybuffer")]) {
    assert.deepEqual((await read(bytes)).worksheets[0].getColumn("O").values.slice(2), expected);
  }
  const book = await read(await buildOrderSheets(job));
  const first = book.worksheets[0];
  assert.equal(first.name, "수플린");
  assert.deepEqual(first.getColumn(3).values.slice(1), expected);
  assert.equal(first.getCell("G1").fill.fgColor.argb, "FFFFFF00");
  assert.equal(book.getWorksheet("_피벗원본").state, "veryHidden");
  const pivot = book.getWorksheet("Sheet1");
  assert.equal(pivot.getCell(pivot.rowCount, 2).value, 180);
  assert.equal(pivot.getColumn(2).values.slice(4,-1).reduce((s,v) => s + Number(v), 0), 180);
  assert.equal(getShipmentSummary(job).boxes, 180);
});

test("취소 복구는 같은 번호의 모든 행 또는 번호 없는 한 행만 복원하고 자동 취소를 유지한다", async () => {
  const book = new ExcelJS.Workbook();
  const headers = ["상품주문번호", "상품명", "수량"];
  book.addWorksheet("주문서확인처리_원우").addRows([headers, ["A","귤",1],["B","배",4],["A","배",2],["","귤",3],["C","감",1]]);
  book.addWorksheet("취소").addRows([headers, ["B","배",4]]);
  const jobs = await readOriginalFiles([new File([await book.xlsx.writeBuffer()], "원우.xlsx")]);
  const source = "original-1";
  const keyed = {source, orderKey:"A"};
  const keyless = {source, orderKey:"", rowNumber:5};
  const all = cancelOriginalOrders({jobs, uploadedReplyFiles:[], replyTrackingByOrder:{}}, [keyed,keyless,{source,orderKey:"C"}]);
  const next = await undoCancellation(structuredClone(all), keyed);
  assert.deepEqual(next.jobs[source].originalRowNumbers, [2,4]);
  const restored = await undoCancellation(next, keyless);
  assert.deepEqual(restored.jobs[source].originalRowNumbers, [2,4,5]);
  assert.deepEqual(restored.jobs[source].manualCancellationHistory.map(o=>o.orderKey), ["C"]);
  assert.deepEqual(getShipmentSummary(restored.jobs[source]), {boxes:6,cancelled:2});
  await assert.rejects(undoCancellation({...all,uploadedReplyFiles:[{}]}, keyed), /회신/);
  await assert.rejects(undoCancellation(all, {source, orderKey:"B"}), /수동/);
});

test("동일한 원본 행만 한 번 세고 같은 주문의 다른 행과 복수 송장은 박스 기준으로 처리한다", async () => {
  const row = {상품약어:"귤", 상품명:"감귤", 상품주문번호:"A", 박스수량:3, 송장번호:"001", "송장번호(2)":"002"};
  const job = {originalFileName:"수플린.xlsx", originalHeaders:Object.keys(row), originalRowNumbers:[2,2,3],
    originalRows:[row, {...row}, {...row, 박스수량:2}]};
  const book = await read(await buildOrderSheets(job));
  const pivot = book.getWorksheet("Sheet1");
  assert.equal(pivot.getCell(pivot.rowCount, 2).value, 5);
  assert.equal(book.worksheets[0].rowCount, 2);
  assert.equal(getShipmentSummary(job).boxes, 5);
});
