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

const JSZip = require("jszip");
const { buildAggregateRows } = load("src/lib/excel/writeAggregate.ts");
const { buildCjGroupedRows, downloadCjUploadsZip } = load("src/lib/excel/writeCJUploads.ts");
const { readOriginalFiles } = load("src/lib/excel/readOriginals.ts");
const { buildDeliveryOrder } = load("src/lib/excel/deliveryOrder.ts");

const product = "고당도 제주직송 감귤 선물세트 총 3KG (로얄과/12brix이상)";
const alias = "(세트) 하우스 감귤_3kg";
const group = "타이벡감귤_세트_3kg(S~M)";
const source = { originalFileName: "수플린.xlsx", suplinSheetName: "수플린" };
const rows = [
  { 상품주문번호: "A", 품번코드: 101224, 상품약어: alias, 상품명: product, 옵션: "로얄과", 수량: 2 },
  { 상품주문번호: "B", 상품약어: "타이벡 감귤 선물세트 3kg", 상품명: "타이벡 감귤 선물세트 3kg", 수량: 3 },
];

test("수플린 101224를 기존 타이벡 세트에 합산하고 신규 품목을 만들지 않는다", async () => {
  const book = new ExcelJS.Workbook();
  const headers = Object.keys(rows[0]);
  for (const name of ["하3세트_2", "수플린"]) {
    const sheet = book.addWorksheet(name);
    sheet.addRow(headers);
    for (const row of rows) sheet.addRow(headers.map((key) => row[key]));
  }
  const jobs = await readOriginalFiles([new File([await book.xlsx.writeBuffer()], source.originalFileName)]);
  const delivery = await buildDeliveryOrder(jobs);
  assert.deepEqual(delivery.filter((row) => row.newItem), []);
  assert.deepEqual(delivery.filter((row) => row.kakao), [
    { variety: "타이벡감귤", kind: "세트", weight: "3kg(S~M)", kakao: 5, talkDeal: 0, admin: 0, personal: 0 },
  ]);
});

test("품목별 집계와 ZIP은 한 그룹이며 CJ 17열과 원상품명, 옵션, 주문별 수량을 유지한다", async () => {
  const aggregate = buildAggregateRows(rows, source);
  assert.deepEqual(aggregate.map((row) => [row.itemName, row.totalBox]), [[group, 5]]);
  await downloadCjUploadsZip(buildCjGroupedRows([], rows, source));
  const zip = await JSZip.loadAsync(await downloads.pop().blob.arrayBuffer());
  assert.deepEqual(Object.keys(zip.files), ["1. " + group + "_5건.xlsx"]);
  const book = new ExcelJS.Workbook();
  await book.xlsx.load(await zip.file("1. " + group + "_5건.xlsx").async("arraybuffer"));
  assert.equal(book.worksheets.length, 1);
  const sheet = book.worksheets[0];
  assert.deepEqual(sheet.getRow(1).values.slice(1), [
    "기타1", "기타1", "보내는분성명", "보내는분전화번호", "보내는분우편번호", "보내는분주소(전체, 분할)",
    "품목명", "사용안함", "박스수량", "받는분성명", "받는분전화번호", "받는분우편번호",
    "받는분주소(전체, 분할)", "배송메세지1", "고객주문번호", "운송장번호", "기타2",
  ]);
  assert.equal(sheet.rowCount, 3);
  assert.deepEqual(["G2", "I2", "O2", "I3", "O3"].map((cell) => sheet.getCell(cell).text),
    [product + " / 로얄과", "2", "A", "3", "B"]);
});

test("재출고 태그와 상품명 단독 입력을 지원하고 다른 중량과 벌크는 분리한다", () => {
  const grouped = (상품약어) => buildAggregateRows([{ 상품약어, 상품명: product, 수량: 1 }], source)[0].itemName;
  assert.equal(grouped("[재출고] " + alias), group);
  assert.equal(grouped(""), group);
  for (const other of ["하우스 감귤 벌크 3kg"]) {
    assert.equal(grouped(other), product);
  }
});

test("어드민과 톡딜에 수플린 카카오 세트 규칙을 적용하지 않는다", async () => {
  const talk = { ...rows[0], 옵션: "중량: 타이벡감귤 2kg 소과" };
  const admin = { originalFileName: "주문서_어드민.xlsx" };
  assert.equal(buildAggregateRows([rows[0]], admin)[0].itemName, alias + " / 로얄과");
  assert.deepEqual([...buildCjGroupedRows([], [talk], { ...source, talkDeal: true }).keys()], ["타이벡감귤_벌크_2kg(2S)"]);
  const delivery = await buildDeliveryOrder({ job: { ...source, talkDeal: true, originalRows: [talk] } });
  assert.equal(delivery.find((row) => row.talkDeal).weight, "2kg(2S)");
});
