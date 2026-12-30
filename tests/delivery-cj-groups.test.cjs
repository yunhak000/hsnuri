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
const { buildCjGroupedRows, downloadCjUploadsZip, downloadCjUploadsSingle } = load("src/lib/excel/writeCJUploads.ts");
const { buildDeliveryOrder } = load("src/lib/excel/deliveryOrder.ts");

const source = { originalFileName: "수플린.xlsx" };

async function readBook(buffer) {
  const book = new ExcelJS.Workbook();
  await book.xlsx.load(buffer);
  return book;
}

async function zipOrders(rows, job) {
  await downloadCjUploadsZip(buildCjGroupedRows([], rows, job));
  const zip = await JSZip.loadAsync(await downloads.pop().blob.arrayBuffer());
  const result = {};
  for (const [name, file] of Object.entries(zip.files)) {
    const book = await readBook(await file.async("arraybuffer"));
    const sheet = book.worksheets[0];
    assert.equal(sheet.columnCount, 17);
    result[name] = sheet.getColumn("O").values.slice(2);
  }
  return result;
}

test("발주양식의 같은 행은 판매처와 상품명이 달라도 원본 안에서 합치고 등급·세트는 분리한다", async () => {
  const rows = [
    { 상품주문번호: "01", 상품약어: "(벌크) 레드향_4kg (17~25입)", 상품명: "레드향 총 4kg 이상", 수량: 1 },
    { 상품주문번호: "02", 상품명: "감귤", 옵션: "중량: 타이벡감귤 2kg 소과", 수량: 2 },
    { 상품주문번호: "03", 상품명: "감귤", 옵션: "중량: 타이벡감귤 2kg 로얄과", 수량: 3 },
    { 상품주문번호: "04", 상품약어: "[재출고] 타이벡감귤 벌크 2kg 2S", 상품명: "제주 감귤", 수량: 4 },
    { 상품주문번호: "05", 상품명: "다른 판매명", 쇼핑몰명: "톡딜", 옵션: "중량: 레드향 벌크 4kg", 수량: 5 },
    { 상품주문번호: "06", 상품명: "타이벡감귤 세트 3kg", 수량: 6 },
    { 상품주문번호: "07", 상품명: "타이벡감귤 벌크 3kg", 수량: 7 },
  ];
  const expected = [
    ["타이벡감귤_벌크_2kg(2S)", 6, ["04", "02"]],
    ["타이벡감귤_벌크_2kg(S~M)", 3, ["03"]],
    ["타이벡감귤_벌크_3kg(S~M)", 7, ["07"]],
    ["타이벡감귤_세트_3kg(S~M)", 6, ["06"]],
    ["레드향_벌크_4kg(17~25입)", 6, ["01", "05"]],
  ];
  const delivery = await buildDeliveryOrder({ job: { ...source, originalRows: rows } });
  assert.deepEqual(delivery.filter((r) => r.kakao + r.talkDeal).map((r) =>
    [[r.variety, r.kind, r.weight].join("_"), r.kakao + r.talkDeal]), expected.map(([name, qty]) => [name, qty]));
  assert.deepEqual(buildAggregateRows(rows, source).map((r) => [r.itemName, r.totalBox]),
    expected.map(([name, qty]) => [name, qty]));
  assert.deepEqual(await zipOrders(rows, source), Object.fromEntries(expected.map(([name, qty, ids], i) => [`${i+1}. ${name}_${qty}건.xlsx`, ids])));
  await downloadCjUploadsSingle(buildCjGroupedRows([], rows, source, "single"), source.originalFileName);
  const single = await readBook(await downloads.pop().blob.arrayBuffer());
  assert.deepEqual(single.worksheets[0].getColumn("O").values.slice(2), ["04", "01", "02", "03", "05", "06", "07"]);
});

test("어드민과 톡딜은 각각 발주양식과 같은 행으로 묶고 서로 다른 원본은 섞지 않는다", async () => {
  const admin = { originalFileName: "주문서_오늘.xlsx", originalRows: [
    { 상품주문번호: "A", 품목명: "노지 4.5kg 로얄과", 박스수량: "1,000" },
    { 상품주문번호: "B", 품목명: "11brix 일반감귤 4.5kg 2S~M", 수량: 2 },
    { 상품주문번호: "C", 품목명: "타이벡 벌크 2.5kg", 수량: 3 },
  ] };
  const talk = { originalFileName: "오늘_톡딜.xlsx", originalRows: [
    { 상품주문번호: "D", 상품명: "감귤", 옵션: "중량: 타이벡감귤 4.5kg 로얄과", 수량: 4 },
  ] };
  const delivery = await buildDeliveryOrder({ admin, talk });
  const royal = delivery.find((r) => r.weight === "4.5kg(S~M)");
  assert.deepEqual([royal.admin, royal.talkDeal], [1002, 4]);
  assert.deepEqual(buildAggregateRows(admin.originalRows, admin).map((r) => r.totalBox), [3, 1002]);
  assert.deepEqual(await zipOrders(admin.originalRows, admin), {
    "1. 고당_벌크_2.5kg(S~M)_3건.xlsx": ["C"], "2. 타이벡감귤_벌크_4.5kg(S~M)_1002건.xlsx": ["A", "B"],
  });
  assert.deepEqual(await zipOrders(talk.originalRows, talk), { "1. 타이벡감귤_벌크_4.5kg(S~M)_4건.xlsx": ["D"] });
});

test("신규 행의 이름과 규격을 모두 구분하고 파일명 충돌 시에도 주문을 보존한다", async () => {
  const rows = ["귤/1", "귤:1", "귤_1 (2)", "같은 상품", "같은 상품", "같은 상품"].map((상품명, i) => ({
    상품명, 상품주문번호: String(i), 수량: 1, 상품약어: ["", "", "", "카라향 6kg", "카라향 7kg", "카라향 6kg"][i],
  }));
  const delivery = await buildDeliveryOrder({ job: { ...source, originalRows: rows } });
  assert.equal(delivery.filter((r) => r.newItem).length, 5);
  const groups = await zipOrders(rows, source);
  assert.equal(Object.keys(groups).length, 5);
  assert.deepEqual(Object.values(groups), [["0"], ["1"], ["2"], ["3", "5"], ["4"]]);
  assert.deepEqual(buildAggregateRows(rows, source).map((r) => r.totalBox), [1, 1, 1, 2, 1]);
});

test("재출고 태그만 있고 상품명이 없는 행도 발주양식과 ZIP에 남는다", async () => {
  const rows = [{ 상품주문번호: "001", 상품약어: "[재출고]", 수량: 2 }];
  const delivery = await buildDeliveryOrder({ job: { ...source, originalRows: rows } });
  assert.equal(delivery.find((row) => row.newItem).newItem, "품목명 없음");
  assert.equal(buildAggregateRows(rows, source)[0].itemName, "품목명 없음");
  assert.deepEqual(await zipOrders(rows, source), { "1. 품목명 없음_2건.xlsx": ["001"] });
});
