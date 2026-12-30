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

const variant = (rows, variety, kind, weight) => rows.find((row) => row.variety === variety && row.kind === kind && row.weight === weight);
const fixture = {
  admin: {
    originalFileName: "주문서_샘플.xlsx",
    originalRows: [
      { 품목명: "제주도 서귀포 노지감귤 로얄과(2S~M) 4.5kg (최소 11brix 이상)", 박스수량: 5 },
      { 품목명: "제주도 서귀포 타이벡 감귤 로얄과 (2S~M) 2.5kg (최소 12brix 이상)", 박스수량: 5, 수량: 50 },
      { 품목명: "제주도 서귀포 노지감귤 로얄과(2S~M) 9kg (최소 11brix 이상)", 수량: 4 },
      { 품목명: "제주도 서귀포 노지감귤 로얄과(2S~M) 2.5kg (최소 11brix 이상)", 박스수량: 2 },
    ],
  },
  talk: {
    talkDeal: true,
    originalFileName: "주문서확인처리.xlsx",
    originalRows: [
      { 상품명: "고당도 타이벡 감귤 소과/로얄과/중과 5kg 외 / 중량: 타이벡감귤 3kg (로얄과/S-M)", 수량: 202 },
      { 상품명: "고당도 타이벡 감귤 소과/로얄과/중과 3kg 외", 옵션: "중량: 타이벡감귤 4.5kg (중과/M-L)", 쇼핑몰명: "카카오톡스토어", 수량: 7 },
      { 상품명: "고당도 타이벡 감귤 3kg 외", 옵션: "중량: 타이벡감귤 2kg (소과/2S)", 수량: 20 },
      { 상품명: "고당도 타이벡 감귤 3kg 외", 옵션: "타이벡감귤 2kg (로얄과/S~M)", 매출처: "카카오 톡딜", 쇼핑몰명: "카카오톡스토어", 수량: 6 },
      { 상품명: "고당도 타이벡 감귤 소과/로얄과/중과 5kg 외", 옵션: "중량: 타이벡감귤 3kg (중과/M-L)", 수량: 22 },
    ],
  },
  kakao: { originalFileName: "수플린.xlsx", originalRows: [
      { 상품약어: "[재출고] [수플린] 고당도 제주직송 타이벡 감귤 1.5KG (로얄과/11brix 이상)", 상품명: "감귤 2.5kg 외", 옵션: "단품", 수량: 55 },
      { 상품약어: "[수플린] 고당도 제주직송 타이벡 감귤 2.5KG (로얄과/11brix 이상)", 상품명: "감귤 3kg 외", 옵션: "단품", 수량: 140 },
    ],
  },
};

test("the eleven reported rows use the final template, including separate Kakao, Talk Deal and admin quantities", async () => {
  const rows = await buildDeliveryOrder(fixture);
  assert.equal(rows.filter((row) => row.newItem).length, 0);
  const expected = [
    ["고당", "벌크", "2.5(S~M)", "admin", 5],
    ["타이벡감귤", "벌크", "4.5kg(S~M)", "admin", 5],
    ["타이벡감귤", "벌크", "9kg(S~M)", "admin", 4],
    ["타이벡감귤", "벌크", "2.5(S~M)", "admin", 2],
    ["타이벡감귤", "벌크", "3kg(S~M)", "talkDeal", 202],
    ["타이벡감귤", "벌크", "4.5kg(2L)", "talkDeal", 7],
    ["타이벡감귤", "벌크", "2kg(2S)", "talkDeal", 20],
    ["타이벡감귤", "벌크", "2kg(S~M)", "talkDeal", 6],
    ["타이벡감귤", "벌크", "3kg(2L)", "talkDeal", 22],
    ["타이벡감귤", "벌크", "1.5(S~M)", "kakao", 55],
    ["타이벡감귤", "벌크", "2.5(S~M)", "kakao", 140],
  ];
  for (const [variety, kind, weight, source, count] of expected) {
    assert.equal(variant(rows, variety, kind, weight)[source], count, [variety, kind, weight, source].join(" "));
  }
});

test("the final layout has all 42 rows, the reference cell blocks and a saved total for each channel", async () => {
  const rows = await buildDeliveryOrder({
    ...fixture,
    extra: { originalFileName: "톡딜.xlsx", originalRows: [
      { 판매처: "카카오 톡딜", 상품명: "카라향 6kg", 수량: 4 },
    ] },
    extraKakao: { originalFileName: "수플린.xlsx", originalRows: [
      { 상품명: "한라봉 세트 2.5kg 7~11입", 수량: 3 },
    ] },
  });
  assert.equal(rows.length, 43);
  assert.deepEqual(rows.filter((row) => row.newItem).map((row) => [row.newItem, row.talkDeal]), [["카라향 6kg", 4]]);
  await downloadDeliveryOrder(rows, new Date("2026-12-11T01:00:00Z"));
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(await downloads.pop().blob.arrayBuffer());
  const sheet = workbook.getWorksheet("전체");
  assert.deepEqual(Array.from({ length: 42 }, (_, index) => sheet.getCell(index + 5, 3).text), [
    "2.5(S~M)", "1.5kg(S~M)", "3kg(S~M)",
    "1.5(S~M)", "2kg(2S)", "2kg(S~M)", "2kg(2L)", "2.5(S~M)", "3kg(S~M)", "3kg(2L)",
    "4.5kg(3S)", "4.5kg(S~M)", "4.5kg(2L)", "5kg(S~M)", "9kg(S~M)", "1.5kg(S~M)", "3kg(S~M)",
    "2kg(9~12입)", "2.5kg(10~14입)", "2.5kg(6~12입)", "4kg(17~25입)", "4kg(10~19입)", "9kg(24~42입)", "2.5kg(7~11입)", "4.5kg(13~18입)", "2kg(8~11입)", "2.5kg(9~13입)", "2.5kg(6~12입)", "4kg(16~22입)", "4kg(10~19입)", "9kg(24~42입)", "2.5kg(9~13입)", "4.5kg(12~16입)",
    "2kg(10~15입)", "2.5kg(10~15입)", "2.5kg(9~13입)", "4.5kg(15~21입)", "2.5kg(6~12입)", "4kg(10~19입)", "9kg(24~42입)", "2.5kg(7~12입)", "4.5kg(12~22입)",
  ]);
  assert.equal(sheet.getCell("G2").master.address, "A2");
  assert.equal(sheet.getCell("A21").master.address, "A8");
  assert.equal(sheet.getCell("B19").master.address, "B8");
  assert.equal(sheet.getCell("B21").master.address, "B20");
  assert.equal(sheet.getCell("C8").fill.fgColor.argb, "FFBD9ED9");
  assert.equal(sheet.getCell("C8").font.color.argb, "FF000000");
  assert.equal(sheet.getCell("C9").fill.fgColor.argb, "FFFFFF00");
  assert.equal(sheet.getCell("C15").fill.fgColor.argb, "FF00B0F0");
  assert.equal(sheet.getCell("C36").text, "2.5kg(9~13입)");
  assert.equal(sheet.getCell("E36").value, 3);
  assert.equal(sheet.getCell("C46").text, "4.5kg(12~22입)");
  assert.deepEqual(sheet.getCell("D47").value, { formula: "SUM(E47:H47)", result: 4 });
  assert.deepEqual(["D", "E", "F", "G"].map((column) => sheet.getCell(`${column}48`).result), [475, 198, 261, 16]);
});
