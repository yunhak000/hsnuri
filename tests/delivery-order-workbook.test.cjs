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
const { buildDeliveryOrder } = load("src/lib/excel/deliveryOrder.ts");
const { downloadDeliveryOrder } = load("src/lib/excel/writeDeliveryOrder.ts");

const makeJob = (originalFileName, originalRows, extra = {}) => ({ originalFileName, originalRows, ...extra });
const product = (name, boxes, fields = {}) => ({ 품목명: name, 박스수량: boxes, ...fields });
const find = (rows, variety, kind, weight) =>
  rows.find((row) => row.variety === variety && row.kind === kind && row.weight === weight);

test("delivery order groups uploaded sources and uses product keys, variant, packing and quantity together", async () => {
  const legacy = new ExcelJS.Workbook();
  legacy.addWorksheet("다른 시트");
  legacy.addWorksheet("12월 수플린 주문");
  const jobs = {
    first: makeJob("주문서_20261211.xlsx", [
      product("타이벡 감귤 12Brix 벌크 2.5kg", 2, { 수량: 99 }),
      product("제주 초고당도 감귤 13 brix 1.5 KG", "1,002"),
      product("타이벡 감귤 13brix 3kg 선물세트", 3),
      product("제주 노지 감귤 꼬마과 4.5kg", 4),
      product("제주 노지 감귤 4.5kg", 5),
      product("산지 레드향 2kg", 6),
      product("제주 한라봉 2.5kg", "", { 수량: 7 }),
      product("황금향 벌크 2.5kg", 8),
      product("황금향 4.5kg", 9),
      product("천혜향 세트 2500g", 10),
    ]),
    second: makeJob("제주_주문서확인처리.xlsx", [
      { 상품명: "고당도 타이벡 여러 규격 2.5kg 외", 옵션: "타이벡감귤 세트 3kg (S-M)", 수량: 11 },
      { 상품명: "감귤 신선배송", 옵션: "타이벡 감귤 1.5kg", 수량: 12 },
      product("카카오 고당 감귤 12brix 2.5kg", 13),
      product("천혜향 4.5kg", 14),
      product("타이벡감귤 벌크 5kg", 15),
      product("타이벡감귤 벌크 9kg", 16),
    ]),
    sheetWins: makeJob("주문서_수신.xlsx", [product("타이벡감귤 2.5kg", 17)], {
      originalWorkbookBuffer: await new Blob([await legacy.xlsx.writeBuffer()]).arrayBuffer(),
    }),
    outputForm: makeJob("기본_주문서출력기본양식_12월.xlsx", [product("레드향 세트 4.5kg 13-18입", 18)]),
    suplinFile: makeJob("수플린_12월.xlsx", [product("한라봉 세트 4.5kg", 19)]),
  };

  const rows = await buildDeliveryOrder(jobs);
  assert.equal(rows.length, 23);
  assert.deepEqual([find(rows, "고당", "벌크(12brix)", "2.5(S~M)").kakao,
    find(rows, "고당", "벌크(12brix)", "2.5(S~M)").admin], [13, 2]);
  assert.equal(find(rows, "고당", "세트(13brix)", "1.5(S~M)").admin, 1002);
  assert.equal(find(rows, "고당", "세트(13brix)", "3(S~M)").admin, 3);
  assert.equal(find(rows, "타이벡감귤", "벌크", "4.5(3S)").admin, 4);
  assert.equal(find(rows, "타이벡감귤", "벌크", "4.5(S~M)").admin, 5);
  assert.equal(find(rows, "타이벡감귤", "세트", "3(S~M)").kakao, 11);
  assert.equal(find(rows, "타이벡감귤", "벌크", "1.5(S~M)").kakao, 12);
  assert.equal(find(rows, "타이벡감귤", "벌크", "2.5(S~M)").kakao, 17);
  assert.equal(find(rows, "타이벡감귤", "벌크", "5(S~M)").kakao, 15);
  assert.equal(find(rows, "타이벡감귤", "벌크", "9(S~M)").kakao, 16);
  assert.equal(find(rows, "레드향", "벌크", "2(9~12입)").admin, 6);
  assert.equal(find(rows, "레드향", "세트", "4.5(13~18입)").kakao, 18);
  assert.equal(find(rows, "한라봉", "세트", "2.5(7~11입)").admin, 7);
  assert.equal(find(rows, "한라봉", "세트", "4.5(12~16입)").kakao, 19);
  assert.equal(find(rows, "황금향", "벌크", "2.5(10~15입)").admin, 8);
  assert.equal(find(rows, "황금향", "세트", "4.5(15~21입)").admin, 9);
  assert.equal(find(rows, "천혜향", "세트", "2.5").admin, 10);
  assert.equal(find(rows, "천혜향", "세트", "4.5").kakao, 14);
});

test("new products retain box quantities above the totals with styles and numeric formula caches", async () => {
  const rows = await buildDeliveryOrder({
    admin: makeJob("주문서_.xlsx", [
      product("카라향 선물세트 3.5kg", 5), product("카라향 선물세트 3.5kg", 7),
      product("황금향 벌크 2kg", 2), product("한라봉 세트 2.5kg", 3), product("천혜향 4.5kg", 4),
    ]),
    kakao: makeJob("수플린.xlsx", [
      product("카라향 선물세트 3.5kg", 8), product("타이벡 감귤 4.5kg 중과 M-L", 9),
      product("레드향 2kg", 6), product("레드향 세트 2.5kg 4~6입", 10),
    ]),
  });
  const newRows = rows.filter((row) => row.newItem);
  assert.equal(rows.length, 26);
  assert.deepEqual(newRows.map(({ newItem, kakao, admin }) => [newItem, kakao, admin]), [
    ["카라향 선물세트 3.5kg", 8, 12], ["타이벡 감귤 4.5kg 중과 M-L", 9, 0], ["레드향 세트 2.5kg 4~6입", 10, 0],
  ]);
  await downloadDeliveryOrder(rows, new Date("2026-12-10T15:05:00Z"));
  const { blob, name } = downloads.pop();
  assert.equal(name, "2026-12-11_한섬누리_택배발주_전체.xlsx");
  const buffer = await blob.arrayBuffer();
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer);
  assert.deepEqual(workbook.worksheets.map((sheet) => sheet.name), ["전체"]);
  const sheet = workbook.worksheets[0];
  assert.equal(sheet.getCell("A1").formula, "TODAY()");
  assert.equal(sheet.getCell("A2").text, " 택  배  발  주(전체)");
  assert.equal(sheet.getCell("A2").font.bold, true);
  assert.equal(sheet.getCell("A2").alignment.horizontal, "center");
  assert.equal(sheet.getColumn("G").hidden, true);
  assert.equal(sheet.getCell("G5").value, null);
  assert.deepEqual(sheet.getRow(4).values.slice(1), ["품종", "구분", "중량(kg)", "계", "카카오", "어드민", "기타"]);
  assert.equal(sheet.getCell("A7").master.address, "A5");
  assert.equal(sheet.getCell("A15").master.address, "A8");
  for (const [line, color] of [[16, "FFFADBD8"], [19, "FFD9EAD3"], [22, "FFFFF2CC"], [26, "FFFCE5CD"], [28, "FFFFF3CD"]]) {
    assert.equal(sheet.getCell(`D${line}`).fill.fgColor.argb, color);
  }
  assert.deepEqual(sheet.getCell("D28").value, { formula: "E28+F28", result: 20 });
  assert.deepEqual(sheet.getCell("D31").value, { formula: "SUM(D5:D30)", result: 54 });
  assert.deepEqual(sheet.getCell("E31").value, { formula: "SUM(E5:E30)", result: 33 });
  assert.deepEqual(sheet.getCell("F31").value, { formula: "SUM(F5:F30)", result: 21 });
  assert.equal(sheet.getCell("C31").master.address, "A31");

  const zip = await JSZip.loadAsync(buffer);
  const xml = await zip.file("xl/worksheets/sheet1.xml").async("string");
  assert.match(xml, /<c r="A1"[^>]*><f>TODAY\(\)<\/f><v>46367<\/v><\/c>/);
  assert.match(xml, /<c r="D5"[^>]*><f>E5\+F5<\/f><v>0<\/v><\/c>/);
  assert.match(xml, /<c r="D31"[^>]*><f>SUM\(D5:D30\)<\/f><v>54<\/v><\/c>/);
});

test("delivery order reports unrecognized sources or invalid box quantities instead of dropping them", async () => {
  const rows = [product("카라향 3.5kg", 7)];
  await assert.rejects(buildDeliveryOrder({ only: makeJob("일반.xlsx", rows) }), /일반\.xlsx.*출처/);
  const invalid = [product("카라향 3.5kg", "1,2")];
  await assert.rejects(buildDeliveryOrder({ only: makeJob("주문서_.xlsx", invalid, { originalRowNumbers: [12] }) }), /12행.*정수/);
});
