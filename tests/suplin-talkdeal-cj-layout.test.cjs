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
const { buildCjGroupedRows, downloadCjUploadsSingle, downloadCjUploadsZip } = load("src/lib/excel/writeCJUploads.ts");
const { todayKst } = load("src/lib/utils/filename.ts");
const { CJ_UPLOAD_HEADERS } = load("src/lib/constants/excel.ts");

const headers = [
  "기타1", "기타1", "보내는분성명", "보내는분전화번호", "보내는분우편번호", "보내는분주소(전체, 분할)",
  "품목명", "사용안함", "박스수량", "받는분성명", "받는분전화번호", "받는분우편번호",
  "받는분주소(전체, 분할)", "배송메세지1", "고객주문번호", "운송장번호", "기타2",
];
const order = {
  주문자명: "주문자", 주문자전화번호1: "010-0000-0000", 주문자우편번호: "01234", 주문자주소: "발송지",
  상품명: "감귤 3kg", 옵션: "로얄과", 수량: 2, 수취인명: "수취인", 수취인전화번호2: "010-1111-1111",
  "수취인우편번호(2)": "00123", 받는분주소: "", 수취인주소: "배송지", 배송메시지: "문 앞",
  상품주문번호: "000123456789012345", "★쇼핑몰 주문번호★": "00002", 고객주문번호: "00003",
  "사방넷 주문번호": "00987",
};
const rows = [
  order,
  { ...order, 상품주문번호: "", 옵션: "", 운송장번호: "00112" },
  { ...order, 상품명: "한라봉 2kg", 상품주문번호: "", "★쇼핑몰 주문번호★": "" },
];

async function read(buffer) {
  const book = new ExcelJS.Workbook();
  await book.xlsx.load(buffer);
  return book;
}

async function generate(source) {
  const groups = buildCjGroupedRows(Object.keys(order), rows, source);
  await downloadCjUploadsSingle(buildCjGroupedRows(Object.keys(order), rows, source, "single"), source.originalFileName);
  const single = await read(await downloads.pop().blob.arrayBuffer());
  await downloadCjUploadsZip(groups);
  const zip = await JSZip.loadAsync(await downloads.pop().blob.arrayBuffer());
  assert.deepEqual(Object.keys(zip.files), source.originalFileName === "일반.xlsx"
    ? ["1. 감귤 3kg_4건.xlsx", "2. 한라봉 2kg_2건.xlsx"]
    : ["1. 한라봉_벌크_2kg(8~11입)_2건.xlsx", "2. 감귤 3kg _ 로얄과_2건.xlsx", "3. 감귤 3kg_2건.xlsx"]);
  const zipped = await Promise.all(Object.values(zip.files).map(async (entry) => read(await entry.async("arraybuffer"))));
  return { single, zipped };
}

for (const source of [
  { originalFileName: "수플린.xlsx" },
  { originalFileName: "다른이름.xlsx", suplinSheetName: "12월 수플린" },
  { originalFileName: "주문_톡딜.xlsx" },
]) {
  test(source.originalFileName + " 통합 및 모든 ZIP 파일에서 A~Q 헤더와 주문별 값, 포장일 수식을 유지한다", async () => {
    const { single, zipped } = await generate(source);
    const [year, month, day] = todayKst().split("-").map(Number);
    const producer = "생산지: 한섬누리농업회사법인, \n포장일: ";
    const expected = rows.map((row, i) => [
      "주문자", "010-0000-0000", "01234", "발송지", [row.상품명, row.옵션].filter(Boolean).join(" / "),
      "", "2", "수취인", "010-1111-1111", "00123", "배송지", "문 앞",
      [order.상품주문번호, "00002", "00003"][i], row.운송장번호 || "", "00987",
    ]);
    for (const books of [[single], zipped]) {
      const actual = [];
      for (const book of books) {
        const split = book === single && source.originalFileName.includes("톡딜");
        assert.deepEqual(book.worksheets.map(sheet => sheet.name), split ? ["극소", "소"] : ["Sheet1"]);
        const sheet = book.worksheets[0];
        assert.equal(sheet.columnCount, 17);
        assert.deepEqual(sheet.getRow(1).values.slice(1), headers);
        for (let n = 2; n <= sheet.rowCount; n++) {
          const row = sheet.getRow(n);
          assert.equal(row.getCell(1).formula, '"원산지:제주도, 판매원: 주식회사 수플린"');
          assert.equal(row.getCell(1).text, "원산지:제주도, 판매원: 주식회사 수플린");
          assert.equal(row.getCell(2).formula, '"' + producer + '" & TEXT(TODAY(), "yyyy년 m월 d일")');
          assert.equal(row.getCell(2).text, producer + year + "년 " + month + "월 " + day + "일");
          assert.equal(row.getCell(8).value, null);
          actual.push(Array.from({ length: 15 }, (_, index) => row.getCell(index + 3).text));
        }
      }
      assert.deepEqual(actual, books === zipped ? [expected[2], expected[0], expected[1]] : expected);
    }
  });
}

test("일반 및 어드민 주문서는 기존 CJ 헤더와 시트 구성을 유지한다", async () => {
  for (const originalFileName of ["일반.xlsx", "주문서_수플린.xlsx"]) {
    const { single, zipped } = await generate({ originalFileName });
    assert.deepEqual(single.worksheets.map((s) => s.name), originalFileName === "일반.xlsx" ? ["Sheet1"] : ["극소", "소"]);
    for (const book of [single, ...zipped]) {
      for (const sheet of book.worksheets) assert.deepEqual(sheet.getRow(1).values.slice(1), [...CJ_UPLOAD_HEADERS]);
      assert.equal(book.worksheets[0].getCell("A2").text, "검사원: 신종석 2-006-201");
    }
  }
});
