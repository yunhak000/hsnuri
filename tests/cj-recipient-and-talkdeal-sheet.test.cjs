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
const { buildCjGroupedRows, sanitizeRecipientName, sanitizeRecipientPhone } = load("src/lib/excel/writeCJUploads.ts");
const { readOriginalWorkbook } = load("src/lib/excel/read.ts");
const DEFAULT_TEL = "070-7107-3874";
const base = (extra) => ({ 상품주문번호: "K1", 상품명: "상품", 수량: 1, ...extra });
test("받는분 전화번호에 * 또는 +가 있으면 전부 지우고 070-7107-3874로 바꾼다", () => {
  for (const phone of ["010-4***-0***", "01*12345678", "+82 10-1234-5678", "+86-138-0000-0000", "010-1234-+567"]) {
    assert.equal(sanitizeRecipientPhone(phone), DEFAULT_TEL, phone);
  }
  for (const phone of ["010-1234-5678", "01012345678", ""]) assert.equal(sanitizeRecipientPhone(phone), phone);
});
test("받는분 이름이 한 글자면 뒤에 A를 붙이고 두 글자 이상은 그대로 둔다", () => {
  assert.equal(sanitizeRecipientName("집"), "집A");
  assert.equal(sanitizeRecipientName(" 밍 "), "밍A");
  assert.equal(sanitizeRecipientName("김집"), "김집");
  assert.equal(sanitizeRecipientName("A"), "AA");
});
test("CJ 품목별 ZIP과 통합 엑셀 행에 받는분 치환이 적용되고 보내는분은 건드리지 않는다", () => {
  const rows = [
    base({ 상품주문번호: "1", 받는분성명: "집", 수취인전화번호1: "010-1***-2***", 주문자전화번호1: "010-4***-0***" }),
    base({ 상품주문번호: "2", 받는분성명: "홍길동", 수취인전화번호1: "+82 10-1111-2222" }),
    base({ 상품주문번호: "3", 받는분성명: "이순신", 수취인전화번호1: "010-9999-8888" }),
  ];
  for (const output of ["zip", "single"]) {
    const out = [...buildCjGroupedRows([], rows, { originalFileName: "일반.xlsx" }, output).values()].flat();
    assert.deepEqual(out.map((row) => [row.받는분성명, row.받는분전화번호]),
      [["집A", DEFAULT_TEL], ["홍길동", DEFAULT_TEL], ["이순신", "010-9999-8888"]], output);
    assert.equal(out[0].보내는분전화번호, "010-4***-0***");
  }
});
const headers = ["No.", "상품약어", "쇼핑몰명", "상품명", "옵션", "수량", "받는분성명", "★쇼핑몰 주문번호★"];
const makeWorkbook = (sheets) => {
  const workbook = new ExcelJS.Workbook();
  for (const [name, count] of sheets) {
    const sheet = workbook.addWorksheet(name);
    sheet.addRow(headers);
    for (let i = 0; i < count; i += 1) sheet.addRow([i + 1, "(톡딜) 타이벡감귤", "카카오톡스토어", "제주 감귤", "중량: 타이벡감귤 3kg", 1, "김톡딜", `${name}-${i}`]);
  }
  return workbook.xlsx.writeBuffer();
};
const toArrayBuffer = (buffer) => buffer.buffer.slice(buffer.byteOffset, buffer.byteOffset + buffer.byteLength);
test("톡딜 주문 시트는 맨 뒤에 있고 이름에 '원우'가 없어도 읽는다", async () => {
  const buffer = toArrayBuffer(Buffer.from(await makeWorkbook([
    ["타2소과_2", 2], ["취소", 1], ["20261216_주문서확인처리_수플린_발주양식2.2_주문", 5],
  ])));
  const result = await readOriginalWorkbook("20261216_톡딜.xlsx", buffer);
  assert.equal(result.rows.length, 5);
  assert.ok(String(result.rows[0]["★쇼핑몰 주문번호★"]).startsWith("20261216"));
});
test("톡딜 주문 시트 이름에 힌트가 없으면 주문 헤더가 있는 시트 중 행이 가장 많은 시트를 읽는다", async () => {
  const buffer = toArrayBuffer(Buffer.from(await makeWorkbook([["타2소과_2", 2], ["취소", 1], ["주문전체", 6], ["Sheet1", 0]])));
  const result = await readOriginalWorkbook("주문_톡딜.xlsx", buffer);
  assert.equal(result.rows.length, 6);
});
test("톡딜 주문 시트를 찾을 수 없으면 오류를 표시한다", async () => {
  const workbook = new ExcelJS.Workbook();
  workbook.addWorksheet("기타").addRow(["a", "b"]);
  const buffer = toArrayBuffer(Buffer.from(await workbook.xlsx.writeBuffer()));
  await assert.rejects(readOriginalWorkbook("주문_톡딜.xlsx", buffer), /주문 시트를 찾지 못했습니다/);
});
test("톡딜 주문은 양식과 파일명에 관계없이 품목명에 상품명과 옵션을 함께 적는다", () => {
  const row = base({ 쇼핑몰명: "카카오톡스토어", 상품명: "제주 감귤 3kg 외", 옵션: "중량: 타이벡감귤 3kg (로얄과/S-M)" });
  for (const output of ["zip", "single"]) {
    for (const fileName of ["일반.xlsx", "20261216_톡딜.xlsx"]) {
      const [out] = [...buildCjGroupedRows([], [row], { originalFileName: fileName }, output).values()].flat();
      assert.equal(out.품목명, "제주 감귤 3kg 외 / 중량: 타이벡감귤 3kg (로얄과/S-M)", `${output} ${fileName}`);
    }
  }
});
