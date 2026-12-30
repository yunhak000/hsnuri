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
const { buildCjGroupedRows, downloadCjUploadsSingle, downloadCjUploadsZip } = load("src/lib/excel/writeCJUploads.ts");
const { readOriginalFiles } = load("src/lib/excel/readOriginals.ts");

test("어드민 통합 및 ZIP의 M열은 거래처·고객 번호를 우선하고 O열은 매칭 키를 유지한다", async () => {
  const fileName = "주문서_20261230.xlsx";
  const source = new ExcelJS.Workbook();
  const sheet = source.addWorksheet("주문");
  const candidates = ["거래처주문번호", "거래처 주문번호", "고객주문번호", "고객 주문번호",
    "사방넷 주문번호", "사방넷주문번호", "주문번호"];
  sheet.addRow(["상품주문번호", "품목명", "수량", ...candidates]);
  const expected = [];
  for (let i = 0; i <= candidates.length; i++) {
    const numbers = candidates.map((_, j) => j < i ? " " : "000" + j);
    sheet.addRow(["KEY" + i, "노지 2.5kg", 1, ...numbers]);
    expected.push([numbers[i] ?? "", "KEY" + i]);
  }
  const [job] = Object.values(await readOriginalFiles([new File([await source.xlsx.writeBuffer()], fileName)]));
  const groups = mode => buildCjGroupedRows(job.originalHeaders, job.originalRows, job, mode);
  await downloadCjUploadsSingle(groups("single"), fileName);
  await downloadCjUploadsZip(groups("zip"));
  const zip = await JSZip.loadAsync(await downloads.pop().blob.arrayBuffer());
  for (const bytes of [await downloads.pop().blob.arrayBuffer(), await Object.values(zip.files)[0].async("arraybuffer")]) {
    const result = (await new ExcelJS.Workbook().xlsx.load(bytes)).worksheets[0];
    assert.equal(result.getCell("M1").text, "거래처주문번호");
    assert.deepEqual(result.getRows(2, result.rowCount - 1).map(row => [row.getCell("M").text, row.getCell("O").text]), expected);
  }
});

test("거래처 또는 고객 번호만 있는 경우에도 M열이 비지 않는다", () => {
  for (const header of ["거래처주문번호", "거래처 주문번호", "고객주문번호", "고객 주문번호"]) {
    const row = { 상품주문번호: "A", 품목명: "감귤", 수량: 1, [header]: "00123" };
    const groups = buildCjGroupedRows(Object.keys(row), [row], { originalFileName: "주문서_테스트.xlsx" });
    assert.equal([...groups.values()][0][0].거래처주문번호, "00123");
  }
});
