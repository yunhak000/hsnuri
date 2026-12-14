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

const { matchWorkspace } = load("src/lib/excel/matchWorkspace.ts");
const { readCjReplyFiles } = load("src/lib/excel/readCJReply.ts");
const { downloadUnmatchedExcel } = load("src/lib/excel/applyTrackingToOriginal.ts");
const { displayItem } = load("src/lib/excel/unmatched.ts");

const workspace = (originalRows) => ({
  jobs: { first: { originalFileName: "원본.xlsx", originalHeaders: ["상품주문번호"], originalRows } },
  replyTrackingByOrder: {}, uploadedReplyFiles: [],
});

async function readReply(rows) {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet("회신");
  sheet.addRow(["고객주문번호", "운송장번호", "품 목 명", "규격"]);
  sheet.addRows(rows);
  return readCjReplyFiles([new File([await book.xlsx.writeBuffer()], "회신.xlsx")]);
}

test("원본 누락·복수 품목과 회신 오류를 구분하고 정상 운송장은 그대로 반영한다", async () => {
  const original = workspace([
    { 상품주문번호: "A", 상품명: "감귤", 옵션: "3kg" },
    { 상품주문번호: "B", 품목명: "한라봉", 규격: "2kg" },
    { 상품주문번호: "B", 상품약어: "레드향 3kg" },
    { 상품주문번호: "B", 상품약어: "레드향 3kg" },
    { 상품명: "천혜향", 상품옵션: "세트" },
  ]);
  const reply = await readReply([["A", "001", "감귤"], ["B", ""], ["", "003", "황금향", "2kg"]]);
  const next = matchWorkspace(original, reply.map, reply.unmatched, reply.replyRows);
  assert.equal(next.result.matchedCount, 1);
  assert.equal(next.jobs.first.originalRows[0].운송장번호, "001");
  assert.deepEqual(next.result.unmatched.map((row) => [row.source, row.customerOrderNo, row.itemName]), [
    ["회신", "B", "한라봉 / 2kg · 레드향 3kg"],
    ["회신", "", "황금향 / 2kg"],
    ["원본", "", "천혜향 / 세트"],
    ["원본", "B", "한라봉 / 2kg · 레드향 3kg"],
  ]);
});

test("보류된 주문은 원본별로 구분하고 회신 품목은 운송장별로 새로고침과 추가 업로드 후에도 유지한다", async () => {
  const original = workspace([{ 상품주문번호: "A", 상품명: "감귤" }]);
  original.jobs.second = { ...original.jobs.first, originalFileName: "다른.xlsx",
    originalRows: [{ 상품주문번호: "A", 품목명: "한라봉" }] };
  const reply = await readReply([["A", "001", "회신품목"], ["X", "002", "레드향"], ["X", "003", "황금향"],
    ["X", "002", "청견"], ["X", "002", "레드향"]]);
  const next = matchWorkspace(original, reply.map, reply.unmatched, reply.replyRows);
  const restored = matchWorkspace(structuredClone(next), new Map([["Y", ["004"]]]));
  assert.equal(restored.result.matchedCount, 0);
  assert.deepEqual(restored.result.unmatched.map(displayItem),
    ["감귤", "한라봉", "회신품목", "레드향 · 청견", "황금향", "(없음)"]);
  assert.equal(restored.result.unmatched[4].sourceFileName, "회신.xlsx");
  assert.equal(restored.result.unmatched[4].rowNumber, 4);
});

test("엑셀은 기존 열을 유지하고 화면과 같은 품목을 20건 이후까지 출력한다", async () => {
  const original = workspace(Array.from({ length: 22 }, (_, i) => ({
    상품주문번호: String(i + 1), 상품명: i ? "감귤 " + i : "", 옵션: i ? "3kg" : "",
  })));
  const { unmatched } = matchWorkspace(original, new Map()).result;
  await downloadUnmatchedExcel(unmatched);
  const book = new ExcelJS.Workbook();
  await book.xlsx.load(await downloads.pop().blob.arrayBuffer());
  const sheet = book.worksheets[0];
  assert.deepEqual(sheet.getRow(1).values.slice(1),
    ["고객주문번호", "운송장번호", "구분", "파일명", "엑셀 행 번호", "미매칭 사유", "품목"]);
  assert.equal(sheet.rowCount, 23);
  assert.deepEqual(sheet.getColumn("G").values.slice(2), unmatched.map(displayItem));
  assert.equal(sheet.getCell("G2").text, "(없음)");
  assert.equal(sheet.getCell("G23").text, "감귤 21 / 3kg");
});

test("PC 표와 모바일 카드는 품목을 포함한 상위 20건만 렌더링한다", () => {
  const page = fs.readFileSync(path.resolve(__dirname, "../src/app/page.tsx"), "utf8");
  const preview = page.slice(page.indexOf("{/* Unmatched preview */}"), page.indexOf("{/* Duplicate key preview */}"));
  const code = ts.transpileModule("const ui = {}; module.exports = ({localResult}) => <>" + preview + "</>", {
    compilerOptions: { jsx: ts.JsxEmit.ReactJSX, module: ts.ModuleKind.CommonJS },
  }).outputText;
  const component = {};
  new Function("require", "module", "exports", "displayItem", code)(require, component, {}, displayItem);
  const unmatched = Array.from({ length: 21 }, (_, i) => ({ itemName: "테스트상품" + (i + 1) + "번" }));
  const html = require("react-dom/server").renderToStaticMarkup(
    require("react").createElement(component.exports, { localResult: { unmatched } }),
  );
  assert.match(html, />품목<\/th>/);
  assert.equal(html.match(/>품목<\/dt>/g).length, 20);
  assert.equal(html.match(/테스트상품20번/g).length, 2);
  assert.doesNotMatch(html, /테스트상품21번/);
});
