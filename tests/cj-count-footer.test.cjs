/* eslint-disable @typescript-eslint/no-require-imports */
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const test = require("node:test");
const ts = require("typescript");
const ExcelJS = require("exceljs");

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
    if (id.startsWith("@/")) return load(`src/${id.slice(2)}.ts`);
    if (id.startsWith(".")) return load(path.relative(path.resolve(__dirname, ".."), path.resolve(path.dirname(filename), `${id}.ts`)));
    return require(id);
  };
  new Function("require", "module", "exports", code)(localRequire, loaded, loaded.exports);
  return loaded.exports;
}

const { readCjReplyFile, readCjReplyFiles } = load("src/lib/excel/readCJReply.ts");

async function reservation(rows) {
  const book = new ExcelJS.Workbook();
  book.addWorksheet("예약현황").addRows([["No", "집화예정점소", "접수일자", "고객주문번호", "운송장번호"], ...rows]);
  return new File([await book.xlsx.writeBuffer()], "예약현황.xlsx");
}

test("CJ 일괄 예약현황의 마지막 건수는 단일·누적 회신에서 제외한다", async () => {
  const file = await reservation([[1, "제주", "", "A", "001"], [2, "제주", "", "B", "002"], ["", "건수", 2]]);
  const single = await readCjReplyFile(file);
  assert.equal(single.records.length, 2);
  assert.deepEqual(single.skipped, []);
  const batch = await readCjReplyFiles([file, await reservation([[1,"","","C","003"], [""," 건수 ","1"]])]);
  assert.deepEqual([...batch.map.keys()], ["A", "B", "C"]);
  assert.deepEqual(batch.unmatched, []);
});

test("번호가 누락된 주문과 건수 문구가 들어간 실제 주문은 유지한다", async () => {
  const file = await reservation([[1,"제주", "", "A", ""], [2,"건수", 2, "", "002"], ["","건수",3,"B","003"]]);
  const result = await readCjReplyFiles([file]);
  assert.deepEqual(result.unmatched.map(row => row.rowNumber), [2,3]);
  assert.deepEqual(result.map.get("B"), ["003"]);
});
