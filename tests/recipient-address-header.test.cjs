/* eslint-disable @typescript-eslint/no-require-imports */
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const test = require("node:test");
const ExcelJS = require("exceljs");
const JSZip = require("jszip");
const ts = require("typescript");

const downloads = [];
const cache = new Map();
const src = path.resolve(__dirname, "../src");

function load(filename) {
  if (cache.has(filename)) return cache.get(filename).exports;
  const loaded = { exports: {} };
  cache.set(filename, loaded);
  const { outputText } = ts.transpileModule(fs.readFileSync(filename, "utf8"), {
    compilerOptions: { target: ts.ScriptTarget.ES2017, module: ts.ModuleKind.CommonJS, esModuleInterop: true },
  });
  const localRequire = (id) => {
    if (id === "file-saver") return { saveAs: (blob) => downloads.push(blob) };
    if (id.startsWith("@/")) return load(path.join(src, id.slice(2) + ".ts"));
    if (id.startsWith(".")) return load(path.resolve(path.dirname(filename), id + ".ts"));
    return require(id);
  };
  new Function("require", "module", "exports", outputText)(localRequire, loaded, loaded.exports);
  return loaded.exports;
}

test("the personal order address header feeds both CJ downloads and the Jeju delivery count", async () => {
  const { readOriginalFiles } = load(path.join(src, "lib/excel/readOriginals.ts"));
  const { buildCjGroupedRows, downloadCjUploadsSingle, downloadCjUploadsZip } =
    load(path.join(src, "lib/excel/writeCJUploads.ts"));
  const { getJejuDeliverySummary } = load(path.join(src, "lib/utils/jejuDelivery.ts"));
  const original = new ExcelJS.Workbook();
  const sheet = original.addWorksheet("통합");
  sheet.addRows([
    ["상품주문번호", "품목명", "박스수량", "받는분주소", "받는분주소(전체, 분할)"],
    ["A", "감귤", 2, "", "제주특별자치도 제주시"],
    ["B", "감귤", 3, "부산광역시", "제주특별자치도 서귀포시"],
    ["C", "감귤", 1, "", ""],
  ]);
  const file = new File([await original.xlsx.writeBuffer()], "개인발주.xlsx");
  const [job] = Object.values(await readOriginalFiles([file]));

  assert.deepEqual(getJejuDeliverySummary(job.originalRows), { hasJejuDelivery: true, totalBox: 2 });
  const groups = buildCjGroupedRows(job.originalHeaders, job.originalRows);
  await downloadCjUploadsSingle(groups, file.name);
  await downloadCjUploadsZip(groups);

  const zip = await JSZip.loadAsync(await downloads[1].arrayBuffer());
  const buffers = [await downloads[0].arrayBuffer(), await zip.file("1. 감귤_6건.xlsx").async("nodebuffer")];
  for (const buffer of buffers) {
    const output = new ExcelJS.Workbook();
    await output.xlsx.load(buffer);
    const [outputSheet] = output.worksheets;
    const addressColumn = outputSheet.getRow(1).values.indexOf("받는분주소");
    assert.ok(addressColumn > 0);
    const addresses = [2, 3, 4].map((row) => outputSheet.getRow(row).getCell(addressColumn).text);
    assert.deepEqual(addresses, ["제주특별자치도 제주시", "부산광역시", ""]);
  }
});
