/* eslint-disable @typescript-eslint/no-require-imports */
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const test = require("node:test");
const ts = require("typescript");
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

const { getOriginalOrderKey } = load("src/lib/utils/orderKey.ts");

test("사방넷 주문번호는 앞의 세 값이 모두 비어 있을 때만 사용한다", () => {
  const row = { "사방넷주문번호": " 0012 ", 고객주문번호: "C", "★쇼핑몰 주문번호★": "M", 상품주문번호: "P" };
  assert.equal(getOriginalOrderKey(row), "P");
  row.상품주문번호 = "";
  assert.equal(getOriginalOrderKey(row), "M");
  row["★쇼핑몰 주문번호★"] = " ";
  assert.equal(getOriginalOrderKey(row), "C");
  delete row.고객주문번호;
  assert.equal(getOriginalOrderKey(row), "0012");
  row.사방넷주문번호 = "";
  assert.equal(getOriginalOrderKey(row), "");
});
