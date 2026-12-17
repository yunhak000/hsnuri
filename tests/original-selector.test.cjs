/* eslint-disable @typescript-eslint/no-require-imports */
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const test = require("node:test");
const ts = require("typescript");
const React = require("react");
const { renderToStaticMarkup } = require("react-dom/server");

function load(file) {
  const code = ts.transpileModule(fs.readFileSync(file, "utf8"), {
    fileName: file,
    compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022, jsx: ts.JsxEmit.ReactJSX },
  }).outputText;
  const exports = {};
  const localRequire = id => id.startsWith(".") ? load(path.resolve(path.dirname(file), id + ".ts")) : require(id);
  new Function("exports", "require", code)(exports, localRequire);
  return exports;
}

const { OriginalSelector } = load(path.resolve(__dirname, "../src/app/OriginalSelector.tsx"));
for (const count of [1, 2, 5, 12]) {
  test(`원본 ${count}개 선택 버튼은 순번과 엑셀을 두 줄로 유지한다`, () => {
    const sources = Array.from({ length: count }, (_, i) => "source-" + i);
    const html = renderToStaticMarkup(React.createElement(OriginalSelector, {
      sources, activeSource: sources.at(-1), onSelect: () => {},
    }));
    assert.match(html, /repeat\(auto-fit,minmax\(4\.25rem,1fr\)\)/);
    const buttons = [...html.matchAll(/<button ([^>]+)><span class="block">([^<]+)<\/span><span class="block">엑셀<\/span><\/button>/g)];
    assert.equal(buttons.length, count);
    buttons.forEach(([, attrs, ordinal], index) => {
      assert.match(attrs, /whitespace-nowrap/);
      assert.ok(attrs.includes(`aria-pressed="${index === count - 1}"`));
      assert.doesNotMatch(ordinal, /\s/);
    });
    assert.equal(buttons[0][2], "첫번째");
    if (count >= 5) assert.equal(buttons[4][2], "다섯번째");
    if (count >= 12) assert.equal(buttons[11][2], "12번째");
  });
}
