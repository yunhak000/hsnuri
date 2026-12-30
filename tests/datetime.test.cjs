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

const { toText } = load("src/lib/utils/normalize.ts");
const { formatKstDateTime } = load("src/lib/utils/datetime.ts");
const { getJejuDeliverySummary } = load("src/lib/utils/jejuDelivery.ts");

test("aggregate groups Tyvek first and sorts each cultivation group by weight", () => {
  const { buildAggregateRows } = load("src/lib/excel/writeAggregate.ts");
  const names = [
    "제주도 서귀포 노지감귤 로얄과(2S~M) 2.5kg",
    "제주도 서귀포 타이벡 감귤 로얄과 (2S~M) 2.5kg",
    "제주도 서귀포 노지감귤 꼬마과(3S) 5kg",
    "제주도 서귀포 노지감귤 로얄과(2S~M) 5kg",
    "제주도 서귀포 노지감귤 로얄과(2S~M) 10kg",
  ];
  const quantities = [4, 5, 1, 7, 2];
  const rows = names.map((품목명, index) => ({ 품목명, 박스수량: quantities[index] }));
  const result = buildAggregateRows(rows);
  assert.deepEqual(result.map((row) => row.itemName), [names[1], names[0], names[2], names[3], names[4]]);
  assert.deepEqual(result.map((row) => row.totalBox), [5, 4, 1, 7, 2]);
  assert.equal(result.reduce((sum, row) => sum + row.totalBox, 0), 19);
  assert.deepEqual(result.map((row) => row.kg), [2.5, 2.5, 5, 5, 10]);

  const extraTyvek = "제주도 서귀포 타이벡 감귤 로얄과 10kg";
  const expanded = buildAggregateRows([{ 품목명: extraTyvek, 박스수량: 3 }, ...rows]);
  assert.deepEqual(expanded.slice(0, 2).map((row) => row.itemName), [names[1], extraTyvek]);
});

test("aggregate preserves source weights for original and Sabangnet orders and Excel export", async () => {
  const { buildAggregateRows, downloadAggregateExcel } = load("src/lib/excel/writeAggregate.ts");
  const weights = [10, 5, 9, 4.5];
  for (const source of ["original", "sabangnet"]) {
    const rows = weights.map((kg) => source === "original"
      ? { 품목명: `노지감귤 ${kg}kg`, 박스수량: 2 }
      : { 상품약어: `노지감귤 ${kg}kg`, 상품명: "판매 상품명", 수량: 2 });
    const result = buildAggregateRows(rows);
    assert.deepEqual(result.map((row) => row.kg), [4.5, 5, 9, 10]);
    const expectedNames = ["노지감귤 4.5kg", "노지감귤 5kg", "노지감귤 9kg", "노지감귤 10kg"];
    assert.deepEqual(result.map((row) => row.itemName), expectedNames);
    assert.equal(result.reduce((sum, row) => sum + row.totalBox, 0), 8);
    downloads = [];
    await downloadAggregateExcel(result);
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(await downloads[0].blob.arrayBuffer());
    const sheet = workbook.worksheets[0];
    assert.deepEqual(expectedNames.map((_, index) => sheet.getCell(`A${index + 2}`).value), expectedNames);
  }
});

test("Jeju delivery warning sums boxes once per matching address", () => {
  assert.deepEqual(getJejuDeliverySummary([
    { 받는분주소: "제주도 제주시", 박스수량: 2 },
    { 받는분주소: "제주특별자치도 서귀포시", 박스수량: "3" },
    { 받는분주소: "제주도 제주특별자치도 제주시", 박스수량: 4 },
    { "받는분 주소": "제주도 제주시", "박스 수량": " 1,000 " },
    { 받는분주소: "서울특별시", 박스수량: 100 },
    { 보내는분주소: "제주도", 박스수량: 100 },
    { 받는분주소: "제주도", 박스수량: "수량 미입력", 수량: 100 },
    { 받는분주소: "제주도", 박스수량: null },
  ]), { hasJejuDelivery: true, totalBox: 1009 });
  assert.deepEqual(getJejuDeliverySummary([]), { hasJejuDelivery: false, totalBox: 0 });
  assert.deepEqual(getJejuDeliverySummary([{ 받는분주소: "부산광역시", 박스수량: 2 }]), { hasJejuDelivery: false, totalBox: 0 });
});

test("Jeju delivery uses Sabangnet quantity and preserves box quantity priority", () => {
  assert.deepEqual(getJejuDeliverySummary([
    { 받는분주소: "제주도 제주시", 수량: "2" },
    { 받는분주소: "제주특별자치도 서귀포시", 수량: "3" },
    { 받는분주소: "제주도", 박스수량: 4, 수량: 20 },
    { 받는분주소: "제주도", 박스수량: 0, 수량: 20 },
    { 받는분주소: "제주도", 박스수량: " ", 수량: 1 },
    { 받는분주소: "서울특별시", 수량: 100 },
  ]), { hasJejuDelivery: true, totalBox: 10 });
});

test("spreadsheet times stay unchanged and explicit timezones convert to Korea", () => {
  const originalTimezone = process.env.TZ;
  try {
    for (const timezone of ["Asia/Seoul", "UTC", "America/Los_Angeles"]) {
      process.env.TZ = timezone;
      assert.equal(toText(new Date("2026-11-04T13:05:09Z")), "2026-11-04 13:05:09");
      assert.equal(toText({ result: new Date("2026-11-04T13:05:09Z") }), "2026-11-04 13:05:09");
      assert.equal(toText("2026-11-04T13:05:09Z"), "2026-11-04 22:05:09");
      assert.equal(toText("2026-11-04T13:05:09+09:00"), "2026-11-04 13:05:09");
      assert.equal(toText("Wed Nov 04 2026 13:05:09 GMT+0900 (Korean Standard Time)"), "2026-11-04 13:05:09");
      assert.equal(toText({ text: "2026-11-04 13:05:09 KST" }), "2026-11-04 13:05:09");
      assert.equal(toText("2026.11.04 13.05.09"), "2026-11-04 13:05:09");
      assert.equal(toText("2026/1/4 3:05"), "2026-01-04 03:05:00");
      assert.equal(toText("2026-11-04"), "2026-11-04");
      assert.equal(toText("2026-02-30 13:05:09"), "2026-02-30 13:05:09");
      assert.equal(toText("20261104130509"), "20261104130509");
      assert.equal(toText("주문 2026.11.04"), "주문 2026.11.04");
      assert.equal(formatKstDateTime(new Date("2026-11-04T15:00:00Z")), "2026-11-05 00:00:00");
      assert.equal(toText(null), "");
      assert.equal(toText(new Date("invalid")), "");
    }
  } finally {
    if (originalTimezone === undefined) delete process.env.TZ;
    else process.env.TZ = originalTimezone;
  }
});

test("final workbook preserves original timestamps while CJ exports normalized timestamps", async () => {
  const source = new ExcelJS.Workbook();
  const sheet = source.addWorksheet("원본");
  sheet.addRow(["주문일시", "회신일시"]);
  sheet.addRow([new Date("2026-11-04T13:05:09Z"), "Wed Nov 04 2026 13:05:09 GMT+0900 (Korean Standard Time)"]);
  sheet.getCell("A2").numFmt = "yyyy-mm-dd hh:mm:ss";
  const { readExcelFile } = load("src/lib/excel/read.ts");
  const original = await readExcelFile(new File([await source.xlsx.writeBuffer()], "원본.xlsx"));
  const { downloadOriginalWithTracking } = load("src/lib/excel/applyTrackingToOriginal.ts");
  const { downloadCjUploadsSingle, downloadCjUploadsZip } = load("src/lib/excel/writeCJUploads.ts");
  downloads = [];
  await downloadOriginalWithTracking(original.headers, original.rows, "원본.xlsx", original.originalWorkbookBuffer);
  const final = new ExcelJS.Workbook();
  await final.xlsx.load(await downloads[0].blob.arrayBuffer());
  assert.equal(final.worksheets[0].getCell("A2").value.toISOString(), "2026-11-04T13:05:09.000Z");
  assert.equal(final.worksheets[0].getCell("B2").value, "Wed Nov 04 2026 13:05:09 GMT+0900 (Korean Standard Time)");

  const groups = new Map([["테스트", [{ 박스수량: 1, 품목명: original.rows[0]["주문일시"] }]]]);
  await downloadCjUploadsSingle(groups);
  await downloadCjUploadsZip(groups);
  const JSZip = require("jszip");
  const zip = await JSZip.loadAsync(await downloads[2].blob.arrayBuffer());
  const buffers = [await downloads[1].blob.arrayBuffer(), await zip.file("1. 테스트_1건.xlsx").async("nodebuffer")];
  for (const buffer of buffers) {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(buffer);
    const ws = workbook.worksheets[0];
    const col = ws.getRow(1).values.indexOf("품목명");
    assert.equal(ws.getRow(2).getCell(col).value, "2026-11-04 13:05:09");
  }
  for (const { name } of downloads.slice(1)) assert.match(name, /^\d{4}-\d{2}-\d{2}_/);
});

test("Sabangnet ZIP and combined exports map product, admin product and sales channel", async () => {
  const { buildCjGroupedRows, downloadCjUploadsSingle, downloadCjUploadsZip } = load("src/lib/excel/writeCJUploads.ts");
  const rows = [
    { "★쇼핑몰 주문번호★": "S1", "사방넷 주문번호": "A1", 상품약어: "타이벡_5kg", 상품명: "고당도 타이벡 감귤 5KG", 쇼핑몰명: "카카오톡선물하기", 수량: 2, 옵션: "옵션 추가 금지" },
    { "★쇼핑몰 주문번호★": "S2", "사방넷 주문번호": "A2", 상품약어: "황금향_2kg", 상품명: "제주 황금향 2KG", 쇼핑몰명: "스마트스토어", 수량: 1 },
  ];
  const groups = buildCjGroupedRows(Object.keys(rows[0]), rows);
  downloads = [];
  await downloadCjUploadsSingle(groups);
  await downloadCjUploadsZip(groups);
  assert.match(downloads[1].name, /^\d{4}-\d{2}-\d{2}_한섬누리_CJ제출용_품목별엑셀\.zip$/);
  const zip = await require("jszip").loadAsync(await downloads[1].blob.arrayBuffer());
  const cases = [[await downloads[0].blob.arrayBuffer(), rows]];
  for (const row of rows) cases.push([await zip.file(`${rows.indexOf(row)+1}. ${row.상품약어}_${row.수량}건.xlsx`).async("nodebuffer"), [row]]);
  for (const [buffer, expected] of cases) {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(buffer);
    const ws = workbook.worksheets[0];
    expected.forEach((row, index) => {
      const number = index + 2;
      assert.equal(ws.getCell(`F${number}`).value, row.상품명);
      assert.equal(ws.getCell(`P${number}`).value, row.상품약어);
      assert.equal(ws.getCell(`Q${number}`).value, `사방넷-(${row.쇼핑몰명})`);
      assert.equal(ws.getCell(`G${number}`).value, String(row.수량));
      assert.equal(ws.getCell(`O${number}`).value, row["★쇼핑몰 주문번호★"]);
    });
  }
});

test("admin CJ combined export sorts matching orders into two sheets with identical headers", async () => {
  const { buildCjGroupedRows, downloadCjUploadsSingle } = load("src/lib/excel/writeCJUploads.ts");
  const items = ["라 감귤 4.5kg", "다 감귤 4.5 KG 세트", "나 감귤 19kg", "가 감귤 9kg", "마 감귤 14.5kg 세트", "나 감귤 9KG"];
  const rows = items.map((품목명, index) => ({ 상품주문번호: String(index + 1), 품목명, 원본엑셀상품명: "판매용 이름" }));
  const groups = buildCjGroupedRows(Object.keys(rows[0]), rows);
  downloads = [];
  await downloadCjUploadsSingle(groups, "주문서_20261124_091923.xlsx");
  assert.match(downloads[0].name, /^\d{4}-\d{2}-\d{2}_한섬누리_CJ제출용_통합엑셀\.xlsx$/);
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(await downloads[0].blob.arrayBuffer());
  assert.deepEqual(workbook.worksheets.map((sheet) => sheet.name), ["극소", "소"]);
  const [extraSmall, small] = workbook.worksheets;
  assert.deepEqual(extraSmall.getRow(1).values, small.getRow(1).values);
  const column = extraSmall.getRow(1).values.indexOf("어드민품목명");
  const readItems = (sheet) => sheet.getRows(2, sheet.rowCount - 1).map((row) => row.getCell(column).value);
  assert.deepEqual(readItems(extraSmall), [items[2], items[0], items[4]]);
  assert.deepEqual(readItems(small), [items[3], items[5], items[1]]);

  await downloadCjUploadsSingle(groups, "사방넷_주문서_20261124_091923.xlsx");
  const regular = new ExcelJS.Workbook();
  await regular.xlsx.load(await downloads[1].blob.arrayBuffer());
  assert.deepEqual(regular.worksheets.map((sheet) => sheet.name), ["Sheet1"]);
});

test("Suplin upload and final tracking process only the named sheet", async () => {
  const source = new ExcelJS.Workbook();
  const { readOriginalFiles } = load("src/lib/excel/readOriginals.ts");
  const { matchWorkspace } = load("src/lib/excel/matchWorkspace.ts");
  const { downloadOriginalWithTracking } = load("src/lib/excel/applyTrackingToOriginal.ts");
  const first = source.addWorksheet("사방넷");
  first.addRow(["사방넷 주문번호", "쇼핑몰명", "상품약어", "★쇼핑몰 주문번호★", "품목명", "운송장번호"]);
  first.addRow(["S1", "쇼핑몰", "일반", "A", "일반", ""]);
  const suplin = source.addWorksheet("11월 수플린 주문");
  suplin.addRow(["상품주문번호", "품목명", "운송장번호"]);
  suplin.addRow(["A", "수플린 품목", ""]);
  const buffer = await source.xlsx.writeBuffer();
  const fileName = "주문내역.xlsx";
  const jobs = await readOriginalFiles([new File([buffer], fileName)]);
  const workspace = { id: "current", jobs, uploadedReplyFiles: [], replyTrackingByOrder: {} };
  const matched = matchWorkspace(workspace, new Map([["A", ["000123"]]]));
  const job = matched.jobs["original-1"];
  assert.equal(job.suplinSheetName, suplin.name);
  assert.deepEqual(job.originalRows.map((row) => row.품목명), ["수플린 품목"]);

  downloads = [];
  await downloadOriginalWithTracking(job.originalHeaders, job.originalRows, job.originalFileName, job.originalWorkbookBuffer, job.replyTrackingByOrder, job.suplinSheetName);
  assert.equal(downloads[0].name, "주문내역_운송장번호_반영완료_1건.xlsx");
  const result = new ExcelJS.Workbook();
  await result.xlsx.load(await downloads[0].blob.arrayBuffer());
  assert.equal(result.getWorksheet(first.name).getCell("A1").value, "사방넷 주문번호");
  assert.equal(result.getWorksheet(first.name).getCell("F2").value, "");
  assert.equal(result.getWorksheet(suplin.name).getCell("C2").value, "000123");
});

test("Suplin final export moves its sheet first, removes its header, and fills matching detail rows", async () => {
  const { readOriginalFiles } = load("src/lib/excel/readOriginals.ts");
  const { matchWorkspace } = load("src/lib/excel/matchWorkspace.ts");
  const { downloadOriginalWithTracking } = load("src/lib/excel/applyTrackingToOriginal.ts");
  const source = new ExcelJS.Workbook();
  const detail = source.addWorksheet("품목별");
  detail.addTable({
    name: "DetailOrders", ref: "A1", headerRow: true,
    columns: ["사방넷 주문번호", "쇼핑몰명", "상품약어", "★쇼핑몰 주문번호★", "품목명", "송장번호"].map((name) => ({ name })),
    rows: [["S1", "쇼핑몰", "품목", "A", "품목", null]],
  });
  const notes = source.addWorksheet("Sheet1");
  notes.getCell("A2").value = "메모";
  const suplin = source.addWorksheet("11월 수플린 주문");
  suplin.addRow(["상품주문번호", "품목명", "송장번호"]);
  suplin.addRow(["A", "품목", ""]);
  source.views = [{ firstSheet: 1, activeTab: 2, visibility: "visible" }];

  const fileName = "수플린_주문내역.xlsx";
  const jobs = await readOriginalFiles([new File([await source.xlsx.writeBuffer()], fileName)]);
  const matched = matchWorkspace({ id: "current", jobs, uploadedReplyFiles: [], replyTrackingByOrder: {} }, new Map([["A", ["000123"]]]));
  const job = matched.jobs["original-1"];

  for (const sheetName of [job.suplinSheetName, undefined]) {
    downloads = [];
    await downloadOriginalWithTracking(job.originalHeaders, job.originalRows, job.originalFileName, job.originalWorkbookBuffer, job.replyTrackingByOrder, sheetName);
    assert.equal(downloads[0].name, "수플린_주문내역_운송장번호_반영완료_1건.xlsx");
    const result = new ExcelJS.Workbook();
    await result.xlsx.load(await downloads[0].blob.arrayBuffer());
    assert.deepEqual(result.worksheets.map((sheet) => sheet.name), [suplin.name, detail.name, notes.name]);
    assert.equal(result.views[0].activeTab, 0);
    assert.equal(result.views[0].firstSheet, 0);
    assert.deepEqual(result.getWorksheet(suplin.name).getRow(1).values.slice(1), ["A", "품목", "000123"]);
    assert.equal(result.getWorksheet(suplin.name).rowCount, 1);
    assert.equal(result.getWorksheet(detail.name).getCell("F1").value, "송장번호");
    assert.equal(result.getWorksheet(detail.name).getCell("F2").value, "000123");
    assert.equal(result.getWorksheet(detail.name).getTable("DetailOrders").table.headerRow, true);
    assert.equal(result.getWorksheet(notes.name).getCell("A2").value, "메모");
  }
});

test("final export fills matching orders across all original sheets without duplicating totals", async () => {
  const source = new ExcelJS.Workbook();
  const all = source.addWorksheet("전체 주문");
  const headers = ["상품약어", "상품명", "수량", "★쇼핑몰 주문번호★", "송장번호"];
  all.addRow(headers);
  all.addRow(["타이벡_1.5KG", "타이벡 1.5kg", 2, "S1", ""]);
  all.addRow(["타이벡_4.5KG", "타이벡 4.5kg", 1, "S2", ""]);
  all.getCell("A1").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF00FF00" } };
  all.getColumn(1).width = 35;
  all.getCell("F1").value = "송장번호(2)";
  for (const address of ["F1", "F2", "F3"]) {
    all.getCell(address).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFF59D" } };
  }
  const small = source.addWorksheet("타이벡 1.5KG");
  small.addRow(headers);
  small.addRow(["타이벡_1.5KG", "타이벡 1.5kg", 2, "S1", ""]);
  small.addRow(["별도 주문", "유지", 1, "UNKNOWN", "기존 송장"]);
  small.addRow(["반복된 주문", "동일 번호도 반영", 2, "S1", ""]);
  const large = source.addWorksheet("타이벡 4.5KG");
  large.addRow(["운송장번호", "★쇼핑몰 주문번호★", "상품명"]);
  large.addRow(["", "S2", "타이벡 4.5kg"]);
  large.addRow(["", "ONLY_ON_DETAIL", "품목 시트에만 있는 주문"]);
  const notes = source.addWorksheet("안내");
  notes.addRow(["메모", "보존할 내용"]);
  notes.getCell("A2").value = { formula: "1+1", result: 2 };
  notes.state = "hidden";
  notes.mergeCells("B2:C2");
  notes.getCell("B2").value = "합쳐진 안내문";

  const { readExcelFile } = load("src/lib/excel/read.ts");
  const original = await readExcelFile(new File([await source.xlsx.writeBuffer()], "사방넷.xlsx"));
  assert.equal(original.rows.length, 2);
  assert.ok(original.originalWorkbookBuffer instanceof ArrayBuffer);
  const { buildAggregateRows } = load("src/lib/excel/writeAggregate.ts");
  assert.equal(buildAggregateRows(original.rows).reduce((sum, row) => sum + row.totalBox, 0), 3);

  const { applyTracking, downloadOriginalWithTracking } = load("src/lib/excel/applyTrackingToOriginal.ts");
  const applied = applyTracking(original.headers, original.rows, new Map([
    ["S2", ["000222"]],
    ["S1", ["000111", "000112"]],
  ]));
  // The buffer also survives the structured clone used when persisting job state.
  const buffer = structuredClone(original.originalWorkbookBuffer);
  downloads = [];
  await downloadOriginalWithTracking(applied.updatedHeaders, applied.updatedRows, "사방넷.xlsx", buffer, {
    S1: ["000111", "000112"], S2: ["000222"], ONLY_ON_DETAIL: ["000333"],
  });
  const final = new ExcelJS.Workbook();
  await final.xlsx.load(await downloads[0].blob.arrayBuffer());
  assert.deepEqual(final.worksheets.map((sheet) => sheet.name), ["전체 주문", "타이벡 1.5KG", "타이벡 4.5KG", "안내"]);
  for (const name of ["전체 주문", "타이벡 1.5KG"]) {
    const sheet = final.getWorksheet(name);
    assert.equal(sheet.getCell("E2").value, "000111");
    assert.equal(sheet.getCell("F1").value, "송장번호(2)");
    assert.equal(sheet.getCell("F2").value, "000112");
    assert.equal(sheet.getCell("F2").fill.fgColor.argb, "FFFFF59D");
    if (name === "전체 주문") {
      assert.equal(sheet.getCell("F1").fill?.fgColor?.argb, "FFFFF59D");
      assert.equal(sheet.getCell("F3").fill?.fgColor?.argb, "FFFFF59D");
    } else {
      assert.notEqual(sheet.getCell("F3").fill?.fgColor?.argb, "FFFFF59D");
    }
  }
  assert.equal(final.getWorksheet("전체 주문").getCell("E3").value, "000222");
  assert.equal(final.getWorksheet("타이벡 4.5KG").getCell("A2").value, "000222");
  assert.equal(final.getWorksheet("타이벡 4.5KG").getCell("A3").value, "000333");
  assert.equal(final.getWorksheet("타이벡 1.5KG").getCell("E3").value, "기존 송장");
  assert.equal(final.getWorksheet("타이벡 1.5KG").getCell("E4").value, "000111");
  assert.equal(final.getWorksheet("전체 주문").getColumn(1).width, 35);
  assert.equal(final.getWorksheet("전체 주문").getCell("A1").fill.fgColor.argb, "FF00FF00");
  assert.deepEqual(final.getWorksheet("안내").getCell("A2").value, { formula: "1+1", result: 2 });
  assert.equal(final.getWorksheet("안내").getCell("B1").value, "보존할 내용");
  assert.equal(final.getWorksheet("안내").state, "hidden");
  assert.equal(final.getWorksheet("안내").getCell("C2").master.address, "B2");
  assert.match(downloads[0].name, /_3건\.xlsx$/);
});

test("single-sheet source keeps its name and highlights only populated tracking cells", async () => {
  const source = new ExcelJS.Workbook();
  const sheet = source.addWorksheet("기존 주문서 이름");
  sheet.addRow(["상품주문번호", "품목명", "운송장번호", "운송장번호(2)"]);
  sheet.addRow(["A", "감귤 5kg", "", ""]);
  sheet.addRow(["B", "감귤 10kg", "", ""]);
  const { readExcelFile } = load("src/lib/excel/read.ts");
  const original = await readExcelFile(new File([await source.xlsx.writeBuffer()], "원본.xlsx"));
  assert.ok(original.originalWorkbookBuffer instanceof ArrayBuffer);
  const { applyTracking, downloadOriginalWithTracking } = load("src/lib/excel/applyTrackingToOriginal.ts");
  const applied = applyTracking(original.headers, original.rows, new Map([["A", ["001", "002"]], ["B", ["003"]]]));
  for (const buffer of [original.originalWorkbookBuffer]) {
    downloads = [];
    await downloadOriginalWithTracking(applied.updatedHeaders, applied.updatedRows, "원본.xlsx", buffer);
    const final = new ExcelJS.Workbook();
    await final.xlsx.load(await downloads[0].blob.arrayBuffer());
    const ws = final.worksheets[0];
    if (buffer) assert.equal(ws.name, "기존 주문서 이름");
    assert.equal(ws.getCell("D2").value, "002");
    assert.equal(ws.getCell("D2").fill.fgColor.argb, "FFFFF59D");
    assert.notEqual(ws.getCell("D3").fill?.fgColor?.argb, "FFFFF59D");
    assert.notEqual(ws.getCell("D1").fill?.fgColor?.argb, "FFFFF59D");
  }
  await assert.rejects(() => downloadOriginalWithTracking(applied.updatedHeaders, applied.updatedRows, "원본.xlsx"), /1단계/);
});

test("tracking export preserves original table, filter, workbook and unrelated sheet parts byte for byte", async () => {
  const source = new ExcelJS.Workbook();
  for (const name of ["전체 주문", "품목별 주문"]) {
    const sheet = source.addWorksheet(name);
    sheet.addTable({
      name: name === "전체 주문" ? "Orders" : "ProductOrders",
      ref: "A1", headerRow: true,
      columns: ["상품명", "★쇼핑몰 주문번호★", "송장번호"].map((name) => ({ name, filterButton: true })),
      rows: [["감귤 5kg", "S1", ""], ["감귤 10kg", "S2", ""]],
    });
  }
  const notes = source.addWorksheet("관련없는 시트");
  notes.addRow(["그대로 보존", { formula: "1+1", result: 2 }]);
  notes.mergeCells("A2:C2");
  const sourceBuffer = await source.xlsx.writeBuffer();
  const { readExcelFile } = load("src/lib/excel/read.ts");
  const original = await readExcelFile(new File([sourceBuffer], "표가있는원본.xlsx"));
  const { applyTracking, downloadOriginalWithTracking } = load("src/lib/excel/applyTrackingToOriginal.ts");
  const applied = applyTracking(original.headers, original.rows, new Map([["S1", ["0001", "0002"]], ["S2", ["0003"]]]));
  downloads = [];
  await downloadOriginalWithTracking(applied.updatedHeaders, applied.updatedRows, "표가있는원본.xlsx", original.originalWorkbookBuffer);
  const JSZip = require("jszip");
  const before = await JSZip.loadAsync(sourceBuffer);
  const after = await JSZip.loadAsync(await downloads[0].blob.arrayBuffer());
  assert.deepEqual(Object.keys(after.files).sort(), Object.keys(before.files).sort());
  const changedParts = new Set(["xl/styles.xml", "xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml"]);
  for (const [path, part] of Object.entries(before.files)) {
    if (part.dir || changedParts.has(path)) continue;
    assert.equal(await after.file(path).async("string"), await part.async("string"), path);
  }
  const result = new ExcelJS.Workbook();
  await result.xlsx.load(await downloads[0].blob.arrayBuffer());
  for (const sheet of result.worksheets.slice(0, 2)) {
    assert.equal(sheet.getCell("C2").value, "0001");
    assert.equal(sheet.getCell("D2").value, "0002");
    assert.notEqual(sheet.getCell("D3").fill?.fgColor?.argb, "FFFFF59D");
  }
});

test("original headers and untouched cells remain identical and extra tracking starts at Z", async () => {
  const source = new ExcelJS.Workbook();
  const headers = Array.from({ length: 25 }, (_, index) => `원본열${index + 1}`);
  headers[18] = "★쇼핑몰 주문번호★";
  headers[19] = "송장번호";
  for (const name of ["전체 주문", "타1.5_146"]) {
    const sheet = source.addWorksheet(name);
    sheet.addRow(headers);
    for (const [number, key] of [[2, "A"], [3, "B"], [4, "NO_REPLY"], [5, "EXISTING"]]) {
      sheet.getCell(`S${number}`).value = key;
      sheet.getCell(`Y${number}`).value = "원본내용";
    }
    sheet.getCell("T1").font = { color: { argb: "FFFFFFFF" }, bold: true };
    sheet.getCell("T1").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF993300" } };
    sheet.getCell("T2").border = { bottom: { style: "thin" } };
    sheet.getCell("T4").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF00FF00" } };
    sheet.getCell("T5").value = "0005";
    sheet.getCell("T5").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF112233" } };
    sheet.getColumn("T").width = 7.25;
    // Style-only cells used to make the append position drift to AA or later.
    sheet.getCell("Z1").fill = { type: "pattern", pattern: "none" };
    sheet.getCell("AA2").fill = { type: "pattern", pattern: "none" };
  }
  source.addWorksheet("수정없는 시트").addRow(["그대로 보존"]);
  const originalBytes = await source.xlsx.writeBuffer();
  const { readExcelFile } = load("src/lib/excel/read.ts");
  const original = await readExcelFile(new File([originalBytes], "원본.xlsx"));
  const { downloadOriginalWithTracking } = load("src/lib/excel/applyTrackingToOriginal.ts");
  downloads = [];
  await downloadOriginalWithTracking(original.headers, original.rows, "원본.xlsx", original.originalWorkbookBuffer, {
    A: ["0001", "0001", "0002"], B: ["0003"], EXISTING: ["0005"],
  });
  const outputBytes = await downloads[0].blob.arrayBuffer();
  const result = new ExcelJS.Workbook();
  await result.xlsx.load(outputBytes);
  for (const sheet of result.worksheets.slice(0, 2)) {
    assert.equal(sheet.getCell("T1").value, "송장번호");
    assert.equal(sheet.getCell("T1").fill.fgColor.argb, "FF993300");
    assert.equal(sheet.getCell("T1").font.color.argb, "FFFFFFFF");
    assert.equal(sheet.getCell("Z1").value, "송장번호(2)");
    assert.equal(sheet.getCell("Z1").fill.fgColor.argb, "FF993300");
    assert.equal(sheet.getCell("Z2").value, "0002");
    assert.equal(sheet.getCell("Z2").border.bottom.style, "thin");
    assert.equal(sheet.getCell("AA1").value, null);
    assert.equal(sheet.getCell("Z3").value, null);
    assert.notEqual(sheet.getCell("Z3").fill?.fgColor?.argb, "FFFFF59D");
    assert.equal(sheet.getCell("T4").fill.fgColor.argb, "FF00FF00");
    assert.equal(sheet.getCell("T5").fill.fgColor.argb, "FF112233");
    assert.equal(sheet.getColumn("T").width, 7.25);
  }
  const JSZip = require("jszip");
  const before = await JSZip.loadAsync(originalBytes);
  const after = await JSZip.loadAsync(outputBytes);
  const { DOMParser, XMLSerializer } = require("@xmldom/xmldom");
  const xml = new XMLSerializer();
  for (const path of ["xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml"]) {
    const readCells = async (zip) => new Map(Array.from(new DOMParser().parseFromString(await zip.file(path).async("string"), "application/xml").getElementsByTagName("c"))
      .map((cell) => [cell.getAttribute("r"), xml.serializeToString(cell)]));
    const originalCells = await readCells(before);
    const outputCells = await readCells(after);
    for (const [address, content] of originalCells) {
      if (["T2", "T3", "Z1", "Z2"].includes(address)) continue;
      assert.equal(outputCells.get(address), content, `${path}:${address}`);
    }
  }
  assert.equal(await after.file("xl/worksheets/sheet3.xml").async("string"), await before.file("xl/worksheets/sheet3.xml").async("string"));
});

test("conflicting original tracking is preserved and export is blocked", async () => {
  const source = new ExcelJS.Workbook();
  const sheet = source.addWorksheet("기존 주문");
  sheet.addRow(["품목명", "상품주문번호", "운송장번호"]);
  sheet.addRow(["감귤", "A", "기존번호"]);
  const { readExcelFile } = load("src/lib/excel/read.ts");
  const original = await readExcelFile(new File([await source.xlsx.writeBuffer()], "원본.xlsx"));
  const { applyTracking, downloadOriginalWithTracking } = load("src/lib/excel/applyTrackingToOriginal.ts");
  assert.throws(() => applyTracking(original.headers, original.rows, new Map([["A", ["새번호"]]])), /기존 값은 변경하지 않았습니다/);
  downloads = [];
  await assert.rejects(() => downloadOriginalWithTracking(original.headers, original.rows, "원본.xlsx", original.originalWorkbookBuffer, { A: ["새번호"] }), /기존 값은 변경하지 않았습니다/);
  assert.equal(downloads.length, 0);
  assert.equal(original.rows[0].운송장번호, "기존번호");
});

test("duplicate tracking numbers in a CJ reply do not create extra tracking columns", async () => {
  const source = new ExcelJS.Workbook();
  const sheet = source.addWorksheet("회신");
  sheet.addRow(["고객주문번호", "운송장번호"]);
  sheet.addRow(["A", "0001"]);
  sheet.addRow(["A", "0001"]);
  sheet.addRow(["A", "0002"]);
  const { readCjReplyFiles } = load("src/lib/excel/readCJReply.ts");
  const { map } = await readCjReplyFiles([new File([await source.xlsx.writeBuffer()], "회신.xlsx")]);
  assert.deepEqual(map.get("A"), ["0001", "0002"]);
  const { applyTracking } = load("src/lib/excel/applyTrackingToOriginal.ts");
  const applied = applyTracking(["상품주문번호", "운송장번호"], [{ 상품주문번호: "A" }], new Map([["A", ["0001", "0001", "0002"]]]));
  assert.deepEqual(applied.updatedHeaders, ["상품주문번호", "운송장번호", "운송장번호(2)"]);
});

test("only Sabangnet final export removes the first worksheet header after filling tracking", async () => {
  const { isSabangnetHeaders } = load("src/lib/excel/orderFormat.ts");
  assert.equal(isSabangnetHeaders(["사방넷주문번호", "쇼핑몰명", "상품약어", "★쇼핑몰 주문번호★"]), true);
  assert.equal(isSabangnetHeaders(["품목명", "상품주문번호", "운송장번호"]), false);
  const source = new ExcelJS.Workbook();
  const all = source.addWorksheet("전체 주문 원본 이름");
  const headers = ["사방넷 주문번호", "쇼핑몰명", "상품약어", "상품명", "★쇼핑몰 주문번호★", "송장번호"];
  all.addTable({
    name: "AllOrders", ref: "A1", headerRow: true,
    columns: headers.map((name) => ({ name, filterButton: true })),
    rows: [["S1", "카카오톡선물하기", "타이벡_5kg", "감귤 5kg", "A", ""], ["S2", "스마트스토어", "타이벡_5kg", "감귤 5kg", "B", ""]],
  });
  all.getCell("C2").font = { bold: true, color: { argb: "FF123456" } };
  all.views = [{ state: "frozen", ySplit: 1 }];
  const detail = source.addWorksheet("타이벡");
  detail.addRow(headers);
  detail.addRow(["S1", "카카오톡선물하기", "타이벡_5kg", "감귤 5kg", "A", ""]);
  const unrelated = source.addWorksheet("기타 메모");
  unrelated.addRow(["그대로 유지"]);
  const originalBytes = await source.xlsx.writeBuffer();
  const { readExcelFile } = load("src/lib/excel/read.ts");
  const original = await readExcelFile(new File([originalBytes], "파일명으로판별하지않음.xlsx"));
  assert.deepEqual(original.headers, headers);
  assert.equal(original.rows.length, 2);
  const { downloadOriginalWithTracking } = load("src/lib/excel/applyTrackingToOriginal.ts");
  downloads = [];
  await downloadOriginalWithTracking(original.headers, original.rows, "사방넷.xlsx", original.originalWorkbookBuffer, { A: ["0001", "0002"], B: ["0003"] });
  const outputBytes = await downloads[0].blob.arrayBuffer();
  const final = new ExcelJS.Workbook();
  await final.xlsx.load(outputBytes);
  assert.deepEqual(final.worksheets.map((sheet) => sheet.name), ["전체 주문 원본 이름", "타이벡", "기타 메모"]);
  const first = final.worksheets[0];
  assert.equal(first.rowCount, 2);
  assert.equal(first.getCell("A1").value, "S1");
  assert.equal(first.getCell("C1").font.color.argb, "FF123456");
  assert.equal(first.getCell("F1").value, "0001");
  assert.equal(first.getCell("G1").value, "0002");
  assert.equal(first.getCell("F2").value, "0003");
  assert.equal(first.getCell("F1").fill.fgColor.argb, "FFFFF59D");
  assert.equal(final.worksheets[1].getCell("F1").value, "송장번호");
  assert.equal(final.worksheets[1].getCell("F2").value, "0001");
  assert.equal(final.worksheets[1].getCell("G1").value, "송장번호(2)");
  assert.equal(original.rows.length, 2);
  assert.deepEqual(original.headers, headers);
  const JSZip = require("jszip");
  const before = await JSZip.loadAsync(originalBytes);
  const after = await JSZip.loadAsync(outputBytes);
  assert.equal(await after.file("xl/worksheets/sheet3.xml").async("string"), await before.file("xl/worksheets/sheet3.xml").async("string"));
  assert.equal(await after.file("xl/workbook.xml").async("string"), await before.file("xl/workbook.xml").async("string"));
  const { DOMParser } = require("@xmldom/xmldom");
  const table = new DOMParser().parseFromString(await after.file("xl/tables/table1.xml").async("string"), "application/xml");
  assert.equal(table.documentElement.getAttribute("headerRowCount"), "0");
  assert.equal(table.documentElement.getAttribute("ref"), "A1:F2");
  assert.equal(table.getElementsByTagName("autoFilter").length, 0);
  const firstXml = new DOMParser().parseFromString(await after.file("xl/worksheets/sheet1.xml").async("string"), "application/xml");
  assert.equal(firstXml.getElementsByTagName("pane").length, 0);
});

test("CJ ZIP and combined workbook use original product names with item name fallback", async () => {
  const { buildCjGroupedRows, downloadCjUploadsSingle, downloadCjUploadsZip } = load("src/lib/excel/writeCJUploads.ts");
  const rows = [
    { 상품주문번호: "1", 수량: 1, 상품약어: "분류A", 품목명: "품목A", 원본엑셀상품명: "원본 상품A", 옵션: "옵션A", 매출처: "거래처A" },
    { 상품주문번호: "2", 수량: 1, 상품약어: "분류A", 품목명: "품목B", 원본엑셀상품명: "", 상품명: "다른 상품B", 상품옵션: "옵션B", 매출처: "거래처B" },
    { 상품주문번호: "3", 수량: 1, 상품약어: "분류B", 품목명: "품목C", 원본엑셀상품명: "  \n ", 매출처: "거래처C" },
    { 상품주문번호: "4", 수량: 1, 상품약어: "분류B", 품목명: "품목D", 매출처: "" },
  ];
  const groups = buildCjGroupedRows(Object.keys(rows[0]), rows);
  downloads = [];
  await downloadCjUploadsSingle(groups);
  await downloadCjUploadsZip(groups);

  const JSZip = require("jszip");
  const zip = await JSZip.loadAsync(await downloads[1].blob.arrayBuffer());
  assert.deepEqual(Object.keys(zip.files), ["1. 분류A_2건.xlsx", "2. 분류B_2건.xlsx"]);
  const cases = [
    [await downloads[0].blob.arrayBuffer(), ["원본 상품A", "품목B", "품목C", "품목D"], ["품목A", "품목B", "품목C", "품목D"], ["거래처A", "거래처B", "거래처C", ""]],
    [await zip.file("1. 분류A_2건.xlsx").async("nodebuffer"), ["원본 상품A", "품목B"], ["품목A", "품목B"], ["거래처A", "거래처B"]],
    [await zip.file("2. 분류B_2건.xlsx").async("nodebuffer"), ["품목C", "품목D"], ["품목C", "품목D"], ["거래처C", ""]],
  ];
  for (const [buffer, expected, expectedAdminNames, expectedSalesAccounts] of cases) {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(buffer);
    const ws = workbook.worksheets[0];
    const col = ws.getRow(1).values.indexOf("품목명");
    const actual = Array.from({ length: ws.rowCount - 1 }, (_, index) => ws.getRow(index + 2).getCell(col).value);
    assert.deepEqual(actual, expected);
    assert.equal(ws.getCell("P1").value, "어드민품목명");
    const adminNames = Array.from({ length: ws.rowCount - 1 }, (_, index) => ws.getCell(`P${index + 2}`).value);
    assert.deepEqual(adminNames, expectedAdminNames);
    assert.equal(ws.getCell("Q1").value, "매출처");
    const salesAccounts = Array.from({ length: ws.rowCount - 1 }, (_, index) => ws.getCell(`Q${index + 2}`).value);
    assert.deepEqual(salesAccounts, expectedSalesAccounts);
  }
});

test("missing order numbers remain in unmatched results and the downloaded workbook", async () => {
  const source = new ExcelJS.Workbook();
  const sheet = source.addWorksheet("원본");
  sheet.addRow(["상품주문번호", "★쇼핑몰 주문번호★", "품목명", "박스수량", "운송장번호"]);
  sheet.addRow(["", "", "감귤", 6, ""]);
  sheet.addRow([]);
  sheet.addRow(["A", "", "감귤", 1, ""]);
  sheet.addRow(["", "B", "감귤", 1, ""]);
  const { readExcelFile } = load("src/lib/excel/read.ts");
  const original = await readExcelFile(new File([await source.xlsx.writeBuffer()], "원본.xlsx"));
  assert.deepEqual(original.rowNumbers, [2, 4, 5]);

  const replyBook = new ExcelJS.Workbook();
  const replySheet = replyBook.addWorksheet("회신");
  replySheet.addRow(["고객주문번호", "운송장번호"]);
  replySheet.addRow(["", "000123"]);
  replySheet.addRow([]);
  replySheet.addRow(["A", "000456"]);
  replySheet.addRow(["B", "000789"]);
  replySheet.addRow(["C", ""]);
  const { readCjReplyFiles } = load("src/lib/excel/readCJReply.ts");
  const reply = await readCjReplyFiles([new File([await replyBook.xlsx.writeBuffer()], "회신.xlsx")]);
  assert.equal(reply.map.size, 2);
  assert.deepEqual(reply.unmatched.map((row) => [row.customerOrderNo, row.tracking, row.rowNumber, row.reason]), [
    ["", "000123", 2, "고객주문번호 비어있음"],
    ["C", "", 6, "운송장번호 비어있음"],
  ]);
  const { applyTracking, downloadUnmatchedExcel } = load("src/lib/excel/applyTrackingToOriginal.ts");
  const applied = applyTracking(original.headers, original.rows, reply.map, { fileName: "원본.xlsx", rowNumbers: original.rowNumbers });
  assert.equal(applied.unmatched.length, 1);
  assert.equal(applied.unmatched[0].source, "원본");
  assert.equal(applied.unmatched[0].rowNumber, 2);
  assert.equal(applied.updatedRows[0].운송장번호, "");
  assert.equal(applied.updatedRows[1].운송장번호, "000456");
  assert.equal(applied.updatedRows[2].운송장번호, "000789");
  const unmatched = [...applied.unmatched, ...reply.unmatched];
  assert.equal(unmatched.length, 3);
  const unmatchedReplyKeys = new Set(applied.unmatched.filter((row) => row.source === "회신" && reply.map.has(row.customerOrderNo)).map((row) => row.customerOrderNo));
  assert.equal(reply.map.size - unmatchedReplyKeys.size, 2);
  downloads = [];
  await downloadUnmatchedExcel(unmatched);
  const exported = new ExcelJS.Workbook();
  await exported.xlsx.load(await downloads[0].blob.arrayBuffer());
  const output = exported.worksheets[0];
  assert.equal(output.rowCount, 4);
  assert.equal(output.getCell("H2").value, "원본.xlsx");
  assert.equal(output.getCell("I2").value, 2);
  assert.match(output.getCell("J2").value, /원본 주문번호 비어있음/);
  assert.equal(output.getCell("F3").value, "000123");
  assert.equal(output.getCell("H3").value, "회신.xlsx");
  assert.equal(output.getCell("J3").value, "고객주문번호 비어있음");
});

test("reply without a customer order column retains every data row as unmatched", async () => {
  const source = new ExcelJS.Workbook();
  const sheet = source.addWorksheet("회신");
  sheet.addRow(["운송장번호", "받는분성명"]);
  sheet.addRow(["000123", "테스트"]);
  const { readCjReplyFiles } = load("src/lib/excel/readCJReply.ts");
  const reply = await readCjReplyFiles([new File([await source.xlsx.writeBuffer()], "번호컬럼없음.xlsx")]);
  assert.equal(reply.map.size, 0);
  assert.equal(reply.unmatched.length, 1);
  assert.equal(reply.unmatched[0].tracking, "000123");
  assert.equal(reply.unmatched[0].reason, "고객주문번호 컬럼 없음");
  assert.equal(reply.unmatched[0].rowNumber, 2);
});

test("customer order fallback survives CJ generation, reply matching and all-sheet export", async () => {
  const { getOriginalOrderKey } = load("src/lib/utils/orderKey.ts");
  const { buildCjGroupedRows } = load("src/lib/excel/writeCJUploads.ts");
  const { readExcelFile } = load("src/lib/excel/read.ts");
  const { applyTracking, downloadOriginalWithTracking } = load("src/lib/excel/applyTrackingToOriginal.ts");
  const headers = ["상품주문번호", "★쇼핑몰 주문번호★", "고객 주문번호", "품목명", "운송장번호"];
  const values = [
    ["P1", "S1", "C1", "감귤", ""],
    [" ", "S2", "C2", "감귤", ""],
    ["", " ", "000003", "감귤", ""],
    ["", "", "", "감귤", ""],
  ];
  const source = new ExcelJS.Workbook();
  source.addWorksheet("안내").addRow(["메모"]);
  const main = source.addWorksheet("원본");
  main.addRow(headers);
  values.forEach((row) => main.addRow(row));
  const detail = source.addWorksheet("상세");
  detail.addRow(["고객주문번호", "운송장번호"]);
  detail.addRow(["000003", ""]);
  const original = await readExcelFile(new File([await source.xlsx.writeBuffer()], "고객주문.xlsx"));
  assert.deepEqual(original.rows.map(getOriginalOrderKey), ["P1", "S2", "000003", ""]);
  assert.equal(getOriginalOrderKey({ 고객주문번호: { result: "000004" } }), "000004");
  const grouped = buildCjGroupedRows(original.headers, original.rows);
  assert.deepEqual(grouped.get("감귤").map((row) => row.상품주문번호), ["P1", "S2", "000003"]);
  const reply = new Map([["P1", ["001"]], ["S2", ["002"]], ["000003", ["003", "004"]]]);
  const applied = applyTracking(original.headers, original.rows, reply);
  assert.deepEqual(applied.updatedRows.map((row) => row.운송장번호), ["001", "002", "003", ""]);
  assert.equal(applied.updatedRows[2]["운송장번호(2)"], "004");
  assert.equal(applied.unmatched.length, 1);
  assert.match(applied.unmatched[0].reason, /고객주문번호/);
  downloads = [];
  await downloadOriginalWithTracking(applied.updatedHeaders, applied.updatedRows, "고객주문.xlsx", original.originalWorkbookBuffer);
  const exported = new ExcelJS.Workbook();
  await exported.xlsx.load(await downloads[0].blob.arrayBuffer());
  assert.equal(exported.getWorksheet("원본").getCell("E4").value, "003");
  assert.equal(exported.getWorksheet("원본").getCell("F4").value, "004");
  assert.equal(exported.getWorksheet("상세").getCell("B2").value, "003");
  assert.equal(exported.getWorksheet("상세").getCell("C2").value, "004");
});

test("workspace routes mixed CJ replies to separate originals and holds cross-source collisions", async () => {
  const { matchWorkspace } = load("src/lib/excel/matchWorkspace.ts");
  const makeJob = async (source, keys) => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("원본");
    const headers = source === "sabangnet"
      ? ["사방넷 주문번호", "쇼핑몰명", "상품약어", "상품명", "★쇼핑몰 주문번호★", "송장번호"]
      : ["상품주문번호", "품목명", "박스수량", "운송장번호"];
    sheet.addRow(headers);
    for (const key of keys) sheet.addRow(source === "sabangnet" ? [`S-${key}`, "몰", "감귤", "감귤", key, ""] : [key, "감귤", 1, ""]);
    const { readExcelFile } = load("src/lib/excel/read.ts");
    const parsed = await readExcelFile(new File([await workbook.xlsx.writeBuffer()], `${source}.xlsx`));
    return { createdAt: "today", originalFileName: `${source}.xlsx`, originalHeaders: parsed.headers, originalRows: parsed.rows, originalRowNumbers: parsed.rowNumbers, originalWorkbookBuffer: parsed.originalWorkbookBuffer };
  };
  const workspace = {
    id: "current", jobs: { sabangnet: await makeJob("sabangnet", ["S1", "BOTH"]), admin: await makeJob("admin", ["A1", "A2", "BOTH"]) },
    uploadedReplyFiles: [], replyTrackingByOrder: {},
  };
  const first = matchWorkspace(workspace, new Map([["S1", ["001"]], ["A1", ["002"]], ["BOTH", ["BAD"]], ["UNKNOWN", ["003"]]]));
  assert.equal(workspace.jobs.admin.originalRows[0].운송장번호, "");
  assert.equal(first.jobs.sabangnet.originalRows[0].송장번호, "001");
  assert.equal(first.jobs.admin.originalRows[0].운송장번호, "002");
  assert.equal(first.jobs.admin.originalRows[2].운송장번호, "");
  assert.equal(first.jobs.sabangnet.originalRows[1].송장번호, "");
  assert.equal(first.result.matchedCount, 2);
  assert.deepEqual(first.result.sources.admin, { matchedCount: 1, unmatchedCount: 2 });
  assert.ok(first.result.unmatched.some((row) => row.customerOrderNo === "BOTH" && row.reason.includes("보류")));
  assert.ok(first.result.unmatched.some((row) => row.customerOrderNo === "UNKNOWN"));
  const second = matchWorkspace(first, new Map([["A2", ["004", "005"]]]));
  assert.equal(second.result.matchedCount, 3);
  assert.equal(second.jobs.admin.originalRows[0].운송장번호, "002");
  assert.equal(second.jobs.admin.originalRows[1]["운송장번호(2)"], "005");
  assert.equal(second.result.sources.admin.unmatchedCount, 1);
  const { downloadOriginalWithTracking } = load("src/lib/excel/applyTrackingToOriginal.ts");
  downloads = [];
  for (const [source, job] of Object.entries(second.jobs)) {
    await downloadOriginalWithTracking(job.originalHeaders, job.originalRows, source + ".xlsx", job.originalWorkbookBuffer, job.replyTrackingByOrder);
  }
  assert.equal(downloads.length, 2);
  const sabang = new ExcelJS.Workbook();
  await sabang.xlsx.load(await downloads[0].blob.arrayBuffer());
  assert.equal(sabang.worksheets[0].getCell("F1").value, "001");
  assert.equal(sabang.worksheets[0].getCell("F2").value, "");
  const admin = new ExcelJS.Workbook();
  await admin.xlsx.load(await downloads[1].blob.arrayBuffer());
  assert.equal(admin.worksheets[0].getCell("D2").value, "002");
  assert.equal(admin.worksheets[0].getCell("D3").value, "004");
  assert.equal(admin.worksheets[0].getCell("E3").value, "005");
  assert.equal(admin.worksheets[0].getCell("D4").value, "");
});

test("workspace supports a single source, persists invalid replies, and rejects conflicting original values atomically", () => {
  const { matchWorkspace } = load("src/lib/excel/matchWorkspace.ts");
  const workspace = {
    id: "current", jobs: { admin: { createdAt: "today", originalFileName: "admin.xlsx", originalHeaders: ["상품주문번호", "운송장번호"], originalRows: [{ 상품주문번호: "A", 운송장번호: "OLD" }, { 상품주문번호: "B" }] } },
    uploadedReplyFiles: [], replyTrackingByOrder: {},
  };
  assert.throws(() => matchWorkspace(workspace, new Map([["A", ["NEW"]]])), /원본 운송장/);
  assert.equal(workspace.jobs.admin.originalRows[0].운송장번호, "OLD");
  const issue = { customerOrderNo: "", tracking: "123", source: "회신", reason: "고객주문번호 비어있음" };
  const first = matchWorkspace(workspace, new Map([["A", ["OLD"]]]), [issue]);
  const second = matchWorkspace(first, new Map([["B", ["002"]]]));
  assert.equal(second.result.matchedCount, 2);
  assert.deepEqual(second.replyIssues, [issue]);
  assert.equal(second.result.unmatched.length, 1);
});

test("original upload accepts any number of files and appends same-format jobs in selection order", async () => {
  const { readOriginalFiles } = load("src/lib/excel/readOriginals.ts");
  const { getOriginalLabel } = load("src/lib/utils/originalLabel.ts");
  const makeFile = async (name, key, headers = ["상품 주문번호", "품목명", "박스수량", "운송장번호"]) => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("원본");
    sheet.addRow(headers);
    sheet.addRow([key, "감귤", 1, ""]);
    return new File([await workbook.xlsx.writeBuffer()], name);
  };
  const files = await Promise.all([makeFile("임의이름.xlsx", "A"), makeFile("주문서.xlsx", "B"), makeFile("일반.xlsx", "C")]);
  const jobs = await readOriginalFiles(files);
  assert.deepEqual(Object.keys(jobs), ["original-1", "original-2", "original-3"]);
  assert.deepEqual(Object.values(jobs).map((job) => job.originalFileName), files.map((file) => file.name));
  assert.deepEqual(Object.keys(jobs).map((_, index) => getOriginalLabel(index)), ["첫 번째 엑셀", "두 번째 엑셀", "세 번째 엑셀"]);
  for (const job of Object.values(jobs)) assert.ok(job.originalWorkbookBuffer.byteLength > 0);
  assert.equal(getOriginalLabel(10), "11번째 엑셀");
  const fourth = await makeFile("추가.xlsx", "D");
  const extra = await readOriginalFiles([fourth], jobs);
  assert.deepEqual(Object.keys(extra), ["original-4"]);
  assert.equal(Object.keys(jobs).length, 3);
  assert.deepEqual(Object.keys(await readOriginalFiles([files[0]])), ["original-1"]);
  await assert.rejects(readOriginalFiles([files[0], files[0]]), /이미 선택하거나 업로드한/);
  await assert.rejects(readOriginalFiles([files[0]], jobs), /이미 선택하거나 업로드한/);
  const invalid = await makeFile("안내.xlsx", "Z", ["메모"]);
  await assert.rejects(readOriginalFiles([fourth, invalid], jobs), /품목명 또는 상품명/);
  assert.equal(Object.keys(jobs).length, 3);
  const empty = await makeFile("빈 주문.xlsx", "");
  await assert.rejects(readOriginalFiles([empty]), /주문번호를 찾지 못했습니다/);
});

test("three originals route mixed reply files independently and hold orders shared by all three", async () => {
  const { readOriginalFiles } = load("src/lib/excel/readOriginals.ts");
  const { readCjReplyFiles } = load("src/lib/excel/readCJReply.ts");
  const { matchWorkspace } = load("src/lib/excel/matchWorkspace.ts");
  const originalFiles = [];
  const replyFiles = [];
  for (let index = 1; index <= 3; index++) {
    const original = new ExcelJS.Workbook();
    const sheet = original.addWorksheet("원본");
    sheet.addRow(["상품주문번호", "품목명", "박스수량", "운송장번호"]);
    sheet.addRow([`A${index}`, "감귤", 1, ""]);
    sheet.addRow(["SHARED", "감귤", 1, ""]);
    originalFiles.push(new File([await original.xlsx.writeBuffer()], `원본${index}.xlsx`));
    const reply = new ExcelJS.Workbook();
    const replySheet = reply.addWorksheet("회신");
    replySheet.addRow(["고객주문번호", "운송장번호"]);
    replySheet.addRow([`A${index}`, `00${index}`]);
    replySheet.addRow(["SHARED", `99${index}`]);
    replyFiles.push(new File([await reply.xlsx.writeBuffer()], `회신${index}.xlsx`));
  }
  const jobs = await readOriginalFiles(originalFiles);
  const reply = await readCjReplyFiles(replyFiles);
  const workspace = { id: "current", jobs, uploadedReplyFiles: [], replyTrackingByOrder: {} };
  const matched = matchWorkspace(workspace, reply.map);
  assert.equal(matched.result.matchedCount, 3);
  assert.equal(matched.result.totalReplyCount, 4);
  for (let index = 1; index <= 3; index++) {
    const id = `original-${index}`;
    assert.equal(matched.jobs[id].originalRows[0].운송장번호, `00${index}`);
    assert.equal(matched.jobs[id].originalRows[1].운송장번호, "");
    assert.deepEqual(matched.result.sources[id], { matchedCount: 1, unmatchedCount: 1 });
  }
  assert.equal(matched.result.unmatched.filter((row) => row.source === "원본" && row.reason.includes("보류")).length, 3);
  assert.ok(matched.result.unmatched.some((row) => row.sourceFileName === "세 번째 엑셀 / 원본3.xlsx"));
  const { downloadOriginalWithTracking } = load("src/lib/excel/applyTrackingToOriginal.ts");
  downloads = [];
  for (const job of Object.values(matched.jobs)) {
    await downloadOriginalWithTracking(job.originalHeaders, job.originalRows, job.originalFileName, job.originalWorkbookBuffer, job.replyTrackingByOrder);
  }
  assert.equal(downloads.length, 3);
  for (let index = 0; index < downloads.length; index++) {
    const exported = new ExcelJS.Workbook();
    await exported.xlsx.load(await downloads[index].blob.arrayBuffer());
    assert.equal(exported.worksheets[0].getCell("D2").value, `00${index + 1}`);
    assert.equal(exported.worksheets[0].getCell("D3").value, "");
  }
  const restored = matchWorkspace(structuredClone(matched), new Map());
  assert.deepEqual(Object.keys(restored.jobs), Object.keys(jobs));
  assert.equal(restored.result.matchedCount, 3);
});
