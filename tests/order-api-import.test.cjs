/* eslint-disable @typescript-eslint/no-require-imports */
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const test = require("node:test");
const ts = require("typescript");
const ExcelJS = require("exceljs");

// 프로젝트 TypeScript를 그대로 불러와 검증한다 (테스트 런타임 의존성 추가 없음).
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

const ENV_KEYS = [
  "SABANGNET_CLIENT_ID", "SABANGNET_CLIENT_SECRET", "SABANGNET_SERVICE_CODE",
  "SABANGNET_API_BASE_URL", "SABANGNET_ADAPTER_CONFIRMED",
  "SUPLIN_API_URL", "SUPLIN_API_KEY", "SUPLIN_ADAPTER_CONFIRMED",
  "CJ_API_URL", "CJ_API_KEY", "CJ_ADAPTER_CONFIRMED",
];

const withEnv = async (values, run) => {
  const saved = Object.fromEntries(ENV_KEYS.map((key) => [key, process.env[key]]));
  try {
    for (const key of ENV_KEYS) delete process.env[key];
    for (const [key, value] of Object.entries(values ?? {})) process.env[key] = value;
    return await run();
  } finally {
    for (const key of ENV_KEYS) {
      if (saved[key] === undefined) delete process.env[key];
      else process.env[key] = saved[key];
    }
  }
};

const { getOriginalOrderKey } = load("src/lib/utils/orderKey.ts");
const { mapRecordsToSheet } = load("src/lib/orders/mapping.ts");
const { mergeApiRows, getApiRowSignature } = load("src/lib/orders/dedupe.ts");
const { fetchOrdersForSites, listSiteEntries } = load("src/lib/orders/sites/registry.ts");
const { ApiNotConfiguredError } = load("src/lib/orders/errors.ts");
const { validateOrderQuery, isIsoDate } = load("src/lib/orders/query.ts");
const { SITE_CATALOG } = load("src/lib/orders/sites/catalog.ts");
const { SABANGNET_FIELDS } = load("src/lib/orders/sites/sabangnet.ts");
const { collectAllPages } = load("src/lib/orders/mapping.ts");
const { buildApiJobs } = load("src/lib/excel/fromApiOrders.ts");
const { applyCjReplies } = load("src/lib/orders/applyCjReplies.ts");
const { parseCjReplyRecords } = load("src/lib/orders/cj.ts");

const SABANGNET_HEADERS = SITE_CATALOG.find((site) => site.id === "sabangnet").headers;
const SUPLIN_HEADERS = SITE_CATALOG.find((site) => site.id === "suplin").headers;

test("API JSON maps to the same 한프 rows and missing values name the site", () => {
  const records = [
    {
      productOrderNo: "P1", mallOrderNo: "M1", customerOrderNo: "C1",
      상품약어: "타이벡_5kg", 상품명: "고당도 타이벡 감귤 5KG", 수량: 2,
      쇼핑몰명: "카카오톡선물하기", 수취인명: "홍길동", 수취인전화번호1: "010-1111-2222",
      수취인우편번호: "63001", 수취인주소: "제주특별자치도 제주시 애월읍 1", 배송메시지: "문 앞",
    },
    { mallOrderNo: "M2", 상품약어: "황금향_2kg", 수량: "1" },
    { customerOrderNo: "C3", 상품약어: "노지_10kg", 수량: 3 },
    { 상품약어: "주문번호없음", 수량: 1 },
    { productOrderNo: "P5", 수량: 1 },
  ];

  // 주문번호 세 후보를 모두 가진 열 구성에서는 상품주문번호가 우선한다.
  const priorityHeaders = ["상품주문번호", "★쇼핑몰 주문번호★", "고객주문번호", "상품명", "상품약어", "수량"];
  const prioritySheet = mapRecordsToSheet({
    siteLabel: "사방넷",
    headers: priorityHeaders,
    records,
    fields: SABANGNET_FIELDS,
  });
  assert.deepEqual(prioritySheet.rows.map(getOriginalOrderKey), ["P1", "M2", "C3"]);
  assert.deepEqual(prioritySheet.rowNumbers, [2, 3, 4]);
  assert.equal(prioritySheet.rows[0]["상품명"], "고당도 타이벡 감귤 5KG");

  const sheet = mapRecordsToSheet({
    siteLabel: "사방넷",
    headers: SABANGNET_HEADERS,
    records,
    fields: SABANGNET_FIELDS,
  });

  assert.deepEqual(sheet.headers, [...SABANGNET_HEADERS]);
  assert.equal(sheet.rows.length, 3);
  // 사방넷 열 구성에는 상품주문번호가 없으므로 ★쇼핑몰 주문번호★ → 고객주문번호 순으로 쓴다.
  assert.deepEqual(sheet.rows.map(getOriginalOrderKey), ["M1", "M2", "C3"]);
  // 원본 엑셀과 같은 행 구조: 모든 열이 키로 존재하고 값은 문자열
  assert.deepEqual(Object.keys(sheet.rows[0]), [...SABANGNET_HEADERS]);
  assert.equal(sheet.rows[0]["상품명"], "고당도 타이벡 감귤 5KG");
  assert.equal(sheet.rows[0]["수량"], "2");
  assert.equal(sheet.rows[0]["받는분성명"], "홍길동");
  assert.equal(sheet.rows[0]["받는분주소"], "제주특별자치도 제주시 애월읍 1");
  assert.equal(sheet.rows[1]["받는분주소"], "");
  // 1행은 헤더이므로 데이터는 2행부터
  assert.deepEqual(sheet.rowNumbers, [2, 3, 4]);

  // 필수 값 누락은 사이트명과 사유를 남긴다.
  assert.deepEqual(sheet.warnings.length, 2);
  assert.match(sheet.warnings[0], /사방넷/);
  assert.match(sheet.warnings[0], /주문번호/);
  assert.match(sheet.warnings[1], /사방넷/);
  assert.match(sheet.warnings[1], /주문번호/);

  // 주문번호는 있어도 품목이 없으면 사유에 주문번호를 남긴다.
  assert.throws(
    () => mapRecordsToSheet({ siteLabel: "수플린", headers: ["상품주문번호", "품목명"], records: [{ 상품주문번호: "P9" }], fields: SABANGNET_FIELDS }),
    /수플린.*P9/,
  );

  // 한 행도 못 쓰면 사이트명을 포함한 오류
  assert.throws(
    () => mapRecordsToSheet({ siteLabel: "사방넷", headers: SABANGNET_HEADERS, records: [{ 상품약어: "x" }], fields: SABANGNET_FIELDS }),
    /사방넷/,
  );
  assert.throws(
    () => mapRecordsToSheet({ siteLabel: "수플린", headers: [], records: [], fields: SABANGNET_FIELDS }),
    /수플린/,
  );
});

test("order number priority follows 상품주문번호 → ★쇼핑몰 주문번호★ → 고객주문번호", () => {
  assert.equal(getOriginalOrderKey({ 상품주문번호: "A", "★쇼핑몰 주문번호★": "B", 고객주문번호: "C" }), "A");
  assert.equal(getOriginalOrderKey({ 상품주문번호: " ", "★쇼핑몰 주문번호★": "B", 고객주문번호: "C" }), "B");
  assert.equal(getOriginalOrderKey({ 상품주문번호: "", "★쇼핑몰 주문번호★": "", 고객주문번호: "C" }), "C");
  assert.equal(getOriginalOrderKey({ 고객주문번호: "C" }), "C");
  assert.equal(getOriginalOrderKey({ 품목명: "번호 없음" }), "");
});

test("re-querying the same period updates rows instead of duplicating them", () => {
  const rows = [
    { 상품주문번호: "O1", 품목명: "노지감귤 5kg", 수량: "1" },
    { 상품주문번호: "O1", 품목명: "황금향 2kg", 수량: "2" },
    { 상품주문번호: "O2", 품목명: "노지감귤 10kg", 수량: "1" },
  ];

  // 한 주문에 상품이 여러 개면 상품 행은 각각 유지된다.
  const first = mergeApiRows([], rows);
  assert.deepEqual(first, { added: 3, updated: 0, skipped: 0, rows: rows.map((row) => ({ ...row })) });

  // 같은 기간을 다시 조회해도 행이 늘지 않는다.
  const second = mergeApiRows(first.rows, rows);
  assert.equal(second.rows.length, 3);
  assert.deepEqual({ added: second.added, updated: second.updated }, { added: 0, updated: 3 });

  // 수량이 바뀌면 새 행이 아니라 기존 행을 갱신하고, 기존에만 있던 열(운송장 등)은 보존한다.
  const tracked = second.rows.map((row, index) => (index === 0 ? { ...row, 운송장번호: "0001" } : row));
  const third = mergeApiRows(tracked, [{ 상품주문번호: "O1", 품목명: "노지감귤 5kg", 수량: "5" }]);
  assert.equal(third.rows.length, 3);
  assert.equal(third.updated, 1);
  assert.equal(third.rows[0]["수량"], "5");
  assert.equal(third.rows[0]["운송장번호"], "0001");

  // 주문번호가 없으면 중복 판정 자체가 불가능하므로 버린다.
  assert.equal(mergeApiRows([], [{ 품목명: "번호 없음" }]).skipped, 1);
  assert.equal(getApiRowSignature({ 상품주문번호: "O1", 품목명: "A", 수량: "1" }), getApiRowSignature({ 상품주문번호: "O1", 품목명: "A", 수량: "9" }));
});

test("a failing site does not remove another site's result", async () => {
  const okResult = {
    site: "suplin", fileName: "suplin_API주문_20261209.xlsx",
    headers: [...SUPLIN_HEADERS], rows: [{ 상품주문번호: "S1", 품목명: "감귤", 수량: "1" }],
    rowNumbers: [2], warnings: [],
  };
  const adapters = {
    sabangnet: { envKeys: [], isConfigured: () => true, fetchOrders: async () => { throw new Error("사방넷 응답 오류"); } },
    suplin: { envKeys: [], isConfigured: () => true, fetchOrders: async () => okResult },
  };

  const results = await fetchOrdersForSites({ sites: ["sabangnet", "suplin"], from: "2026-12-09", to: "2026-12-09" }, adapters);
  assert.deepEqual(results.map((item) => item.site), ["sabangnet", "suplin"]);
  assert.equal(results[0].status, "error");
  assert.equal(results[0].count, 0);
  assert.match(results[0].error, /사방넷 응답 오류/);
  assert.equal(results[1].status, "ok");
  assert.equal(results[1].count, 1);
  assert.deepEqual(results[1].rows, okResult.rows);

  const notConfigured = await fetchOrdersForSites({ sites: ["suplin"], from: "2026-12-09", to: "2026-12-09" }, {
    suplin: { envKeys: ["SUPLIN_API_KEY"], isConfigured: () => false, fetchOrders: async () => { throw new ApiNotConfiguredError("수플린", ["SUPLIN_API_KEY"]); } },
  });
  assert.equal(notConfigured[0].status, "not_configured");
  assert.match(notConfigured[0].error, /SUPLIN_API_KEY/);
});

test("unconfigured sites report not_configured and manual upload keeps working", async () => {
  await withEnv({}, async () => {
    const results = await fetchOrdersForSites({ sites: ["sabangnet", "suplin"], from: "2026-12-09", to: "2026-12-09" });
    assert.deepEqual(results.map((item) => item.status), ["not_configured", "not_configured"]);
    for (const result of results) {
      assert.match(result.error, /환경변수/);
      assert.equal(result.rows, undefined);
    }
    const entries = listSiteEntries();
    assert.deepEqual(entries.map((entry) => [entry.id, entry.configured]), [["sabangnet", false], ["suplin", false]]);

    // 미설정 응답으로는 원본 작업이 만들어지지 않는다.
    const { jobs, reports } = await buildApiJobs(results, {}, { from: "2026-12-09", to: "2026-12-09" });
    assert.deepEqual(Object.keys(jobs), []);
    assert.deepEqual(reports.map((report) => report.status), ["not_configured", "not_configured"]);

    // 수동 업로드 경로는 그대로 동작한다.
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("수플린");
    sheet.addRow([...SUPLIN_HEADERS]);
    sheet.addRow(["2026-12-09 09:00:00", "S1", "C1", "노지감귤 5kg", "2", "홍길동", "010-1111-2222", "63001", "제주시", "", "홍길동", "010-1111-2222", "63001", "제주시"]);
    const { readOriginalFiles } = load("src/lib/excel/readOriginals.ts");
    const jobsFromFile = await readOriginalFiles([new File([await workbook.xlsx.writeBuffer()], "수플린_주문.xlsx")]);
    assert.equal(jobsFromFile["original-1"].originalRows.length, 1);
    assert.equal(jobsFromFile["original-1"].orderApi, undefined);
  });
});

test("sabangnet API 3.0 needs OAuth config, a fixed IP server, and a confirmed spec", async () => {
  // 미설정 → not_configured
  await withEnv({}, async () => {
    const [result] = await fetchOrdersForSites({ sites: ["sabangnet"], from: "2026-12-09", to: "2026-12-09" });
    assert.equal(result.status, "not_configured");
  });

  // 인증정보는 있으나 스펙 미확정 → 실제 호출 없이 사유만 돌려준다.
  await withEnv({
    SABANGNET_CLIENT_ID: "client-id-value",
    SABANGNET_CLIENT_SECRET: "super-secret-value",
    SABANGNET_SERVICE_CODE: "mw000001",
    SABANGNET_API_BASE_URL: "https://sandbox.invalid",
  }, async () => {
    const [result] = await fetchOrdersForSites({ sites: ["sabangnet"], from: "2026-12-09", to: "2026-12-09" });
    assert.equal(result.status, "error");
    assert.match(result.error, /사방넷/);
    assert.match(result.error, /스펙/);
    // 비밀값은 오류 메시지에 남기지 않는다.
    assert.doesNotMatch(result.error, /super-secret-value/);
    assert.equal(result.rows, undefined);
  });
});

test("CJ reply API records match readCJReply output so the existing matcher is reused", async () => {
  const records = parseCjReplyRecords({
    data: [
      { 고객주문번호: "S1", 운송장번호: "111122223333" },
      { 고객주문번호: "S1", 운송장번호: "111122223333" },
      { 고객주문번호: "S2", invoiceNo: "444455556666" },
      { 고객주문번호: "", 운송장번호: "999" },
      { 고객주문번호: "S3", 운송장번호: "" },
    ],
  });
  assert.deepEqual(records, [
    { key: "S1", tracking: "111122223333" },
    { key: "S1", tracking: "111122223333" },
    { key: "S2", tracking: "444455556666" },
  ]);

  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("회신");
  sheet.addRow(["고객주문번호", "운송장번호"]);
  sheet.addRow(["S1", "111122223333"]);
  sheet.addRow(["S1", "111122223333"]);
  sheet.addRow(["S2", "444455556666"]);
  const { readCjReplyFiles } = load("src/lib/excel/readCJReply.ts");
  const { map } = await readCjReplyFiles([new File([await workbook.xlsx.writeBuffer()], "회신.xlsx")]);
  const workspace = { id: "current", jobs: {}, uploadedReplyFiles: [], replyTrackingByOrder: {} };
  assert.deepEqual(
    Object.entries(applyCjReplies(workspace, records).replyTrackingByOrder),
    Array.from(map),
  );
});

const CJ_UPLOAD_HEADERS = load("src/lib/constants/excel.ts").CJ_UPLOAD_HEADERS;
const gridOf = (worksheet) => Array.from({ length: worksheet.rowCount }, (_, index) => {
  const values = worksheet.getRow(index + 1).values;
  return values.slice(values[0] === undefined ? 1 : 0).map((value) => (value == null ? "" : String(value)));
});

/**
 * API 경로로 만든 원본과 수동 업로드 원본이 2~4단계에서 완전히 같은 결과를 내는지 확인한다.
 * (CJ 열 순서·시트 구성·최종 엑셀 반영 결과 불변 조건)
 */
const assertSamePipeline = async ({ site, headers, rows, replies }) => {
  const { readOriginalFiles } = load("src/lib/excel/readOriginals.ts");
  const { buildCjGroupedRows, downloadCjUploadsSingle } = load("src/lib/excel/writeCJUploads.ts");
  const { matchWorkspace } = load("src/lib/excel/matchWorkspace.ts");
  const { readCjReplyFiles } = load("src/lib/excel/readCJReply.ts");
  const { downloadOriginalWithTracking } = load("src/lib/excel/applyTrackingToOriginal.ts");

  // 1) 수동 업로드 경로
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("주문");
  sheet.addRow([...headers]);
  for (const row of rows) sheet.addRow(headers.map((header) => String(row[header] ?? "")));
  const manualJobs = await readOriginalFiles([new File([await workbook.xlsx.writeBuffer()], `${site}_수동.xlsx`)]);
  const manualWorkspace = { id: "current", jobs: manualJobs, uploadedReplyFiles: [], replyTrackingByOrder: {} };

  // 2) API 경로
  const response = {
    site, label: site === "suplin" ? "수플린" : "사방넷", status: "ok", count: rows.length,
    fileName: `${site}_API주문_20261209.xlsx`, headers: [...headers],
    rows: rows.map((row) => Object.fromEntries(headers.map((header) => [header, String(row[header] ?? "")]))), rowNumbers: rows.map((_, index) => index + 2), warnings: [],
  };
  const apiBuilt = await buildApiJobs([response], {}, { from: "2026-12-09", to: "2026-12-09" });
  assert.deepEqual(Object.keys(apiBuilt.jobs), [`api-${site}`]);
  const apiJob = apiBuilt.jobs[`api-${site}`];
  assert.ok(apiJob.originalWorkbookBuffer);
  assert.equal(apiJob.orderApi.replyStatus, "waiting");
  assert.deepEqual(apiJob.originalRows, Object.values(manualJobs)[0].originalRows);

  // 3) 2단계: CJ 통합 엑셀 열 순서·값·시트 구성이 동일
  const cjGrids = [];
  for (const job of [Object.values(manualJobs)[0], apiJob]) {
    const groups = buildCjGroupedRows(job.originalHeaders, job.originalRows);
    downloads = [];
    await downloadCjUploadsSingle(groups, job.originalFileName);
    const result = new ExcelJS.Workbook();
    await result.xlsx.load(await downloads[0].blob.arrayBuffer());
    const worksheets = result.worksheets;
    assert.deepEqual(worksheets.map((item) => item.name), ["Sheet1"]);
    const grid = gridOf(worksheets[0]);
    assert.deepEqual(grid[0], [...CJ_UPLOAD_HEADERS]);
    cjGrids.push(grid);
  }
  assert.deepEqual(cjGrids[0], cjGrids[1]);

  // 4) 3~4단계: 회신(PDF) 반영 결과가 동일
  const replyWorkbook = new ExcelJS.Workbook();
  const replySheet = replyWorkbook.addWorksheet("회신");
  replySheet.addRow(["고객주문번호", "운송장번호"]);
  for (const reply of replies) replySheet.addRow([reply.key, reply.tracking]);
  const { map } = await readCjReplyFiles([new File([await replyWorkbook.xlsx.writeBuffer()], "회신.xlsx")]);

  const finalGrids = [];
  for (const workspace of [manualWorkspace, { id: "current", jobs: apiBuilt.jobs, uploadedReplyFiles: [], replyTrackingByOrder: {} }]) {
    const matched = workspace === manualWorkspace
      ? matchWorkspace(workspace, map)
      : applyCjReplies(workspace, replies);
    const job = Object.values(matched.jobs)[0];
    assert.equal(matched.result.matchedCount, replies.length);
    downloads = [];
    await downloadOriginalWithTracking(job.originalHeaders, job.originalRows, job.originalFileName, job.originalWorkbookBuffer, job.replyTrackingByOrder, job.suplinSheetName);
    const result = new ExcelJS.Workbook();
    await result.xlsx.load(await downloads[0].blob.arrayBuffer());
    assert.match(downloads[0].name, /_운송장번호_반영완료_\d+건\.xlsx$/);
    finalGrids.push({ sheets: result.worksheets.map((item) => item.name), grid: gridOf(result.worksheets[0]) });
  }
  assert.deepEqual(finalGrids[0].sheets, finalGrids[1].sheets);
  assert.deepEqual(finalGrids[0].grid, finalGrids[1].grid);
  for (const { grid } of finalGrids) {
    assert.ok(grid.flat().includes(replies[0].tracking), "최종 엑셀에 회신 운송장이 반영되어야 한다");
  }
};

test("API import and manual upload produce the same CJ and final output (수플린)", async () => {
  const rows = [
    { 주문일시: "2026-12-09 09:00:00", 상품주문번호: "S-1", 고객주문번호: "C-1", 품목명: "노지감귤 5kg", 수량: "2", 받는분성명: "홍길동", 받는분전화번호: "010-1111-2222", 받는분우편번호: "63001", 받는분주소: "제주특별자치도 제주시 애월읍 1", 배송메세지: "문 앞", 주문자: "홍길동", 주문자전화번호1: "010-1111-2222", 주문자우편번호: "63001", 주문자주소: "제주시" },
    { 주문일시: "2026-12-09 09:05:00", 상품주문번호: "S-1", 고객주문번호: "C-1", 품목명: "황금향 2kg", 수량: "1", 받는분성명: "홍길동", 받는분전화번호: "010-1111-2222", 받는분우편번호: "63001", 받는분주소: "제주특별자치도 제주시 애월읍 1", 배송메세지: "문 앞", 주문자: "홍길동", 주문자전화번호1: "010-1111-2222", 주문자우편번호: "63001", 주문자주소: "제주시" },
    { 주문일시: "2026-12-09 10:00:00", 상품주문번호: "S-2", 고객주문번호: "C-2", 품목명: "노지감귤 10kg", 수량: "1", 받는분성명: "김철수", 받는분전화번호: "010-3333-4444", 받는분우편번호: "06236", 받는분주소: "서울특별시 강남구 2", 배송메세지: "", 주문자: "김철수", 주문자전화번호1: "010-3333-4444", 주문자우편번호: "06236", 주문자주소: "서울" },
  ];
  await assertSamePipeline({
    site: "suplin", headers: SUPLIN_HEADERS, rows,
    replies: [{ key: "S-1", tracking: "111122223333" }, { key: "S-2", tracking: "444455556666" }],
  });
});

test("API import and manual upload produce the same CJ and final output (사방넷)", async () => {
  const rows = [
    { 주문일시: "2026-12-09 09:00:00", "사방넷 주문번호": "A-1", 쇼핑몰명: "카카오톡선물하기", 상품약어: "타이벡_5kg", 상품명: "고당도 타이벡 감귤 5KG", "★쇼핑몰 주문번호★": "M-1", 고객주문번호: "C-1", 수량: "2", 받는분성명: "홍길동", 받는분전화번호: "010-1111-2222", 받는분우편번호: "63001", 받는분주소: "제주특별자치도 제주시 애월읍 1", 배송메세지: "문 앞", 주문자: "홍길동", 주문자전화번호1: "010-1111-2222", 주문자우편번호: "63001", 주문자주소: "제주시" },
    { 주문일시: "2026-12-09 09:05:00", "사방넷 주문번호": "A-1", 쇼핑몰명: "카카오톡선물하기", 상품약어: "황금향_2kg", 상품명: "제주 황금향 2KG", "★쇼핑몰 주문번호★": "M-1", 고객주문번호: "C-1", 수량: "1", 받는분성명: "홍길동", 받는분전화번호: "010-1111-2222", 받는분우편번호: "63001", 받는분주소: "제주특별자치도 제주시 애월읍 1", 배송메세지: "문 앞", 주문자: "홍길동", 주문자전화번호1: "010-1111-2222", 주문자우편번호: "63001", 주문자주소: "제주시" },
    { 주문일시: "2026-12-09 10:00:00", "사방넷 주문번호": "A-2", 쇼핑몰명: "스마트스토어", 상품약어: "노지_10kg", 상품명: "노지 감귤 10KG", "★쇼핑몰 주문번호★": "M-2", 고객주문번호: "C-2", 수량: "1", 받는분성명: "김철수", 받는분전화번호: "010-3333-4444", 받는분우편번호: "06236", 받는분주소: "서울특별시 강남구 2", 배송메세지: "", 주문자: "김철수", 주문자전화번호1: "010-3333-4444", 주문자우편번호: "06236", 주문자주소: "서울" },
  ];
  await assertSamePipeline({
    site: "sabangnet", headers: SABANGNET_HEADERS, rows,
    replies: [{ key: "M-1", tracking: "111122223333" }, { key: "M-2", tracking: "444455556666" }],
  });
});

test("importing the same period twice keeps one original job and one row per product", async () => {
  const rows = [
    { 상품주문번호: "S-1", 고객주문번호: "C-1", 품목명: "노지감귤 5kg", 수량: "2" },
    { 상품주문번호: "S-1", 고객주문번호: "C-1", 품목명: "황금향 2kg", 수량: "1" },
  ];
  const response = {
    site: "suplin", label: "수플린", status: "ok", count: 2, fileName: "suplin_API주문_20261209.xlsx",
    headers: [...SUPLIN_HEADERS], rows, rowNumbers: [2, 3], warnings: [],
  };

  const first = await buildApiJobs([response], {}, { from: "2026-12-09", to: "2026-12-09" });
  const second = await buildApiJobs([response], first.jobs, { from: "2026-12-09", to: "2026-12-10" });
  assert.deepEqual(Object.keys(second.jobs), ["api-suplin"]);
  assert.equal(second.jobs["api-suplin"].originalRows.length, 2);
  assert.deepEqual(second.reports[0].added, 0);
  assert.equal(second.reports[0].updated, 2);
  // 처음 가져온 기간은 유지한다.
  assert.equal(second.jobs["api-suplin"].orderApi.from, "2026-12-09");
  assert.equal(second.jobs["api-suplin"].orderApi.replyStatus, "waiting");

  // 다른 원본과 겹치면 지우지 않고 경고만 남긴다.
  const manualJob = { createdAt: "2026-12-09T00:00:00.000Z", originalFileName: "수동.xlsx", originalHeaders: [...SUPLIN_HEADERS], originalRows: [{ ...rows[0] }] };
  const third = await buildApiJobs([response], { "original-1": manualJob }, { from: "2026-12-09", to: "2026-12-09" });
  assert.equal(third.jobs["api-suplin"].originalRows.length, 2);
  assert.equal(third.jobs["original-1"].originalRows.length, 1);
  assert.match(third.reports[0].warnings.join("\n"), /다른 원본\(수동\.xlsx\)/);
});

test("pagination follows every page and stops at the guard", async () => {
  const seen = [];
  const collected = await collectAllPages(async (page) => {
    seen.push(page);
    return { records: [`p${page}`], hasNext: page < 3 };
  });
  assert.deepEqual(seen, [1, 2, 3]);
  assert.deepEqual(collected, { records: ["p1", "p2", "p3"], pages: 3, truncated: false });

  const capped = await collectAllPages(async (page) => ({ records: [page], hasNext: true }), { maxPages: 2 });
  assert.equal(capped.pages, 2);
  assert.equal(capped.truncated, true);
  assert.deepEqual(capped.records, [1, 2]);
});

test("order query validation rejects bad dates and unknown sites", () => {
  assert.equal(isIsoDate("2026-12-09"), true);
  assert.equal(isIsoDate("2026-02-30"), false);
  assert.equal(isIsoDate("2026-12-9"), false);

  assert.deepEqual(validateOrderQuery({ sites: ["sabangnet", "sabangnet"], from: "2026-12-09", to: "2026-12-09" }), {
    ok: true, sites: ["sabangnet"], from: "2026-12-09", to: "2026-12-09",
  });
  assert.match(validateOrderQuery({ sites: [], from: "2026-12-09", to: "2026-12-09" }).error, /사이트/);
  assert.match(validateOrderQuery({ sites: ["coupang"], from: "2026-12-09", to: "2026-12-09" }).error, /알 수 없는 사이트/);
  assert.match(validateOrderQuery({ sites: ["sabangnet"], from: "2026-12-10", to: "2026-12-09" }).error, /늦습니다/);
  assert.match(validateOrderQuery({ sites: ["sabangnet"], from: "2026-12-09", to: "오늘" }).error, /YYYY-MM-DD/);
});

test("secrets stay in server env and .env.example lists names only", () => {
  const example = fs.readFileSync(path.join(__dirname, "..", ".env.example"), "utf8");
  for (const key of ["SABANGNET_CLIENT_ID", "SABANGNET_CLIENT_SECRET", "SABANGNET_SERVICE_CODE", "SUPLIN_API_URL", "SUPLIN_API_KEY", "CJ_API_URL", "CJ_API_KEY"]) {
    assert.match(example, new RegExp(`^${key}=$`, "m"));
  }
  // 값이 채워진 환경변수 줄이 없어야 한다.
  assert.doesNotMatch(example, /^[A-Z_]+=.+$/m);

  const page = fs.readFileSync(path.join(__dirname, "..", "src", "app", "page.tsx"), "utf8");
  // 화면 코드는 서버 환경변수를 직접 읽지 않는다.
  assert.doesNotMatch(page, /process\.env/);
  const readme = fs.readFileSync(path.join(__dirname, "..", "README.md"), "utf8");
  assert.match(readme, /고정 IPv4/);
  assert.match(readme, /5만 원/);
  assert.match(readme, /API 3\.0/);
  // 사방넷 1.0의 XML 공개 URL 방식은 쓰지 않는다.
  const sources = fs.readdirSync(path.join(__dirname, "..", "src", "lib", "orders"), { recursive: true })
    .filter((name) => String(name).endsWith(".ts"))
    .map((name) => fs.readFileSync(path.join(__dirname, "..", "src", "lib", "orders", String(name)), "utf8"));
  assert.equal(sources.some((source) => /xml_url=|registerTempXml/.test(source)), false);
});
