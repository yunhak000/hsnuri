import type ExcelJS from "exceljs";
import JSZip from "jszip";

const main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const attr = (value: string) => value.replace(/&/g, "&amp;").replace(/</g, "&lt;")
  .replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/\n/g, "&#10;").replace(/\r/g, "&#13;").replace(/\t/g, "&#9;");
const relationship = (type: string, target: string, id = "rId1") =>
  `<Relationship Id="${id}" Type="${rel}/${type}" Target="${target}"/>`;
const relationships = (content: string) =>
  `${xml}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${content}</Relationships>`;

export type PivotValue = string | number;
export type PivotSource = {
  headers: string[];
  data: PivotValue[][];
  alias: number;
  product: number;
  quantity: number;
};

const valueXml = (value: PivotValue) => value === "" ? "<m/>" :
  typeof value === "number" ? `<n v="${value}"/>` : `<s v="${attr(value)}"/>`;

// ExcelJS가 지원하지 않는 피벗 정의와 캐시를 새 통합 문서에 연결한다. 2026-12-28 by yunhak
export async function addOrderPivot(book: ExcelJS.Workbook, sheet: ExcelJS.Worksheet,
  source: ExcelJS.Worksheet, input: PivotSource) {
  const { headers, data, alias, product, quantity } = input;
  const axes = [alias, product];
  const subtotal = new Map<string, Map<string, number>>();
  const dictionaries = headers.map(() => new Map<string, { label: string; index: number }>());
  const axisItem = (column: number, value: PivotValue) => {
    const dict = dictionaries[column];
    const label = String(value);
    const key = label.toLowerCase();
    const existing = dict.get(key);
    if (existing) return existing;
    const item = { label, index: dict.size };
    dict.set(key, item);
    return item;
  };
  for (const row of data) {
    const key = axisItem(alias, row[alias]).label;
    const name = axisItem(product, row[product]).label;
    const products = subtotal.get(key) ?? new Map<string, number>();
    products.set(name, (products.get(name) ?? 0) + Number(row[quantity]));
    subtotal.set(key, products);
  }

  sheet.columns = [{ width: 82 }, { width: 18 }];
  sheet.views = [{ state: "frozen", ySplit: 3 }];
  const line = (label: string, count: string | number, color?: string) => {
    const row = sheet.addRow([label || "(비어 있음)", count]);
    row.height = color ? 24 : Math.max(22, Math.ceil(label.length / 38) * 18);
    row.getCell(1).alignment = { indent: color ? 0 : 2, wrapText: true, vertical: "middle" };
    row.getCell(2).numFmt = "#,##0";
    row.eachCell(cell => {
      cell.font = { name: "맑은 고딕", size: 10, bold: !!color, color: { argb: "FF173A37" } };
      if (color) cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: color } };
    });
  };
  sheet.getRow(2).height = 6;
  line("행 레이블", "합계 : 출고 박스", "FFBCE5DA");
  const items: string[] = [];
  let total = 0;
  for (const [key, products] of subtotal) {
    const sum = [...products.values()].reduce((a, b) => a + b, 0);
    total += sum;
    line(key, "", "FFE5F3EF");
    items.push(`<i><x v="${axisItem(alias, key).index}"/></i>`);
    for (const [name, count] of products) {
      line(name, count);
      items.push(`<i r="1"><x v="${axisItem(product, name).index}"/></i>`);
    }
  }
  line("총합계", total, "FFBCE5DA");
  items.push('<i t="grand"><x/></i>');

  const fields = headers.map((name, i) => {
    const values = [...dictionaries[i].values()].map(item => item.label);
    const numbers = data.map(row => row[i]).filter((v): v is number => typeof v === "number");
    const blank = data.some(row => row[i] === "");
    const strings = data.some(row => typeof row[i] === "string" && row[i] !== "");
    const flags = [blank ? 'containsBlank="1"' : "", strings ? "" : 'containsString="0"',
      numbers.length ? 'containsNumber="1"' : "", numbers.length && strings ? 'containsMixedTypes="1"' : "",
      numbers.length && !strings && !blank ? 'containsSemiMixedTypes="0"' : "",
      numbers.length && numbers.every(Number.isInteger) ? 'containsInteger="1"' : ""].filter(Boolean).join(" ");
    const shared = axes.includes(i)
      ? `<sharedItems ${flags} count="${values.length}">${values.map(valueXml).join("")}</sharedItems>`
      : `<sharedItems ${flags}/>`;
    return `<cacheField name="${attr(name)}">${shared}</cacheField>`;
  });
  const records = data.map(row => "<r>" + row.map((v, i) => axes.includes(i)
    ? `<x v="${axisItem(i, v).index}"/>` : valueXml(v)).join("") + "</r>");
  const pivots = headers.map((_, i) => {
    if (!axes.includes(i)) return `<pivotField showAll="0"${i === quantity ? ' dataField="1"' : ""}/>`;
    const entries = [...dictionaries[i].values()].map(item => `<item x="${item.index}"/>`);
    return `<pivotField axis="axisRow" defaultSubtotal="0" showAll="0"><items count="${entries.length}">${entries.join("")}</items></pivotField>`;
  });
  const zip = await JSZip.loadAsync(await book.xlsx.writeBuffer());
  const insert = async (path: string, tag: string, fragment: string) => {
    const original = await zip.file(path)?.async("string");
    if (!original?.includes(tag)) throw new Error(`피벗 연결 오류 (${path})`);
    zip.file(path, original.replace(tag, fragment + tag));
  };
  const cache = "pivotCache/pivotCacheDefinition1.xml";
  const table = "pivotTables/pivotTable1.xml";
  const rows = "pivotCache/pivotCacheRecords1.xml";
  await insert("[Content_Types].xml", "</Types>", [[cache, "pivotCacheDefinition"], [table, "pivotTable"], [rows, "pivotCacheRecords"]].map(([path, type]) =>
    `<Override PartName="/xl/${path}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.${type}+xml"/>`).join(""));
  await insert("xl/_rels/workbook.xml.rels", "</Relationships>", relationship("pivotCacheDefinition", cache, "rIdPivot"));
  await insert("xl/workbook.xml", "</workbook>", '<pivotCaches><pivotCache cacheId="1" r:id="rIdPivot"/></pivotCaches>');
  zip.file(`xl/worksheets/_rels/sheet${sheet.id}.xml.rels`, relationships(relationship("pivotTable", "../" + table)));
  zip.file("xl/pivotTables/_rels/pivotTable1.xml.rels", relationships(relationship("pivotCacheDefinition", "../" + cache)));
  zip.file("xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels", relationships(relationship("pivotCacheRecords", "pivotCacheRecords1.xml")));
  zip.file("xl/" + rows, `${xml}<pivotCacheRecords xmlns="${main}" count="${records.length}">${records.join("")}</pivotCacheRecords>`);
  zip.file("xl/" + cache, `${xml}<pivotCacheDefinition xmlns="${main}" xmlns:r="${rel}" r:id="rId1" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="${data.length}">
    <cacheSource type="worksheet"><worksheetSource ref="A1:${source.getColumn(headers.length).letter}${data.length + 1}" sheet="${attr(source.name)}"/></cacheSource>
    <cacheFields count="${fields.length}">${fields.join("")}</cacheFields></pivotCacheDefinition>`);
  zip.file("xl/" + table, `${xml}<pivotTableDefinition xmlns="${main}" name="OrderPivot" cacheId="1" dataCaption="값" updatedVersion="6" minRefreshableVersion="3" createdVersion="6" outline="1" outlineData="1" useAutoFormatting="1">
    <location ref="A3:B${sheet.rowCount}" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/>
    <pivotFields count="${pivots.length}">${pivots.join("")}</pivotFields>
    <rowFields count="2"><field x="${alias}"/><field x="${product}"/></rowFields>
    <rowItems count="${items.length}">${items.join("")}</rowItems><colItems count="1"><i/></colItems>
    <dataFields count="1"><dataField name="합계 : 출고 박스" fld="${quantity}" subtotal="sum" baseField="0" baseItem="0"/></dataFields>
    <pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/>
    </pivotTableDefinition>`);
  return zip.generateAsync({ type: "arraybuffer", compression: "DEFLATE" });
}
