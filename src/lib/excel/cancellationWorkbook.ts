import type ExcelJS from "exceljs";
import { getOriginalOrderKey } from "@/lib/utils/orderKey";
import { normalizeHeader, toText } from "@/lib/utils/normalize";
import type { TCellPatch, TSheetPatch } from "./patchOriginalWorkbook";
import { findCancellationWorksheet, readHeaders, readWorksheetRows } from "./read";

export const addCancellationPatches = (
  workbook: ExcelJS.Workbook,
  orderSheet: ExcelJS.Worksheet,
  cancelledKeys: Set<string>,
  cancelledRowNumbers: Set<number>,
  patches: TSheetPatch[],
) => {
  const sourceHeaders = readHeaders(orderSheet);
  const source = readWorksheetRows(orderSheet, sourceHeaders);
  const cancelledRows = source.rows.filter((row, index) =>
    cancelledKeys.has(getOriginalOrderKey(row)) || cancelledRowNumbers.has(source.rowNumbers[index]));
  if (!cancelledRows.length) return undefined;

  const existing = findCancellationWorksheet(workbook);
  const target = existing ?? workbook.addWorksheet("취소");
  const bySheet = new Map(patches.map((patch) => [patch.name, patch]));
  for (const sheet of workbook.worksheets) {
    if (sheet === target) continue;
    const { rows, rowNumbers } = readWorksheetRows(sheet, readHeaders(sheet));
    const removeRows = rowNumbers.filter((rowNumber, index) => cancelledKeys.has(getOriginalOrderKey(rows[index]))
      || (sheet === orderSheet && cancelledRowNumbers.has(rowNumber)));
    if (!removeRows.length) continue;
    const patch = bySheet.get(sheet.name);
    if (patch) patch.removeRows = removeRows;
    else patches.push({ name: sheet.name, cells: [], removeRows });
  }

  const targetHeaders = readHeaders(target);
  const existingKeys = new Set(readWorksheetRows(target, targetHeaders).rows.map(getOriginalOrderKey).filter(Boolean));
  const rowsToAdd = cancelledRows.filter((row) => !existingKeys.has(getOriginalOrderKey(row)));
  if (!rowsToAdd.length) return undefined;

  const positions = new Map<string, number>();
  targetHeaders.forEach((header, index) => {
    if (header) positions.set(normalizeHeader(header), index + 1);
  });
  const cells: TCellPatch[] = [];
  let nextColumn = targetHeaders.length + 1;
  let rowNumber = Math.max(1, target.rowCount) + 1;
  for (const header of sourceHeaders) {
    if (!header || positions.has(normalizeHeader(header))) continue;
    positions.set(normalizeHeader(header), nextColumn);
    cells.push({ address: target.getRow(1).getCell(nextColumn).address, value: header });
    nextColumn += 1;
  }
  for (const row of rowsToAdd) {
    sourceHeaders.forEach((header) => {
      const column = positions.get(normalizeHeader(header));
      const value = toText(row[header]);
      if (column && value) cells.push({ address: target.getRow(rowNumber).getCell(column).address, value });
    });
    rowNumber += 1;
  }
  const existingPatch = bySheet.get(target.name);
  if (existingPatch) existingPatch.cells.push(...cells);
  else patches.push({ name: target.name, cells });
  return existing ? undefined : target.name;
};
