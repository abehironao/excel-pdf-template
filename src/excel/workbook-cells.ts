import type ExcelJS from 'exceljs';

/** "'見積書'!$B$14:$B$28" -> the cells B14, B15, ..., B28 */
const expandRange = (workbook: ExcelJS.Workbook, range: string): ExcelJS.Cell[] => {
  const separator = range.lastIndexOf('!');
  const sheetName = range.slice(0, separator).replace(/^'|'$/g, '');
  const [start, end = start] = range
    .slice(separator + 1)
    .replaceAll('$', '')
    .split(':');
  const sheet = workbook.getWorksheet(sheetName);
  if (!sheet || !start || !end) return [];

  const from = sheet.getCell(start);
  const to = sheet.getCell(end);
  const cells: ExcelJS.Cell[] = [];
  for (let row = Number(from.row); row <= Number(to.row); row++) {
    for (let col = Number(from.col); col <= Number(to.col); col++) {
      cells.push(sheet.getCell(row, col));
    }
  }
  return cells;
};

/** The cells that have the name, top to bottom. Empty when the name does not exist. */
export const cellsByName = (workbook: ExcelJS.Workbook, name: string): ExcelJS.Cell[] =>
  workbook.definedNames
    .getRanges(name)
    .ranges.flatMap((range) => expandRange(workbook, range))
    .sort((a, b) => Number(a.row) - Number(b.row));
