import ExcelJS from 'exceljs';
import { quoteSchema, type Quote } from '../quote/schema';
import { CELL_NAMES, ITEM_COLUMN_NAMES } from './names';
import { cellsByName } from './workbook-cells';

export type ReadQuoteResult =
  { success: true; quote: Quote } | { success: false; errors: string[] };

const NOT_A_TEMPLATE = 'このファイルは見積書のテンプレートではありません';

/** A cell value as plain text, number or undefined (empty) */
const plain = (value: ExcelJS.CellValue): string | number | Date | undefined => {
  if (value === null || value === undefined) return undefined;
  if (typeof value === 'object' && !(value instanceof Date)) {
    if ('richText' in value) return value.richText.map((part) => part.text).join('');
    if ('result' in value) return plain(value.result as ExcelJS.CellValue);
    if ('text' in value) return String(value.text);
    return undefined;
  }
  if (typeof value === 'string') return value.trim() || undefined;
  if (typeof value === 'boolean') return String(value);
  return value;
};

const asText = (value: ExcelJS.CellValue) => {
  const v = plain(value);
  return v instanceof Date ? v.toISOString().slice(0, 10) : v === undefined ? undefined : String(v);
};

/** Numbers can also be typed as text, e.g. "1,000" or "１０００" */
const asNumber = (value: ExcelJS.CellValue) => {
  const v = plain(value);
  if (typeof v !== 'string') return v;
  const normalized = v.normalize('NFKC').replaceAll(',', '');
  return /^-?\d+(\.\d+)?$/.test(normalized) ? Number(normalized) : v;
};

/** Day 0 of Excel dates (Excel counts days from here, so 46357 is 2026-12-01) */
const EXCEL_EPOCH = Date.UTC(1899, 11, 30);
const DAY = 24 * 60 * 60 * 1000;

/** A date cell, or text such as "2026/12/1" -> "2026-12-01" */
const asDate = (value: ExcelJS.CellValue) => {
  const v = plain(value);
  // Excel dates have no time zone. ExcelJS reads them as UTC.
  if (v instanceof Date) return v.toISOString().slice(0, 10);
  // ExcelJS reads a date as a number when it does not know the date format of the cell.
  // This happens when Excel changes the format, e.g. after the user types a date in Japanese Excel.
  if (typeof v === 'number' && v >= 1 && v < 2958466) {
    return new Date(EXCEL_EPOCH + Math.floor(v) * DAY).toISOString().slice(0, 10);
  }
  const match =
    typeof v === 'string' && v.normalize('NFKC').match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  if (!match) return v;
  const [, year, month, day] = match;
  return `${year}-${month!.padStart(2, '0')}-${day!.padStart(2, '0')}`;
};

/**
 * Reads a quote from an .xlsx file made from the template.
 * Only the input cells are read. Amounts are not read: calculateQuote() makes them again.
 * The errors say where the problem is, e.g. "明細 3 行目: 単価は数値で入力してください".
 */
export const readQuoteWorkbook = async (file: Uint8Array): Promise<ReadQuoteResult> => {
  const workbook = new ExcelJS.Workbook();
  try {
    await workbook.xlsx.load(file.slice().buffer);
  } catch {
    return { success: false, errors: ['Excel ファイル（.xlsx）を読み込めませんでした'] };
  }

  const value = (name: string) => cellsByName(workbook, name)[0]?.value;
  const names = [...Object.values(CELL_NAMES), ...Object.values(ITEM_COLUMN_NAMES)];
  if (names.some((name) => !cellsByName(workbook, name).length)) {
    return { success: false, errors: [NOT_A_TEMPLATE] };
  }

  // Item rows: skip empty rows, but remember the row number for error messages
  const columns = {
    name: cellsByName(workbook, ITEM_COLUMN_NAMES.name),
    quantity: cellsByName(workbook, ITEM_COLUMN_NAMES.quantity),
    unit: cellsByName(workbook, ITEM_COLUMN_NAMES.unit),
    unitPrice: cellsByName(workbook, ITEM_COLUMN_NAMES.unitPrice),
    taxRate: cellsByName(workbook, ITEM_COLUMN_NAMES.taxRate),
  };
  const rows = columns.name
    .map((_, i) => ({
      rowNo: i + 1,
      item: {
        name: asText(columns.name[i]?.value),
        quantity: asNumber(columns.quantity[i]?.value),
        unit: asText(columns.unit[i]?.value),
        unitPrice: asNumber(columns.unitPrice[i]?.value),
        taxRate: asNumber(columns.taxRate[i]?.value),
      },
    }))
    .filter(({ item }) => Object.values(item).some((v) => v !== undefined));

  const result = quoteSchema.safeParse({
    quoteNo: asText(value(CELL_NAMES.quoteNo)),
    issueDate: asDate(value(CELL_NAMES.issueDate)),
    validUntil: asDate(value(CELL_NAMES.validUntil)),
    customer: {
      name: asText(value(CELL_NAMES.customerName)),
      honorific: asText(value(CELL_NAMES.customerHonorific)),
    },
    subject: asText(value(CELL_NAMES.subject)),
    items: rows.map((row) => row.item),
    notes: asText(value(CELL_NAMES.notes)) ?? '',
  });
  if (result.success) return { success: true, quote: result.data };

  const errors = result.error.issues.map((issue) => {
    const [first, index] = issue.path;
    if (first === 'items' && typeof index === 'number') {
      return `明細 ${rows[index]!.rowNo} 行目: ${issue.message}`;
    }
    return issue.message;
  });
  return { success: false, errors };
};
