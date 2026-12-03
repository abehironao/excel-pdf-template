import ExcelJS from 'exceljs';
import { calculateQuote } from '../quote/calculate';
import { formatYen, isIsoDate } from '../quote/format';
import type { Quote } from '../quote/schema';
import { CELL_NAMES, FORMULA_NAMES, ITEM_COLUMN_NAMES } from './names';
import { cellsByName } from './workbook-cells';

/** "2026-12-01" -> a Date that Excel shows as 2026/12/1 (Excel dates have no time zone) */
const excelDate = (isoDate: string) => new Date(`${isoDate}T00:00:00Z`);

/** Writes the quote into a copy of the template and returns the .xlsx file */
export const fillQuoteTemplate = async (template: Uint8Array, quote: Quote) => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(template.slice().buffer);

  const set = (name: string, value: ExcelJS.CellValue) => {
    const [target] = cellsByName(workbook, name);
    if (!target) throw new Error(`The template has no cell named "${name}"`);
    target.value = value;
  };

  set(CELL_NAMES.quoteNo, quote.quoteNo);
  set(CELL_NAMES.issueDate, excelDate(quote.issueDate));
  set(
    CELL_NAMES.validUntil,
    isIsoDate(quote.validUntil) ? excelDate(quote.validUntil) : quote.validUntil,
  );
  set(CELL_NAMES.customerName, quote.customer.name);
  set(CELL_NAMES.customerHonorific, quote.customer.honorific);
  set(CELL_NAMES.subject, quote.subject);
  set(CELL_NAMES.notes, quote.notes);

  for (const [field, name] of Object.entries(ITEM_COLUMN_NAMES)) {
    cellsByName(workbook, name).forEach((target, i) => {
      target.value = quote.items[i]?.[field as keyof typeof ITEM_COLUMN_NAMES] ?? null;
    });
  }

  // Keep the formulas, but also save our results (see FORMULA_NAMES)
  const totals = calculateQuote(quote);
  const rate = (value: 10 | 8) => totals.byRate.find((summary) => summary.rate === value);
  const setResult = (name: string, result: number | string, index = 0) => {
    const target = cellsByName(workbook, name)[index];
    if (target?.formula) target.value = { formula: target.formula, result };
  };
  const taxableLabel = (value: 10 | 8) => `${value}% 対象 ${formatYen(rate(value)?.subtotal ?? 0)}`;
  totals.lineAmounts.forEach((amount, i) => setResult(FORMULA_NAMES.itemAmount, amount, i));
  setResult(FORMULA_NAMES.subtotal, totals.subtotal);
  setResult(FORMULA_NAMES.taxable10, taxableLabel(10));
  setResult(FORMULA_NAMES.tax10, rate(10)?.tax ?? 0);
  setResult(FORMULA_NAMES.taxable8, taxableLabel(8));
  setResult(FORMULA_NAMES.tax8, rate(8)?.tax ?? 0);
  setResult(FORMULA_NAMES.total, totals.total);
  setResult(FORMULA_NAMES.amountDue, totals.total);

  return new Uint8Array(await workbook.xlsx.writeBuffer());
};
