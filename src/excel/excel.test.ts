import { readFileSync } from 'node:fs';
import ExcelJS from 'exceljs';
import { beforeAll, describe, expect, it } from 'vitest';
import { sampleQuote } from '../quote/sample';
import { MAX_ITEMS, quoteSchema } from '../quote/schema';
import { fillQuoteTemplate } from './fill-template';
import { CELL_NAMES, FORMULA_NAMES, ITEM_COLUMN_NAMES, SHEET_NAME } from './names';
import { readQuoteWorkbook } from './read-quote';
import { cellsByName } from './workbook-cells';

/** The template in the repository (made by `pnpm build:template`) */
const template = new Uint8Array(readFileSync('templates/quote.xlsx'));
const quote = quoteSchema.parse(sampleQuote);

const load = async (file: Uint8Array) => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(file.slice().buffer);
  return workbook;
};

type Change =
  [name: string, value: ExcelJS.CellValue] | [name: string, row: number, value: ExcelJS.CellValue];

/**
 * Changes cells like a user in Excel, then saves the file.
 * Cells are found by name, so the tests do not depend on the layout.
 * For item columns, give the row (0 = the first item row).
 */
const edit = async (file: Uint8Array, changes: Change[]) => {
  const workbook = await load(file);
  for (const change of changes) {
    const [name, row, value] = change.length === 3 ? change : [change[0], 0, change[1]];
    cellsByName(workbook, name)[row]!.value = value;
  }
  return new Uint8Array(await workbook.xlsx.writeBuffer());
};
const { name, quantity, unit, unitPrice, taxRate } = ITEM_COLUMN_NAMES;
const clearRow = (row: number): Change[] =>
  [name, quantity, unit, unitPrice, taxRate].map((column) => [column, row, null]);

const errorsOf = async (file: Uint8Array) => {
  const result = await readQuoteWorkbook(file);
  return result.success ? [] : result.errors;
};

describe('template', () => {
  let workbook: ExcelJS.Workbook;
  beforeAll(async () => {
    workbook = await load(template);
  });

  it('has a name for every input cell', () => {
    for (const name of Object.values(CELL_NAMES)) {
      expect(cellsByName(workbook, name), name).toHaveLength(1);
    }
    for (const name of Object.values(ITEM_COLUMN_NAMES)) {
      expect(cellsByName(workbook, name), name).toHaveLength(MAX_ITEMS);
    }
  });

  it('is protected, and only the input cells can be edited', () => {
    const sheet = workbook.getWorksheet(SHEET_NAME)!;
    // sheetProtection is not in the types of ExcelJS, but it is in the model.
    // Formatting, inserting and deleting are blocked by default, so only `sheet` is saved.
    expect((sheet as unknown as { sheetProtection: object }).sheetProtection).toMatchObject({
      sheet: true,
    });

    const inputs = [...Object.values(CELL_NAMES), ...Object.values(ITEM_COLUMN_NAMES)].flatMap(
      (name) => cellsByName(workbook, name),
    );
    for (const cell of inputs) expect(cell.protection?.locked, cell.address).toBe(false);

    const formulas = Object.values(FORMULA_NAMES).flatMap((name) => cellsByName(workbook, name));
    for (const cell of formulas) expect(cell.protection?.locked, cell.address).not.toBe(false);
  });

  it('puts each name on the top-left cell of a merged cell', () => {
    // A name on another cell of a merged area points to a cell that the user cannot select
    const names = [CELL_NAMES, ITEM_COLUMN_NAMES, FORMULA_NAMES].flatMap(Object.values);
    for (const cell of names.flatMap((name) => cellsByName(workbook, name))) {
      expect(cell.isMerged ? cell.master.address : cell.address, cell.address).toBe(cell.address);
    }
  });

  it('prints on one A4 page', () => {
    const { pageSetup } = workbook.getWorksheet(SHEET_NAME)!;
    expect(pageSetup).toMatchObject({
      paperSize: 9,
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 1,
    });
  });
});

describe('fill and read', () => {
  it('reads back the same quote that was written', async () => {
    const file = await fillQuoteTemplate(template, quote);
    expect(await readQuoteWorkbook(file)).toEqual({ success: true, quote });
  });

  it('saves the calculated amounts with the formulas', async () => {
    const workbook = await load(await fillQuoteTemplate(template, quote));
    const [total] = cellsByName(workbook, FORMULA_NAMES.total);
    expect(total!.formula).toBe('G32+G33+G34');
    expect(total!.result).toBe(319296);
  });

  it('reads values that the user changed in Excel', async () => {
    const file = await edit(await fillQuoteTemplate(template, quote), [
      // Change the unit price of row 1, and add row 6
      [unitPrice, 0, 100000],
      [name, 5, 'ポスター印刷'],
      [quantity, 5, 2],
      [unit, 5, '枚'],
      [unitPrice, 5, 3000],
      [taxRate, 5, 10],
    ]);
    const result = await readQuoteWorkbook(file);
    expect(result.success && result.quote.items.map((item) => item.unitPrice)).toEqual([
      100000, 45000, 25000, 980, 150, 3000,
    ]);
  });

  it('accepts numbers and dates typed as text', async () => {
    const file = await edit(await fillQuoteTemplate(template, quote), [
      [unitPrice, 0, '１２０,０００'],
      [CELL_NAMES.issueDate, '2026/12/1'],
    ]);
    const result = await readQuoteWorkbook(file);
    expect(result.success && result.quote.items[0]!.unitPrice).toBe(120000);
    expect(result.success && result.quote.issueDate).toBe('2026-12-01');
  });

  it('reads a date that has a date format ExcelJS does not know', async () => {
    // Japanese Excel can save a date with its own format. ExcelJS then reads the date as a number.
    const workbook = await load(await fillQuoteTemplate(template, quote));
    const [cell] = cellsByName(workbook, CELL_NAMES.issueDate);
    cell!.numFmt = 'General';
    cell!.value = 46357;
    const result = await readQuoteWorkbook(new Uint8Array(await workbook.xlsx.writeBuffer()));
    expect(result.success && result.quote.issueDate).toBe('2026-12-01');
  });

  it('reads a quote number typed as a number, and a valid-until date typed as text', async () => {
    const file = await edit(await fillQuoteTemplate(template, quote), [
      [CELL_NAMES.quoteNo, 123],
      [CELL_NAMES.validUntil, '今月末まで'],
    ]);
    const result = await readQuoteWorkbook(file);
    expect(result.success && result.quote).toMatchObject({
      quoteNo: '123',
      validUntil: '今月末まで',
    });
  });

  it('skips empty rows between items', async () => {
    const file = await edit(await fillQuoteTemplate(template, quote), clearRow(1));
    const result = await readQuoteWorkbook(file);
    expect(result.success && result.quote.items).toHaveLength(4);
  });
});

describe('errors', () => {
  it('says which item row has the problem', async () => {
    const file = await edit(await fillQuoteTemplate(template, quote), [
      [unitPrice, 2, 'お問い合わせ'],
      [taxRate, 3, 5],
    ]);
    expect(await errorsOf(file)).toEqual([
      '明細 3 行目: 単価は数値で入力してください',
      '明細 4 行目: 税率は 10 か 8 を入力してください',
    ]);
  });

  it('lists the missing fields of an empty template', async () => {
    expect(await errorsOf(template)).toContain('見積番号を入力してください');
    expect(await errorsOf(template)).toContain('発行日を入力してください');
    expect(await errorsOf(template)).toContain('明細を 1 行以上入力してください');
  });

  it('rejects an Excel file that is not the template', async () => {
    const workbook = new ExcelJS.Workbook();
    workbook.addWorksheet('Sheet1').getCell('A1').value = '見積書';
    const file = new Uint8Array(await workbook.xlsx.writeBuffer());
    expect(await errorsOf(file)).toEqual(['このファイルは見積書のテンプレートではありません']);
  });

  it('rejects a file that is not Excel', async () => {
    const file = new TextEncoder().encode('not an excel file');
    expect(await errorsOf(file)).toEqual(['Excel ファイル（.xlsx）を読み込めませんでした']);
  });
});
