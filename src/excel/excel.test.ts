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

/** Changes cells like a user in Excel, then saves the file */
const edit = async (file: Uint8Array, changes: Record<string, ExcelJS.CellValue>) => {
  const workbook = await load(file);
  const sheet = workbook.getWorksheet(SHEET_NAME)!;
  for (const [address, value] of Object.entries(changes)) sheet.getCell(address).value = value;
  return new Uint8Array(await workbook.xlsx.writeBuffer());
};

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
    expect(total!.formula).toBe('G30+G31+G32');
    expect(total!.result).toBe(319296);
  });

  it('reads values that the user changed in Excel', async () => {
    const file = await edit(await fillQuoteTemplate(template, quote), {
      // Change the unit price of row 1, and add row 6
      E14: 100000,
      B19: 'ポスター印刷',
      C19: 2,
      D19: '枚',
      E19: 3000,
      F19: 10,
    });
    const result = await readQuoteWorkbook(file);
    expect(result.success && result.quote.items.map((item) => item.unitPrice)).toEqual([
      100000, 45000, 25000, 980, 150, 3000,
    ]);
  });

  it('accepts numbers and dates typed as text', async () => {
    const file = await edit(await fillQuoteTemplate(template, quote), {
      E14: '１２０,０００',
      G4: '2026/12/1',
    });
    const result = await readQuoteWorkbook(file);
    expect(result.success && result.quote.items[0]!.unitPrice).toBe(120000);
    expect(result.success && result.quote.issueDate).toBe('2026-12-01');
  });

  it('skips empty rows between items', async () => {
    const file = await edit(await fillQuoteTemplate(template, quote), {
      B15: null,
      C15: null,
      D15: null,
      E15: null,
      F15: null,
    });
    const result = await readQuoteWorkbook(file);
    expect(result.success && result.quote.items).toHaveLength(4);
  });
});

describe('errors', () => {
  it('says which item row has the problem', async () => {
    const file = await edit(await fillQuoteTemplate(template, quote), {
      E16: 'お問い合わせ',
      F17: 5,
    });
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
