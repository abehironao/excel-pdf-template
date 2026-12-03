import ExcelJS from 'exceljs';
import { issuer } from '../quote/issuer';
import { MAX_ITEMS, TAX_RATES } from '../quote/schema';
import { CELL_NAMES, FORMULA_NAMES, ITEM_COLUMN_NAMES, SHEET_NAME } from './names';

const FONT = 'Yu Gothic';
const thin: Partial<ExcelJS.Border> = { style: 'thin', color: { argb: 'FF555555' } };
const box: Partial<ExcelJS.Borders> = { top: thin, left: thin, bottom: thin, right: thin };
const gray: ExcelJS.Fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEEEEE' } };
/** Light yellow: the cells that the user can edit */
const inputFill: ExcelJS.Fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FFFFF9DB' },
};

const FIRST_ITEM_ROW = 14;
const LAST_ITEM_ROW = FIRST_ITEM_ROW + MAX_ITEMS - 1;
const items = (column: string) => `${column}${FIRST_ITEM_ROW}:${column}${LAST_ITEM_ROW}`;

/**
 * Builds the quote template: A4 portrait, the same layout as the HTML/PDF.
 *
 * - Only the input cells (light yellow) are unlocked. The sheet is protected,
 *   so the user cannot change the layout (column widths, rows, formats).
 * - Input cells have names (see names.ts) and data validation.
 * - Amounts are formulas, so the user sees the totals while editing.
 *   The server does not trust them and calculates again.
 */
export const buildQuoteTemplate = async (): Promise<ExcelJS.Workbook> => {
  const workbook = new ExcelJS.Workbook();
  workbook.calcProperties.fullCalcOnLoad = true;
  const sheet = workbook.addWorksheet(SHEET_NAME, {
    pageSetup: {
      paperSize: 9, // A4
      orientation: 'portrait',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 1,
      margins: { left: 0.55, right: 0.55, top: 0.55, bottom: 0.5, header: 0.3, footer: 0.3 },
      horizontalCentered: true,
    },
    views: [{ showGridLines: false }],
  });

  // No / 品名 / 数量 / 単位 / 単価 / 税率 / 金額
  // Column A is also the label column of 件名 and 有効期限, so it is wider than No. needs.
  sheet.columns = [9, 32, 7, 6, 11, 8, 13].map((width) => ({ width }));
  sheet.properties.defaultRowHeight = 18;

  // Sets the default font only the first time, so a later call does not reset the style
  const styled = new Set<string>();
  const cell = (address: string) => {
    const target = sheet.getCell(address);
    if (!styled.has(target.address)) {
      styled.add(target.address);
      target.font = { name: FONT, size: 10 };
      target.alignment = { vertical: 'middle' };
    }
    return target;
  };
  const input = (address: string, name?: string) => {
    const target = cell(address);
    target.protection = { locked: false };
    target.fill = inputFill;
    if (name) target.name = name;
    return target;
  };

  // Title
  sheet.mergeCells('A1:G1');
  Object.assign(cell('A1'), {
    value: '御 見 積 書',
    font: { name: FONT, size: 20, bold: true },
    alignment: { horizontal: 'center', vertical: 'middle' },
    border: { bottom: { style: 'double' } },
  });
  sheet.getRow(1).height = 36;

  // Quote number and issue date
  const left: Partial<ExcelJS.Alignment> = { horizontal: 'left', vertical: 'middle' };
  cell('F3').value = '見積番号';
  Object.assign(input('G3', CELL_NAMES.quoteNo), { alignment: left });
  cell('F4').value = '発行日';
  Object.assign(input('G4', CELL_NAMES.issueDate), {
    numFmt: 'yyyy"年"m"月"d"日"',
    alignment: left,
  });

  // Customer
  sheet.mergeCells('A5:C5');
  Object.assign(input('A5', CELL_NAMES.customerName), {
    font: { name: FONT, size: 13, bold: true },
    border: { bottom: { style: 'thin' } },
  });
  input('D5', CELL_NAMES.customerHonorific).dataValidation = {
    type: 'list',
    allowBlank: false,
    formulae: ['"御中,様"'],
    showErrorMessage: true,
    error: '「御中」か「様」を選んでください',
  };
  sheet.getRow(5).height = 26;
  sheet.mergeCells('A6:C6');
  cell('A6').value = '下記のとおりお見積り申し上げます。';

  cell('A7').value = '件名';
  sheet.mergeCells('B7:C7');
  input('B7', CELL_NAMES.subject);
  cell('A8').value = '有効期限';
  Object.assign(input('B8', CELL_NAMES.validUntil), {
    numFmt: 'yyyy"年"m"月"d"日"',
    alignment: left,
  });

  // Total (formula)
  sheet.mergeCells('A10:B10');
  Object.assign(cell('A10'), {
    value: 'お見積金額（税込）',
    font: { name: FONT, size: 11, bold: true },
  });
  sheet.mergeCells('C10:D10');
  Object.assign(cell('C10'), {
    name: FORMULA_NAMES.amountDue,
    value: { formula: 'G33' },
    numFmt: '"¥"#,##0',
    font: { name: FONT, size: 15, bold: true },
    alignment: { horizontal: 'right', vertical: 'middle' },
  });
  for (const address of ['A10', 'C10']) cell(address).border = { ...box };
  sheet.getRow(10).height = 30;

  // Issuer (fixed text)
  const issuerLines = [
    issuer.name,
    `〒${issuer.postalCode}`,
    issuer.address,
    issuer.building,
    `TEL: ${issuer.tel}`,
    `登録番号: ${issuer.registrationNo}`,
    `担当: ${issuer.person}`,
  ];
  issuerLines.forEach((line, i) => {
    const row = 5 + i;
    sheet.mergeCells(`E${row}:G${row}`);
    Object.assign(cell(`E${row}`), {
      value: line,
      font: { name: FONT, size: i === 0 ? 11 : 9, bold: i === 0 },
    });
  });

  // Item table
  const header = ['No.', '品名', '数量', '単位', '単価', '税率(%)', '金額'];
  header.forEach((text, i) => {
    const target = cell(`${String.fromCharCode(65 + i)}13`);
    Object.assign(target, {
      value: text,
      fill: gray,
      border: { ...box },
      alignment: { horizontal: 'center', vertical: 'middle' },
    });
  });
  for (let row = FIRST_ITEM_ROW; row <= LAST_ITEM_ROW; row++) {
    Object.assign(cell(`A${row}`), {
      value: row - FIRST_ITEM_ROW + 1,
      alignment: { horizontal: 'center', vertical: 'middle' },
    });
    input(`B${row}`, ITEM_COLUMN_NAMES.name);
    Object.assign(input(`C${row}`, ITEM_COLUMN_NAMES.quantity), {
      numFmt: '#,##0',
      dataValidation: {
        type: 'whole',
        operator: 'between',
        allowBlank: true,
        formulae: [1, 9999],
        showErrorMessage: true,
        error: '数量は 1〜9999 の整数で入力してください',
      },
    });
    Object.assign(input(`D${row}`, ITEM_COLUMN_NAMES.unit), {
      alignment: { horizontal: 'center', vertical: 'middle' },
    });
    Object.assign(input(`E${row}`, ITEM_COLUMN_NAMES.unitPrice), {
      numFmt: '#,##0',
      dataValidation: {
        type: 'whole',
        operator: 'between',
        allowBlank: true,
        formulae: [0, 99_999_999],
        showErrorMessage: true,
        error: '単価は 0 以上の整数（円）で入力してください',
      },
    });
    Object.assign(input(`F${row}`, ITEM_COLUMN_NAMES.taxRate), {
      // A plain number. A format such as 0"%" is shown as 1000% in some apps.
      alignment: { horizontal: 'center', vertical: 'middle' },
      dataValidation: {
        type: 'list',
        allowBlank: true,
        formulae: [`"${TAX_RATES.join(',')}"`],
        showErrorMessage: true,
        error: '税率は 10 か 8 を選んでください',
      },
    });
    Object.assign(cell(`G${row}`), {
      name: FORMULA_NAMES.itemAmount,
      value: { formula: `IF(OR(C${row}="",E${row}=""),"",C${row}*E${row})` },
      numFmt: '#,##0',
    });
    for (const column of 'ABCDEFG') cell(`${column}${row}`).border = { ...box };
  }
  cell(`A${LAST_ITEM_ROW + 1}`).value = '税率に 8 を入れた品目は、軽減税率（8%）の対象です';
  cell(`A${LAST_ITEM_ROW + 1}`).font = { name: FONT, size: 8, color: { argb: 'FF555555' } };

  // Summary (formulas). Tax is calculated once per rate and the fraction is cut off.
  type Formula = { formula: string; name: string };
  const summary: [number, string, Formula | null, Formula][] = [
    [30, '小計（税抜）', null, { formula: `SUM(${items('G')})`, name: FORMULA_NAMES.subtotal }],
    [
      31,
      '10% 対象',
      { formula: `SUMIF(${items('F')},10,${items('G')})`, name: FORMULA_NAMES.taxable10 },
      { formula: 'ROUNDDOWN(F31*10/100,0)', name: FORMULA_NAMES.tax10 },
    ],
    [
      32,
      '8% 対象',
      { formula: `SUMIF(${items('F')},8,${items('G')})`, name: FORMULA_NAMES.taxable8 },
      { formula: 'ROUNDDOWN(F32*8/100,0)', name: FORMULA_NAMES.tax8 },
    ],
    [33, '合計（税込）', null, { formula: 'G30+G31+G32', name: FORMULA_NAMES.total }],
  ];
  for (const [row, label, base, value] of summary) {
    Object.assign(cell(`E${row}`), { value: label, fill: gray, border: { ...box } });
    const baseCell = Object.assign(cell(`F${row}`), { numFmt: '"¥"#,##0', border: { ...box } });
    if (base) Object.assign(baseCell, { value: { formula: base.formula }, name: base.name });
    Object.assign(cell(`G${row}`), {
      value: { formula: value.formula },
      name: value.name,
      numFmt: '"¥"#,##0',
      border: { ...box },
    });
  }
  for (const column of 'EFG') cell(`${column}33`).font = { name: FONT, size: 11, bold: true };

  // Notes
  cell('A35').value = '備考';
  sheet.mergeCells('A36:G38');
  for (const row of [36, 37, 38]) sheet.getRow(row).height = 18;
  Object.assign(input('A36', CELL_NAMES.notes), {
    alignment: { vertical: 'top', wrapText: true },
    border: { ...box },
  });

  sheet.pageSetup.printArea = 'A1:G38';
  // Protection is to stop mistakes, not for security. The server checks every value again.
  await sheet.protect('', {
    selectLockedCells: true,
    selectUnlockedCells: true,
    formatCells: false,
    formatColumns: false,
    formatRows: false,
    insertRows: false,
    deleteRows: false,
    insertColumns: false,
    deleteColumns: false,
  });

  return workbook;
};
