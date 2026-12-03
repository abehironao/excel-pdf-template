import ExcelJS from 'exceljs';
import { issuer } from '../quote/issuer';
import { MAX_ITEMS, TAX_RATES } from '../quote/schema';
import { CELL_NAMES, FORMULA_NAMES, ITEM_COLUMN_NAMES, SHEET_NAME } from './names';

/** Excel for Windows and Mac has this font. (Quick Look on Mac does not, so it shows another font.) */
const FONT = 'Yu Gothic';
/** Same colors as the PDF */
const TEXT = 'FF1A1A1A';
const MUTED = 'FF555555';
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
      // Same as @page in the PDF: 14mm 14mm 12mm
      margins: { left: 0.55, right: 0.55, top: 0.55, bottom: 0.47, header: 0.3, footer: 0.3 },
      horizontalCentered: true,
    },
    views: [{ showGridLines: false }],
  });

  // Column widths follow the PDF (A4, 182 mm wide inside the margins).
  // Width in Excel = about (mm * 3.78 - 5) / 7.
  //   No 18mm / 品名 75mm / 数量 14mm / 単位 12mm / 単価 22mm / 税率 13mm / 金額 28mm
  // Column A is also the label column of 件名 and 有効期限, so it is wider than No. needs.
  sheet.columns = [9, 39.8, 6.9, 5.8, 11.2, 6.3, 14.4].map((width) => ({ width }));

  // Sets the default font only the first time, so a later call does not reset the style
  const styled = new Set<string>();
  const cell = (address: string) => {
    const target = sheet.getCell(address);
    if (!styled.has(target.address)) {
      styled.add(target.address);
      target.font = { name: FONT, size: 9, color: { argb: TEXT } };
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
  const font = (options: Partial<ExcelJS.Font>): Partial<ExcelJS.Font> => ({
    name: FONT,
    size: 9,
    color: { argb: TEXT },
    ...options,
  });
  const muted = font({ color: { argb: MUTED } });
  const left: Partial<ExcelJS.Alignment> = { horizontal: 'left', vertical: 'middle' };
  const right: Partial<ExcelJS.Alignment> = { horizontal: 'right', vertical: 'middle' };
  const center: Partial<ExcelJS.Alignment> = { horizontal: 'center', vertical: 'middle' };
  const dateFormat = 'yyyy"年"m"月"d"日"';

  // Row heights in points (1 mm = 2.83 pt)
  const heights: Record<number, number> = { 1: 34, 2: 8, 3: 18, 4: 8, 5: 24, 12: 12, 13: 20 };
  for (let row = 6; row <= 11; row++) heights[row] = 17;
  for (let row = FIRST_ITEM_ROW; row <= LAST_ITEM_ROW; row++) heights[row] = 20;
  Object.assign(heights, { 29: 15, 30: 6, 31: 20, 32: 20, 33: 20, 34: 22, 35: 14, 36: 16 });
  for (const row of [37, 38, 39]) heights[row] = 18;
  for (const [row, height] of Object.entries(heights)) sheet.getRow(Number(row)).height = height;

  // Title
  sheet.mergeCells('A1:G1');
  Object.assign(cell('A1'), {
    value: '御 見 積 書',
    font: font({ size: 20, bold: true }),
    alignment: center,
    border: { bottom: { style: 'double', color: { argb: TEXT } } },
  });

  // Quote number and issue date: one line on the right, like the PDF
  sheet.mergeCells('C3:D3');
  Object.assign(cell('C3'), { value: '見積番号:', alignment: right });
  Object.assign(input('E3', CELL_NAMES.quoteNo), { alignment: left });
  Object.assign(cell('F3'), { value: '発行日:', alignment: right });
  Object.assign(input('G3', CELL_NAMES.issueDate), { numFmt: dateFormat, alignment: left });

  // Customer: name and honorific on one underline
  const underline: Partial<ExcelJS.Borders> = { bottom: { style: 'thin', color: { argb: TEXT } } };
  sheet.mergeCells('A5:B5');
  Object.assign(input('A5', CELL_NAMES.customerName), {
    font: font({ size: 13, bold: true }),
    border: underline,
  });
  Object.assign(input('C5', CELL_NAMES.customerHonorific), {
    font: font({ size: 11, bold: true }),
    border: underline,
    dataValidation: {
      type: 'list',
      allowBlank: false,
      formulae: ['"御中,様"'],
      showErrorMessage: true,
      error: '「御中」か「様」を選んでください',
    },
  });
  sheet.mergeCells('A6:C6');
  cell('A6').value = '下記のとおりお見積り申し上げます。';

  Object.assign(cell('A7'), { value: '件名', font: muted });
  sheet.mergeCells('B7:C7');
  input('B7', CELL_NAMES.subject);
  Object.assign(cell('A8'), { value: '有効期限', font: muted });
  Object.assign(input('B8', CELL_NAMES.validUntil), { numFmt: dateFormat, alignment: left });

  // Amount box (2 rows): label / amount / （税込）
  const line: Partial<ExcelJS.Border> = { style: 'thin', color: { argb: TEXT } };
  sheet.mergeCells('A10:A11');
  Object.assign(cell('A10'), {
    value: 'お見積金額',
    font: font({ bold: true }),
    alignment: { ...left, indent: 1 },
    border: { top: line, left: line, bottom: line },
  });
  sheet.mergeCells('B10:B11');
  Object.assign(cell('B10'), {
    name: FORMULA_NAMES.amountDue,
    value: { formula: 'F34' },
    numFmt: '"¥"#,##0',
    font: font({ size: 17, bold: true }),
    alignment: right,
    border: { top: line, bottom: line },
  });
  sheet.mergeCells('C10:C11');
  Object.assign(cell('C10'), {
    value: '（税込）',
    font: font({ size: 8, color: { argb: MUTED } }),
    alignment: center,
    border: { top: line, right: line, bottom: line },
  });

  // Issuer (fixed text), on the right of the customer
  const issuerLines = [
    issuer.name,
    `〒${issuer.postalCode}`,
    issuer.address,
    issuer.building,
    `TEL: ${issuer.tel}`,
    `登録番号: ${issuer.registrationNo}`,
    `担当: ${issuer.person}`,
  ];
  issuerLines.forEach((text, i) => {
    const row = 5 + i;
    sheet.mergeCells(`D${row}:G${row}`);
    Object.assign(cell(`D${row}`), {
      value: text,
      font: i === 0 ? font({ size: 11, bold: true }) : font({ size: 8.5 }),
      alignment: { ...left, indent: 3 },
    });
  });

  // Item table
  const header = ['No.', '品名', '数量', '単位', '単価', '税率', '金額'];
  header.forEach((text, i) => {
    Object.assign(cell(`${String.fromCharCode(65 + i)}13`), {
      value: text,
      fill: gray,
      border: { ...box },
      alignment: center,
    });
  });
  for (let row = FIRST_ITEM_ROW; row <= LAST_ITEM_ROW; row++) {
    Object.assign(cell(`A${row}`), { value: row - FIRST_ITEM_ROW + 1, alignment: center });
    Object.assign(input(`B${row}`, ITEM_COLUMN_NAMES.name), { alignment: { ...left, indent: 1 } });
    Object.assign(input(`C${row}`, ITEM_COLUMN_NAMES.quantity), {
      numFmt: '#,##0',
      alignment: { ...right, indent: 1 },
      dataValidation: {
        type: 'whole',
        operator: 'between',
        allowBlank: true,
        formulae: [1, 9999],
        showErrorMessage: true,
        error: '数量は 1〜9999 の整数で入力してください',
      },
    });
    Object.assign(input(`D${row}`, ITEM_COLUMN_NAMES.unit), { alignment: center });
    Object.assign(input(`E${row}`, ITEM_COLUMN_NAMES.unitPrice), {
      numFmt: '#,##0',
      alignment: { ...right, indent: 1 },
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
      // Full-width ％: a normal % in the format would multiply the value by 100
      numFmt: '0"％"',
      alignment: center,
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
      alignment: { ...right, indent: 1 },
    });
    for (const column of 'ABCDEFG') cell(`${column}${row}`).border = { ...box };
  }
  Object.assign(cell(`A${LAST_ITEM_ROW + 1}`), {
    value: '税率 8％ の品目は、軽減税率の対象です',
    font: font({ size: 8, color: { argb: MUTED } }),
  });

  // Summary: 2 columns like the PDF ("10% 対象 ¥240,000" | "消費税 ¥24,000").
  // Tax is calculated once per rate and the fraction is cut off.
  const taxable = (rate: number) => `SUMIF(${items('F')},${rate},${items('G')})`;
  const summary: [number, ExcelJS.CellValue, string | null, string, string, string][] = [
    [31, '小計（税抜）', null, `SUM(${items('G')})`, FORMULA_NAMES.subtotal, '"¥"#,##0'],
    [
      32,
      { formula: `"10% 対象 ¥"&TEXT(${taxable(10)},"#,##0")` },
      FORMULA_NAMES.taxable10,
      `ROUNDDOWN(${taxable(10)}*10/100,0)`,
      FORMULA_NAMES.tax10,
      '"消費税 ¥"#,##0',
    ],
    [
      33,
      { formula: `"8% 対象 ¥"&TEXT(${taxable(8)},"#,##0")` },
      FORMULA_NAMES.taxable8,
      `ROUNDDOWN(${taxable(8)}*8/100,0)`,
      FORMULA_NAMES.tax8,
      '"消費税 ¥"#,##0',
    ],
    [34, '合計（税込）', null, 'F31+F32+F33', FORMULA_NAMES.total, '"¥"#,##0'],
  ];
  for (const [row, label, labelName, formula, name, numFmt] of summary) {
    const grand = row === 34;
    sheet.mergeCells(`D${row}:E${row}`);
    Object.assign(cell(`D${row}`), {
      value: label,
      fill: gray,
      border: { ...box },
      alignment: { ...left, indent: 1 },
      font: font({ bold: grand, size: grand ? 10.5 : 9 }),
    });
    if (labelName) cell(`D${row}`).name = labelName;
    sheet.mergeCells(`F${row}:G${row}`);
    Object.assign(cell(`F${row}`), {
      value: { formula },
      name,
      numFmt,
      border: { ...box },
      alignment: { ...right, indent: 1 },
      font: font({ bold: grand, size: grand ? 10.5 : 9 }),
    });
  }

  // Notes: the label is inside the box, like the PDF
  sheet.mergeCells('A36:G36');
  Object.assign(cell('A36'), {
    value: '備考',
    font: muted,
    alignment: { ...left, indent: 1 },
    border: { top: thin, left: thin, right: thin },
  });
  sheet.mergeCells('A37:G39');
  Object.assign(input('A37', CELL_NAMES.notes), {
    alignment: { vertical: 'top', wrapText: true, indent: 1 },
    border: { left: thin, right: thin, bottom: thin },
  });

  sheet.pageSetup.printArea = 'A1:G39';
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
