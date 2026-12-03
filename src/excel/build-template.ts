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
const gray: ExcelJS.Fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEEEEE' } };
/** Light yellow: the cells that the user can edit */
const inputFill: ExcelJS.Fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FFFFF9DB' },
};

const FIRST_ITEM_ROW = 15;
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

  // No / 品名 (B:C) / 数量 / 単位 / 単価 / 税率 / 金額
  // Columns A:B are also the labels of 件名 and 有効期限, so 品名 uses two columns.
  sheet.columns = [5, 5.5, 37.33, 6.83, 5.83, 11.16, 6.33, 14.33].map((width) => ({ width }));

  // Row heights in points (1 mm = 2.83 pt)
  const heights: Record<number, number> = {
    ...{ 1: 34, 2: 8, 3: 15, 4: 15, 5: 24, 6: 8, 7: 24, 8: 17, 9: 17, 10: 15 },
    ...{ 11: 20, 12: 26, 13: 15, 14: 20 },
    ...{ 30: 15, 31: 6, 32: 20, 33: 20, 34: 20, 35: 22, 36: 15, 37: 16, 38: 18, 39: 18 },
  };
  for (let row = FIRST_ITEM_ROW; row <= LAST_ITEM_ROW; row++) heights[row] = 22;
  for (const [row, height] of Object.entries(heights)) sheet.getRow(Number(row)).height = height;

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
  /** Merges the range (if it has more than one cell) and returns the top-left cell */
  const area = (range: string) => {
    if (range.includes(':')) sheet.mergeCells(range);
    return cell(range.split(':')[0]!);
  };
  /** An input cell. The name is put on the top-left cell, so it works with merged cells. */
  const input = (range: string, name: string) => {
    const target = area(range);
    target.protection = { locked: false };
    target.fill = inputFill;
    target.name = name;
    return target;
  };
  /** Draws the outside border of a range. Each cell on the edge gets its part of the border. */
  const outline = (range: string, border: Partial<ExcelJS.Border>) => {
    const [from, to = from] = range.split(':').map((address) => sheet.getCell(address!));
    for (let row = Number(from!.row); row <= Number(to!.row); row++) {
      for (let col = Number(from!.col); col <= Number(to!.col); col++) {
        const target = sheet.getCell(row, col);
        // Cells of a merged area share one style object. Copy it, so each cell has its own border.
        target.style = { ...target.style };
        target.border = {
          ...target.border,
          ...(row === Number(from!.row) && { top: border }),
          ...(row === Number(to!.row) && { bottom: border }),
          ...(col === Number(from!.col) && { left: border }),
          ...(col === Number(to!.col) && { right: border }),
        };
      }
    }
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
  const dark: Partial<ExcelJS.Border> = { style: 'thin', color: { argb: TEXT } };

  // Title
  Object.assign(area('A1:H1'), {
    value: '御 見 積 書',
    font: font({ size: 20, bold: true }),
    alignment: center,
  });
  for (const column of 'ABCDEFGH')
    sheet.getCell(`${column}1`).border = { bottom: { style: 'thick' } };

  // Quote number and issue date: one line on the right, like the PDF
  Object.assign(area('D3:E3'), { value: '見積番号:', alignment: right });
  Object.assign(input('F3', CELL_NAMES.quoteNo), { alignment: left });
  Object.assign(cell('G3'), { value: '発行日:', alignment: right });
  Object.assign(input('H3', CELL_NAMES.issueDate), { numFmt: dateFormat, alignment: left });

  // Customer: name and honorific on one underline
  Object.assign(input('A5:C5', CELL_NAMES.customerName), {
    font: font({ size: 13, bold: true }),
    alignment: left,
  });
  Object.assign(input('D5', CELL_NAMES.customerHonorific), {
    font: font({ size: 11, bold: true }),
    dataValidation: {
      type: 'list',
      allowBlank: false,
      formulae: ['"御中,様"'],
      showErrorMessage: true,
      error: '「御中」か「様」を選んでください',
    },
  });
  for (const column of 'ABCD') sheet.getCell(`${column}5`).border = { bottom: dark };

  Object.assign(area('A7:D7'), {
    value: '下記のとおりお見積り申し上げます。',
    alignment: { horizontal: 'left', vertical: 'top' },
  });
  Object.assign(area('A8:B8'), { value: '件名', font: muted, alignment: left });
  input('C8:D8', CELL_NAMES.subject);
  Object.assign(area('A9:B9'), { value: '有効期限', font: muted, alignment: left });
  Object.assign(input('C9', CELL_NAMES.validUntil), { numFmt: dateFormat, alignment: left });

  // Amount box: お見積金額 / amount / （税込）
  for (const address of ['A11', 'B11']) cell(address).font = font({ bold: true });
  Object.assign(area('A12:B12'), {
    value: 'お見積金額',
    font: font({ bold: true }),
    alignment: { horizontal: 'center', vertical: 'top' },
  });
  Object.assign(area('C11:C12'), {
    name: FORMULA_NAMES.amountDue,
    value: { formula: 'G35' },
    numFmt: '"¥"#,##0',
    font: font({ size: 17, bold: true }),
    alignment: right,
  });
  cell('D11').font = font({ size: 8, color: { argb: MUTED } });
  Object.assign(cell('D12'), {
    value: '（税込）',
    font: font({ size: 8, color: { argb: MUTED } }),
    alignment: { horizontal: 'center', vertical: 'top' },
  });
  outline('A11:D12', dark);

  // Issuer (fixed text), on the right of the customer
  Object.assign(area('E5:H5'), {
    value: issuer.name,
    font: font({ size: 11, bold: true }),
    alignment: { horizontal: 'left', indent: 3 },
  });
  Object.assign(area('E7:H12'), {
    value: [
      `〒${issuer.postalCode}`,
      issuer.address,
      issuer.building,
      `TEL: ${issuer.tel}`,
      `登録番号: ${issuer.registrationNo}`,
      `担当: ${issuer.person}`,
    ].join('\n'),
    font: font({ size: 8 }),
    alignment: { horizontal: 'left', vertical: 'top', indent: 3, wrapText: true },
  });

  // Item table
  const header: [string, string][] = [
    ['A14', 'No.'],
    ['B14:C14', '品名'],
    ['D14', '数量'],
    ['E14', '単位'],
    ['F14', '単価'],
    ['G14', '税率'],
    ['H14', '金額'],
  ];
  for (const [range, text] of header) {
    Object.assign(area(range), { value: text, fill: gray, alignment: center });
    outline(range, thin);
  }
  for (let row = FIRST_ITEM_ROW; row <= LAST_ITEM_ROW; row++) {
    Object.assign(cell(`A${row}`), { value: row - FIRST_ITEM_ROW + 1, alignment: center });
    Object.assign(input(`B${row}:C${row}`, ITEM_COLUMN_NAMES.name), {
      alignment: { ...left, indent: 1 },
    });
    Object.assign(input(`D${row}`, ITEM_COLUMN_NAMES.quantity), {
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
    Object.assign(input(`E${row}`, ITEM_COLUMN_NAMES.unit), { alignment: center });
    Object.assign(input(`F${row}`, ITEM_COLUMN_NAMES.unitPrice), {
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
    Object.assign(input(`G${row}`, ITEM_COLUMN_NAMES.taxRate), {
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
    Object.assign(cell(`H${row}`), {
      name: FORMULA_NAMES.itemAmount,
      value: { formula: `IF(OR(D${row}="",F${row}=""),"",D${row}*F${row})` },
      numFmt: '#,##0',
      alignment: { ...right, indent: 1 },
    });
    for (const range of ['A', 'B:C', 'D', 'E', 'F', 'G', 'H']) {
      outline(range.replace(/([A-H])/g, `$1${row}`), thin);
    }
  }
  Object.assign(cell(`A${LAST_ITEM_ROW + 1}`), {
    value: '※ は軽減税率（8%）の対象です',
    font: font({ size: 8, color: { argb: MUTED } }),
  });

  // Summary: 2 columns like the PDF ("10% 対象 ¥240,000" | "消費税 ¥24,000").
  // Tax is calculated once per rate and the fraction is cut off.
  const taxable = (rate: number) => `SUMIF(${items('G')},${rate},${items('H')})`;
  const summary: [number, ExcelJS.CellValue, string | null, string, string, string][] = [
    [32, '小計（税抜）', null, `SUM(${items('H')})`, FORMULA_NAMES.subtotal, '"¥"#,##0'],
    [
      33,
      { formula: `"10% 対象 ¥"&TEXT(${taxable(10)},"#,##0")` },
      FORMULA_NAMES.taxable10,
      `ROUNDDOWN(${taxable(10)}*10/100,0)`,
      FORMULA_NAMES.tax10,
      '"消費税 ¥"#,##0',
    ],
    [
      34,
      { formula: `"8% 対象 ¥"&TEXT(${taxable(8)},"#,##0")` },
      FORMULA_NAMES.taxable8,
      `ROUNDDOWN(${taxable(8)}*8/100,0)`,
      FORMULA_NAMES.tax8,
      '"消費税 ¥"#,##0',
    ],
    [35, '合計（税込）', null, 'G32+G33+G34', FORMULA_NAMES.total, '"¥"#,##0'],
  ];
  for (const [row, label, labelName, formula, name, numFmt] of summary) {
    const grand = row === 35;
    Object.assign(area(`E${row}:F${row}`), {
      value: label,
      fill: gray,
      alignment: { ...left, indent: 1 },
      font: font({ bold: grand, size: grand ? 10 : 9 }),
    });
    if (labelName) cell(`E${row}`).name = labelName;
    Object.assign(area(`G${row}:H${row}`), {
      value: { formula },
      name,
      numFmt,
      alignment: { ...right, indent: 1 },
      font: font({ bold: grand, size: grand ? 10 : 9 }),
    });
    outline(`E${row}:F${row}`, thin);
    outline(`G${row}:H${row}`, thin);
  }

  // Notes: the label is inside the box, like the PDF
  Object.assign(area('A37:H37'), {
    value: '備考',
    font: muted,
    alignment: { ...left, indent: 1 },
  });
  Object.assign(input('A38:H39', CELL_NAMES.notes), {
    alignment: { horizontal: 'left', vertical: 'top', wrapText: true, indent: 1 },
  });
  outline('A37:H39', thin);

  sheet.pageSetup.printArea = 'A1:H39';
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
