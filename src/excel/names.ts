/**
 * Names of the input cells in the Excel template.
 * The code finds cells by these names, not by addresses such as "G3",
 * so the template layout can change without changing the code.
 */
export const CELL_NAMES = {
  quoteNo: 'quote_no',
  issueDate: 'issue_date',
  validUntil: 'valid_until',
  customerName: 'customer_name',
  customerHonorific: 'customer_honorific',
  subject: 'subject',
  notes: 'notes',
} as const;

/** Each name points to a column of the item rows (one cell per row) */
export const ITEM_COLUMN_NAMES = {
  name: 'item_name',
  quantity: 'item_quantity',
  unit: 'item_unit',
  unitPrice: 'item_unit_price',
  taxRate: 'item_tax_rate',
} as const;

/**
 * Cells with formulas. The server does not read them.
 * When it fills the template, it writes its own results into them,
 * so the amounts are shown even in apps that do not calculate formulas (e.g. Quick Look).
 */
export const FORMULA_NAMES = {
  itemAmount: 'item_amount',
  amountDue: 'amount_due',
  subtotal: 'subtotal',
  taxable10: 'taxable_10',
  tax10: 'tax_10',
  taxable8: 'taxable_8',
  tax8: 'tax_8',
  total: 'total',
} as const;

export const SHEET_NAME = '見積書';
