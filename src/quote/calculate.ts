import { TAX_RATES, type Quote, type TaxRate } from './schema';

export type TaxSummary = {
  rate: TaxRate;
  /** Total of the items with this rate, before tax */
  subtotal: number;
  tax: number;
};

export type QuoteTotals = {
  /** quantity x unitPrice of each item, in the same order as the items */
  lineAmounts: number[];
  /** One row per tax rate that is used. 10% first. */
  byRate: TaxSummary[];
  subtotal: number;
  tax: number;
  total: number;
};

/**
 * Calculates the amounts of a quote. All amounts are integers (yen).
 *
 * Tax is calculated once per tax rate, not once per item, and the fraction is cut off.
 * This is the rule for qualified invoices (適格請求書) in Japan,
 * and we use the same rule for quotes so that the quote and the invoice match.
 */
export const calculateQuote = (quote: Pick<Quote, 'items'>): QuoteTotals => {
  const lineAmounts = quote.items.map((item) => item.quantity * item.unitPrice);

  const byRate = TAX_RATES.flatMap((rate) => {
    const amounts = quote.items.flatMap((item, i) =>
      item.taxRate === rate ? [lineAmounts[i]!] : [],
    );
    if (!amounts.length) return [];
    const subtotal = sum(amounts);
    // Integer math: no floating point errors such as 1.1 * 100 = 110.00000000000001
    return [{ rate, subtotal, tax: Math.floor((subtotal * rate) / 100) }];
  });

  const subtotal = sum(lineAmounts);
  const tax = sum(byRate.map((summary) => summary.tax));
  return { lineAmounts, byRate, subtotal, tax, total: subtotal + tax };
};

const sum = (values: number[]) => values.reduce((total, value) => total + value, 0);
