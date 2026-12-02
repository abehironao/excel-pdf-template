import { describe, expect, it } from 'vitest';
import { calculateQuote } from './calculate';
import type { QuoteItem } from './schema';

const item = (unitPrice: number, taxRate: 10 | 8, quantity = 1): QuoteItem => ({
  name: '品名',
  quantity,
  unit: '式',
  unitPrice,
  taxRate,
});

describe('calculateQuote', () => {
  it('calculates each line as quantity x unit price', () => {
    const totals = calculateQuote({ items: [item(980, 8, 40), item(25000, 10, 3)] });
    expect(totals.lineAmounts).toEqual([39200, 75000]);
  });

  it('calculates tax once per rate, not once per item', () => {
    // Per item: floor(10.5) + floor(10.5) = 20. Per rate: floor(21) = 21.
    const totals = calculateQuote({ items: [item(105, 10), item(105, 10)] });
    expect(totals.byRate).toEqual([{ rate: 10, subtotal: 210, tax: 21 }]);
  });

  it('cuts off the fraction of the tax', () => {
    const totals = calculateQuote({ items: [item(999, 8)] });
    // 999 x 8% = 79.92
    expect(totals.tax).toBe(79);
  });

  it('shows 10% first and 8% second when both are used', () => {
    const totals = calculateQuote({ items: [item(1000, 8), item(2000, 10), item(500, 8)] });
    expect(totals.byRate).toEqual([
      { rate: 10, subtotal: 2000, tax: 200 },
      { rate: 8, subtotal: 1500, tax: 120 },
    ]);
    expect(totals).toMatchObject({ subtotal: 3500, tax: 320, total: 3820 });
  });

  it('leaves out a rate that is not used', () => {
    const totals = calculateQuote({ items: [item(1000, 8)] });
    expect(totals.byRate.map((summary) => summary.rate)).toEqual([8]);
  });

  it('has no floating point errors', () => {
    // 1.1 * 100 would be 110.00000000000001
    const totals = calculateQuote({ items: [item(100, 10)] });
    expect(totals.total).toBe(110);
  });

  it('handles a free item (0 yen)', () => {
    const totals = calculateQuote({ items: [item(0, 10)] });
    expect(totals).toMatchObject({ subtotal: 0, tax: 0, total: 0 });
  });
});
