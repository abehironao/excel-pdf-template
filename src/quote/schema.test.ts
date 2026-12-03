import { describe, expect, it } from 'vitest';
import { sampleQuote } from './sample';
import { MAX_ITEMS, quoteSchema } from './schema';

const messages = (input: unknown) => {
  const result = quoteSchema.safeParse(input);
  return result.success ? [] : result.error.issues.map((issue) => issue.message);
};

describe('quoteSchema', () => {
  it('accepts the sample quote', () => {
    expect(quoteSchema.safeParse(sampleQuote).success).toBe(true);
  });

  it('shows Japanese messages for the person who edits the Excel file', () => {
    expect(messages({ ...sampleQuote, quoteNo: '見積1', subject: '' })).toEqual([
      '見積番号は英数字と「-」「_」で入力してください',
      '件名を入力してください',
    ]);
  });

  it('rejects a tax rate other than 10 or 8', () => {
    const items = [{ ...sampleQuote.items[0], taxRate: 5 }];
    expect(messages({ ...sampleQuote, items })).toEqual(['税率は 10 か 8 を入力してください']);
  });

  it(`accepts up to ${MAX_ITEMS} items, the rows of the Excel template`, () => {
    const items = (count: number) => Array.from({ length: count }, () => sampleQuote.items[0]);
    expect(messages({ ...sampleQuote, items: items(MAX_ITEMS) })).toEqual([]);
    expect(messages({ ...sampleQuote, items: items(MAX_ITEMS + 1) })).toEqual([
      `明細は ${MAX_ITEMS} 行までです`,
    ]);
  });

  it('accepts any quote number of letters, numbers, "-" and "_"', () => {
    for (const quoteNo of ['123', 'Q-2026-0001', 'est_01']) {
      expect(messages({ ...sampleQuote, quoteNo }), quoteNo).toEqual([]);
    }
  });

  it('accepts text as the valid-until date', () => {
    expect(messages({ ...sampleQuote, validUntil: '今月末まで' })).toEqual([]);
  });

  it('rejects a valid-until date before the issue date', () => {
    expect(messages({ ...sampleQuote, validUntil: '2026-11-30' })).toEqual([
      '有効期限は発行日より後の日付にしてください',
    ]);
  });
});
