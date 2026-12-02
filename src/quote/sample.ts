import type { QuoteInput } from './schema';

/** A sample quote (fictional). Used in tests and examples. */
export const sampleQuote = {
  quoteNo: 'Q-2026-0001',
  issueDate: '2026-12-01',
  validUntil: '2026-12-31',
  customer: { name: '株式会社サンプル商事', honorific: '御中' },
  subject: '社内勉強会の開催支援',
  items: [
    { name: '会場使用料（1 日）', quantity: 1, unit: '式', unitPrice: 120000, taxRate: 10 },
    { name: '音響・映像機材レンタル', quantity: 1, unit: '式', unitPrice: 45000, taxRate: 10 },
    { name: '運営スタッフ', quantity: 3, unit: '名', unitPrice: 25000, taxRate: 10 },
    { name: '昼食（弁当）', quantity: 40, unit: '個', unitPrice: 980, taxRate: 8 },
    { name: '飲み物（ペットボトル）', quantity: 80, unit: '本', unitPrice: 150, taxRate: 8 },
  ],
  notes: 'お支払い条件: 開催月の末日締め、翌月末払い',
} satisfies QuoteInput;
