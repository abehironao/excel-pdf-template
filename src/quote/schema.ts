import { z } from 'zod';
import { isIsoDate } from './format';

/** The Excel template has this many item rows, so a quote can have up to this many items. */
export const MAX_ITEMS = 15;

/** Consumption tax rates in Japan (%) */
export const TAX_RATES = [10, 8] as const;
export type TaxRate = (typeof TAX_RATES)[number];

const text = (label: string, max: number) =>
  z
    .string({ error: `${label}を入力してください` })
    .trim()
    .min(1, `${label}を入力してください`)
    .max(max, `${label}は ${max} 文字以内で入力してください`);

const date = (label: string) =>
  z.iso.date({
    error: (issue) =>
      issue.input === undefined
        ? `${label}を入力してください`
        : `${label}は日付で入力してください（例: 2026-12-01）`,
  });

export const quoteItemSchema = z.object({
  name: text('品名', 40),
  quantity: z
    .number({ error: '数量は数値で入力してください' })
    .int('数量は整数で入力してください')
    .min(1, '数量は 1 以上で入力してください')
    .max(9999, '数量は 9999 以下で入力してください'),
  /** e.g. 式, 名, 時間, 台 */
  unit: text('単位', 4),
  /** Yen, before tax */
  unitPrice: z
    .number({ error: '単価は数値で入力してください' })
    .int('単価は整数（円）で入力してください')
    .min(0, '単価は 0 以上で入力してください')
    .max(99_999_999, '単価は 99,999,999 円以下で入力してください'),
  taxRate: z.union([z.literal(10), z.literal(8)], { error: '税率は 10 か 8 を入力してください' }),
});

export const quoteSchema = z
  .object({
    /** e.g. Q-2026-0001. It is also the file name, so only letters, numbers, "-" and "_". */
    quoteNo: text('見積番号', 20).regex(
      /^[A-Za-z0-9_-]+$/,
      '見積番号は英数字と「-」「_」で入力してください',
    ),
    issueDate: date('発行日'),
    /** A date ("2026-12-31") or text ("今月末まで", "発行日から 30 日") */
    validUntil: text('有効期限', 20),
    customer: z.object({
      name: text('宛先', 40),
      honorific: z.enum(['御中', '様'], { error: '敬称は「御中」か「様」を入力してください' }),
    }),
    subject: text('件名', 40),
    items: z
      .array(quoteItemSchema)
      .min(1, '明細を 1 行以上入力してください')
      .max(MAX_ITEMS, `明細は ${MAX_ITEMS} 行までです`),
    notes: z.string().trim().max(200, '備考は 200 文字以内で入力してください').default(''),
  })
  .refine((quote) => !isIsoDate(quote.validUntil) || quote.validUntil >= quote.issueDate, {
    path: ['validUntil'],
    message: '有効期限は発行日より後の日付にしてください',
  });

export type QuoteInput = z.input<typeof quoteSchema>;
export type Quote = z.output<typeof quoteSchema>;
export type QuoteItem = z.output<typeof quoteItemSchema>;
