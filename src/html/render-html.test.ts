import { describe, expect, it } from 'vitest';
import { sampleQuote } from '../quote/sample';
import { MAX_ITEMS, quoteSchema } from '../quote/schema';
import { renderQuoteHtml } from './render-html';

const render = (input: unknown) => renderQuoteHtml(quoteSchema.parse(input));

describe('renderQuoteHtml', () => {
  it('shows each line amount and the totals per tax rate', async () => {
    const html = await render(sampleQuote);
    expect(html).toContain('<td class="total">75,000</td>');
    expect(html).toContain('10% 対象 ¥240,000');
    expect(html).toContain('消費税 ¥4,096');
  });

  it(`always has ${MAX_ITEMS} rows, like the Excel template`, async () => {
    const html = await render(sampleQuote);
    expect(html.match(/<td class="no">/g)).toHaveLength(MAX_ITEMS);
  });

  it('marks reduced-rate (8%) items with ※ and explains the mark', async () => {
    const html = await render(sampleQuote);
    expect(html).toContain('<td class="rate">8%※</td>');
    expect(html).toContain('※ は軽減税率（8%）の対象です');
  });

  it('does not show the ※ note when there is no 8% item', async () => {
    const items = sampleQuote.items.filter((item) => item.taxRate === 10);
    const html = await render({ ...sampleQuote, items });
    expect(html).not.toContain('軽減税率');
  });

  it('shows a valid-until date as a Japanese date, and text as it is', async () => {
    expect(await render(sampleQuote)).toContain('<dd>2026年12月31日</dd>');
    expect(await render({ ...sampleQuote, validUntil: '今月末まで' })).toContain(
      '<dd>今月末まで</dd>',
    );
  });

  it('escapes the text, so a name cannot break the HTML', async () => {
    const html = await render({
      ...sampleQuote,
      customer: { name: '<script>x</script>', honorific: '様' },
    });
    expect(html).not.toContain('<script>');
    expect(html).toContain('&lt;script&gt;');
  });
});
