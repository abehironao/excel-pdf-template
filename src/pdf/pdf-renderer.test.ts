import { extractText, getDocumentProxy } from 'unpdf';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { renderQuoteHtml } from '../html/render-html';
import { sampleQuote } from '../quote/sample';
import { MAX_ITEMS, quoteSchema } from '../quote/schema';
import { createPdfRenderer, pdfFontCss, type PdfRenderer } from './pdf-renderer';

let renderer: PdfRenderer;
beforeAll(async () => {
  renderer = await createPdfRenderer();
});
afterAll(() => renderer.close());

const renderPdf = async (input: unknown) => {
  const quote = quoteSchema.parse(input);
  return renderer.render(await renderQuoteHtml(quote, { fontCss: pdfFontCss() }));
};

const readPdf = async (pdf: Uint8Array) => {
  // unpdf may take over the buffer, so give it a copy
  const document = await getDocumentProxy(pdf.slice());
  const { text } = await extractText(document, { mergePages: true });
  return { pages: document.numPages, text: text.replace(/\s+/g, '') };
};

describe('PDF', () => {
  it('fits the quote on one A4 page', async () => {
    const { pages } = await readPdf(await renderPdf(sampleQuote));
    expect(pages).toBe(1);
  });

  it('fits on one page even with the maximum number of items', async () => {
    const items = Array.from({ length: MAX_ITEMS }, () => sampleQuote.items[0]);
    const { pages } = await readPdf(await renderPdf({ ...sampleQuote, items }));
    expect(pages).toBe(1);
  });

  it('contains the Japanese text and the total (the text can be searched and copied)', async () => {
    const { text } = await readPdf(await renderPdf(sampleQuote));
    expect(text).toContain('御見積書');
    expect(text).toContain('株式会社サンプル商事');
    // 120,000 + 45,000 + 75,000 = 240,000 (10%) / 39,200 + 12,000 = 51,200 (8%)
    // 240,000 + 24,000 + 51,200 + 4,096 = 319,296
    expect(text).toContain('¥319,296');
  });

  it('embeds Noto Sans JP, so the PDF looks the same on any computer', async () => {
    const pdf = await renderPdf(sampleQuote);
    const raw = Buffer.from(pdf).toString('latin1');
    expect(raw).toMatch(/\/FontName\s*\/[A-Z]{6}\+NotoSansJP/);
  });
});
