/**
 * Makes the quote files (.xlsx and .pdf) as bytes.
 * The CLI saves them to files, and the API sends them in responses.
 */
import { readFileSync } from 'node:fs';
import { fillQuoteTemplate } from './excel/fill-template';
import { renderQuoteHtml } from './html/render-html';
import { pdfFontCss, type PdfRenderer } from './pdf/pdf-renderer';
import { quoteSchema, type Quote } from './quote/schema';

export const TEMPLATE_PATH = 'templates/quote.xlsx';

export type ParseQuoteResult =
  { success: true; quote: Quote } | { success: false; errors: string[] };

/** Checks the quote data. The errors say where the problem is, e.g. "items.1.unitPrice: ..." */
export const parseQuote = (data: unknown): ParseQuoteResult => {
  const result = quoteSchema.safeParse(data);
  if (result.success) return { success: true, quote: result.data };
  return {
    success: false,
    errors: result.error.issues.map((issue) =>
      issue.path.length ? `${issue.path.join('.')}: ${issue.message}` : issue.message,
    ),
  };
};

/** The empty template */
export const readTemplate = () => new Uint8Array(readFileSync(TEMPLATE_PATH));

/** The template with the quote written in */
export const makeXlsx = (quote: Quote) => fillQuoteTemplate(readTemplate(), quote);

export const makePdf = async (renderer: PdfRenderer, quote: Quote) =>
  renderer.render(await renderQuoteHtml(quote, { fontCss: pdfFontCss() }));
