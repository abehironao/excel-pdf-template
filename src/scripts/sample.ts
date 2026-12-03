/**
 * Writes the sample quote to out/sample.html, out/sample.pdf and out/sample.xlsx.
 * Open the HTML in a browser to adjust the layout, then check the PDF.
 */
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { fillQuoteTemplate } from '../excel/fill-template';
import { renderQuoteHtml } from '../html/render-html';
import { fontFaceCss, localFontBaseUrl } from '../pdf/fonts';
import { createPdfRenderer, pdfFontCss } from '../pdf/pdf-renderer';
import { sampleQuote } from '../quote/sample';
import { quoteSchema } from '../quote/schema';

const quote = quoteSchema.parse(sampleQuote);
mkdirSync('out', { recursive: true });

writeFileSync(
  'out/sample.html',
  await renderQuoteHtml(quote, { fontCss: fontFaceCss(localFontBaseUrl()) }),
);

const renderer = await createPdfRenderer();
try {
  const pdf = await renderer.render(await renderQuoteHtml(quote, { fontCss: pdfFontCss() }));
  writeFileSync('out/sample.pdf', pdf);
} finally {
  await renderer.close();
}

const template = new Uint8Array(readFileSync('templates/quote.xlsx'));
writeFileSync('out/sample.xlsx', await fillQuoteTemplate(template, quote));

console.log('Wrote out/sample.html, out/sample.pdf and out/sample.xlsx');
