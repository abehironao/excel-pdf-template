/**
 * Writes the sample quote to out/sample.html and out/sample.pdf.
 * Open the HTML in a browser to adjust the layout, then check the PDF.
 */
import { mkdirSync, writeFileSync } from 'node:fs';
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

console.log('Wrote out/sample.html and out/sample.pdf');
