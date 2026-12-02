import { chromium, type Browser } from 'playwright';
import { fontFaceCss, fontFilePath } from './fonts';

/** The HTML loads fonts from this origin. Requests to it are answered from local files. */
const FONT_ORIGIN = 'https://fonts.local';

/** @font-face rules to put in the HTML that is turned into a PDF */
export const pdfFontCss = () => fontFaceCss(FONT_ORIGIN);

export type PdfRenderer = {
  render: (html: string) => Promise<Uint8Array>;
  close: () => Promise<void>;
};

/**
 * Starts Chromium once and reuses it for every PDF.
 * Starting Chromium takes about a second, so do not start it for each PDF.
 */
export const createPdfRenderer = async (): Promise<PdfRenderer> => {
  const browser: Browser = await chromium.launch();

  return {
    render: async (html) => {
      const page = await browser.newPage();
      try {
        await page.route(`${FONT_ORIGIN}/**`, (route) =>
          route.fulfill({ path: fontFilePath(route.request().url()) }),
        );
        await page.setContent(html, { waitUntil: 'load' });
        // Wait until the fonts for the characters on the page are loaded
        await page.evaluate('document.fonts.ready');
        // Paper size and margins come from @page in the CSS
        return await page.pdf({ preferCSSPageSize: true, printBackground: true });
      } finally {
        await page.close();
      }
    },
    close: () => browser.close(),
  };
};
