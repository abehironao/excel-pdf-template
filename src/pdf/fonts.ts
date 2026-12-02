import { readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { dirname, join } from 'node:path';
import { pathToFileURL } from 'node:url';

/**
 * Noto Sans JP from the @fontsource package (SIL Open Font License).
 * The font comes with the app, so the PDF looks the same on any server,
 * even when no Japanese font is installed.
 */
const fontDir = dirname(createRequire(import.meta.url).resolve('@fontsource/noto-sans-jp/400.css'));

const WEIGHTS = [400, 500, 700] as const;

/**
 * @font-face rules with the font files at `baseUrl`.
 * Each rule has a unicode-range, so the browser loads only the files for the characters on the page.
 */
export const fontFaceCss = (baseUrl: string) =>
  WEIGHTS.map((weight) => readFileSync(join(fontDir, `${weight}.css`), 'utf8'))
    .join('\n')
    .replaceAll('url(./files/', `url(${baseUrl}/files/`);

/** The path of a font file, from a URL such as `.../files/noto-sans-jp-0-400-normal.woff2` */
export const fontFilePath = (url: string) => {
  const fileName = new URL(url).pathname.split('/').pop() ?? '';
  // Only plain file names: no "../"
  if (!/^[\w.-]+$/.test(fileName)) throw new Error(`Invalid font file: ${fileName}`);
  return join(fontDir, 'files', fileName);
};

/** A file:// URL of the fonts, for HTML files that are opened in a browser */
export const localFontBaseUrl = () => pathToFileURL(fontDir).href;
