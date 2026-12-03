import { Hono, type Context } from 'hono';
import { bodyLimit } from 'hono/body-limit';
import { readQuoteWorkbook } from '../excel/read-quote';
import type { PdfRenderer } from '../pdf/pdf-renderer';
import { makePdf, makeXlsx, parseQuote, readTemplate } from '../quote-files';
import { UploadPage } from './upload-page';

export const MAX_BODY_SIZE = 1024 * 1024;

const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const PDF_TYPE = 'application/pdf';

/** Sends a file to download. The file names are ASCII only (e.g. Q-2026-0001.pdf). */
const download = (c: Context, body: Uint8Array, type: string, fileName: string) =>
  c.body(body as Uint8Array<ArrayBuffer>, 200, {
    'Content-Type': type,
    'Content-Disposition': `attachment; filename="${fileName}"`,
  });

const badRequest = (c: Context, errors: string[]) => c.json({ errors }, 400);

/** Reads the quote from a JSON body */
const quoteFromJson = async (c: Context) => {
  let data: unknown;
  try {
    data = await c.req.json();
  } catch {
    return { success: false as const, errors: ['JSON を読み込めませんでした'] };
  }
  return parseQuote(data);
};

/** The renderer is given from outside, so Chromium is started once for the server (or the tests). */
export const createApp = ({ renderer }: { renderer: PdfRenderer }) => {
  const app = new Hono();

  app.use(
    '/api/*',
    bodyLimit({
      maxSize: MAX_BODY_SIZE,
      onError: (c) => c.json({ errors: ['送信するデータは 1 MB 以下にしてください'] }, 413),
    }),
  );

  app.get('/', (c) => c.html(`<!doctype html>${UploadPage()}`));

  app.get('/health', (c) => c.json({ status: 'ok' }));

  app.get('/api/template', (c) => download(c, readTemplate(), XLSX_TYPE, 'quote-template.xlsx'));

  /** JSON -> .xlsx (the CLI's generate) */
  app.post('/api/quotes/xlsx', async (c) => {
    const result = await quoteFromJson(c);
    if (!result.success) return badRequest(c, result.errors);
    const xlsx = await makeXlsx(result.quote);
    return download(c, xlsx, XLSX_TYPE, `${result.quote.quoteNo}.xlsx`);
  });

  /** JSON -> .pdf (the CLI's generate) */
  app.post('/api/quotes/pdf', async (c) => {
    const result = await quoteFromJson(c);
    if (!result.success) return badRequest(c, result.errors);
    const pdf = await makePdf(renderer, result.quote);
    return download(c, pdf, PDF_TYPE, `${result.quote.quoteNo}.pdf`);
  });

  /** An .xlsx made from the template -> .pdf (the CLI's convert) */
  app.post('/api/conversions', async (c) => {
    let file: unknown;
    try {
      file = (await c.req.parseBody()).file;
    } catch {
      file = undefined;
    }
    if (!(file instanceof File)) {
      return badRequest(c, ['file に .xlsx ファイルを指定してください']);
    }
    const result = await readQuoteWorkbook(new Uint8Array(await file.arrayBuffer()));
    if (!result.success) return badRequest(c, result.errors);
    const pdf = await makePdf(renderer, result.quote);
    return download(c, pdf, PDF_TYPE, `${result.quote.quoteNo}.pdf`);
  });

  return app;
};
