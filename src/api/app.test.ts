import { readFileSync } from 'node:fs';
import { extractText, getDocumentProxy } from 'unpdf';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { readQuoteWorkbook } from '../excel/read-quote';
import { createPdfRenderer, type PdfRenderer } from '../pdf/pdf-renderer';
import { MAX_BODY_SIZE, createApp } from './app';

let renderer: PdfRenderer;
let app: ReturnType<typeof createApp>;
beforeAll(async () => {
  renderer = await createPdfRenderer();
  app = createApp({ renderer });
});
afterAll(() => renderer.close());

const quote = () => JSON.parse(readFileSync('examples/quote.json', 'utf8'));

const postJson = (path: string, body: unknown) =>
  app.request(path, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: typeof body === 'string' ? body : JSON.stringify(body),
  });

const upload = (file?: Blob) => {
  const form = new FormData();
  if (file) form.append('file', file, 'quote.xlsx');
  return app.request('/api/conversions', { method: 'POST', body: form });
};

const pdfText = async (response: Response) => {
  const pdf = await getDocumentProxy(new Uint8Array(await response.arrayBuffer()));
  const { text, totalPages } = await extractText(pdf, { mergePages: true });
  return { text, totalPages };
};

describe('API', () => {
  it('GET /health', async () => {
    const response = await app.request('/health');
    expect(await response.json()).toEqual({ status: 'ok' });
  });

  it('GET / shows the upload page', async () => {
    const response = await app.request('/');
    expect(response.headers.get('Content-Type')).toMatch(/^text\/html/);
    expect(await response.text()).toContain('action="/api/conversions"');
  });

  it('GET /api/template sends the empty template', async () => {
    const response = await app.request('/api/template');
    expect(response.headers.get('Content-Disposition')).toBe(
      'attachment; filename="quote-template.xlsx"',
    );
    const result = await readQuoteWorkbook(new Uint8Array(await response.arrayBuffer()));
    expect(!result.success && result.errors).toContain('見積番号を入力してください');
  });

  describe('POST /api/quotes/xlsx', () => {
    it('makes an .xlsx that can be read again', async () => {
      const response = await postJson('/api/quotes/xlsx', quote());
      expect(response.status).toBe(200);
      expect(response.headers.get('Content-Disposition')).toBe(
        'attachment; filename="Q-2026-0001.xlsx"',
      );
      const result = await readQuoteWorkbook(new Uint8Array(await response.arrayBuffer()));
      expect(result.success && result.quote.quoteNo).toBe('Q-2026-0001');
    });

    it('returns 400 with the errors', async () => {
      const data = quote();
      data.items[1].unitPrice = -1;
      const response = await postJson('/api/quotes/xlsx', data);
      expect(response.status).toBe(400);
      expect(((await response.json()) as { errors: string[] }).errors[0]).toMatch(
        /^items\.1\.unitPrice: /,
      );
    });

    it('returns 400 for a body that is not JSON', async () => {
      const response = await postJson('/api/quotes/xlsx', '{');
      expect(response.status).toBe(400);
      expect(await response.json()).toEqual({ errors: ['JSON を読み込めませんでした'] });
    });
  });

  it('POST /api/quotes/pdf makes a one-page PDF', async () => {
    const response = await postJson('/api/quotes/pdf', quote());
    expect(response.headers.get('Content-Type')).toBe('application/pdf');
    expect(response.headers.get('Content-Disposition')).toBe(
      'attachment; filename="Q-2026-0001.pdf"',
    );
    const { text, totalPages } = await pdfText(response);
    expect(totalPages).toBe(1);
    expect(text).toContain('¥319,296');
  });

  describe('POST /api/conversions', () => {
    it('makes a PDF from the uploaded .xlsx', async () => {
      const xlsx = await (await postJson('/api/quotes/xlsx', quote())).blob();
      const response = await upload(xlsx);
      expect(response.status).toBe(200);
      expect(response.headers.get('Content-Disposition')).toBe(
        'attachment; filename="Q-2026-0001.pdf"',
      );
      expect((await pdfText(response)).text).toContain('¥319,296');
    });

    it('returns the errors of the Excel file', async () => {
      const response = await upload(new Blob([readFileSync('templates/quote.xlsx')]));
      expect(response.status).toBe(400);
      expect(((await response.json()) as { errors: string[] }).errors).toContain(
        '見積番号を入力してください',
      );
    });

    it('returns 400 for a file that is not .xlsx', async () => {
      const response = await upload(new Blob(['hello']));
      expect(await response.json()).toEqual({
        errors: ['Excel ファイル（.xlsx）を読み込めませんでした'],
      });
    });

    it('returns 400 without a file', async () => {
      const response = await upload();
      expect(response.status).toBe(400);
      expect(await response.json()).toEqual({
        errors: ['file に .xlsx ファイルを指定してください'],
      });
    });

    it('returns 413 for a large file', async () => {
      const response = await upload(new Blob([new Uint8Array(MAX_BODY_SIZE + 1)]));
      expect(response.status).toBe(413);
    });
  });
});
