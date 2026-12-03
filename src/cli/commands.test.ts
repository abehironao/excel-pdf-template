import { mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { extractText, getDocumentProxy } from 'unpdf';
import { beforeEach, describe, expect, it } from 'vitest';
import { convert, generate } from './commands';

let outDir: string;
beforeEach(() => {
  outDir = mkdtempSync(join(tmpdir(), 'quote-'));
});

const pdfText = async (path: string) => {
  const pdf = await getDocumentProxy(new Uint8Array(readFileSync(path)));
  const { text, totalPages } = await extractText(pdf, { mergePages: true });
  return { text, totalPages };
};

describe('generate', () => {
  it('makes an .xlsx and a .pdf from JSON', async () => {
    const result = await generate('examples/quote.json', outDir);
    expect(result).toEqual({
      success: true,
      files: [join(outDir, 'Q-2026-0001.xlsx'), join(outDir, 'Q-2026-0001.pdf')],
    });
  });

  it('shows where the JSON is wrong', async () => {
    const json = JSON.parse(readFileSync('examples/quote.json', 'utf8'));
    json.items[1].unitPrice = -1;
    const path = join(outDir, 'bad.json');
    writeFileSync(path, JSON.stringify(json));
    const result = await generate(path, outDir);
    expect(result.success).toBe(false);
    expect(!result.success && result.errors[0]).toMatch(/^items\.1\.unitPrice: /);
  });
});

describe('convert', () => {
  it('makes a one-page PDF from the generated Excel file', async () => {
    await generate('examples/quote.json', outDir);
    const result = await convert(join(outDir, 'Q-2026-0001.xlsx'), join(outDir, 'pdf'));
    expect(result).toEqual({ success: true, files: [join(outDir, 'pdf', 'Q-2026-0001.pdf')] });

    const { text, totalPages } = await pdfText(join(outDir, 'pdf', 'Q-2026-0001.pdf'));
    expect(totalPages).toBe(1);
    expect(text).toContain('¥319,296');
  });

  it('returns the errors of the Excel file', async () => {
    const result = await convert('templates/quote.xlsx', outDir);
    expect(result.success).toBe(false);
    expect(!result.success && result.errors).toContain('見積番号を入力してください');
  });

  it('reports a missing file', async () => {
    expect(await convert(join(outDir, 'none.xlsx'), outDir)).toEqual({
      success: false,
      errors: [`ファイルが見つかりません: ${join(outDir, 'none.xlsx')}`],
    });
  });
});
