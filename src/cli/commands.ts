import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { basename, extname, join } from 'node:path';
import { readQuoteWorkbook } from '../excel/read-quote';
import { createPdfRenderer } from '../pdf/pdf-renderer';
import type { Quote } from '../quote/schema';
import { makePdf, makeXlsx, parseQuote } from '../quote-files';

export type CommandResult =
  { success: true; files: string[] } | { success: false; errors: string[] };

const writePdf = async (quote: Quote, path: string) => {
  const renderer = await createPdfRenderer();
  try {
    writeFileSync(path, await makePdf(renderer, quote));
  } finally {
    await renderer.close();
  }
};

/** JSON data -> <quoteNo>.xlsx and <quoteNo>.pdf */
export const generate = async (jsonPath: string, outDir: string): Promise<CommandResult> => {
  let data: unknown;
  try {
    data = JSON.parse(readFileSync(jsonPath, 'utf8'));
  } catch {
    return { success: false, errors: [`JSON ファイルを読み込めませんでした: ${jsonPath}`] };
  }
  const result = parseQuote(data);
  if (!result.success) return result;

  const quote = result.quote;
  mkdirSync(outDir, { recursive: true });
  const xlsxPath = join(outDir, `${quote.quoteNo}.xlsx`);
  const pdfPath = join(outDir, `${quote.quoteNo}.pdf`);
  writeFileSync(xlsxPath, await makeXlsx(quote));
  await writePdf(quote, pdfPath);
  return { success: true, files: [xlsxPath, pdfPath] };
};

/** An .xlsx made from the template (maybe edited in Excel) -> .pdf with the same name */
export const convert = async (xlsxPath: string, outDir: string): Promise<CommandResult> => {
  let file: Uint8Array;
  try {
    file = new Uint8Array(readFileSync(xlsxPath));
  } catch {
    return { success: false, errors: [`ファイルが見つかりません: ${xlsxPath}`] };
  }
  const result = await readQuoteWorkbook(file);
  if (!result.success) return result;

  mkdirSync(outDir, { recursive: true });
  const pdfPath = join(outDir, `${basename(xlsxPath, extname(xlsxPath))}.pdf`);
  await writePdf(result.quote, pdfPath);
  return { success: true, files: [pdfPath] };
};
