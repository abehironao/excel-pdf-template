/** Builds templates/quote.xlsx. Run it after changing build-template.ts. */
import { buildQuoteTemplate } from '../excel/build-template';

const workbook = await buildQuoteTemplate();
await workbook.xlsx.writeFile('templates/quote.xlsx');
console.log('Wrote templates/quote.xlsx');
