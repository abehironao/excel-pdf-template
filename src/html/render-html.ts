import { issuer as defaultIssuer, type Issuer } from '../quote/issuer';
import type { Quote } from '../quote/schema';
import { QuoteDocument } from './quote-document';

/** Renders the quote to a full HTML document */
export const renderQuoteHtml = async (
  quote: Quote,
  { fontCss = '', issuer = defaultIssuer }: { fontCss?: string; issuer?: Issuer } = {},
) => {
  const body = await QuoteDocument({ quote, issuer, fontCss }).toString();
  return `<!doctype html>${body}`;
};
