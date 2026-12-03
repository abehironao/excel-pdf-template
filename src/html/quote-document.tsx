import { raw } from 'hono/html';
import { calculateQuote } from '../quote/calculate';
import { formatDate, formatNumber, formatYen } from '../quote/format';
import type { Issuer } from '../quote/issuer';
import { MAX_ITEMS, type Quote } from '../quote/schema';
import { quoteStyles } from './styles';

type QuoteDocumentProps = {
  quote: Quote;
  issuer: Issuer;
  /** @font-face rules. Fonts are given from outside, so the same HTML works in a browser and in the PDF. */
  fontCss: string;
};

/** The quote as an HTML page. Empty rows are added up to MAX_ITEMS, like the Excel template. */
export const QuoteDocument = ({ quote, issuer, fontCss }: QuoteDocumentProps) => {
  const totals = calculateQuote(quote);
  const emptyRows = MAX_ITEMS - quote.items.length;
  const hasReduced = quote.items.some((item) => item.taxRate === 8);

  return (
    <html lang="ja">
      <head>
        <meta charset="utf-8" />
        <title>{`御見積書 ${quote.quoteNo}`}</title>
        <style>{raw(fontCss + quoteStyles)}</style>
      </head>
      <body>
        <h1>御見積書</h1>

        <div class="meta">
          <span>見積番号: {quote.quoteNo}</span>
          <span>発行日: {formatDate(quote.issueDate)}</span>
        </div>

        <div class="header">
          <div>
            <p class="customer">
              {quote.customer.name}
              <span>{quote.customer.honorific}</span>
            </p>
            <p class="lead">下記のとおりお見積り申し上げます。</p>
            <dl class="facts">
              <dt>件名</dt>
              <dd>{quote.subject}</dd>
              <dt>有効期限</dt>
              <dd>{formatDate(quote.validUntil)}</dd>
            </dl>
            <p class="amount">
              <span class="label">お見積金額</span>
              <span class="value">{formatYen(totals.total)}</span>
              <span class="note">（税込）</span>
            </p>
          </div>

          <address class="issuer" style="font-style: normal">
            <p class="name">{issuer.name}</p>
            <p>〒{issuer.postalCode}</p>
            <p>{issuer.address}</p>
            <p>{issuer.building}</p>
            <p>TEL: {issuer.tel}</p>
            <p>登録番号: {issuer.registrationNo}</p>
            <p>担当: {issuer.person}</p>
          </address>
        </div>

        <table class="items">
          <thead>
            <tr>
              <th class="no">No.</th>
              <th>品名</th>
              <th class="qty">数量</th>
              <th class="unit">単位</th>
              <th class="price">単価</th>
              <th class="rate">税率</th>
              <th class="total">金額</th>
            </tr>
          </thead>
          <tbody>
            {quote.items.map((item, i) => (
              <tr>
                <td class="no">{i + 1}</td>
                <td>{item.name}</td>
                <td class="qty">{formatNumber(item.quantity)}</td>
                <td class="unit">{item.unit}</td>
                <td class="price">{formatNumber(item.unitPrice)}</td>
                <td class="rate">
                  {item.taxRate}%{item.taxRate === 8 && '※'}
                </td>
                <td class="total">{formatNumber(totals.lineAmounts[i]!)}</td>
              </tr>
            ))}
            {Array.from({ length: emptyRows }, (_, i) => (
              <tr>
                <td class="no">{quote.items.length + i + 1}</td>
                <td />
                <td />
                <td />
                <td />
                <td />
                <td />
              </tr>
            ))}
          </tbody>
        </table>
        {hasReduced && <p class="reduced-note">※ は軽減税率（8%）の対象です</p>}

        <table class="summary">
          <tbody>
            <tr>
              <th>小計（税抜）</th>
              <td>{formatYen(totals.subtotal)}</td>
            </tr>
            {totals.byRate.map((summary) => (
              <tr>
                <th>
                  {summary.rate}% 対象 {formatYen(summary.subtotal)}
                </th>
                <td>消費税 {formatYen(summary.tax)}</td>
              </tr>
            ))}
            <tr class="grand">
              <th>合計（税込）</th>
              <td>{formatYen(totals.total)}</td>
            </tr>
          </tbody>
        </table>

        <section class="notes">
          <h2>備考</h2>
          <p>{quote.notes}</p>
        </section>
      </body>
    </html>
  );
};
