/** Styles of the quote. A4 portrait, the same layout as the Excel template. */
export const quoteStyles = `
@page { size: A4; margin: 14mm 14mm 12mm; }
* { box-sizing: border-box; margin: 0; padding: 0; }
body {
  font-family: 'Noto Sans JP', sans-serif;
  font-size: 9pt;
  line-height: 1.5;
  color: #1a1a1a;
  font-variant-numeric: tabular-nums;
}
h1 {
  font-size: 20pt;
  font-weight: 700;
  letter-spacing: 0.5em;
  text-align: center;
  padding-bottom: 2mm;
  border-bottom: 1.5pt double #1a1a1a;
  margin-bottom: 4mm;
}
.meta { display: flex; justify-content: flex-end; gap: 6mm; margin-bottom: 4mm; }
.header { display: grid; grid-template-columns: 1fr 66mm; gap: 8mm; margin-bottom: 5mm; }
.customer {
  display: flex;
  justify-content: space-between;
  align-items: baseline;
  gap: 3mm;
  font-size: 13pt;
  font-weight: 700;
  border-bottom: 0.75pt solid #1a1a1a;
  padding-bottom: 1mm;
  margin-bottom: 3mm;
}
/* The honorific stays at the right end of the line, like the Excel template */
.customer span { font-size: 11pt; flex-shrink: 0; }
.lead { margin-bottom: 3mm; }
.facts { display: grid; grid-template-columns: 18mm 1fr; row-gap: 1mm; margin-bottom: 4mm; }
.facts dt { color: #555; }
.amount {
  display: flex;
  align-items: baseline;
  gap: 4mm;
  border: 1pt solid #1a1a1a;
  padding: 2.5mm 4mm;
}
.amount .label { font-weight: 700; }
.amount .value { font-size: 17pt; font-weight: 700; margin-left: auto; }
.amount .note { font-size: 8pt; color: #555; }
.issuer { font-size: 8.5pt; line-height: 1.6; padding-top: 1mm; }
.issuer .name { font-size: 11pt; font-weight: 700; margin-bottom: 1mm; }
table { width: 100%; border-collapse: collapse; }
th, td { border: 0.5pt solid #555; padding: 0 2mm; height: 7mm; }
th { background: #eee; font-weight: 500; text-align: center; }
.items .no { width: 9mm; }
.items .qty { width: 14mm; }
.items .unit { width: 12mm; }
.items .price { width: 22mm; }
.items .rate { width: 13mm; }
.items .total { width: 28mm; }
.items td.no, .items td.unit, .items td.rate { text-align: center; }
.items td.qty, .items td.price, .items td.total { text-align: right; }
.reduced-note { font-size: 8pt; color: #555; margin-top: 1mm; }
.summary { width: 82mm; margin-left: auto; margin-top: 3mm; }
.summary th { text-align: left; width: 42mm; }
.summary td { text-align: right; }
.summary .grand th, .summary .grand td { font-weight: 700; font-size: 10.5pt; }
.notes { margin-top: 5mm; border: 0.5pt solid #555; padding: 2mm 3mm; min-height: 18mm; }
.notes h2 { font-size: 9pt; font-weight: 500; color: #555; margin-bottom: 1mm; }
.notes p { white-space: pre-line; }
`;
