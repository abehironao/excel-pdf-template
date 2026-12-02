/** The company that issues the quote (fictional) */
export const issuer = {
  name: '株式会社サンプルイベント',
  postalCode: '100-0000',
  address: '東京都千代田区サンプル町 1-2-3',
  building: 'サンプルビル 5F',
  tel: '03-0000-0000',
  /** Registration number for qualified invoices (fictional) */
  registrationNo: 'T1234567890123',
  person: '営業部 山田',
};

export type Issuer = typeof issuer;
