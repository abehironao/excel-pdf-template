const yenFormat = new Intl.NumberFormat('ja-JP');

/** 1234567 -> "1,234,567" */
export const formatNumber = (value: number) => yenFormat.format(value);

/** 1234567 -> "¥1,234,567" */
export const formatYen = (value: number) => `¥${yenFormat.format(value)}`;

/** "2026-12-01" (a date that the schema checked) */
export const isIsoDate = (value: string) => /^\d{4}-\d{2}-\d{2}$/.test(value);

/** "2026-12-01" -> "2026年12月1日". Other text, such as "今月末まで", is returned as it is. */
export const formatDate = (value: string) => {
  if (!isIsoDate(value)) return value;
  const [year, month, day] = value.split('-').map(Number);
  return `${year}年${month}月${day}日`;
};
