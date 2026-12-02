const yenFormat = new Intl.NumberFormat('ja-JP');

/** 1234567 -> "1,234,567" */
export const formatNumber = (value: number) => yenFormat.format(value);

/** 1234567 -> "¥1,234,567" */
export const formatYen = (value: number) => `¥${yenFormat.format(value)}`;

/** "2026-12-01" -> "2026年12月1日" */
export const formatDate = (isoDate: string) => {
  const [year, month, day] = isoDate.split('-').map(Number);
  return `${year}年${month}月${day}日`;
};
