export function parsePageRanges(value, total) {
  if (!value?.trim()) throw new Error('Hãy nhập phạm vi trang.');
  const pages = new Set();
  for (const token of value.split(',').map(x => x.trim()).filter(Boolean)) {
    const match = token.match(/^(\d+)(?:\s*[-:]\s*(\d+))?$/);
    if (!match) throw new Error(`Phạm vi không hợp lệ: ${token}`);
    const start = Number(match[1]), end = Number(match[2] || match[1]);
    if (start < 1 || end < start || end > total) throw new Error(`Trang phải nằm trong khoảng 1–${total}.`);
    for (let page = start; page <= end; page++) pages.add(page - 1);
  }
  return [...pages].sort((a, b) => a - b);
}
