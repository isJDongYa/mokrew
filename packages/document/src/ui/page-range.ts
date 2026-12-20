export function pdfPageRange(text: string, total: number, limit = 200, preserveOrder = false): number[] {
  const pages = new Set<number>();
  for (const part of text.split(/[,，]/u)) {
    const range = part.trim().match(/^(\d+)(?:\s*[-–]\s*(\d+))?$/u);
    if (!range) return [];
    const first = Number(range[1]), last = Number(range[2] ?? range[1]);
    if (!Number.isSafeInteger(first) || !Number.isSafeInteger(last) || first < 1 || last < first || last > total || last-first >= limit) return [];
    for (let page = first; page <= last; page++) pages.add(page);
  }
  if (pages.size > limit) return [];
  return preserveOrder ? [...pages] : [...pages].sort((a, b) => a-b);
}
