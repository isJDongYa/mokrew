export function scrollWordPaperEdge(root: HTMLElement, point: Pick<PointerEvent, 'clientX' | 'clientY'>): boolean {
  const bounds = root.getBoundingClientRect();
  const speed = (cursor: number, start: number, size: number) => {
    if (cursor < start + 30) return -Math.min(18, (start + 30 - cursor) / 3);
    if (cursor > start + size - 30) return Math.min(18, (cursor - start - size + 30) / 3);
    return 0;
  };
  const top = root.scrollTop, left = root.scrollLeft;
  const dx = speed(point.clientX, bounds.left, root.clientWidth);
  const dy = speed(point.clientY, bounds.top, root.clientHeight);
  if (dx || dy) root.scrollBy(dx, dy);
  return top !== root.scrollTop || left !== root.scrollLeft;
}
