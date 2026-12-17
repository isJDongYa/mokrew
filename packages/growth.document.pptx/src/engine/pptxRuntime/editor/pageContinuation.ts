type Fields = Readonly<Record<string, any>>;
type Line = { paragraph: number; bounds: { y: number; height: number } };
type Unit = { start: number; end: number; lines: number; top: number; bottom: number; number?: number };

export function continuationPolicy(slide: Fields, shape: Fields) {
  const timing = !!(slide.activeTiming || slide.animations?.length);
  const policy = { notes: 'repeat', timing: timing ? 'review' : 'none', section: 'inherit', otherShapes: 'repeat' };
  const conflicts = [];
  if (timing) conflicts.push({ reason: 'timing-targets', slideId: slide.id, shapeId: shape.id });
  if (slide.comments?.length || slide.modernComments?.length) {
    conflicts.push({ reason: 'review-anchors', slideId: slide.id, shapeId: shape.id });
  }
  return { policy, conflicts };
}

// Split only at native paragraph boundaries. Keep nested levels with the
// parent item. A copied list carries its original numbering across the break.
export function paragraphPages(slide: Fields, shape: Fields, options: Fields, box: Fields) {
  const { policy, conflicts } = continuationPolicy(slide, shape);
  const rows: Fields[] = shape.textBody?.paragraphs ?? [];
  const { maxLines = 256, maxHeight = shape.bounds.height } = options;
  if (shape.type !== 'shape' || !rows.length || !Number.isSafeInteger(maxLines) || maxLines < 1 ||
    !Number.isSafeInteger(maxHeight) || maxHeight <= 0) throw new Error('需要指定原生文字框和有效的续页行数或高度。');
  const blocked = (reason: string, paragraph = 0) => ({ conflicts: [{ reason, paragraph, shapeId: shape.id }], policy });
  if (conflicts.length) return { conflicts, policy };
  if (!box?.measured || box.truncated || box.columns !== 1 || box.rotated || shape.rotation || box.overflow.x > 0) {
    return blocked('requires-manual-layout');
  }
  const lines: Line[] = box.lines;
  const blocks: Unit[] = [];
  let last: { type: string; value: number } | undefined;
  for (const [index, paragraph] of rows.entries()) {
    if (paragraph.runs.some((run: Fields) => run.math)) return blocked('equation', index);
    const group = lines.filter(line => line.paragraph === index);
    if (!group.length) return blocked('no-measured-line', index);
    const top = group[0]!.bounds.y, bottom = group.at(-1)!.bounds.y + group.at(-1)!.bounds.height;
    if (paragraph.level > 0 && blocks.length) {
      const block = blocks.at(-1)!;
      block.end = index + 1;
      block.bottom = bottom;
      block.lines += group.length;
      continue;
    }
    const bullet = paragraph.bullet;
    if (bullet?.kind === 'number') {
      const value: number = bullet.explicitStart ?? (last && last.type === bullet.type ? last.value + 1 : bullet.startAt ?? 1);
      last = { type: bullet.type, value };
    } else last = undefined;
    blocks.push({ start: index, end: index + 1, top, bottom, lines: group.length,
      ...(last && bullet.explicitStart === undefined ? { number: last.value } : {}) });
  }
  const insets = Math.max(0, box.requiredHeight - (blocks.at(-1)!.bottom - blocks[0]!.top));
  const fits = (unit: Unit) => unit.lines <= maxLines && unit.bottom - unit.top + insets <= maxHeight + 1;
  const pages: Unit[] = [];
  for (const block of blocks) {
    if (!fits(block)) return blocked('indivisible-paragraph', block.start);
    const page = pages.at(-1);
    const joined = page && { ...page, end: block.end, bottom: block.bottom, lines: page.lines + block.lines };
    if (joined && fits(joined)) pages[pages.length - 1] = joined;
    else pages.push(block);
  }
  return { pages, policy, maxHeight, maxLines, expectedCount: rows.length };
}

export function checkConstraints(plan: Fields, options: Fields, layout: Fields) {
  const constraints = options.constraints ?? {};
  const { minFontSize, minScale, maxScale, maxLines, maxHeight } = constraints;
  if ([minFontSize, minScale, maxScale, maxLines, maxHeight].some(n => n !== undefined && (!Number.isFinite(n) || n <= 0))
      || minScale > 1 || maxScale < minScale || maxLines !== undefined && !Number.isInteger(maxLines)) throw new RangeError('排版约束值无效。');
  const conflicts: Fields[] = [];
  for (const target of plan.targets ?? []) {
    if (target.type !== 'shape') continue;
    const found = layout.changes.find((item: Fields) => item.slideId === target.slideId &&
      item.after.shapeId === target.shapeId && !item.after.cellId);
    const box = found?.after;
    const reason = !box?.measured ? 'unmeasured' : box.lineCount > maxLines ? 'line-count'
      : box.requiredHeight > maxHeight ? 'height' : box.scale < minScale || box.scale > maxScale ? 'text-scale'
      : minFontSize && (!box.sizes.length || Math.min(...box.sizes) < minFontSize) ? 'font-size'
      : box.overflow.x || box.overflow.y || box.clippedRanges.length ? 'overflow' : undefined;
    if (reason) conflicts.push({ ...target, reason, measured: box, alternatives: ['shorten-text', 'continue-on-next-slide', 'change-layout'] });
  }
  return conflicts;
}
