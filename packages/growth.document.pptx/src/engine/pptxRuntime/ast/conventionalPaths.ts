/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import { posix } from 'node:path';

// The user confirms these moves before the separate archive is materialized.
// Use only the snapshot's part list and relationship graph at planning time.
type Link = { sourcePart: string; relationships: readonly { targetMode:string; target:string }[] };
type Source = {
  presentationPart: string;
  parts: readonly { partPath: string; contentType?:string }[];
  relationshipSets: readonly Link[];
};
export type PartMove = Readonly<{ from: string; to: string }>;
export function planConventionalPaths(source: Source, slides: readonly { partPath:string }[]) {
  const occupied = new Set(source.parts.map(p => p.partPath.toLowerCase()));
  for (const slide of slides) occupied.add(slide.partPath.toLowerCase());
  const moves: PartMove[] = [];
  const blockers: string[] = [];
  const move = (from:string, to:string) => {
    if (from === to) return;
    if (occupied.has(to.toLowerCase())) {
      blockers.push('副本的目标部件已存在 ' + to);
      return;
    }
    occupied.add(to.toLowerCase());
    moves.push(Object.freeze({ from, to }));
  };
  move(source.presentationPart, 'ppt/presentation.xml');
  for (const [index, slide] of slides.entries()) {
    if (/^ppt\/slides\/slide[0-9]+\.xml$/u.test(slide.partPath)) continue;
    let n = index + 1;
    while (occupied.has(('ppt/slides/slide' + n + '.xml').toLowerCase())) n++;
    move(slide.partPath, 'ppt/slides/slide' + n + '.xml');
  }
  let image = 1;
  for (const { partPath, contentType } of source.parts) {
    if (!contentType?.startsWith('image/') || !partPath.includes('%') || !/^ppt\/media\/[^/]+\.[a-zA-Z0-9]+$/u.test(partPath)) continue;
    const ext = posix.extname(partPath);
    while (occupied.has(('ppt/media/image' + image + ext).toLowerCase())) image++;
    move(partPath, 'ppt/media/image' + image++ + ext);
  }
  const moved = new Map(moves.map(item => [item.from,item.to]));
  for (const {sourcePart,relationships} of source.relationshipSets) {
    const next = moved.get(sourcePart);
    if (next && posix.dirname(next) !== posix.dirname(sourcePart) &&
      relationships.some(r => r.targetMode === 'External' && !/^[a-z][a-z0-9+.\-]*:/iu.test(r.target))) {
      blockers.push('移动部件将改变外部相对地址 ' + sourcePart);
    }
  }
  return { moves: Object.freeze(moves), blockers };
}
