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
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import type { DrawingNode } from '../ast/drawingExtensions.js';

// A speaker note is the body placeholder of the notes page. Its idx need
// not match the notes master. Footers and independent text are not notes.
export function pptxNotesBody(tree: DrawingNode | undefined, p: string) {
  if (!tree) return { issue: 'missing-notes-tree' };
  const select = (node: DrawingNode, name: string): DrawingNode[] => childOoxmlElements(node, p, name) as DrawingNode[];
  const labels: DrawingNode[] = [];
  const indexes = new Set<number>();
  function scan(node: DrawingNode) {
    for (const child of childOoxmlElements(node)) {
      if (child.name.namespaceUri === p && child.name.localName === 'ph') {
        indexes.add(Number(getOoxmlAttribute(child, '', 'idx') ?? 0));
        if (getOoxmlAttribute(child, '', 'type') === 'body') labels.push(child as DrawingNode);
      }
      scan(child as DrawingNode);
    }
  }
  scan(tree);
  if (!labels.length) {
    let index = 0;
    while (indexes.has(index)) index++;
    return { index };
  }
  if (labels.length !== 1) return { issue: 'ambiguous-notes-body' };
  // A nested or alternate branch has no unique direct write site.
  for (const shape of select(tree, 'sp')) {
    const properties = select(shape, 'nvSpPr');
    const drawing = properties.flatMap(node => select(node, 'nvPr'));
    const slots = drawing.flatMap(node => select(node, 'ph'));
    if (properties.length !== 1 || drawing.length !== 1 || slots.length !== 1 || slots[0] !== labels[0]) continue;
    const bodies = select(shape, 'txBody');
    if (bodies.length > 1) return { issue: 'ambiguous-notes-text' };
    return { shape, textBody: bodies[0] };
  }
  return { issue: 'unresolved-notes-body' };
}
