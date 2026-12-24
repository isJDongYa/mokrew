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
import { paintGlyphEffects } from './word-format-settings.js';
import { element } from '@mokrew/workbench/ui/elements';
import { numeric, object, solidColor, type Fields } from '@mokrew/contracts/field-values';

export function paintWordFontHover(range: Range, format: Fields): (() => void) | undefined {
  const owner = range.commonAncestorContainer;
  if (!owner.isConnected || range.collapsed) return;
  const document = owner.ownerDocument;
  if (!document) return;
  const walk = document.createTreeWalker(owner, NodeFilter.SHOW_TEXT);
  const parts: { node: Text; first: number; last: number }[] = [];
  for (let node = owner instanceof Text ? owner : walk.nextNode(); node; node = walk.nextNode()) {
    if(!(node instanceof Text))continue;
    if (!range.intersectsNode(node) || node.parentElement?.closest('[contenteditable="false"], .word-list-marker')) continue;
    const first = node === range.startContainer ? range.startOffset : 0;
    const last = node === range.endContainer ? range.endOffset : node.length;
    if (last > first) parts.push({ node, first, last });
  }
  // Replacing text nodes shifts both endpoints of the live inactive highlight.
  // The temporary spans draw their own selection until the original nodes return.
  const inactive = CSS.highlights?.get('word-paper-inactive');
  const highlight = [...inactive ?? []].find((item): item is Range => item instanceof Range && item.intersectsNode(owner));
  const original = highlight && new StaticRange({
    startContainer: highlight.startContainer, startOffset: highlight.startOffset,
    endContainer: highlight.endContainer, endOffset: highlight.endOffset,
  });
  if (highlight) inactive?.delete(highlight);
  const restore = parts.map(({ node, first, last }) => {
    const sample = element('span', 'word-font-hover-preview', node.data.slice(first, last));
    if (typeof format.fontFamily === 'string') sample.style.fontFamily = format.fontFamily;
    if (typeof format.fontSize === 'number') sample.style.fontSize = format.fontSize + 'pt';
    if (typeof format.bold === 'boolean') sample.style.fontWeight = format.bold ? '700' : '400';
    if (typeof format.italic === 'boolean') sample.style.fontStyle = format.italic ? 'italic' : 'normal';
    if (solidColor(format.color)) sample.style.color = solidColor(format.color);
    if ('glyphFill' in format) {
      sample.style.webkitTextFillColor=format.glyphFill==='none'?'transparent':'currentColor';
      const line=object(format.glyphOutline);
      sample.style.webkitTextStroke=numeric(line.width)>0 ? line.width+'pt '+(solidColor(line.color)||'currentColor') : '0 transparent';
    }
    if (Object.keys(format).some(key=>key.startsWith('glyph'))) paintGlyphEffects(sample,format);
    const before = document.createTextNode(node.data.slice(0, first));
    const after = document.createTextNode(node.data.slice(last));
    node.replaceWith(before, sample, after);
    return () => {
      sample.replaceWith(node);
      before.remove();
      after.remove();
    };
  });
  return () => {
    for (const undo of restore) undo();
    if (inactive && highlight && original && CSS.highlights?.get('word-paper-inactive') === inactive
      && original.startContainer.isConnected && original.endContainer.isConnected) {
      highlight.setStart(original.startContainer, original.startOffset);
      highlight.setEnd(original.endContainer, original.endOffset);
      inactive.add(highlight);
    }
  };
}
