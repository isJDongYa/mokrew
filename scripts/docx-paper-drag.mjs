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
export function paperTextDrag(call, evaluate) {
  return async (selector, start, end, reverse) => {
    const [a, b] = await evaluate('(' + ((selector, start, end) => {
      const p = document.querySelector(selector);
      p.scrollIntoView({ block: 'center' });
      const point = (offset, fraction) => {
        const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
        while (walker.nextNode()) {
          const node = walker.currentNode;
          if (node.parentElement.closest('[contenteditable=false],[aria-hidden=true]')) continue;
          if (offset >= node.length) { offset -= node.length; continue }
          const range = new Range();
          range.setStart(node, offset);
          range.setEnd(node, offset + 1);
          const box = range.getBoundingClientRect();
          const x = box.x + box.width * fraction, y = box.y + box.height / 2;
          if (!p.contains(document.elementFromPoint(x, y))) throw new Error('Obscured text at ' + offset);
          return { x, y };
        }
        throw new Error('Missing glyph in ' + selector);
      };
      return [point(start, .18), point(end - 1, .82)];
    }).toString() + ')(' + JSON.stringify(selector) + ',' + start + ',' + end + ')');
    const [from, to] = reverse ? [b, a] : [a, b];
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...from });
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...from, button: 'left', buttons: 1, clickCount: 1 });
    for (let i = 1; i <= 6; i++) await call('Input.dispatchMouseEvent', { type: 'mouseMoved', button: 'left', buttons: 1,
      x: from.x + (to.x - from.x) * i / 6, y: from.y + (to.y - from.y) * i / 6 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...to, button: 'left', clickCount: 1 });
    return { from, to };
  };
}
