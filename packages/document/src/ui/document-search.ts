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
export function documentMatch(root: Node, query: string, exact?: { offset: number; length: number }): Range | undefined {
  if (!query) return undefined;
  const owner = root.ownerDocument ?? window.document;
  const chunks: { node: Text; start: number }[] = [];
  let plain = '';
  const walker = owner.createTreeWalker(root, NodeFilter.SHOW_TEXT, {
    acceptNode: node => node.parentElement?.closest('button,select,textarea') || !node.textContent
      ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT,
  });
  while (walker.nextNode()) {
    const node = walker.currentNode;
    if (!(node instanceof (owner.defaultView?.Text ?? Text))) continue;
    chunks.push({ node, start: plain.length });
    plain += node.data;
  }
  const matcher = new RegExp(Array.from(query, character => '.*+?^$()[]{}|\\'.includes(character) ? '\\' + character : character).join(''), 'giu');
  if (exact) matcher.lastIndex = exact.offset;
  let found = matcher.exec(plain);
  if (exact && (found?.index !== exact.offset || found?.[0].length !== exact.length)) found = null;
  if (!found) return undefined;
  const start = chunks.findLast(chunk => chunk.start <= found.index);
  const end = chunks.findLast(chunk => chunk.start < found.index + found[0].length);
  if (!start || !end) return undefined;
  const range = owner.createRange();
  range.setStart(start.node, found.index - start.start);
  range.setEnd(end.node, found.index + found[0].length - end.start);
  return range;
}

export function selectMatch(range: Range, openPage?: (page: number) => void): void {
  const owner = range.startContainer.parentElement?.closest<HTMLElement>('[data-document-page]');
  if (owner?.hidden) openPage?.(Number(owner.dataset.documentPage));
  const selection = range.startContainer.ownerDocument?.getSelection();
  selection?.removeAllRanges();
  selection?.addRange(range);
  range.startContainer.parentElement?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
}

// Match ranges can appear several frames after the page or grid scrolls.
export function waitForDocumentMatch(read: () => Range | undefined, active: () => boolean, timeout = 2000): Promise<Range | undefined> {
  return new Promise(resolve => {
    const end = performance.now() + timeout;
    function check(): void {
      if (!active() || performance.now() >= end) { resolve(undefined); return }
      const range = read();
      if (range) resolve(active() ? range : undefined);
      else requestAnimationFrame(check);
    }
    check();
  });
}

export function locateDocumentMatch(root: HTMLElement, selector: string, query: string,
  active: () => boolean, exact?: { offset: number; length: number }): Promise<Range | undefined> {
  return waitForDocumentMatch(() => {
    const node = root.querySelector<HTMLElement>(selector);
    return node ? documentMatch(node, query, exact) : undefined;
  }, active);
}
