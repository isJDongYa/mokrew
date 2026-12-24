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
import { LineViewport } from './virtual-list.js';
import { wrapText } from './width.js';

/** Wrap streamed plain text while retaining a small mutable suffix for split graphemes. */
export class StreamingText {
  private stable = new LineViewport<string>();
  private source = '';
  private suffix = '';
  private tail: string[] = [];

  constructor(readonly width: number) {}

  get length(): number { return this.stable.length + this.tail.length }

  update(text: string): void {
    if (text === this.source) return;
    const append = text.startsWith(this.source);
    if (!append) {
      this.stable = new LineViewport();
      this.suffix = '';
    }
    let pending = this.suffix + text.slice(append ? this.source.length : 0);
    this.source = text;
    if (!text) {
      this.tail = [];
      return;
    }
    const newline = pending.lastIndexOf('\n');
    if (newline >= 0) {
      this.stable.append(wrapText(pending.slice(0, newline), this.width));
      pending = pending.slice(newline + 1);
    }
    const wrapped = wrapText(pending, this.width);
    const split = Math.max(0, wrapped.length - 2);
    this.stable.append(wrapped.slice(0, split));
    this.tail = wrapped.slice(split);
    this.suffix = this.tail.join('');
  }

  slice(start: number, end: number): string[] {
    if (end <= this.stable.length) return this.stable.slice(start, end);
    return this.stable.slice(start, this.stable.length)
      .concat(this.tail.slice(Math.max(0, start - this.stable.length), end - this.stable.length));
  }
}
