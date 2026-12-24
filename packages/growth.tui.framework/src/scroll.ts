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
export interface ScrollStateOptions {
  viewportSize: number;
  contentSize: number;
  sticky?: 'start' | 'end' | false;
}

export class ScrollState {
  viewportSize: number;
  contentSize: number;
  offset: number;
  private sticky: 'start' | 'end' | false;
  private stickyAtEnd: boolean;

  constructor(options: ScrollStateOptions) {
    this.viewportSize = Math.max(0, Math.floor(options.viewportSize));
    this.contentSize = Math.max(0, Math.floor(options.contentSize));
    this.sticky = options.sticky ?? false;
    this.offset = this.sticky === 'end' ? this.maxOffset() : 0;
    this.stickyAtEnd = this.sticky === 'end';
  }

  updateViewportSize(size: number): void {
    this.viewportSize = Math.max(0, Math.floor(size));
    this.reconcileAfterSizeChange();
  }

  updateContentSize(size: number): void {
    this.contentSize = Math.max(0, Math.floor(size));
    this.reconcileAfterSizeChange();
  }

  scrollBy(delta: number): void {
    this.offset = this.clampOffset(this.offset + Math.floor(delta));
    this.stickyAtEnd = this.offset === this.maxOffset() && this.sticky === 'end';
  }

  scrollToStart(): void {
    this.offset = 0;
    this.stickyAtEnd = false;
  }

  scrollToEnd(): void {
    this.offset = this.maxOffset();
    this.stickyAtEnd = this.sticky === 'end';
  }

  maxOffset(): number {
    return Math.max(0, this.contentSize - this.viewportSize);
  }

  private reconcileAfterSizeChange(): void {
    if (this.sticky === 'end' && this.stickyAtEnd) {
      this.offset = this.maxOffset();
    } else {
      this.offset = this.clampOffset(this.offset);
    }
  }

  private clampOffset(value: number): number {
    return Math.max(0, Math.min(this.maxOffset(), value));
  }
}
