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
import type { Rect } from './geometry.js';

export interface ScrollBoxStateOptions {
  viewport: Rect;
  contentWidth: number;
  contentHeight: number;
  stickyX?: 'start' | 'end' | false;
  stickyY?: 'start' | 'end' | false;
}

export class ScrollBoxState {
  viewport: Rect;
  contentWidth: number;
  contentHeight: number;
  offsetX = 0;
  offsetY = 0;
  private readonly stickyX: 'start' | 'end' | false;
  private readonly stickyY: 'start' | 'end' | false;
  private stickyXActive: boolean;
  private stickyYActive: boolean;

  constructor(options: ScrollBoxStateOptions) {
    this.viewport = { ...options.viewport };
    this.contentWidth = Math.max(0, Math.floor(options.contentWidth));
    this.contentHeight = Math.max(0, Math.floor(options.contentHeight));
    this.stickyX = options.stickyX ?? false;
    this.stickyY = options.stickyY ?? false;
    this.stickyXActive = this.stickyX === 'end';
    this.stickyYActive = this.stickyY === 'end';
    if (this.stickyX === 'end') this.offsetX = this.maxOffsetX();
    if (this.stickyY === 'end') this.offsetY = this.maxOffsetY();
  }

  updateViewport(viewport: Rect): void {
    this.viewport = { ...viewport };
    this.reconcile();
  }

  updateContentSize(width: number, height: number): void {
    this.contentWidth = Math.max(0, Math.floor(width));
    this.contentHeight = Math.max(0, Math.floor(height));
    this.reconcile();
  }

  scrollBy(deltaX: number, deltaY: number): void {
    this.offsetX = clamp(this.offsetX + Math.floor(deltaX), 0, this.maxOffsetX());
    this.offsetY = clamp(this.offsetY + Math.floor(deltaY), 0, this.maxOffsetY());
    this.stickyXActive = this.stickyX === 'end' && this.offsetX === this.maxOffsetX();
    this.stickyYActive = this.stickyY === 'end' && this.offsetY === this.maxOffsetY();
  }

  scrollToStart(): void {
    this.offsetX = 0;
    this.offsetY = 0;
    this.stickyXActive = this.stickyX === 'start';
    this.stickyYActive = this.stickyY === 'start';
  }

  scrollToEnd(): void {
    this.offsetX = this.maxOffsetX();
    this.offsetY = this.maxOffsetY();
    this.stickyXActive = this.stickyX === 'end';
    this.stickyYActive = this.stickyY === 'end';
  }

  maxOffsetX(): number {
    return Math.max(0, this.contentWidth - this.viewport.width);
  }

  maxOffsetY(): number {
    return Math.max(0, this.contentHeight - this.viewport.height);
  }

  private reconcile(): void {
    this.offsetX = this.stickyX === 'end' && this.stickyXActive
      ? this.maxOffsetX()
      : clamp(this.offsetX, 0, this.maxOffsetX());
    this.offsetY = this.stickyY === 'end' && this.stickyYActive
      ? this.maxOffsetY()
      : clamp(this.offsetY, 0, this.maxOffsetY());
  }
}

function clamp(value: number, min: number, max: number): number {
  return Math.max(min, Math.min(max, value));
}
