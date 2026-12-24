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
import { Buffer } from './buffer.js';
import type { Rect } from './geometry.js';
import type { Widget } from './widgets.js';

export class TestFrame {
  readonly buffer: Buffer;

  constructor(width: number, height: number) {
    this.buffer = Buffer.empty(width, height);
  }

  render(widget: Widget, area: Rect): void {
    widget.render(this.buffer, area);
  }

  capturePlain(): string[] {
    return this.buffer.toPlainTextLines();
  }
}

interface ManualTimer {
  id: number;
  at: number;
  callback: () => void;
  cancelled: boolean;
}

export class ManualRuntimeClock {
  now = 0;

  private sequence = 0;
  private readonly timers = new Map<number, ManualTimer>();

  setTimer(callback: () => void, delayMs = 0): number {
    const id = ++this.sequence;
    this.timers.set(id, {
      id,
      at: this.now + Math.max(0, delayMs),
      callback,
      cancelled: false,
    });
    return id;
  }

  clearTimer(id: unknown): void {
    if (typeof id !== 'number') {
      return;
    }
    const timer = this.timers.get(id);
    if (!timer) {
      return;
    }
    timer.cancelled = true;
    this.timers.delete(id);
  }

  advance(ms: number): void {
    const target = this.now + Math.max(0, ms);
    while (true) {
      const next = this.nextDueTimer(target);
      if (!next) {
        break;
      }
      this.now = next.at;
      this.timers.delete(next.id);
      if (!next.cancelled) {
        next.callback();
      }
    }
    this.now = target;
  }

  runAll(): void {
    while (this.timers.size > 0) {
      const next = this.nextDueTimer(Number.POSITIVE_INFINITY);
      if (!next) {
        break;
      }
      this.advance(Math.max(0, next.at - this.now));
    }
  }

  private nextDueTimer(target: number): ManualTimer | null {
    let selected: ManualTimer | null = null;
    for (const timer of this.timers.values()) {
      if (timer.cancelled || timer.at > target) {
        continue;
      }
      if (!selected || timer.at < selected.at || (timer.at === selected.at && timer.id < selected.id)) {
        selected = timer;
      }
    }
    return selected;
  }
}
