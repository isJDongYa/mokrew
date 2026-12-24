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
import { itemAt } from '@mokrew/contracts/field-values';
import type { TuiDirection, TuiFocusTarget } from '@mokrew/contracts/tui';

export interface FocusOptions {
  disabled?: boolean;
}

interface FocusEntry {
  id: string;
  disabled: boolean;
  target?: TuiFocusTarget;
}

export class FocusManager {
  private readonly entries: FocusEntry[] = [];
  private activeIndex = -1;

  get activeId(): string | null {
    return this.activeIndex >= 0 ? this.entries[this.activeIndex]?.id ?? null : null;
  }

  layout(targets: readonly TuiFocusTarget[], preferred = this.activeId ?? undefined): void {
    this.entries.length = 0;
    for (const target of targets) this.entries.push({ id: target.id, disabled: Boolean(target.disabled), target });
    this.activeIndex = this.entries.findIndex(entry => entry.id === preferred && !entry.disabled);
    if (this.activeIndex < 0) this.activeIndex = this.entries.findIndex(entry => !entry.disabled);
  }

  direction(direction: TuiDirection): string | null {
    const current = this.entries[this.activeIndex]?.target;
    if (!current) return this.activeId;
    const horizontal = direction === 'left' || direction === 'right';
    const sign = direction === 'left' || direction === 'up' ? -1 : 1;
    const axis = (target: TuiFocusTarget) => horizontal ? target.x + target.width / 2 : target.y + target.height / 2;
    const lane = (target: TuiFocusTarget) => horizontal ? target.y : target.x;
    const stretch = (target: TuiFocusTarget) => horizontal ? target.height : target.width;
    let best = this.activeIndex;
    let score = Infinity;
    let laneMatch = false;
    for (const [index, entry] of this.entries.entries()) {
      const target = entry.target;
      if (!target || entry.disabled || index === this.activeIndex) continue;
      const forward = sign * (axis(target) - axis(current));
      if (forward <= 0) continue;
      const gap = Math.max(0, lane(target) - lane(current) - stretch(current),
        lane(current) - lane(target) - stretch(target));
      const aligned = Math.min(lane(target) + stretch(target), lane(current) + stretch(current))
        > Math.max(lane(target), lane(current));
      const lateral = Math.abs(lane(target) + stretch(target) / 2 - lane(current) - stretch(current) / 2);
      const distance = forward + gap * 4 + (aligned ? lateral * 0.03 : lateral);
      if (aligned && !laneMatch || aligned === laneMatch && distance < score) {
        best = index;
        score = distance;
        laneMatch = aligned;
      }
    }
    this.activeIndex = best;
    return this.activeId;
  }

  hit(x: number, y: number): string | undefined {
    return this.entries.find(({ target, disabled }) => target && !disabled && x >= target.x && y >= target.y
      && x < target.x + target.width && y < target.y + target.height)?.id;
  }

  register(id: string, options: FocusOptions = {}): void {
    if (this.entries.some((entry) => entry.id === id)) {
      throw new Error(`Focus entry already registered: ${id}`);
    }
    this.entries.push({ id, disabled: Boolean(options.disabled) });
    if (this.activeIndex === -1 && !options.disabled) {
      this.activeIndex = this.entries.length - 1;
    }
  }

  unregister(id: string): void {
    const index = this.entries.findIndex((entry) => entry.id === id);
    if (index === -1) return;
    this.entries.splice(index, 1);
    if (this.activeIndex === index) {
      this.activeIndex = -1;
      this.focusNext();
    } else if (this.activeIndex > index) {
      this.activeIndex -= 1;
    }
  }

  setDisabled(id: string, disabled: boolean): void {
    const index = this.entries.findIndex((entry) => entry.id === id);
    if (index === -1) return;
    itemAt(this.entries, index).disabled = disabled;
    if (disabled && this.activeIndex === index) {
      this.focusNext();
    } else if (this.activeIndex === -1 && !disabled) {
      this.activeIndex = index;
    }
  }

  focus(id: string): boolean {
    const index = this.entries.findIndex((entry) => entry.id === id);
    if (index === -1 || itemAt(this.entries, index).disabled) return false;
    this.activeIndex = index;
    return true;
  }

  focusNext(): string | null {
    return this.move(1);
  }

  focusPrevious(): string | null {
    return this.move(-1);
  }

  private move(delta: 1 | -1): string | null {
    const enabledCount = this.entries.filter((entry) => !entry.disabled).length;
    if (enabledCount === 0) {
      this.activeIndex = -1;
      return null;
    }

    let cursor = this.activeIndex;
    for (let attempts = 0; attempts < this.entries.length; attempts += 1) {
      cursor = (cursor + delta + this.entries.length) % this.entries.length;
      if (!itemAt(this.entries, cursor).disabled) {
        this.activeIndex = cursor;
        return itemAt(this.entries, cursor).id;
      }
    }

    return this.activeId;
  }
}
