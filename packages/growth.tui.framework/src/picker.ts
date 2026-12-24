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
export interface PickerEntry<T = string> {
  id: string;
  label: string;
  value: T;
  disabled?: boolean;
  detail?: string;
}

export class PickerState<T = string> {
  private readonly entries: Array<PickerEntry<T>>;
  selectedIndex = 0;

  constructor(entries: Array<PickerEntry<T>>, selectedIndex = 0) {
    this.entries = entries.map(cloneEntry);
    this.selectedIndex = Math.max(0, Math.min(selectedIndex, Math.max(0, this.entries.length - 1)));
    if (this.selected()?.disabled) {
      this.move(1);
    }
  }

  items(): Array<PickerEntry<T>> {
    return this.entries.map(cloneEntry);
  }

  selected(): PickerEntry<T> | null {
    const selected = this.entries[this.selectedIndex];
    return selected ? cloneEntry(selected) : null;
  }

  move(delta: number): PickerEntry<T> | null {
    if (this.entries.length === 0) return null;
    const direction = delta >= 0 ? 1 : -1;
    let remaining = this.entries.length;
    let index = this.selectedIndex;

    while (remaining > 0) {
      index = (index + direction + this.entries.length) % this.entries.length;
      if (!itemAt(this.entries, index).disabled) {
        this.selectedIndex = index;
        return this.selected();
      }
      remaining -= 1;
    }

    return this.selected();
  }

  confirm(): T | null {
    const selected = this.entries[this.selectedIndex];
    return selected && !selected.disabled ? selected.value : null;
  }
}

function cloneEntry<T>(entry: PickerEntry<T>): PickerEntry<T> {
  return { ...entry };
}
