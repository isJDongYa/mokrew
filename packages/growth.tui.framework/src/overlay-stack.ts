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
import { containsPoint, type Rect } from './geometry.js';

export interface OverlayEntry {
  id: string;
  kind: string;
  rect: Rect;
  input?: 'modal' | 'escape-only' | 'none';
  closable?: boolean;
  zIndex?: number;
  escapePriority?: number;
  returnFocusId?: string | null;
  metadata?: Record<string, unknown>;
}

export class OverlayStack {
  private readonly overlays: OverlayEntry[] = [];

  push(overlay: OverlayEntry): void {
    this.pop(overlay.id);
    this.overlays.push(cloneOverlay(overlay));
  }

  pop(id?: string): OverlayEntry | null {
    if (id === undefined) {
      const overlay = this.overlays.pop();
      return overlay ? cloneOverlay(overlay) : null;
    }

    const index = this.overlays.findIndex((overlay) => overlay.id === id);
    if (index === -1) return null;
    const [overlay] = this.overlays.splice(index, 1);
    return overlay ? cloneOverlay(overlay) : null;
  }

  dismissEscape(): OverlayEntry | null {
    const overlay = this.escapeTarget();
    return overlay ? this.pop(overlay.id) : null;
  }

  top(): OverlayEntry | null {
    return this.renderOrder().at(-1) ?? null;
  }

  topInteractive(): OverlayEntry | null {
    return this.renderOrder().filter((overlay) => overlay.input === 'modal').at(-1) ?? null;
  }

  escapeTarget(): OverlayEntry | null {
    return this.overlays
      .map((overlay, index) => ({ overlay, index }))
      .filter(({ overlay }) => overlay.closable)
      .sort((left, right) => (
        (right.overlay.escapePriority ?? 0) - (left.overlay.escapePriority ?? 0)
        || (right.overlay.zIndex ?? 0) - (left.overlay.zIndex ?? 0)
        || right.index - left.index
      ))
      .map(({ overlay }) => cloneOverlay(overlay))[0] ?? null;
  }

  topAt(x: number, y: number): OverlayEntry | null {
    return this.renderOrder().filter((overlay) => containsPoint(overlay.rect, x, y)).at(-1) ?? null;
  }

  renderOrder(): OverlayEntry[] {
    return this.overlays
      .map((overlay, index) => ({ overlay, index }))
      .sort((left, right) => (left.overlay.zIndex ?? 0) - (right.overlay.zIndex ?? 0) || left.index - right.index)
      .map(({ overlay }) => cloneOverlay(overlay));
  }
}

function cloneOverlay(overlay: OverlayEntry): OverlayEntry {
  return {
    ...overlay,
    rect: { ...overlay.rect },
    metadata: overlay.metadata ? { ...overlay.metadata } : undefined,
  };
}
