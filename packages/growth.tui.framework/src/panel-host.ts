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
import { insetRect, type Rect } from './geometry.js';

export interface PanelDefinition {
  id: string;
  title: string;
  disabled?: boolean;
  order?: number;
  metadata?: Record<string, unknown>;
}

export interface PanelHostOptions {
  activePanelId?: string;
}

export class PanelHost {
  private readonly panels = new Map<string, PanelDefinition>();
  private activePanelId: string | null = null;

  constructor(panels: PanelDefinition[] = [], options: PanelHostOptions = {}) {
    panels.forEach((panel) => this.register(panel));
    if (options.activePanelId) {
      this.activate(options.activePanelId);
    }
    if (!this.activePanelId) {
      this.activePanelId = this.visiblePanels()[0]?.id ?? null;
    }
  }

  register(panel: PanelDefinition): void {
    this.panels.set(panel.id, clonePanel(panel));
    if (!this.activePanelId && !panel.disabled) {
      this.activePanelId = panel.id;
    }
  }

  unregister(id: string): void {
    const wasActive = this.activePanelId === id;
    this.panels.delete(id);
    if (wasActive) {
      this.activePanelId = this.visiblePanels()[0]?.id ?? null;
    }
  }

  activate(id: string): boolean {
    const panel = this.panels.get(id);
    if (!panel || panel.disabled) return false;
    this.activePanelId = id;
    return true;
  }

  activateNext(): PanelDefinition | null {
    return this.activateRelative(1);
  }

  activatePrevious(): PanelDefinition | null {
    return this.activateRelative(-1);
  }

  activePanel(): PanelDefinition | null {
    if (!this.activePanelId) return null;
    const panel = this.panels.get(this.activePanelId);
    return panel && !panel.disabled ? clonePanel(panel) : null;
  }

  visiblePanels(): PanelDefinition[] {
    return orderedPanels(this.panels)
      .filter((panel) => !panel.disabled)
      .map(clonePanel);
  }

  allPanels(): PanelDefinition[] {
    return orderedPanels(this.panels).map(clonePanel);
  }

  layout(area: Rect, maxContentWidth: number): SinglePanelLayout {
    return resolveSinglePanelLayout(area, this.activePanelId ?? '', maxContentWidth);
  }

  private activateRelative(delta: number): PanelDefinition | null {
    const visible = this.visiblePanels();
    if (visible.length === 0) {
      this.activePanelId = null;
      return null;
    }

    const currentIndex = Math.max(0, visible.findIndex((panel) => panel.id === this.activePanelId));
    const nextIndex = (currentIndex + delta + visible.length) % visible.length;
    const next = itemAt(visible, nextIndex);
    this.activePanelId = next.id;
    return clonePanel(next);
  }
}

export interface SinglePanelLayout {
  activePanelId: string;
  panel: Rect;
  content: Rect;
}

export function resolveSinglePanelLayout(
  area: Rect,
  activePanelId: string,
  maxContentWidth: number,
): SinglePanelLayout {
  const panel = { ...area };
  const inner = insetRect(panel, 1);
  const contentWidth = Math.min(inner.width, Math.max(0, Math.floor(maxContentWidth)));
  return {
    activePanelId,
    panel,
    content: {
      x: inner.x + Math.floor((inner.width - contentWidth) / 2),
      y: inner.y,
      width: contentWidth,
      height: inner.height,
    },
  };
}

function clonePanel(panel: PanelDefinition): PanelDefinition {
  return {
    ...panel,
    metadata: panel.metadata ? { ...panel.metadata } : undefined,
  };
}

function orderedPanels(panels: Map<string, PanelDefinition>): PanelDefinition[] {
  return Array.from(panels.values())
    .map((panel, index) => ({ panel, index }))
    .sort((left, right) => (left.panel.order ?? left.index) - (right.panel.order ?? right.index))
    .map(({ panel }) => panel);
}
