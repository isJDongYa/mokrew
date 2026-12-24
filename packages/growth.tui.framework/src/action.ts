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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { KeyEvent } from './key.js';
import type { OperationMode } from './operation-mode.js';

export type ActionResult = unknown | Promise<unknown>;
export type ActionHandler<C = unknown> = (context: C) => ActionResult;

export interface ActionDefinition<C = unknown> {
  id: string;
  title: string;
  description?: string;
  run: ActionHandler<C>;
}

export class ActionRegistry<C = unknown> {
  private readonly actions = new Map<string, ActionDefinition<C>>();

  register(action: ActionDefinition<C>): void {
    this.actions.set(action.id, { ...action });
  }

  unregister(id: string): void {
    this.actions.delete(id);
  }

  get(id: string): ActionDefinition<C> | null {
    const action = this.actions.get(id);
    return action ? { ...action } : null;
  }

  list(): ActionDefinition<C>[] {
    return Array.from(this.actions.values())
      .sort((left, right) => left.id.localeCompare(right.id))
      .map((action) => ({ ...action }));
  }

  async run(id: string, context: C): Promise<unknown> {
    const action = this.actions.get(id);
    if (!action) throw new Error(`Unknown action: ${id}`);
    return action.run(context);
  }
}

export interface ModeActionBinding {
  mode: OperationMode;
  key: string;
  action: string;
  title?: string;
  group?: string;
  when?: (context: Record<string, unknown>) => boolean;
}

export interface ModeActionLayer {
  id: string;
  bindings: ModeActionBinding[];
  enabled?: (context: Record<string, unknown>) => boolean;
}

export interface ModeActionMatch {
  layerId: string;
  mode: OperationMode;
  key: string;
  action: string;
}

export class ModeActionMap {
  private readonly layers: ModeActionLayer[] = [];

  push(layer: ModeActionLayer): () => void {
    const normalized = cloneLayer(layer);
    this.layers.push(normalized);
    return () => this.remove(normalized.id);
  }

  remove(id: string): void {
    const index = this.layers.findIndex((layer) => layer.id === id);
    if (index !== -1) this.layers.splice(index, 1);
  }

  match(
    mode: OperationMode,
    event: KeyEvent,
    context: Record<string, unknown> = {},
  ): ModeActionMatch | null {
    if (event.kind !== 'key') return null;
    const key = normalizeActionKey(event);
    for (let index = this.layers.length - 1; index >= 0; index -= 1) {
      const layer = itemAt(this.layers, index);
      if (layer.enabled && !layer.enabled(context)) continue;
      const binding = layer.bindings.find((entry) => (
        entry.mode === mode
        && entry.key === key
        && (!entry.when || entry.when(context))
      ));
      if (binding) {
        return { layerId: layer.id, mode, key, action: binding.action };
      }
    }
    return null;
  }

  listLayers(): ModeActionLayer[] {
    return this.layers.map(cloneLayer);
  }
}

function cloneLayer(layer: ModeActionLayer): ModeActionLayer {
  return {
    id: layer.id,
    ...optionalField('enabled', layer.enabled),
    bindings: layer.bindings.map((binding) => ({ ...binding, key: normalizeActionKeyValue(binding.key) })),
  };
}

function normalizeActionKey(event: Extract<KeyEvent, { kind: 'key' }>): string {
  return normalizeActionKeyValue(event.text ?? event.name);
}

function normalizeActionKeyValue(value: string): string {
  return value.trim().toLowerCase();
}
