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
// Public types for Growth authors. Type-only imports keep the worker and the
// browser client independent from the Tree's implementation and Node runtime.
import type { Declaration, Trait } from '@mokrew/trait';
import type { GrowthContext } from './module.js';
export type { Declaration, Need, Trait } from '@mokrew/trait';
export type { Wiring } from './index.js';
export type { GrowthModule, GrowthContext, ResourceContext, StorageContext } from './module.js';

export type ViewSurface = 'panel' | 'editor' | 'sidebar' | 'bottom' | 'floating' | 'window' | 'message';

export interface GrowthManifest extends Declaration {
  readonly toolDefinitions?: readonly {
    name: string;
    operation: string;
    description: string;
    parameters?: Record<string, unknown>;
    readOnly?: boolean;
  }[];
  readonly viewDefinitions?: readonly {
    id: string;
    label: string;
    operation: string;
    module?: string;
    /** Destination, independent of the launcher. Defaults to a dockable panel. */
    surface?: ViewSurface;
    placement?: 'navigation' | 'settings' | 'status' | 'context';
    extensions?: readonly string[];
    shortcut?: string;
  }[];
  readonly peerExports?: readonly string[];
}

export type Operations = Record<string, (input: unknown) => unknown>;
export interface ProcessWiring {
  readonly declaration: GrowthManifest;
  use(contract: Trait, provider?: string): Operations;
  optional(contract: Trait, provider?: string): Operations | undefined;
}
export interface ProcessModule {
  start(wiring: ProcessWiring, context: GrowthContext): Operations | Promise<Operations>;
  healthy?(owner: Operations): boolean | Promise<boolean>;
  release?(owner: Operations): unknown;
}

export interface ViewContext {
  readonly signal: AbortSignal;
  /** Actual host, including the fallback when a native window is unavailable. */
  readonly surface: ViewSurface;
  /** Present only on a message card. Mounting a card never repeats the tool call. */
  readonly result?: { readonly text: string; readonly value?: unknown };
  readonly language: string;
  readonly path?: string;
  readonly workspace?: string;
  readonly readOnly?: boolean;
  invoke(input: unknown, operation?: string): Promise<unknown>;
}
type Dispose = () => void;
export interface ViewClient {
  mount(host: HTMLElement, context: ViewContext): void | Dispose | Promise<void | Dispose>;
}
