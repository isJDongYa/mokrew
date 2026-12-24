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
import type { SlideCommand } from './slide-command.js';
import type { SlideCursor, SlideEditOptions } from './slide-edit-history.js';
import type { Tab } from '@mokrew/workbench/workbench';
import type { MenuAction } from '@mokrew/workbench/ui/elements';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeDisplay, OfficeView } from '@mokrew/document/ui/office-workbench';
import type { createOfficeRibbon } from '@mokrew/document/ui/office-ribbon';
import type { OutputHost } from '@mokrew/document/ui/document-output';
import type { createSlideViewControls } from './slide-view-controls.js';
import type { SlideInspector } from './slide-canvas-controls.js';
import type { SlideInlineEditor, SlideTextEntry } from './slide-inline-text.js';
import type { SlideMasterSelection } from './slide-master-view.js';
import type { SlidePageSelection, SlideNavigationEdit } from './slide-navigation.js';
import type { SlideContextControls } from './office-slides.js';

export type SlideEditorDocument = NonNullable<OutputHost['document']> & {
  mode: 'edit' | 'read'; cursor: number; cleanCursor: number; version: string; path?: string; dirty: boolean; canUndo: boolean; canRedo: boolean;
};

export type SlideEditorHost = OutputHost & {
  tab: Tab;
  scope: { id: string; session?: string; workspace: Tab['workspaceId'] };
  readonly document: SlideEditorDocument | undefined;
  readonly pending: Promise<void>;
  readonly switchingMode: boolean;
  readonly loading: boolean;
  view: OfficeView<SlideCommand>;
  panes: Omit<Parameters<typeof createSlideViewControls>[2], 'signal' | 'notes'> & {
    properties: HTMLElement; propertiesTitle: HTMLElement; navContent: HTMLElement;
    navigationTitle: HTMLElement; rulerTrack: HTMLElement;
    inspector: HTMLElement; ribbon: HTMLElement; ruler: HTMLElement; status: HTMLElement;
  };
  commands: {
    officeRibbon: ReturnType<typeof createOfficeRibbon>;
    mode: HTMLButtonElement; quickSave: HTMLButtonElement; undo: HTMLButtonElement; redo: HTMLButtonElement;
    fileCommands(): MenuAction[];
    shortcutPrefix: string;
    syncRibbon(): void;
    scheduleRibbon(): void;
    cancelRibbon(): void;
    readonly ribbonPending: boolean;
    found(query: string): void;
    printDocument(): Promise<void>;
    saveCurrentAs(): void;
    save(): Promise<void>;
    fileMenu: HTMLButtonElement;
    referenceAction(target: Element, separated?: boolean): MenuAction | undefined;
  };
  display: Partial<Record<OfficeDisplay, boolean>>;
  displayKey: string;
  syncDisplay(): void;
  renderInspector(): void;
  syncFontWarning(): void;
  watch(): Promise<void>;
  load(): Promise<void>;
  content(): void;
  read(fields?: Fields, signal?: AbortSignal): Promise<{ document: SlideEditorDocument; content: Fields }>;
  apply(data: Fields & SlideEditOptions): Promise<void>;
  command(data: SlideEditOptions & { command: SlideCommand }): void;
  reserveSave(prepare: (queued: Promise<void>) => Promise<void>): Promise<void>;
  pictureUrl(key: string): Promise<string>;
  download(resource: string, filename: string): Promise<void>;
};

export type SlidePanelState = {
  inspector: SlideInspector;
  master?: SlideMasterSelection;
  context?: SlideContextControls;
};

// Controllers read live selections from one cursor. Only undo entries,
// pending commands and inactive pages keep snapshots.
export type SlideEditorCursor = SlideCursor & Pick<SlideEditorHost, 'app' | 'lifetime' | 'document' | 'signal' | 'read'> & {
  commitInput(wait?: boolean, keepRejectedText?: boolean): Promise<void> | undefined;
  flush(allowRetainedDraft?: boolean): Promise<void>;
  documentRoot: HTMLElement;
  ribbon: HTMLElement;
  shortcutPrefix: string;
  readonly presentation: Fields;
  readonly editable: boolean;
  readonly pendingMutation: Promise<void>;
  readonly snapshotRevision: number | undefined;
  readonly page: number;
  readonly slideId: string;
  thumbnails: SlidePageSelection;
  cellEditors: WeakMap<HTMLElement, (range?: SlideTextEntry) => void>;
  inlineEditors: WeakMap<HTMLElement, SlideInlineEditor>;
  currentSlideInlineEditor(shapeId?: string, cellId?: string): SlideInlineEditor | undefined;
  activeSlideCell(): HTMLElement | undefined;
  inheritedFormat(node: HTMLElement): Fields | undefined;
  capture(anchor?: HTMLElement): { valid(): boolean; check(): void } | undefined;
  thumbnail(): string | undefined;
  selectShape(shape: HTMLElement, cell?: string): void;
  found(query: string): void;
  reload(): Promise<void>;
  edit(command: SlideCommand, navigation?: SlideNavigationEdit): Promise<void>;
};
