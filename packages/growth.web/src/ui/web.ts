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
import { isWorkbenchRecord, readAccountStatus, readActionReply, readConversationReferences, readRuntimeConnection, readToolResult, readWorkbenchRecords } from '@mokrew/contracts/action-results';
import { isFileRevisions, isResource, readSnapshot } from '@mokrew/workbench/action-results';
import { choice, finite, flag, list, nullable, optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import { decodeBase64 } from '@mokrew/workbench/ui/values';
import { trackPointer } from '@mokrew/workbench/ui/pointer-gesture';
import type { DesktopBridge, OfficeWindow, WordWindow } from '@mokrew/contracts/desktop-bridge';
import { defaultAppearance, readAppearance, readEditorModes, readTypography } from '@mokrew/contracts/appearance';
import type { EditorFormat, EditorMode, TypographyPreferences } from '@mokrew/contracts/appearance';
import { documentForClose, finishDocumentExit, installedTab, moveDocumentTab } from './editor-tabs.js';
import { fileObservationKey } from '@mokrew/contracts/file-observation';
import type { FileObservation } from '@mokrew/contracts/file-observation';
import { readComposerDraft, resolveSessionHome, SessionDiagnosticView, withoutSubmission } from '@mokrew/workbench/session-ui';
import { approvalForSession } from '@mokrew/workbench/approval-ui';
import type { DiagnosticSource } from '@mokrew/workbench/session-ui';
import { officePasswordRequiredCode, pdfCertificateRequiredCode, pdfExternalXrefRequiredCode, pdfPasswordRequiredCode } from '@mokrew/contracts/pdf-protection';
import { isOfficeSaveConflictCode } from '@mokrew/contracts/document-version';
import { canOpenDocument, hasDocumentEditor, loadDocumentClient, loadDocumentWorkspace } from '@mokrew/workbench/ui/document-modules';
import { pptxDirectoryErrorCode, pptxModifyPasswordRequiredCode } from '@mokrew/contracts/presentation-protection';
import { extent, followEvents, sessionDraftKey, shrinkingDocks, tabKey, toolOwnerArgs, toolOwnerKey } from '@mokrew/workbench/workbench';
import type { Direction, Rect, SessionHome, Tab, ToolOwner } from '@mokrew/workbench/workbench';
import { captureWindowLayout, changeWindowLayout, displayedDocks, dockNumbers, editorTab, growthWindow, initialWindowLayout, showGrowthWindow,
  occupiedDocks, readWindowLayoutPresets, restoreWindowLayout, windowKind } from '@mokrew/workbench/window-layout';
import type { OccupiedDock, WindowAction, WindowKind, WindowLayout, WindowLayoutPreset } from '@mokrew/workbench/window-layout';
import { eventReader } from '@mokrew/contracts/entries';
import { browserSearchEngine } from '@mokrew/contracts/browser-search';
import { obj, isToolResult, parseJson, type JsonValue } from '@mokrew/contracts/json-values';
import { omitUndefined, setOptionalField, optionalField, tableKeys, isObject, strings } from '@mokrew/contracts/field-values';
import { errorText } from '@mokrew/contracts/schema';
import { diagnosticMessage, sendConfirmationMs } from '@mokrew/contracts/diagnostics';
import { availableViews, say, viewTab } from '@mokrew/workbench/workbench-ui';
import type { Language, Label, Snapshot } from '@mokrew/workbench/workbench-ui';
import type { ResultView, Session, ToolResult, WorkbenchRecord } from '@mokrew/contracts/schema';
import type { ConversationReference } from '@mokrew/contracts/references';
import { mergeReferences, parseReferences, referenceLabel } from '@mokrew/contracts/references';
import { Popups } from './dom.js';
import { eventElement, requiredElement, button, cursor, element, field, icon, input, resourceIcon } from '@mokrew/workbench/ui/elements';
import type { Anchor, MenuAction } from '@mokrew/workbench/ui/elements';
import { createSessionView, createTreeView } from './conversation.js';
import type { ComposerDraft, DraftInput } from './composer.js';
import { GrowthPopouts } from './growth-popouts.js';
import { growthView } from './growth-views.js';
import { createPanel } from './panels.js';
import { invoke, fileInspection, fileVersion, type InspectedFile } from '@mokrew/workbench/ui/panel-tools';
import type { Panel } from './panels.js';
import type { EditorLocation } from './editor.js';
import { editorStateForStorage, restoreEditorState, type EditorState } from './editor-state.js';
import { createManagement } from './management.js';
import { AccountControl } from './account.js';
import { showOnboarding } from './onboarding.js';
import { displayTheme, systemDark } from './theme.js';
import { createRailMore } from './rail-more.js';
import type { ManagementPage, Preferences, SettingsSection } from './management.js';
import { installTypography, readingSizeChanged } from './typography.js';
import { showTerminalWindow } from './terminal-window.js';
import { keepPathPickerOpen, openPathPicker } from '@mokrew/workbench/ui/path-picker';
export type { Panel, WordTabPosition } from './panels.js';
import type { RuntimeConnection } from '@mokrew/contracts/server';

const readFileRevisions = reader(isFileRevisions, 'file revisions');
const readResource = reader(isResource, 'resource');
const readSavedRecord = reader(nullable(isWorkbenchRecord), 'workbench record');
const isOpenDocument = shape({
  revision: finite, readOnlyRecommended: optional(flag), id: text, name: text, path: optional(text),
  mode: choice('edit', 'read'), format: choice('xlsx', 'pptx', 'docx', 'svg', 'pdf', 'markdown'),
  dirty: flag,
});
const readOpenDocument = reader(isOpenDocument, 'document');
const readVersionedDocument = reader(shape({
  revision: finite, readOnlyRecommended: optional(flag), id: text, name: text, path: optional(text),
  mode: choice('edit', 'read'), format: choice('xlsx', 'pptx', 'docx', 'svg', 'pdf', 'markdown'),
  dirty: flag, version: text,
}), 'document version');
const readRecoveryDocument = reader(shape({
  revision: finite, readOnlyRecommended: optional(flag), id: text, name: text, path: optional(text),
  mode: choice('edit', 'read'), format: choice('xlsx', 'pptx', 'docx', 'svg', 'pdf', 'markdown'),
  dirty: flag, docxRecovery: optional(shape({source: optional(text)})),
}), 'document recovery');
const readDocumentPreview = reader(shape({document: isOpenDocument, content: isObject}), 'document.preview');
const readSavedFile = reader(shape({name: text, path: text}), 'document.save');
const readSkill = reader(shape({name: text, body: text}), 'skill.show');

declare global {
  interface Window {
    confirmMokrewWordExit?: () => Promise<boolean>;
    flushMokrewWorkbench?: (restart?: boolean) => Promise<void>;
    mokrew?: DesktopBridge<Tab>;
  }
}

const slab = requiredElement('workbench');
const connection = requiredElement('connection');
const activity = requiredElement('activity');
const board = requiredElement('docks');
const status = requiredElement('status');
const notice = requiredElement('notice');
const compactWidth = 768;
const centerPages: Record<string, ManagementPage | undefined> = { settings: 'settings' };
const defaultSideWidth = () => Math.max(1, Math.round(extent * Math.min(.25, 224 / Math.max(1, innerWidth - 48))));
const graphicalLayout = () => initialWindowLayout(defaultSideWidth());
const extraRailWindows = new Set<WindowKind>(['archived']);
const windowEntries = [
  { id: 'sessions', label: 'sessionTree', icon: 'message-square', feature: 'sessions' },
  { id: 'session', label: 'session', icon: 'messages-square', feature: 'sessions' },
  { id: 'archived', label: 'archive', icon: 'archive', feature: 'sessions' },
  { id: 'files', label: 'files', icon: 'folder-open', feature: 'files' },
  { id: 'search', label: 'search', icon: 'search', feature: 'search' },
  { id: 'approvals', label: 'approvals', icon: 'shield-check', feature: 'approvals' },
  { id: 'skills', label: 'skills', icon: 'book-open', feature: 'skills' },
  { id: 'templates', label: 'systemPrompt', icon: 'file-text', feature: 'templates' },
  { id: 'editor', label: 'editor', icon: 'square-pen', feature: 'files' },
  { id: 'terminal', label: 'terminal', icon: 'square-terminal', feature: 'terminal' },
  { id: 'browser', label: 'browser', icon: 'globe', feature: 'browser' },
  { id: 'growth', label: 'extensions', icon: 'puzzle', feature: 'extensions' },
] as const satisfies { id: WindowKind; label: Label; icon: string; feature: string }[];

type EditorFile = Tab & { pinned?: boolean };
interface EditorTabs { files: EditorFile[]; activeFile?: string }
type OpenDocument = { revision: number; readOnlyRecommended?: boolean; id: string; name: string; path?: string; mode: EditorMode; format: EditorFormat; dirty: boolean };
interface WindowContent { session?: string; home?: SessionHome; editors: Record<string, EditorTabs>; panels?: Record<string, Tab> }
interface MountedWindow { body: HTMLElement; panel: Panel; language?: string; growth?: string }
function retained(key: string): JsonValue | undefined {
  try {
    const text = localStorage.getItem(key);
    return text ? parseJson(text) : undefined;
  } catch { return undefined }
}

function initialLanguage() {
  const language = retained('mokrew-language');
  return typeof language === 'string' ? language : defaultAppearance.language;
}

function initialTheme() {
  const theme = retained('mokrew-theme');
  return theme === 'dark' || theme === 'light' ? theme : defaultAppearance.theme;
}

const savedTab = shape<EditorFile>({
  type: text, name: text, sessionId: optional(text), homeWorkspaceId: optional(text), resource: optional(text),
  workspaceId: optional(text), path: optional(text), localFile: optional(text), mime: optional(text),
  readOnly: optional(flag), pinned: optional(flag),
});
const readEditorTabs = reader(shape<EditorTabs>({ files: list(savedTab), activeFile: optional(text) }), 'editor tabs');
const readToolLocations = reader(shape({ terminal: optional(text), browser: optional(text) }), 'tool locations');

const presentationTab = (tab: Tab) => installedTab(tab, 'pptx') && /\.pptx$/iu.test(tab.name);
const workbookTab = (tab: Tab) => installedTab(tab, 'xlsx');
const wordTab = (tab: Tab) => installedTab(tab, 'docx');

type WordFileTab = Tab & {wordPinned?:boolean; wordDraftOrigin?:string};
const pinnedWordTab = (tab:WordFileTab) => wordTab(tab) && tab.wordPinned === true;

function restoreEditor(data: EditorTabs, owner: ToolOwner): EditorTabs {
  const files = new Map<string, Tab>();
  let activeFile: string | undefined;
  for (const tab of data.files) {
    if (!editorTab(tab) || tab.type === 'editor' && !tab.localFile || tab.type === 'document' && tab.path && !tab.localFile) continue;
    const scoped = omitUndefined({ ...tab, sessionId: owner.sessionId, homeWorkspaceId: owner.homeWorkspaceId });
    if (scoped.type === 'document' && owner.homeWorkspaceId !== undefined) scoped.workspaceId ??= owner.homeWorkspaceId;
    const key = tabKey(scoped);
    files.set(key, scoped);
    if (data.activeFile === tabKey(tab)) activeFile = key;
  }
  return { files: [...files.values()], ...optionalField('activeFile', activeFile ?? [...files.keys()].at(-1)) };
}
function updateTabOverflow(strip: HTMLElement, revealActive = false): void {
  const row = strip.parentElement;
  if (row?.hasAttribute('data-editor-tabs')) {
    const controls = [...row.querySelectorAll<HTMLButtonElement>('.tab-pagination')];
    const room = strip.clientWidth + controls.reduce((sum, control) => sum + control.offsetWidth, 0);
    const content = [...strip.children].reduce((sum, tab) => sum + (tab instanceof HTMLElement ? tab.offsetWidth : 0), 0);
    row.toggleAttribute('data-tab-overflow', content > room + 1);
    if (revealActive) revealActiveTab(strip);
    const previous = controls[0];
    const next = controls[1];
    if (previous) previous.disabled = strip.scrollLeft <= 1;
    if (next) next.disabled = strip.scrollLeft + strip.clientWidth >= strip.scrollWidth - 1;
  } else if (revealActive && strip.classList.contains('browser-tabs')) revealActiveTab(strip);
}
function revealActiveTab(strip: HTMLElement): void {
  const active = strip.querySelector<HTMLElement>('.tab[data-active="true"]');
  if (!active) return;
  const visible = strip.getBoundingClientRect();
  const tab = active.getBoundingClientRect();
  if (tab.right > visible.right) strip.scrollLeft += tab.right - visible.right;
  else if (tab.left < visible.left) strip.scrollLeft += tab.left - visible.left;
}

export type { Popups } from './dom.js';
export class Workbench {
  documents: typeof import('@mokrew/growth.documents/ui') | undefined;

  private rememberWorkbook(tab: Tab) {
    if (workbookTab(tab) && tab.localFile && !tab.readOnly) {
      this.act(async () => (await loadDocumentClient('xlsx')).rememberWorkbook(this, tab));
    }
  }
  private token = '';
  private timer: number | undefined;
  private noticeError: Error | undefined;
  private updating: Promise<void> | undefined;
  private refreshAgain = false;
  private eventSignal?: AbortController;
  private readonly fileObserver = crypto.randomUUID();
  private readonly pptxEditors = new Map<string, string>();
  private pptxNavigation = 0;
  private cancelPptxOpen: (() => void) | undefined;
  private readonly pptxOpenFailures = new WeakSet<Error>();
  private pptxOpenNotice: number | undefined;
  private readonly fileObservers = new Map<HTMLElement, FileObservation[]>();
  private observationTimer: number | undefined;
  private observationRegistration = '';
  private observing = Promise.resolve();
  private offline = false;
  private clientScope: string | undefined;
  private target?: RuntimeConnection['target'];
  private desktopLocal = false;
  officeWindow:OfficeWindow<Tab> | undefined;
  wordWindows:WordWindow[]=[];
  private wordBinding='';
  private movingWord=false;
  get sheetWindow(){return this.officeWindow?.kind==='sheet'?this.officeWindow:undefined}
  private openingFiles = Promise.resolve();
  localRuntime = false;
  private browserHostToken: string | undefined;
  // /_ui/ is served by this workbench's host. An SSH route switches API
  // calls only, so the same module key can identify an unrelated local script.
  get routedRuntime() { return Boolean(this.target) }
  get nativeBrowser() { return Boolean(!this.target && this.browserHostToken && window.mokrew?.presentBrowser) }
  private get entry() { return window.mokrew ? 'desktop' : 'web' }
  async licenseAction(request: Record<string,unknown>, signal: AbortSignal) {
    const response = await fetch('/api/license', {
      method:'POST', credentials:'omit', signal, headers:{...this.headers(true),'x-mokrew-web-origin':location.origin,'content-type':'application/json'},
      body: JSON.stringify(request),
    });
    const result: unknown = await response.json();
    if (!response.ok) throw new Error(isObject(result) && typeof result.error === 'string' ? result.error : 'mk license');
    return result;
  }
  private headers(local = false) {
    const headers: Record<string, string> = { 'x-mokrew-entry': this.entry };
    if (this.token) headers.authorization = 'Bearer ' + this.token;
    else if (this.entry === 'web') headers['x-mokrew-web-origin'] = location.origin;
    if (this.browserHostToken) headers['x-mokrew-desktop-host'] = this.browserHostToken;
    if (this.clientScope) headers['x-mokrew-client-scope'] = this.clientScope;
    if (!local && this.target) headers['x-mokrew-target'] = this.target.route;
    return headers;
  }
  state?: Snapshot;
  readonly sessionDiagnostics = new SessionDiagnosticView();
  private composerScope: string | undefined;
  private layout: WindowLayout = graphicalLayout();
  private content: WindowContent = { editors: {} };
  language: Language = initialLanguage();
  theme: 'dark' | 'light' = initialTheme();
  private themePreference: Preferences['theme'] = this.theme;
  readonly account = new AccountControl(this);
  private railMore: ReturnType<typeof createRailMore> | undefined;
  private railKey = '';
  private readonly railControls = new Map<WindowKind, HTMLButtonElement>();
  private readonly initialFonts = readTypography({ conversationSize: Number(retained('mokrew-conversation-size') ?? defaultAppearance.conversationSize) });
  private savedFonts = this.initialFonts;
  private typography = this.initialFonts;
  private pendingFonts: Promise<void> | undefined;
  private fontRevision = 0;
  private editorModes: ReturnType<typeof readEditorModes> = {};
  private pendingEditorModes?: Promise<unknown>;
  get fonts(): Readonly<TypographyPreferences> { return this.typography }
  editorMode(format: EditorFormat): EditorMode | undefined { return this.editorModes[format] }
  rememberEditorMode(format: EditorFormat, mode: EditorMode): void {
    if (this.editorModes[format] === mode) return;
    this.editorModes[format] = mode;
    const write = (this.pendingEditorModes?.catch(() => undefined) ?? Promise.resolve()).then(() =>
      this.api('settings.set', { values: { appearance: { editorModes: { [format]: mode } } } }, undefined, true, true));
    this.pendingEditorModes = write;
    this.act(() => write);
  }
  popups = new Popups(requiredElement('overlays'));
  private readonly popouts = new GrowthPopouts(this, tab => this.openGrowth(tab, 'panel'));
  private readonly windows = new Map<WindowKind, MountedWindow>();
  editors = new Map<string, EditorState>();
  private readonly editorLocations = new Map<string, EditorLocation>();
  private readonly dirtyDocuments = new Set<string>();
  readonly pendingOfficeEdits=new Map<string,Promise<void>>();
  readonly worksheetBeforeSave=new Map<string,()=>Promise<void>>();
  private readonly pinnedPresentations = new Set<string>();
  private readonly drafts = new Map<string, ComposerDraft>();
  private readonly locations = new Map<string, { terminal?: string; browser?: string }>();
  private readonly storedEditors: Record<string, EditorTabs> = {};
  private readonly writes = new Map<string, Promise<WorkbenchRecord | null>>();
  private readonly storedValues = new Map<string, string>();
  private readonly pendingDrafts = new Map<string, number>();
  folds = new Set<string>();
  private draggedWindow: WindowKind | undefined;
  private draggedFile: string | undefined;
  private preview: HTMLElement | undefined;
  private dividerDrag: AbortController | undefined;
  private management: ReturnType<typeof createManagement> | undefined;
  private managementReturn: HTMLElement | undefined;
  private restoreWordSettings: (() => void) | undefined;
  private terminalShow = 0;
  private readonly terminalPopups = new Map<string, Window>();
  private compact = false;

  tr(label: Label, values?: Record<string, string | number>): string { return say(this.language, label, values) }
  get searchEngine() { return browserSearchEngine(obj(obj(this.state?.settings).runtime).browserSearchEngine) }
  storage(suffix = ''): string { return 'mokrew:' + this.state?.tree + (this.officeWindow&&(this.sheetWindow||suffix.startsWith(':window-'))?':'+this.officeWindow.kind+'-view:'+this.officeWindow.slot:'') + suffix }
  private saveLayout(layout = this.layout): void {
    localStorage.setItem(this.storage(':window-layout'), JSON.stringify(captureWindowLayout(layout)));
  }
  defaultLayout(): WindowLayout { return graphicalLayout() }
  layoutPresets(): WindowLayoutPreset[] {
    return readWindowLayoutPresets(retained(this.storage(':window-layout-presets')) ?? []);
  }
  private writeLayoutPresets(presets: WindowLayoutPreset[]): void {
    const key = this.storage(':window-layout-presets');
    if (presets.length) localStorage.setItem(key, JSON.stringify(presets));
    else localStorage.removeItem(key);
  }
  saveLayoutPreset(value: string, original?: string): void {
    const name = value.trim();
    if (!name) throw new Error(this.tr('layoutNameRequired'));
    const presets = this.layoutPresets();
    const previous = original === undefined ? undefined : presets.find(preset => preset.name === original);
    if (original !== undefined && !previous) throw new Error(this.tr('layoutPresetMissing'));
    if (presets.some(preset => preset !== previous && preset.name === name)) throw new Error(this.tr('layoutNameTaken'));
    this.writeLayoutPresets(previous ? presets.map(preset => preset === previous ? { ...preset, name } : preset)
      : [...presets, { name, layout: captureWindowLayout(this.layout) }]);
  }
  updateLayoutPreset(name: string): void {
    const presets = this.layoutPresets();
    if (!presets.some(preset => preset.name === name)) throw new Error(this.tr('layoutPresetMissing'));
    const layout = captureWindowLayout(this.layout);
    this.writeLayoutPresets(presets.map(preset => preset.name === name ? { name, layout } : preset));
  }
  deleteLayoutPreset(name: string): void {
    this.writeLayoutPresets(this.layoutPresets().filter(preset => preset.name !== name));
  }
  applyLayoutPreset(name?: string): void {
    if (name === undefined) { this.mutate({ type: 'reset', sideWidth: defaultSideWidth() }); return }
    const preset = this.layoutPresets().find(item => item.name === name);
    if (!preset) throw new Error(this.tr('layoutPresetMissing'));
    this.replaceLayout(this.supportedLayout(preset.layout));
  }
  private supportedLayout(layout: WindowLayout): WindowLayout {
    const windows = new Set<WindowKind>(this.availableWindows().map(window => window.id));
    for (const view of this.growthViews()) {
      const key = 'growth:' + view.resource;
      if (growthWindow(key)) windows.add(key);
    }
    const docks = occupiedDocks(layout).filter(dock => !windows.has(dock.window)).map(dock => dock.id);
    return docks.length ? changeWindowLayout(layout, { type: 'hide', docks }) : layout;
  }
  private saveContent(resumeGrowth = false): void {
    this.publishWordTabs();
    if(this.officeWindow)return;
    const { editors, ...window } = this.content;
    // Tab persistence is independent of the browser's window preferences.
    // Once a file is saved, quota failure must not interrupt the transition.
    const state = JSON.stringify({ ...window, resumeGrowth: resumeGrowth || undefined,
      growthBoot: this.state?.resumedGrowthSession ? this.state.cursor.boot : undefined });
    try { localStorage.setItem(this.storage(':window-content'), state) }
    catch (error) { console.warn('Cannot store window preferences', error) }
    for (const [owner, editor] of Object.entries(editors)) {
      const scope = this.recordScope(owner);
      void this.persist('editors', owner, scope, editor).catch((error: unknown) => this.report(error));
    }
  }
  private recordScope(owner: string): { workspace?: string; session?: string } {
    if (owner.startsWith('home:')) {
      const workspace = owner.slice(5);
      return this.state?.workspaces.some(item => item.id === workspace) ? { workspace } : {};
    }
    if (owner.startsWith('new:workspace:')) return { workspace: owner.slice(14) };
    if (owner === 'new') return { ...optionalField('workspace', this.state?.defaultWorkspaceId) };
    if (this.session(owner)?.archive) return {};
    return { session: owner };
  }
  private persist(kind: WorkbenchRecord['kind'], slot: string, scope: { workspace?: string; session?: string; file?: boolean },
    value: unknown, guardDraft = false): Promise<WorkbenchRecord | null> {
    if (!scope.workspace && !scope.session && !scope.file) return Promise.resolve(null);
    const id = kind + ':' + slot;
    const serialized = JSON.stringify(value);
    const queued = this.writes.get(id);
    if (serialized === this.storedValues.get(id) && queued) return queued;
    this.storedValues.set(id, serialized);
    const write = (queued?.catch(() => null) ?? Promise.resolve(null))
      .then(previous => this.api('workbench.save', { kind, slot, ...scope, value: parseJson(serialized),
        editorRevision: scope.file ? previous?.revision ?? 0 : undefined,
        composerRevision: guardDraft ? previous?.revision ?? 0 : undefined },
        kind === 'composer' ? AbortSignal.timeout(sendConfirmationMs) : undefined, kind === 'composer').then(readSavedRecord));
    this.writes.set(id, write);
    void write.catch(() => { if (this.writes.get(id) === write) this.storedValues.delete(id); });
    return write;
  }
  savedLocation(owner: ToolOwner, tool: 'terminal' | 'browser'): string | undefined {
    const key = toolOwnerKey(owner);
    return key ? this.locations.get(key)?.[tool] : undefined;
  }
  rememberLocation(owner: ToolOwner, tool: 'terminal' | 'browser', location: string): void {
    const key = toolOwnerKey(owner);
    if (!key || this.savedLocation(owner, tool) === location) return;
    const value = { ...this.locations.get(key), [tool]: location };
    this.locations.set(key, value);
    void this.persist('tools', key, this.recordScope(key), value).catch((error: unknown) => this.report(error));
  }
  private report(error: unknown): void { this.act(() => { throw error }); }
  get selectedSession(): string | undefined { return this.content.session }
  get toolOwner(): ToolOwner {
    const session = this.activeSession();
    return session ? { sessionId: session.id } : { ...optionalField('homeWorkspaceId', this.sessionHome().workspace) };
  }
  private editorTabs(owner = this.toolOwner): EditorTabs | undefined {
    const key = toolOwnerKey(owner);
    return key ? this.content.editors[key] : undefined;
  }
  openDocumentTabs(): readonly Tab[] {
    return this.editorTabs()?.files.filter(file => file.type === 'document' && file.resource) ?? [];
  }
  openPresentationTabs(owner = this.toolOwner): readonly Tab[] {
    return (this.editorTabs(owner)?.files ?? []).filter(tab => tab.resource && presentationTab(tab));
  }
  activeEditorFile(): Tab | undefined {
    const editor = this.editorTabs();
    return editor?.files.find(file => tabKey(file) === editor.activeFile);
  }
  private ownerWorkspace(owner: ToolOwner): string | undefined {
    return owner.sessionId ? this.session(owner.sessionId)?.workspaceId : owner.homeWorkspaceId;
  }
  private requireToolOwner(owner = this.toolOwner): ToolOwner {
    if (owner.sessionId) return { sessionId: this.requireSession(owner.sessionId) };
    if (owner.homeWorkspaceId && this.state?.workspaces.some(workspace => workspace.id === owner.homeWorkspaceId)) {
      return { homeWorkspaceId: owner.homeWorkspaceId };
    }
    throw new Error(this.tr('chooseWorkspace'));
  }
  private requireSession(id = this.selectedSession): string {
    const session = id ? this.session(id) : undefined;
    if (!session || session.archive) throw new Error(this.tr('selectCurrentSession'));
    return session.id;
  }
  saveFolds(): void { localStorage.setItem(this.storage(':folds'), JSON.stringify([...this.folds])) }
  editorBuffer(key: string): EditorState | undefined { return this.editors.get(key) }
  saveEditor(key: string, value: EditorState | null): Promise<WorkbenchRecord | null> {
    const parts = parseJson(key);
    if (!strings(parts)) return Promise.resolve(null);
    const [type, , , owner] = parts;
    const scope = type === 'local-file' ? { file: true } : owner && this.recordScope(owner);
    if (!scope) return Promise.resolve(null);
    if (value) this.editors.set(key, value);
    else this.editors.delete(key);
    const saved = this.persist('editor', key, scope, value && editorStateForStorage(value));
    void saved.catch((error: unknown) => this.report(error));
    return saved;
  }
  takeEditorLocation(key: string): EditorLocation | undefined {
    const location = this.editorLocations.get(key);
    this.editorLocations.delete(key);
    return location;
  }
  dirtyFile(paths: string[]): string | undefined {
    const matches = new Set(paths);
    const editors = Object.values(this.content.editors);
    for (const tab of editors.flatMap(editor => editor?.files ?? [])) {
      if (tab.type !== 'editor' || !tab.resource || !matches.has(tab.resource)) continue;
      const buffer = this.editorBuffer(tabKey(tab));
      if (buffer && buffer.text !== buffer.original) return tab.name;
    }
    return undefined;
  }
  refreshFiles(paths: string[]): void {
    if (!paths.length) return;
    const changed = new Set(paths);
    const panel = this.windows.get('editor')?.panel;
    if (panel?.refreshFiles) this.act(() => panel.refreshFiles?.(changed));
  }
  observeFiles(host: HTMLElement, paths: FileObservation[]): void {
    if (paths.length) this.fileObservers.set(host, paths);
    else this.fileObservers.delete(host);
    this.scheduleFileObservation();
  }
  fileRevision(kind: FileObservation['kind'], path: string): number | undefined {
    return this.state?.fileRevisions?.paths[fileObservationKey({ kind, path })];
  }
  private scheduleFileObservation(): void {
    if (this.observationTimer !== undefined) return;
    this.observationTimer = window.setTimeout(() => {
      this.observationTimer = undefined;
      this.syncFileObservation();
    }, 0);
  }
  private syncFileObservation(renew = false): void {
    const signal = this.eventSignal?.signal;
    if (!signal || signal.aborted || !this.state?.available.actions.includes('runtime.observeFiles')) return;
    this.observing = this.observing.catch(() => undefined).then(async () => {
      if (signal.aborted) return;
      const paths = new Map<string, FileObservation>();
      for (const [host, scopes] of this.fileObservers) {
        if (host.isConnected) for (const scope of scopes) paths.set(fileObservationKey(scope), scope);
      }
      const ordered = [...paths].sort(([a], [b]) => a < b ? -1 : a > b ? 1 : 0).slice(0, 512);
      const registration = JSON.stringify([this.state?.cursor.boot, ordered.map(([key]) => key)]);
      if (registration === this.observationRegistration && (!renew || !ordered.length)) return;
      if (!ordered.length && !this.observationRegistration) return;
      const revisions = readFileRevisions(await this.api('runtime.observeFiles',
        { client: this.fileObserver, paths: ordered.map(([, scope]) => scope) }, AbortSignal.any([signal, AbortSignal.timeout(sendConfirmationMs)])));
      this.observationRegistration = registration;
      if (Object.entries(revisions.paths).some(([key, version]) => this.state?.fileRevisions?.paths[key] !== version)) await this.refresh();
    });
    void this.observing.catch(() => { this.observationRegistration = '' });
  }
  draft(id: string): ComposerDraft {
    let entry = this.drafts.get(id);
    if (!entry) {
      entry = { value: { text: '', references: [] } };
      this.drafts.set(id, entry);
    }
    return entry;
  }
  isCurrentComposer(key: string): boolean { return this.composerScope === key }
  async validateDraftReferences(key: string, items: ConversationReference[]): Promise<ConversationReference[]> {
    if (!items.length) return [];
    const draft = this.draft(key);
    draft.validatingReferences = (draft.validatingReferences ?? 0) + 1;
    draft.update?.();
    try {
      const scope = this.recordScope(key);
      return readConversationReferences(await this.api('reference.validate', {
        ...scope, homeWorkspace: scope.workspace, references: parseReferences(items),
      },
        AbortSignal.timeout(sendConfirmationMs)));
    } finally {
      draft.validatingReferences -= 1;
      draft.update?.();
    }
  }
  async addConversationReferences(items: ConversationReference[]): Promise<void> {
    const session = this.activeSession();
    const key = session?.id ?? this.homeDraftKey();
    const entry = this.draft(key);
    if (entry.pending || approvalForSession(this.state, session)) {
      throw new Error(this.tr('approvalSwitchToResolve'));
    }
    const references = await this.validateDraftReferences(key, items);
    const current = this.activeSession();
    if ((current?.id ?? this.homeDraftKey()) !== key || entry.pending
      || approvalForSession(this.state, current)) return;
    const value = mergeReferences(entry.value.references, references);
    this.putDraft(key, { ...withoutSubmission(entry.value), references: value });
    if (!this.compact && !this.layout.maximized && !occupiedDocks(this.layout).some(dock => dock.window === 'session')) {
      this.mutate({ type: 'show', window: 'session' });
    }
  }
  putDraft(id: string, draft: DraftInput): void {
    const entry = this.draft(id);
    entry.value = draft;
    entry.update?.();
    clearTimeout(this.pendingDrafts.get(id));
    this.pendingDrafts.set(id, window.setTimeout(() => this.savePendingDraft(id), 120));
  }
  savePendingDraft(id: string): void {
    if (this.pendingDrafts.has(id)) void this.flushDraft(id).catch((error: unknown) => this.report(error));
  }
  flushDraft(id: string, value = this.draft(id).value, guard = !!value.queueEdit): Promise<WorkbenchRecord | null> {
    clearTimeout(this.pendingDrafts.get(id));
    this.pendingDrafts.delete(id);
    const empty = !value.text && !value.references.length && !value.directive && !value.template && !value.permissionMode && !value.pendingRequestId && !value.queueEdit && !value.replace;
    return this.persist('composer', id, this.recordScope(id), empty ? null : { ...value, references: parseReferences(value.references) }, guard);
  }
  restoredDraft(record: WorkbenchRecord): void {
    const value = readComposerDraft(record.value);
    if (!value) return;
    const id = 'composer:' + record.slot;
    this.storedValues.set(id, JSON.stringify(record.value));
    this.writes.set(id, Promise.resolve(record));
    const draft = this.draft(record.slot);
    draft.value = value;
    delete draft.feedback;
    draft.update?.();
  }
  acceptDraft(id: string): void {
    this.storedValues.delete('composer:' + id);
    this.writes.delete('composer:' + id);
    const entry = this.draft(id);
    entry.value = { text: '', references: [], ...optionalField('template', entry.value.template), ...optionalField('permissionMode', entry.value.permissionMode) };
    entry.update?.();
  }
  async flushWorkbench(restart = false): Promise<void> {
    await this.windows.get('editor')?.panel.flushEdits?.('workspace');
    if (this.localRuntime && this.state?.extensions.restart) this.saveContent(true);
    const writes = [this.pendingFonts, this.pendingEditorModes, ...this.writes.values(),
      ...[...this.pendingDrafts.keys()].map(id => this.flushDraft(id))];
    if (restart) await Promise.all([...writes, ...this.pendingOfficeEdits.values()]);
    else await Promise.allSettled(writes);
  }
  markTabDirty(tab: Tab, dirty: boolean): void {
    const key = tabKey(tab);
    if (tab.type === 'document') {
      if (dirty) this.dirtyDocuments.add(key);
      else this.dirtyDocuments.delete(key);
    }
    for (const label of board.querySelectorAll<HTMLElement>('.tab[data-tab-key]')) {
      if (label.dataset.tabKey !== key) continue;
      const indicator = label.querySelector<HTMLElement>('.tab-dirty');
      if (indicator) indicator.hidden = !dirty;
    }
  }

  async api(action: string, args: Record<string, unknown> = {}, signal?: AbortSignal, keepalive = false, local = false): Promise<JsonValue | undefined> {
    const payload = JSON.stringify({ action, args });
    const response = await fetch('/api/action', {
      method: 'POST', credentials: 'omit', headers: { ...this.headers(local), 'content-type': 'application/json' },
      body: payload, ...(signal !== undefined && { signal }), keepalive: keepalive && new TextEncoder().encode(payload).length <= 32 * 1024,
    });
    const value: unknown = await response.json();
    const body = readActionReply(value);
    if (!response.ok) {
      const error = new Error(body.error ?? String(response.status));
      if (body.code === pdfExternalXrefRequiredCode) throw Object.assign(error, { code: body.code, fileName: body.fileName });
      throw body.code === pdfPasswordRequiredCode || body.code === pdfCertificateRequiredCode || body.code === officePasswordRequiredCode
        || body.code === pptxDirectoryErrorCode || body.code === pptxModifyPasswordRequiredCode || isOfficeSaveConflictCode(body.code) || body.code === 'ENOENT' || body.code === 'ENOTDIR'
        ? Object.assign(error, { code: body.code }) : error;
    }
    return body.result;
  }

  ssh(action = 'status', args: Record<string, unknown> = {}, signal?: AbortSignal): Promise<RuntimeConnection> {
    return this.api('runtime.ssh.' + action, args, signal, false, true).then(readRuntimeConnection);
  }

  async selectRuntime(action: 'use' | 'disconnect', args: Record<string, unknown> = {}): Promise<void> {
    await this.flushWorkbench();
    await this.ssh(action, args);
    this.eventSignal?.abort();
    location.reload();
  }

  async resourceBlob(id: string, signal?: AbortSignal): Promise<Blob> {
    const response = await fetch('/api/resource/' + encodeURIComponent(id), { headers: this.headers(), ...(signal !== undefined && { signal }) });
    if (!response.ok) throw new Error(this.tr('resourceUnavailable'));
    return response.blob();
  }
  async objectUrl(id: string): Promise<string> {
    return URL.createObjectURL(await this.resourceBlob(id));
  }
  async filePage(input: Record<string, unknown>, scope: { workspace?: string; session?: string }, signal?: AbortSignal) {
    const report = readToolResult(await this.api('tool.invoke', { name: 'file_read', input, ...scope }, signal));
    if (!report.ok) throw new Error(report.text);
    if (!report.page || (report.page.nextCursor && report.page.nextCursor === input.cursor)) throw new Error(this.tr('resourceUnavailable'));
    return { ...report, page: report.page };
  }
  async fileText(input: Record<string, unknown>, scope: { workspace?: string; session?: string }, signal?: AbortSignal): Promise<ToolResult> {
    const first = await this.filePage({ ...input, maxBytes: 16_384 }, scope, signal);
    const chunks = [first.text];
    let cursor = first.page.nextCursor;
    while (cursor) {
      const next = await this.filePage({ ...input, cursor, maxBytes: 16_384 }, scope, signal);
      chunks.push(next.text);
      cursor = next.page.nextCursor;
    }
    const { page: _page, ...result } = first;
    return { ...result, text: chunks.join('') };
  }
  async resultDetails(id: string, workspace?: string, signal?: AbortSignal): Promise<ToolResult> {
    const result = await this.fileText({ resource: id }, { ...(workspace !== undefined && { workspace }) }, signal);
    const details = parseJson(result.text);
    if (!isToolResult(details)) throw new Error(this.tr('resourceUnavailable'));
    return details;
  }
  alert(message: unknown): void {
    notice.textContent = diagnosticMessage(message);
    this.noticeError = message instanceof Error ? message : undefined;
    if (this.timer) clearTimeout(this.timer);
    this.timer = window.setTimeout(() => this.clearNotice(), 5000);
    this.pptxOpenNotice = message instanceof Error && this.pptxOpenFailures.has(message) ? this.timer : undefined;
  }
  dismissError(error: Error): void {
    if (this.noticeError === error) this.clearNotice();
  }
  private clearNotice(): void {
    if (this.timer) clearTimeout(this.timer);
    this.timer = undefined;
    this.pptxOpenNotice = undefined;
    this.noticeError = undefined;
    notice.textContent = '';
  }
  act(run: () => void | Promise<unknown>): void {
    void Promise.resolve().then(run).catch((error: unknown) => this.alert(error));
  }

  private connectLocalFileOpening(): void {
    const desktop = window.mokrew;
    if (!desktop?.openLocalFiles || !desktop.nextLocalFile || !desktop.completeLocalFile) return;
    const { openLocalFiles, nextLocalFile, completeLocalFile } = desktop;
    desktop.onLocalFiles?.(() => {
      this.openingFiles = this.openingFiles.then(async () => {
        if (!this.localRuntime) return;
        for (let path = await nextLocalFile(); path; path = await nextLocalFile()) {
          try { await this.openPath(path) }
          catch (error) { this.alert(error) }
          await completeLocalFile(path);
        }
      }).catch((error: unknown) => this.alert(error));
    });
    const fileDrop = (event: DragEvent) => this.desktopLocal && !event.defaultPrevented
      && event.dataTransfer?.types.includes('Files');
    slab.addEventListener('dragover', event => {
      if (!event.dataTransfer || !fileDrop(event)) return;
      event.preventDefault();
      event.dataTransfer.dropEffect = 'copy';
    });
    slab.addEventListener('drop', event => {
      if (!event.dataTransfer || !fileDrop(event)) return;
      event.preventDefault();
      const paths = [...event.dataTransfer.files].map(file => desktop.localFilePath?.(file))
        .filter((path): path is string => Boolean(path));
      if (paths.length) this.act(() => openLocalFiles(paths));
    });
  }

  private growthViews(placement?: string) {
    return (this.state?.extensions.entries ?? []).flatMap(entry => entry.views
      .filter(view => view.surface !== 'message' && (!placement || view.placement === placement))
      .map(view => ({ ...view, resource: entry.id + '/' + view.id,
        open: (file?: Tab) => this.open({ type: 'growth', resource: entry.id + '/' + view.id,
          name: view.surface === 'editor' && file?.path ? file.name : view.label,
          ...optionalField('path', file?.path), ...optionalField('workspaceId', file?.workspaceId), ...optionalField('readOnly', file?.readOnly),
          ...optionalField('sessionId', file?.sessionId), ...optionalField('homeWorkspaceId', file?.homeWorkspaceId) }) })));
  }

  connect(): void {
    window.addEventListener('keydown', event => {
      if (event.defaultPrevented || event.isComposing || event.repeat || !(event.ctrlKey || event.metaKey)
          || document.querySelector('dialog[open],.management') || !(event.shiftKey || event.altKey)) return;
      const keys = ['mod', event.altKey && 'alt', event.shiftKey && 'shift', event.key.toLowerCase()].filter(Boolean).join('+');
      const matches = this.growthViews().filter(view => view.shortcut?.toLowerCase() === keys);
      if (matches.length === 1 && matches[0]) { event.preventDefault(); matches[0].open() }
    });
    document.documentElement.dataset.theme = this.theme;
    document.documentElement.dataset.themePreference = this.themePreference;
    document.documentElement.lang = this.language;
    installTypography(this.fonts);
    this.renderStatus();
    this.connectLocalFileOpening();
    systemDark.addEventListener('change', () => {
      if (this.themePreference !== 'system') return;
      this.showPreferences(this.preferences());
      for (const view of this.windows.values()) view.panel.update?.();
    });
    window.addEventListener('pagehide', () => {
      this.popouts.reconcile(true);
      for (const id of this.pendingDrafts.keys()) this.savePendingDraft(id);
    });
    window.addEventListener('resize', () => {
      if (!this.state || slab.hidden) return;
      const compact = innerWidth < compactWidth;
      if (compact !== this.compact || this.dividerDrag) this.render();
      else for (const strip of board.querySelectorAll<HTMLElement>('.tabs')) updateTabOverflow(strip, true);
    });
    this.act(async () => {
      const desktop = await window.mokrew?.connection().catch(() => undefined);
      this.officeWindow=desktop?.officeWindow;
      window.mokrew?.onWordWorkspace?.(links=>{
        this.wordWindows=links;
        this.windows.get('editor')?.panel.wordWindowChanged?.();
      },resource=>{
        if(!resource){if(this.officeWindow?.kind==='word')window.close();return}
        const tab=this.openDocumentTabs().find(t=>t.resource===resource);
        if(tab)this.open(tab);
      });
      if(this.officeWindow?.kind==='word')window.close=()=>{
        const tabs=this.editorTabs()?.files;
        if(tabs?.length)this.closeTabs([...tabs]);
        else this.closeWordWindow();
      };
      if(this.sheetWindow)window.close=()=>this.act(async()=>{
        await this.flushWorkbench();await window.mokrew?.sheetWindow?.('close');
      });
      this.desktopLocal = desktop?.local === true;
      this.clientScope = desktop?.scope;
      if (!window.mokrew) {
        const key = 'mokrew-ssh-scope';
        this.clientScope = sessionStorage.getItem(key) ?? Array.from(crypto.getRandomValues(new Uint8Array(16)),
          byte => byte.toString(16).padStart(2, '0')).join('');
        sessionStorage.setItem(key, this.clientScope);
      }
      this.browserHostToken = desktop?.browserHostToken;
      if (!window.mokrew) {
        try { await this.signIn(''); return }
        catch { /* A listener reachable from another machine uses its configured connection key. */ }
      }
      const token = desktop?.token || sessionStorage.getItem('mokrew-token');
      if (!token) { this.showLogin(); return }
      try { await this.signIn(token) } catch (error) { this.showLogin(error) }
    });
  }
  private showLogin(failure?: unknown): void {
    const form = element('form', 'login');
    const password = input('', '', 'password');
    password.setAttribute('aria-label', this.tr('token'));
    password.autocomplete = 'off';
    password.required = true;
    const go = element('button', 'primary-button', this.tr('connect'));
    go.type = 'submit';
    const error = element('p', 'connection-error');
    error.setAttribute('role', 'alert');
    const report = (value?: unknown) => {
      error.hidden = value === undefined;
      error.textContent = value === undefined ? '' : this.tr('connectionFailed', {
        reason: value instanceof Error ? value.message : String(value),
      });
    };
    report(failure);
    form.append(field(this.tr('token'), password), error, go);
    connection.replaceChildren(form);
    connection.hidden = false;
    if (window.mokrew?.onboarding) {
      status.hidden = true;
      connection.append(button(this.tr('close'), () => window.close(), 'x', 'setup-close'));
      void window.mokrew.onboarding.ready();
    }
    form.addEventListener('submit', e => {
      e.preventDefault();
      if (go.disabled) return;
      go.disabled = true;
      go.textContent = this.tr('connecting');
      form.setAttribute('aria-busy', 'true');
      report();
      this.act(async () => {
        try { await this.signIn(password.value) }
        catch (failure) { report(failure); password.focus(); password.select() }
        finally {
          form.removeAttribute('aria-busy');
          go.textContent = this.tr('connect');
          go.disabled = false;
        }
      });
    });
    password.focus();
  }
  private async signIn(token: string): Promise<void> {
    this.token = token.trim();
    const connectionState = this.clientScope ? await this.ssh().catch(() => undefined) : undefined;
    this.target = connectionState?.target;
    this.localRuntime = this.desktopLocal && !this.target;
    await window.mokrew?.prepareFileWindow?.(this.localRuntime);
    try {
      if (this.target) await this.readLocalControls();
      this.state = readSnapshot(await this.api('runtime.snapshot'));
      if (!this.target && this.state.account) this.account.apply(this.state.account);
    } catch (error) {
      if (!this.target) { this.token = ''; throw error }
      this.offline = true;
      connection.hidden = true;
      slab.hidden = false;
      board.replaceChildren(element('p', 'empty-dock-actions muted', errorText(error)));
      this.renderActivity();
      this.renderStatus();
      this.openManagement('runtime');
      this.events();
      await window.mokrew?.fileWindowReady?.(false);
      return;
    }
    this.showPreferences(readAppearance(this.state.settings, { ...this.fonts, ...this.preferences() }));
    if (!this.target) {
      const appearance = obj(obj(obj(this.state.settings).runtime).appearance);
      this.acceptTypography(appearance, this.fontRevision);
      this.editorModes = readEditorModes(appearance.editorModes);
    }
    // Only the full-size workbench should restore and persist dock layouts.
    if (window.mokrew?.onboarding) {
      connection.hidden = status.hidden = true;
      return showOnboarding(this, this.state, preference => this.showPreferences(preference), window.mokrew.onboarding);
    }
    if (this.token) sessionStorage.setItem('mokrew-token', this.token);
    else sessionStorage.removeItem('mokrew-token');
    for (const item of readWorkbenchRecords(await this.api('workbench.list'))) {
      const id = item.kind + ':' + item.slot;
      this.storedValues.set(id, JSON.stringify(item.value));
      this.writes.set(id, Promise.resolve(item));
      if (item.kind === 'composer') {
        const value = readComposerDraft(item.value);
        if (value) this.drafts.set(item.slot, { value });
      }
      if (item.kind === 'editor') this.editors.set(item.slot, restoreEditorState(item.value));
      if (!this.officeWindow && item.kind === 'editors') this.storedEditors[item.slot] = readEditorTabs(item.value);
      if (item.kind === 'tools') this.locations.set(item.slot, readToolLocations(item.value));
    }
    this.restoreWorkspace();
    if (Object.values(this.content.editors).some(editor => editor.files.some(file => file.type === 'document'))) {
      this.documents ??= await loadDocumentWorkspace();
    }
    if(this.officeWindow){
      const tab=this.officeWindow.tab;
      setOptionalField(this.content, 'session', tab.sessionId);
      if(!tab.sessionId)this.content.home={...optionalField('workspace', tab.homeWorkspaceId??tab.workspaceId)};
    }
    this.terminalShow = Math.max(0, ...this.state.terminals.map(item => item.show ?? 0));
    const folds = retained(this.storage(':folds'));
    this.folds = new Set(strings(folds) ? folds : []);
    this.updateMovedFiles();
    connection.hidden = true;
    connection.replaceChildren();
    slab.hidden = false;
    this.render();
    if(this.officeWindow){
      await this.openEditorTab(this.officeWindow.tab);
      const editor=occupiedDocks(this.layout).find(dock=>dock.window==='editor');
      if(editor&&editor.id!==this.layout.maximized)this.mutate({type:'maximize',dock:editor.id});
    }
    this.events();
    await window.mokrew?.fileWindowReady?.(this.localRuntime);
    this.offerGrowthRestart();
  }
  private restartPrompt: string | undefined;
  private promptingRestart = false;
  offerGrowthRestart(manual = false): void {
    if (!this.state) return;
    const { restart, revision } = this.state.extensions;
    const request = window.mokrew?.restartGrowth;
    if (!this.clientScope || !this.localRuntime || this.officeWindow || !request) return;
    if (!restart) { this.restartPrompt = undefined; return }
    if (this.promptingRestart || !manual && this.restartPrompt === restart.key) return;
    // Wait until the session has durably recorded the installation outcome.
    if (this.state.sessions.some(session => session.activeTurnId && session.turns.find(turn => turn.id === session.activeTurnId)
      ?.steps.some(step => step.kind === 'assistant' && step.tools.some(call => call.name === 'growth_apply' && call.state === 'running')))) return;
    this.restartPrompt = restart.key;
    this.promptingRestart = true;
    this.act(async () => {
      try { await request(revision, this.language === 'en') }
      finally {
        this.promptingRestart = false;
        if (this.state?.extensions.restart?.key !== restart.key) this.offerGrowthRestart();
      }
    });
  }
  private restoreWorkspace(): void {
    this.content = { editors: {} };
    const saved = retained(this.storage(':window-layout'));
    const content = retained(this.storage(':window-content'));
    if (isObject(content)) {
      if (isObject(content.home)) this.content.home = {
        ...((typeof content.home.workspace === 'string') && { workspace: content.home.workspace }),
      };
      if (isObject(content.panels)) for (const [key, tab] of Object.entries(content.panels)) {
        if (growthWindow(key) && savedTab(tab) && tab.type === 'growth' && key === 'growth:' + tab.resource) {
          (this.content.panels ??= {})[key] = tab;
        }
      }
    }
    if (this.clientScope && this.localRuntime && !this.officeWindow && this.state) {
      const focus = isObject(content) && content.resumeGrowth === true && typeof content.session === 'string' ? content.session : undefined;
      const restored = !isObject(content) || content.growthBoot !== this.state.cursor.boot;
      const id = focus ?? (restored && this.state.resumedGrowthSession);
      const session = id && this.session(id);
      if (session && !session.archive) this.content.session = session.id;
    }
    this.layout = this.supportedLayout(restoreWindowLayout(saved, defaultSideWidth()));
    this.writeLayoutPresets(this.layoutPresets());
    this.content.editors = Object.fromEntries(Object.entries(this.storedEditors).map(([key, editor]) => [
      key, restoreEditor(editor, key.startsWith('home:') ? { homeWorkspaceId: key.slice(5) } : { sessionId: key }),
    ]));
    this.reconcileGrowth();
    this.saveLayout();
    this.saveContent();
  }
  refresh(): Promise<void> {
    if (this.updating) {
      this.refreshAgain = true;
      return this.updating;
    }
    this.updating = (async () => {
      do {
        this.refreshAgain = false;
        await this.read();
      } while (this.refreshAgain);
    })().finally(() => { this.updating = undefined });
    return this.updating;
  }
  private async read(): Promise<void> {
    const fontRevision = this.fontRevision;
    const signal = this.eventSignal?.signal;
    const timeout = AbortSignal.timeout(sendConfirmationMs);
    const snapshot = readSnapshot(await this.api('runtime.snapshot', { fileObserver: this.fileObserver },
      signal ? AbortSignal.any([signal, timeout]) : timeout));
    if (signal?.aborted) return;
    const prior = this.state;
    const previous = this.activeSession();
    const home = this.sessionHome();
    this.state = snapshot;
    const growthChanged = prior?.extensions.revision !== snapshot.extensions.revision || prior?.cursor.boot !== snapshot.cursor.boot;
    if (growthChanged) {
      this.reconcileGrowth();
      this.saveLayout();
      this.saveContent();
    }
    this.offerGrowthRestart();
    if (prior?.cursor.boot !== snapshot.cursor.boot) this.scheduleFileObservation();
    if (!this.target && snapshot.account) this.account.apply(snapshot.account);
    const relabel = this.showPreferences(readAppearance(snapshot.settings, { ...this.fonts, ...this.preferences() }));
    if (!this.target) this.acceptTypography(obj(obj(snapshot.settings).runtime).appearance, fontRevision);
    const session = this.activeSession();
    const sessionMissing = Boolean(this.content.session && !session);
    const nextHome = this.sessionHome();
    const homeChanged = !this.content.session && nextHome.workspace !== home.workspace;
    if (sessionMissing || homeChanged) {
      if (sessionMissing || home.workspace !== nextHome.workspace) this.releaseSessionWindows();
      delete this.content.session;
      this.content.home = sessionMissing ? this.sessionHome({ ...optionalField('workspace', previous?.workspaceId) }) : nextHome;
      this.saveContent();
    }
    const filesChanged = this.updateMovedFiles();
    if (this.windows.get('editor')?.body.isConnected) {
      this.refreshFiles(Object.entries(snapshot.fileRevisions?.paths ?? {}).flatMap(([key, version]) =>
        key.startsWith('file:') && (prior?.cursor.boot !== snapshot.cursor.boot || prior.fileRevisions?.paths[key] !== version)
          ? [key.slice(5)] : []));
    }
    this.offline = false;
    const requestedTerminals = snapshot.terminals.filter(item => (item.show ?? 0) > this.terminalShow
      && toolOwnerKey(item) === toolOwnerKey(this.toolOwner));
    this.terminalShow = Math.max(this.terminalShow, ...snapshot.terminals.map(item => item.show ?? 0));
    let showDock = false;
    for (const terminal of requestedTerminals) {
      if (terminal.presentation === 'dock') showDock = true;
      else if (terminal.presentation === 'window' && !this.openTerminalWindow(terminal.id, false)) {
        this.act(() => this.api('terminal.present', { ...toolOwnerArgs(this.toolOwner), id: terminal.id, placement: 'dock' }));
      }
    }
    if (showDock) {
      this.mutate({ type: 'show', window: 'terminal' });
      return;
    }
    if (relabel || sessionMissing || homeChanged || previous?.name !== session?.name || previous?.workspaceId !== session?.workspaceId
      || filesChanged || growthChanged) { this.render(); return }
    this.renderStatus();
    for (const window of this.windows.values()) window.panel.update?.();
    this.management?.update();
  }
  private updateMovedFiles(): boolean {
    const key = this.storage(':file-revision');
    const moves = this.state?.fileMoves ?? [];
    const latest = moves.at(-1)?.revision ?? 0;
    const saved = Number(localStorage.getItem(key) ?? latest);
    const pending = moves.filter(move => move.revision > saved);
    if (!pending.length) { localStorage.setItem(key, String(latest)); return false }
    const editors = Object.values(this.content.editors);
    const tabs = editors.flatMap(editor => editor.files.flatMap(tab => {
      const path = tab.localFile ?? (tab.type === 'editor' ? tab.resource : tab.path);
      return path ? [{ editor, tab, path }] : [];
    }));
    const changes = tabs.flatMap(item => {
      let path = item.path;
      for (const move of pending) {
        if (path === move.from || path.startsWith(move.from + '/') || path.startsWith(move.from + '\\')) {
          path = move.to + path.slice(move.from.length);
        }
      }
      return path === item.path ? [] : [{ ...item, next: path }];
    });
    if (changes.length) {
      this.windows.get('editor')?.panel.dispose?.();
      this.windows.delete('editor');
      const movedBuffers = new Set<string>();
      for (const item of changes) {
        const old = tabKey(item.tab);
        const tab = omitUndefined({ ...item.tab, path: item.next, localFile: item.tab.localFile ? item.next : undefined,
          resource: item.tab.type === 'editor' ? item.next : item.tab.resource,
          name: item.next.split(/[\\/]/).at(-1) ?? item.tab.name });
        const newKey = tabKey(tab);
        item.editor.files = item.editor.files.map(file => file === item.tab ? tab : file);
        if (item.editor.activeFile === old) item.editor.activeFile = newKey;
        const editor = this.editors.get(old);
        if (editor && old !== newKey && !movedBuffers.has(old)) {
          movedBuffers.add(old);
          this.act(async () => { await this.saveEditor(newKey, editor); await this.saveEditor(old, null) });
        }

      }
      this.saveContent();
    }
    localStorage.setItem(key, String(latest));
    return changes.length > 0;
  }
  private events(): void {
    this.eventSignal?.abort();
    const signal = this.eventSignal = new AbortController();
    const reconcile = () => {
      if (document.visibilityState === 'hidden') return;
      this.syncFileObservation(true);
      void this.refresh().catch(() => undefined);
    };
    window.addEventListener('online', reconcile, { signal: signal.signal });
    window.addEventListener('focus', reconcile, { signal: signal.signal });
    window.addEventListener('pageshow', reconcile, { signal: signal.signal });
    document.addEventListener('visibilitychange', reconcile, { signal: signal.signal });
    window.addEventListener('pagehide', event => {
      if (!event.persisted && this.observationRegistration) {
        void this.api('runtime.observeFiles', { client: this.fileObserver, paths: [] }, undefined, true).catch(() => undefined);
      }
    }, { signal: signal.signal });
    const renew = window.setInterval(() => this.syncFileObservation(true), 30_000);
    signal.signal.addEventListener('abort', () => window.clearInterval(renew), { once: true });
    this.scheduleFileObservation();
    const follow = (localControls = false) => {
      return followEvents({
        signal: signal.signal,
        current: () => localControls ? undefined : this.state?.cursor,
        refresh: () => localControls ? this.readLocalControls(signal.signal) : this.refresh(),
        disconnected: () => {
          if (!localControls) { this.offline = true; this.renderStatus() }
        },
        subscribe: async (changed, connection) => {
          const result = await fetch('/api/events', { headers: this.headers(localControls), signal: connection });
          if (!result.ok || !result.body) throw new Error(this.tr('eventConnectionFailed'));
          const reader = result.body.getReader();
          const consume = eventReader(changed);
          try {
            for (;;) {
              const { done, value } = await reader.read();
              if (done) break;
              consume(value);
            }
          } finally { await reader.cancel().catch(() => undefined); reader.releaseLock() }
        },
      });
    };
    void follow();
    if (this.target) void follow(true);
  }

  private mutate(action: WindowAction): void {
    if ((action.type === 'show' || action.type === 'split') && action.window === 'browser' && !this.nativeBrowser) return;
    this.replaceLayout(changeWindowLayout(this.layout, action));
  }
  private replaceLayout(layout: WindowLayout): void {
    this.saveLayout(layout);
    this.railMore?.close();
    this.popups.closeAll();
    this.layout = layout;
    this.render();
  }
  private updateFocus(dock: OccupiedDock): void {
    if (this.layout.focus === dock.id) return;
    this.layout = changeWindowLayout(this.layout, { type: 'focus', dock: dock.id });
    this.saveLayout();
    if (this.compact) this.render();
    else {
      for (const surface of board.querySelectorAll<HTMLElement>('[data-dock]')) surface.dataset.focused = String(surface.dataset.dock === String(dock.id));
    }
  }
  private reconcileGrowth() {
    this.popouts.reconcile();
    const valid = new Set(this.growthViews().map(view => view.resource));
    const panels = this.content.panels;
    if (panels) for (const [key, tab] of Object.entries(panels)) {
      if (!tab.resource || !valid.has(tab.resource)) delete panels[key];
    }
    this.layout = this.supportedLayout(this.layout);
    for (const editor of Object.values(this.content.editors)) {
      const index = editor.files.findIndex(file => tabKey(file) === editor.activeFile);
      editor.files = editor.files.filter(tab => tab.type !== 'growth-editor' || tab.resource && valid.has(tab.resource));
      if (editor.activeFile && !editor.files.some(file => tabKey(file) === editor.activeFile)) {
        const next = editor.files[Math.min(index, editor.files.length - 1)];
        setOptionalField(editor, 'activeFile', next && tabKey(next));
      }
    }
  }

  private openGrowth(tab: Tab, destination?: 'panel' | 'editor' | 'floating' | 'window') {
    const view = growthView(this, tab.resource);
    const key = 'growth:' + tab.resource;
    if (!view || view.surface === 'message' || !growthWindow(key)) return this.alert(this.tr('resourceUnavailable'));
    if (this.routedRuntime && view.module) return this.alert(this.tr('growthRemoteView'));
    const surface = destination ?? view.surface ?? 'panel';
    if (surface === 'editor') {
      this.act(() => this.openEditorTab({ ...tab, type: 'growth-editor' }));
    } else if (surface === 'floating' || surface === 'window') {
      this.act(() => this.popouts.show(tab, surface));
    } else {
      try {
        const layout = showGrowthWindow(this.layout, key, surface);
        (this.content.panels ??= {})[key] = tab;
        this.saveContent();
        this.replaceLayout(layout);
      } catch (error) { this.alert(error) }
    }
  }

  open(tab: Tab): void {
    if (tab.type === 'growth' && tab.resource) return this.openGrowth(tab);
    const page = centerPages[tab.type];
    if (page) { this.openManagement(page); return }
    const window = windowKind(tab.type);
    if (!window) throw new Error(this.tr('viewUnavailable'));
    if (window === 'session' && tab.resource) { this.openSession(tab.resource); return }
    if (editorTab(tab)) { this.act(() => this.openEditorTab(tab)); return }
    if (window === 'browser' && tab.resource) {
      this.act(() => this.revealBrowserPage(tab));
      return;
    }
    this.mutate({ type: 'show', window });
    if (window === 'editor') this.windows.get('editor')?.panel.reveal?.();
  }
  private nextNavigation() {
    this.cancelPptxOpen?.();
    this.cancelPptxOpen = undefined;
    return ++this.pptxNavigation;
  }
  private async openEditorTab(tab: Tab, currentRequest?: () => boolean): Promise<void> {
    if (!currentRequest) this.nextNavigation();
    if (tab.type === 'document') this.documents ??= await loadDocumentWorkspace();
    const owner = this.requireToolOwner(toolOwnerKey(tab) ? tab : undefined);
    const ownerKey = toolOwnerKey(owner);
    if (!ownerKey) throw new Error(this.tr('resourceUnavailable'));
    const file = { ...tab, ...owner };
    const key = tabKey(file);
    const current = this.windows.get('editor')?.panel;
    if (toolOwnerKey(this.toolOwner) === ownerKey && current?.key !== key) await current?.flushEdits?.();
    if (currentRequest && !currentRequest()) return;
    const editor = this.content.editors[ownerKey] ??= { files: [] };
    if (!editor.files.some(item => tabKey(item) === key)) editor.files.push(file);
    editor.activeFile = key;
    this.rememberWorkbook(file);
    this.saveContent();
    if (toolOwnerKey(this.toolOwner) !== ownerKey) return;
    this.mutate({ type: 'show', window: 'editor' });
    this.windows.get('editor')?.panel.reveal?.();
  }
  private async revealBrowserPage(tab: Tab): Promise<void> {
    const id = tab.resource;
    if (!id) throw new Error(this.tr('resourceUnavailable'));
    const owner = this.requireToolOwner(toolOwnerKey(tab) ? tab : undefined);
    const key = toolOwnerKey(owner);
    const find = () => this.state?.browser.find(page => page.id === id && toolOwnerKey(page) === key);
    if (!find()) await this.refresh();
    if (key !== toolOwnerKey(this.toolOwner)) return;
    const page = find();
    if (!page) throw new Error(this.tr('resourceUnavailable'));
    if (page.externalBrowser) await this.api('browser.focus', { ...toolOwnerArgs(owner), id });
    else if (this.nativeBrowser) {
      this.mutate({ type: 'show', window: 'browser' });
      this.windows.get('browser')?.panel.selectPage?.(id);
    }
  }
  session(id: string): Session | undefined { return this.state?.sessions.find(session => session.id === id) }
  private activeSession(): Session | undefined {
    const session = this.content.session ? this.session(this.content.session) : undefined;
    return session?.archive ? undefined : session;
  }
  private releaseSessionWindows(keepEditor?: string): void {
    for (const window of ['editor', 'terminal', 'browser'] as const) {
      if (window === 'editor' && keepEditor && this.windows.get(window)?.panel.key === keepEditor) continue;
      this.windows.get(window)?.panel.dispose?.();
      this.windows.delete(window);
    }
  }
  private afterEditorEdits(next: () => void): void {
    const editor = this.windows.get('editor')?.panel;
    if (!editor?.flushEdits) { next(); return }
    this.act(async () => {
      await editor.flushEdits?.();
      next();
    });
  }
  openSession(id: string): void {
    if (this.selectedSession !== id) this.afterEditorEdits(() => this.showSession(id));
    else this.showSession(id);
  }
  private showSession(id: string): void {
    const session = this.session(id);
    if (!session || session.archive) throw new Error(this.tr('sessionUnavailable'));
    if (this.selectedSession !== id) this.releaseSessionWindows(this.editorTabs({ sessionId: id })?.activeFile);
    this.content.session = id;
    delete this.content.home;
    this.saveContent();
    this.mutate({ type: 'show', window: 'session' });
  }
  sessionHome(home = this.content.home): SessionHome {
    return resolveSessionHome(this.state?.workspaces ?? [], this.state?.defaultWorkspaceId, home);
  }
  homeDraftKey(home = this.sessionHome()): string {
    return sessionDraftKey(home);
  }
  newSession(home: SessionHome = {}): void {
    const owner = this.toolOwner;
    const current = this.activeSession()?.workspaceId ?? owner.homeWorkspaceId;
    const target = this.sessionHome(omitUndefined({ ...home, workspace: home.workspace ?? current }));
    const show = () => {
      const active = this.toolOwner;
      if (active.sessionId || active.homeWorkspaceId !== target.workspace) this.releaseSessionWindows();
      delete this.content.session;
      this.content.home = target;
      this.saveContent();
      this.mutate({ type: 'show', window: 'session' });
      board.querySelector<HTMLTextAreaElement>('.session-home textarea')?.focus({ preventScroll: true });
    };
    if (owner.sessionId || owner.homeWorkspaceId !== target.workspace) this.afterEditorEdits(show);
    else show();
  }
  async openSentSession(id: string, draftKey: string, submittedFrom?: DiagnosticSource): Promise<void> {
    await this.refresh();
    if (!this.session(id)) await this.refresh();
    const session = this.session(id);
    if (!session) throw new Error(this.tr('sessionUnavailable'));
    const workspaceRevealed = this.folds.delete('workspace:' + (session.workspaceId ?? ''));
    const parentRevealed = session.parentId && this.folds.delete(session.parentId);
    if (workspaceRevealed || parentRevealed) this.saveFolds();
    const shouldOpen = () => !this.content.session && this.homeDraftKey() === draftKey
      && displayedDocks(this.layout, this.compact).some(dock => dock.window === 'session');
    if (shouldOpen()) this.afterEditorEdits(() => {
      if (!shouldOpen()) return;
      this.sessionDiagnostics.open(id, this.state, submittedFrom);
      this.showSession(id);
    });
    else if (workspaceRevealed || parentRevealed) this.windows.get('sessions')?.panel.update?.();
  }
  private pickPdfExternalXref(file: string, workspace?: string): Promise<string | undefined> {
    return new Promise(resolve => {
      let chosen: string | undefined;
      const picker = openPathPicker(this, {
        kind: 'file', title: this.tr('pdfExternalXrefTitle', { file }), accept: this.tr('confirm'), ...(workspace !== undefined && { workspace }),
        confirm: async ([path]) => {
          if (path.split(/[\\/]/u).at(-1) !== file) throw new Error(this.tr('pdfExternalXrefExpected', { file }));
          chosen = path;
        },
        accepted: () => resolve(chosen),
        cancelled: () => resolve(undefined),
      });
      if (!picker) resolve(undefined);
    });
  }

  private async requestDocument(name: string, args: Record<string, unknown>) {
    const workspace = typeof args.workspace === 'string' ? args.workspace : undefined;
    const companions = new Map<string, string>();
    const open = async (options: Record<string, unknown>, signal?: AbortSignal): Promise<OpenDocument | undefined> => {
      while (true) {
        try {
          return readOpenDocument(await this.api('document.open', { ...options,
            ...(companions.size ? { pdfExternalXrefPaths: [...companions.values()] } : {}),
          }, signal));
        } catch (error) {
          if (!(error instanceof Error) || !('code' in error) || error.code !== pdfExternalXrefRequiredCode
            || !('fileName' in error) || typeof error.fileName !== 'string') throw error;
          const file = error.fileName;
          if (!this.localRuntime || typeof options.path !== 'string') throw new Error(this.tr('pdfExternalXrefDesktopOnly', { file }));
          if (options.password !== undefined || options.recipientIdentityPath !== undefined) throw new Error(this.tr('pdfExternalXrefEncrypted'));
          if (companions.has(file)) throw new Error(this.tr('pdfExternalXrefUnavailable', { file }));
          const path = await this.pickPdfExternalXref(file, workspace);
          if (!path || signal?.aborted) return;
          companions.set(file, path);
        }
      }
    };
    try { return await open(args) }
    catch (error) {
      if (!(error instanceof Error) || !('code' in error)) throw error;
      if (companions.size && (error.code === pdfCertificateRequiredCode || error.code === pdfPasswordRequiredCode)) {
        throw new Error(this.tr('pdfExternalXrefEncrypted'));
      }
      if (error.code === pdfCertificateRequiredCode) {
        const { requestPdfCertificate } = await loadDocumentClient('pdf');
        return requestPdfCertificate(this, name, workspace, (recipientIdentityPath, recipientIdentityPassword, signal) =>
          open({ ...args, recipientIdentityPath, recipientIdentityPassword }, signal));
      }
      if (error.code !== pdfPasswordRequiredCode && error.code !== officePasswordRequiredCode) throw error;
      this.documents ??= await loadDocumentWorkspace();
      if (!this.documents) throw error;
      return this.documents.requestDocumentPassword(this, name, error.code, (password, signal) => open({ ...args, password }, signal));
    }
  }

  async openPath(path: string, workspaceId?: string, location?: EditorLocation, requestedOwner?: ToolOwner, readOnly?: boolean): Promise<void> {
    const owner = this.requireToolOwner(requestedOwner);
    const tree = this.state?.tree;
    const request = this.nextNavigation();
    workspaceId ??= this.ownerWorkspace(owner);
    const file = await this.inspectPath(path, workspaceId);
    if (tree !== this.state?.tree) return;
    const viewers = this.routedRuntime ? [] : this.growthViews().filter(view => view.module && view.extensions?.some(ext => file.name.toLowerCase().endsWith(ext)));
    if (viewers.length === 1 && viewers[0]) {
      viewers[0].open({ ...owner, type: 'file', name: file.name, path: file.path, ...(workspaceId !== undefined && { workspaceId }), ...optionalField('readOnly', readOnly || file.readOnly) });
      return;
    }
    if (file.kind === 'document' && !hasDocumentEditor(file.format)) throw new Error('未安装文档编辑器 ' + file.format);
    const presentation = file.kind === 'document' && file.format === 'pptx';
    const current = () => !presentation || request === this.pptxNavigation && tree === this.state?.tree;
    if (!current()) return;
    const localFile = file.path;
    if (/\.(mp3|wav|ogg|aac|flac|m4a|opus|aiff|mp4|m4v|webm|ogv|mov|mkv|avi)$/iu.test(file.name)) {
      const preview = fileInspection(await invoke(this, 'file_inspect', { path: localFile, preview: true }, workspaceId));
      if (!preview.base64 || !preview.mime || tree !== this.state?.tree) return;
      const bytes = decodeBase64(preview.base64);
      this.previewMedia(file.name, preview.mime, URL.createObjectURL(new Blob([bytes], { type: preview.mime })));
      return;
    }
    const scoped = { path: localFile, localFile, ...(workspaceId !== undefined && { workspaceId }), ...optionalField('readOnly', readOnly || file.readOnly), ...owner };
    const sessionPdf = file.kind==='document' && /\.pdf$/iu.test(localFile);
    const files = Object.values(this.content.editors).flatMap(editor => editor.files)
      .filter(tab=>!sessionPdf || toolOwnerKey(tab)===toolOwnerKey(owner));
    const alreadyOpen = files.find(tab => tab.localFile === localFile);
    if(!alreadyOpen&&file.kind==='document'&&file.format==='docx'&&this.localRuntime&&
        await window.mokrew?.wordWorkspace?.('locate',scoped))return;
    if (tree !== this.state?.tree || !current()) return;
    let tab: Tab;
    let releaseUnused: (() => void) | undefined;
    if (file.kind === 'document') {
      const scope = { workspace: workspaceId, ...toolOwnerArgs(owner) };
      const priorClient = this.pptxEditors.get(localFile);
      const pptxEditorClient = presentation ? priorClient ?? crypto.randomUUID() : undefined;
      // Keep listening for the original response. If the server has already
      // published the document we still need its id to release this tab's lease.
      if (pptxEditorClient && !priorClient) this.cancelPptxOpen = () => {
        void this.api('document.cancelPptxOpen', { ...scope, path: localFile, client: pptxEditorClient }).catch(() => undefined);
      };
      const value = await this.requestDocument(file.name, { ...scope, path: localFile, editor: true, pptxEditorClient }).finally(() => {
        if (request === this.pptxNavigation) this.cancelPptxOpen = undefined;
      }).catch(async (error: unknown) => {
        if (!current()) return;
        if (tree === this.state?.tree && error instanceof Error && 'code' in error && error.code === pptxDirectoryErrorCode && /\.pptx$/iu.test(file.name)) {
          const { offerPresentationRecovery } = await loadDocumentClient('pptx');
          if (!current() || tree !== this.state?.tree) return;
          return offerPresentationRecovery(this, file.name, localFile, error.message, scope,
            path => this.openPath(path, workspaceId, undefined, owner));
        }
        if (presentation && error instanceof Error) this.pptxOpenFailures.add(error);
        throw error;
      });
      if (!value || tree !== this.state?.tree) return;
      // An open may still finish after a different tab has been
      // chosen. Retire only this request's lease, never another window's tab.
      if (pptxEditorClient && !priorClient) releaseUnused = () => {
        if (this.pptxEditors.get(localFile) === pptxEditorClient) {
          if (Object.values(this.content.editors).some(editor => editor.files.some(file => file.resource === value.id))) return;
          this.pptxEditors.delete(localFile);
        }
        void this.api('document.releasePptxEditor', {
          ...scope, id: value.id, client: pptxEditorClient, revision: value.revision,
        }).catch(() => undefined);
      };
      if (!current()) { releaseUnused?.(); return }
      // Retire only the preceding PPTX open failure. A newer notice, even
      // one with identical wording, belongs to its own operation.
      if (presentation && this.pptxOpenNotice !== undefined && this.pptxOpenNotice === this.timer) {
        clearTimeout(this.timer);
        this.pptxOpenNotice = this.timer = undefined;
        notice.textContent = '';
      }
      tab = { type: 'document', resource: value.id, name: value.name, ...scoped };
      const preferred = scoped.readOnly || value.readOnlyRecommended ? 'read' : this.editorMode(value.format);
      if (!alreadyOpen && !value.dirty && preferred && preferred !== value.mode) {
        // A protected document can still be previewed when its remembered mode needs a password.
        await this.api('document.mode', { ...scope, id: value.id, edit: preferred === 'edit' }).catch(() => undefined);
      }
      if (!current()) { releaseUnused?.(); return }
      if (pptxEditorClient) this.pptxEditors.set(localFile, pptxEditorClient);
    } else {
      tab = { type: 'editor', resource: localFile, name: file.name, ...scoped };
      const key = tabKey(tab);
      if (location) this.editorLocations.set(key, location);
    }
    if (tree !== this.state?.tree) return;
    await this.openEditorTab(tab, current);
    if (!current()) { releaseUnused?.(); return }
    if (file.kind === 'document' && file.format === 'docx' && tree === this.state?.tree) {
      const { rememberWordDocument } = await loadDocumentClient('docx');
      if (current() && tree === this.state?.tree) rememberWordDocument(this, workspaceId, localFile, file);
    }
    this.windows.get('editor')?.panel.update?.();
  }
  private creatingWordDraft=false;
  async newWordDraft(origin:Tab, initialText?:string, wordTemplate?:string) {
    if (this.creatingWordDraft) return;
    this.creatingWordDraft=true;
    try {
      const owner=this.requireToolOwner(toolOwnerKey(origin)?origin:undefined);
      const { createWordDraft } = await loadDocumentClient('docx');
      const value = await createWordDraft(this, {
        names: new Set(this.editorTabs(owner)?.files.map(file => file.name)),
        scope: { workspace:origin.workspaceId, ...toolOwnerArgs(owner) },
        open: (name, options) => this.requestDocument(name, options),
        ...(initialText !== undefined && { initialText }), ...(wordTemplate !== undefined && { wordTemplate }),
      });
      if (!value) return;
      const draft:WordFileTab={type:'document',resource:value.id,name:value.name,...optionalField('workspaceId', origin.workspaceId),
        ...optionalField('sessionId', owner.sessionId),...optionalField('homeWorkspaceId', owner.homeWorkspaceId)};
      if (wordTab(origin)) draft.wordDraftOrigin=tabKey(origin);
      await this.openEditorTab(draft);
      return true;
    } finally { this.creatingWordDraft=false }
  }

  private documentScope(tab: Tab) {
    return { ...optionalField('id', tab.resource), ...optionalField('workspace', tab.workspaceId), ...toolOwnerArgs(tab) };
  }

  private async inspectPath(path: string, workspace?: string, sha256 = false): Promise<InspectedFile> {
    const inspect = async (location: string) => fileInspection(await invoke(this, 'file_inspect', { path: location, sha256 }, workspace));
    try { return await inspect(path) }
    catch (error) {
      if (!(error instanceof Error && 'code' in error && (error.code === 'ENOENT' || error.code === 'ENOTDIR'))) throw error;
      let relocated = path;
      for (const { from, to } of this.state?.fileMoves ?? []) {
        if (relocated === from || relocated.startsWith(from + '/') || relocated.startsWith(from + '\\')) {
          relocated = to + relocated.slice(from.length);
        }
      }
      if (relocated === path) throw error;
      return inspect(relocated);
    }
  }
  async openDetectedDocument(tab: Tab, active: () => boolean): Promise<void> {
    const key = tabKey(tab);
    if (!tab.resource || !active() || this.editorTabs(tab)?.activeFile !== key) return;
    await this.openPath(tab.resource, tab.workspaceId, undefined, tab, tab.readOnly);
  }
  async openResult(view: ResultView, workspaceId?: string, sessionId?: string): Promise<void> {
    if (view.type === 'file') { await this.openPath(view.resource, workspaceId, undefined, sessionId ? { sessionId } : undefined); return }
    if (view.type === 'webpage') { await this.revealBrowserPage({ ...view, ...(workspaceId !== undefined && { workspaceId }), ...(sessionId !== undefined && { sessionId }) }); return }
    const path = view.path ?? (readOpenDocument(await this.api('document.status', { id: view.resource, workspace: workspaceId, session: sessionId }))).path;
    if (path) { await this.openPath(path, workspaceId, undefined, sessionId ? { sessionId } : undefined); return }
    const tab = { ...view, ...(workspaceId !== undefined && { workspaceId }), ...(sessionId !== undefined && { sessionId }) };
    if (editorTab(tab)) await this.openEditorTab(tab);
    else this.open(tab);
  }
  private readonly documentReferences = new Map<string, Extract<ConversationReference, { kind: 'document' }>>();
  private directoryReference?: Extract<ConversationReference, { kind: 'directory' | 'file' }>;

  takeDocumentReference(id: string): Extract<ConversationReference, { kind: 'document' }> | undefined {
    const value = this.documentReferences.get(id);
    this.documentReferences.delete(id);
    return value;
  }

  takeDirectoryReference() {
    const value = this.directoryReference;
    delete this.directoryReference;
    return value;
  }

  showReferenceExcerpt(value: ConversationReference, changed = false): void {
    const panel = element('dialog', 'path-picker skill-reference-picker');
    const heading = element('header', 'path-picker-header');
    heading.append(element('h2', 'path-picker-title', referenceLabel(value)),
      button(this.tr('close'), () => panel.close(), 'x', 'path-picker-icon'));
    panel.append(heading);
    const content = 'excerpt' in value ? value.excerpt : value.kind === 'skill' ? value.content : undefined;
    if (changed) panel.append(element('p', 'navigator-feedback', this.tr(content ? 'referenceChanged' : 'referenceNeedsSelection')));
    const location = value.kind === 'document' ? JSON.stringify(value.anchor, null, 2) : 'path' in value ? value.path : '';
    panel.append(element('pre', 'reference-excerpt', [content, location].filter(Boolean).join('\n\n')));
    if ('path' in value && value.path && value.kind !== 'directory') {
      const path = value.path;
      panel.append(button(this.tr('openCurrentFile'), () => this.act(async () => {
        await this.openPath(path, 'workspaceId' in value ? value.workspaceId : undefined, undefined, undefined,
          value.kind === 'skill' ? value.readOnly : undefined);
        panel.close();
      }), 'file-text', 'flat-button'));
    }
    panel.addEventListener('close', () => panel.remove(), { once: true });
    document.body.append(panel);
    panel.showModal();
  }

  async openConversationReference(value: ConversationReference, session?: Session): Promise<void> {
    const requestedOwner = session ? { sessionId: session.id } : undefined;
    if (value.kind === 'resource') { await this.openResource(value.id, session); return }
    if (value.kind === 'skill') {
      if (value.content) this.showReferenceExcerpt(value);
      else {
        const skill = readSkill(await this.api('skill.show', { id: value.id }));
        this.showReferenceExcerpt({ ...value, name: skill.name, content: skill.body });
      }
      return;
    }
    if (value.kind === 'directory') {
      if (!value.workspaceId) { this.showReferenceExcerpt(value); return }
      this.directoryReference = value;
      this.openFiles();
      this.windows.get('files')?.panel.update?.();
      return;
    }
    if (value.kind === 'document') {
      const owner = this.requireToolOwner(requestedOwner);
      const status = await this.api('document.status', { id: value.documentId,
        ...toolOwnerArgs(owner) }).then(readVersionedDocument).catch(() => undefined);
      let exact = status?.revision === value.revision && (!value.version || value.version === status.version);
      if (!exact && status && value.selectionVersion) {
        const validated = await this.api('reference.validate', {
          ...toolOwnerArgs(owner), references: parseReferences([value]),
        }).then(readConversationReferences).catch(() => []);
        const latest = validated[0];
        if (latest?.kind === 'document' && latest.revision === status.revision) {
          value = { ...value, revision: latest.revision };
          exact = true;
        }
      }
      const equivalent = !exact && value.savedSelection && value.path && value.version
        && (await this.inspectPath(value.path, value.workspaceId, true).catch(() => undefined))?.sha256 === value.version;
      if (!exact && !equivalent) {
        this.showReferenceExcerpt(value, true);
        return;
      }
      const path = exact && status?.path || value.path;
      if (path) await this.openPath(path, value.workspaceId, undefined, owner);
      else if (status) await this.openEditorTab({ type: 'document', name: status.name, resource: value.documentId, ...optionalField('workspaceId', value.workspaceId), ...owner });
      const tab = this.activeEditorFile();
      if (tab?.type !== 'document' || !tab.resource) return;
      const current = readVersionedDocument(await this.api('document.status', this.documentScope(tab)));
      if (current.id === value.documentId && current.revision === value.revision
        || value.savedSelection && !current.dirty && current.version === value.version) {
        this.documentReferences.set(tab.resource, { ...value, documentId: tab.resource, revision: current.revision });
      } else this.showReferenceExcerpt(value, true);
      this.windows.get('editor')?.panel.update?.();
      return;
    }
    const location = value.kind === 'text' ? { ...value.start, endLine: value.end.line, endColumn: value.end.column,
      version: value.version, ...optionalField('excerpt', value.excerpt) } : undefined;
    try { await this.openPath(value.path, value.workspaceId, location, requestedOwner) }
    catch (error) {
      if (value.kind !== 'text' || !(error instanceof Error && 'code' in error && (error.code === 'ENOENT' || error.code === 'ENOTDIR'))) throw error;
      this.showReferenceExcerpt(value, true);
    }
  }
  private previewMedia(name: string, mime: string, url: string) {
    const dialog = element('dialog', 'provider-form media-preview');
    const title = element('header');
    title.append(element('strong', '', name), button(this.tr('close'), () => dialog.close(), 'x'));
    const player = mime.startsWith('video/') ? element('video') : element('audio');
    player.controls = true;
    player.preload = 'metadata';
    player.setAttribute('aria-label', name);
    player.src = url;
    const error = element('p', 'provider-feedback', this.tr('resourceUnavailable'));
    error.hidden = true;
    player.addEventListener('error', () => { error.hidden = false });
    dialog.append(title, player, error);
    dialog.setAttribute('closedby', 'any');
    dialog.addEventListener('close', () => {
      player.pause();
      player.removeAttribute('src');
      URL.revokeObjectURL(url);
      dialog.remove();
    }, { once: true });
    document.body.append(dialog);
    dialog.showModal();
  }

  async openResource(id: string, session?: Session): Promise<void> {
    const requestedOwner = session ? { sessionId: session.id } : this.toolOwner;
    const resource = readResource(await this.api('resource.describe', { id }));
    if (canOpenDocument(resource.name)) {
      const owner = this.requireToolOwner(requestedOwner);
      const workspaceId = this.ownerWorkspace(owner);
      const value = await this.requestDocument(resource.name, {
        resource: id, workspace: workspaceId, ...toolOwnerArgs(owner),
      });
      if (!value) return;
      await this.openEditorTab({ type: 'document', name: value.name, resource: value.id, ...(workspaceId !== undefined && { workspaceId }), ...owner });
    } else if (/^(audio|video)\//u.test(resource.mime)) {
      this.previewMedia(resource.name, resource.mime, await this.objectUrl(id));
    } else if (resource.mime.startsWith('image/')) {
      await this.openEditorTab({ type: 'image', name: resource.name, resource: id, mime: resource.mime, ...requestedOwner });
    } else {
      const url = await this.objectUrl(id);
      const entry = element('a');
      entry.href = url; entry.download = resource.name; entry.click();
      setTimeout(() => URL.revokeObjectURL(url), 2000);
    }
  }

  // Both the picker and another editor of this live document may move it.
  // Use the binding, since a different file can have the same name.
  syncDocumentFile(id: string, saved: {name: string; path: string}, dirty: boolean): void {
    let moved = false;
    for (const editor of Object.values(this.content.editors)) {
      for (const tab of editor.files) {
        if (tab.type !== 'document' || tab.resource !== id || tab.path === saved.path && tab.name === saved.name) continue;
        const file = tab.localFile;
        const previous = moveDocumentTab(editor, tab, saved);
        const key = tabKey(tab);
        this.dirtyDocuments.delete(previous);
        if (dirty) this.dirtyDocuments.add(key);
        if (this.pinnedPresentations.delete(previous)) this.pinnedPresentations.add(key);
        const client = file && this.pptxEditors.get(file);
        if (file && client && file !== saved.path) {
          this.pptxEditors.delete(file);
          this.pptxEditors.set(saved.path, client);
        }
        this.rememberWorkbook(tab);
        moved = true;
      }
    }
    if (moved) {
      this.saveContent();
      queueMicrotask(() => this.render());
    }
  }

  saveDocumentAs(scope: { id?: string; workspace?: string } & ReturnType<typeof toolOwnerArgs>, document: { name: string; path?: string; format?: string; revision?: number },
    accepted: () => void | Promise<void>, options?: {
      notice?: string;
      write?(path: string): Promise<{ name: string; path: string } | undefined>;
    }): void {
    const { name } = document;
    const notice = options?.notice;
    openPathPicker(this, { kind: 'save', ...(notice !== undefined && { notice }), nativePresentation: document.format === 'pptx' && this.localRuntime, title: this.tr('saveAs'), accept: this.tr('save'), ...optionalField('workspace', scope.workspace),
      name, ...optionalField('path', document.path), confirm: async ([path]) => {
        const prepare=scope.id&&this.worksheetBeforeSave.get(scope.id);
        if(prepare)await prepare();
        const attachment = document.format === 'xlsx' && !document.path ? await loadDocumentClient('xlsx') : undefined;
        const saved = options?.write ? await options.write(path) : readSavedFile(await this.api(
          'document.save', { ...scope, path, ...(document.format === 'pptx' ? { revision: document.revision } : {}) }));
        if (!saved) return keepPathPickerOpen;
        if (!scope.id) return;
        if (attachment) attachment.bindWorkbookFile(this, scope.id, scope.workspace, saved.path);
        this.syncDocumentFile(scope.id, saved, false);
        return undefined;
      }, accepted });
  }

  pdfForm(anchor: Anchor, fields: Parameters<Workbench['form']>[1],
    run: (form: Record<string,string>) => unknown | Promise<unknown>, accept = this.tr('confirm'),
    onClose?:()=>void, prepare?:(form: HTMLFormElement)=>void) {
    return this.form(anchor,fields,run,accept,form => { prepare?.(form); return onClose });
  }

  form(anchor: Anchor, fields: { id: string; label: string; value?: string; type?: string; disabled?:boolean; enabledWhen?: { id:string; value:string }; step?: string; min?:string; selectText?: boolean;
    options?: { value: string; label: string }[]; decorateInput?:(control:HTMLInputElement)=>HTMLElement }[],
    run: (form: Record<string, string>) => unknown | Promise<unknown>, accept = this.tr('confirm'),
    decorate?: (form: HTMLFormElement, read: () => Record<string, string>) => (() => void) | undefined,
    dialog?: {label:string;restoreFocus?:()=>void}, accepted?:()=>void): () => void {
    const panel = element('div', 'menu form-popover');
    const form = element('form');
    const inputs = fields.map(spec => {
      const control = spec.options ? element('select') : spec.type === 'textarea' ? element('textarea') : input('', spec.value, spec.type);
      if (control instanceof HTMLSelectElement) control.append(...(spec.options ?? []).map(item => new Option(item.label, item.value)));
      if (control instanceof HTMLInputElement && spec.step) control.step = spec.step;
      if (control instanceof HTMLInputElement && spec.min) control.min = spec.min;
      if (spec.value !== undefined) control.value = spec.value;
      control.setAttribute('aria-label', spec.label);
      if (spec.decorateInput && control instanceof HTMLInputElement) {
        const view = element('div','field');
        view.append(element('span','',spec.label),spec.decorateInput(control));
        return {id:spec.id,control,view};
      }
      if (spec.disabled) control.disabled=true;
      return { id: spec.id, control, view: field(spec.label, control) };
    });
    fields.forEach(({enabledWhen},index)=>{
      if (!enabledWhen) return;
      const source = inputs.find(input=>input.id===enabledWhen.id)?.control;
      const target = inputs[index]?.control;
      if (!target) return;
      const refresh = () => { target.disabled = source?.value !== enabledWhen.value };
      source?.addEventListener('input',refresh);
      source?.addEventListener('change',refresh);
      refresh();
    });
    const submit = element('button', 'primary-button', accept);
    submit.type = 'submit';
    const restoreDialogFocus = () => queueMicrotask(() => {
      if (!dialog) return;
      if (dialog.restoreFocus) dialog.restoreFocus();
      else if (document.activeElement === document.body && anchor instanceof HTMLElement) anchor.focus({ preventScroll: true });
    });
    form.append(...inputs.map(item => item.view));
    const cancel = dialog ? button(this.tr('cancel'), () => dismiss(), undefined, 'flat-button') : undefined;
    const error = dialog ? element('p', 'form-popover-error') : undefined;
    if (dialog && cancel && error) {
      panel.setAttribute('aria-label', dialog.label);
      const actions = element('div', 'actions form-popover-actions');
      actions.append(cancel, submit);
      error.setAttribute('role', 'alert');
      error.hidden = true;
      form.append(error, actions);
    } else form.append(submit);
    panel.append(form);
    const read = () => Object.fromEntries(inputs.map(item => [item.id, item.control.value]));
    const close = decorate?.(form, read);
    form.addEventListener('submit', event => {
      event.preventDefault();
      if (submit.disabled) return;
      submit.disabled = true;
      if (cancel) cancel.disabled = true;
      if (error) error.hidden = true;
      if (dialog) panel.setAttribute('aria-busy', 'true');
      this.act(async () => {
        try {
          await run(read());
          if (panel.isConnected) {
            dismiss();
            accepted?.();
          } else if (dialog) restoreDialogFocus();
        } catch (failure) {
          if (!error || !panel.isConnected) throw failure;
          error.textContent = failure instanceof Error ? failure.message : String(failure);
          error.hidden = false;
        } finally {
          submit.disabled = false;
          if (cancel) cancel.disabled = false;
          if (dialog) panel.removeAttribute('aria-busy');
        }
      });
    });
    const dismiss = dialog ? this.popups.dialog(anchor instanceof HTMLElement ? anchor.getBoundingClientRect() : anchor, panel, restoreDialogFocus)
      : this.popups.open(anchor, panel, true, false, 'bottom', close);
    const focused = inputs.find(({ control }) => control === document.activeElement);
    if (focused?.control instanceof HTMLInputElement && fields.find(spec => spec.id === focused.id)?.selectText) focused.control.select();
    return dismiss;
  }
  preferences(): Preferences {
    return { theme: this.themePreference, language: this.language };
  }
  async savePreferences(previous: Preferences, preference: Preferences): Promise<void> {
    const appearance = Object.fromEntries(tableKeys(preference)
      .filter(key => previous[key] !== preference[key]).map(key => [key, preference[key]] as const));
    if (Object.keys(appearance).length) await this.api('settings.set', { values: { appearance } });
  }
  private showPreferences(preference: Preferences): boolean {
    this.themePreference = preference.theme;
    document.documentElement.dataset.themePreference = this.themePreference;
    const theme = displayTheme(preference.theme);
    if (this.theme !== theme) {
      this.theme = theme;
      document.documentElement.dataset.theme = this.theme;
    }
    const languageChanged = this.language !== preference.language;
    if (languageChanged) {
      this.language = preference.language;
      document.documentElement.lang = this.language;
      this.popouts.relabel();
    }
    return languageChanged;
  }
  private async readLocalControls(signal?: AbortSignal): Promise<void> {
    const revision = ++this.fontRevision;
    const timeout = AbortSignal.timeout(sendConfirmationMs);
    const request = signal ? AbortSignal.any([signal, timeout]) : timeout;
    const [value, account] = await Promise.all([
      this.api('settings.get', { key: 'appearance' }, request, false, true),
      this.api('account.status', {}, request, false, true).then(readAccountStatus).catch(() => undefined),
    ]);
    if (signal?.aborted) return;
    if (account) this.account.apply(account);
    this.editorModes = readEditorModes(obj(value).editorModes);
    this.acceptTypography(value, revision);
  }
  openTerminalWindow(id: string, activate = true): boolean {
    const bridge = window.mokrew;
    if (bridge) {
      this.act(() => bridge.terminalWindow(id, activate));
      return true;
    }
    // The presentation event also arrives after a manual detach. Reuse the
    // popup without navigating it again or changing focus on that event.
    for (const [key, popup] of this.terminalPopups) if (popup.closed) this.terminalPopups.delete(key);
    const existing = this.terminalPopups.get(id);
    if (existing) {
      if (activate) existing.focus();
      return true;
    }
    const url = new URL(location.href);
    url.search = '';
    url.searchParams.set('terminal', id);
    const opened = window.open(url.href, 'mokrew-terminal-' + id, 'popup,width=820,height=510');
    if (!opened) this.alert(this.tr('terminalWindowBlocked'));
    else {
      this.terminalPopups.set(id, opened);
      if (!activate) window.focus();
    }
    return Boolean(opened);
  }
  private acceptTypography(value: unknown, revision: number): void {
    if (this.pendingFonts || revision !== this.fontRevision) return;
    this.savedFonts = readTypography(value, this.initialFonts);
    this.showTypography(this.savedFonts);
  }
  async applyTypography(patch: Partial<TypographyPreferences>): Promise<void> {
    this.fontRevision++;
    const saving = (this.pendingFonts ?? Promise.resolve()).then(async () => {
      const result = await this.api('settings.set', { values: { appearance: patch } }, undefined, false, true);
      this.savedFonts = readTypography(obj(result).appearance, this.initialFonts);
    });
    const pending = this.pendingFonts = saving.catch(() => {});
    this.showTypography({ ...this.fonts, ...patch });
    try { await saving }
    finally {
      if (this.pendingFonts === pending) {
        this.pendingFonts = undefined;
        this.fontRevision++;
        this.showTypography(this.savedFonts);
      }
    }
  }
  private showTypography(fonts: TypographyPreferences): void {
    const previous = this.fonts;
    if (tableKeys(fonts).every(key => fonts[key] === previous[key])) return;
    this.typography = fonts;
    installTypography(fonts);
    if (fonts.editorSize !== previous.editorSize || fonts.editorFont !== previous.editorFont || fonts.editorLigatures !== previous.editorLigatures) {
      this.windows.get('editor')?.panel.update?.();
    }
    if (fonts.terminalSize !== previous.terminalSize) this.windows.get('terminal')?.panel.update?.();
    if (fonts.uiSize !== previous.uiSize) {
      for (const strip of board.querySelectorAll<HTMLElement>('.tabs')) updateTabOverflow(strip, true);
    }
    if (fonts.conversationSize !== previous.conversationSize) document.dispatchEvent(new Event(readingSizeChanged));
    this.management?.update();
  }
  openWordSettings(): void {
    if (this.management) return;
    this.restoreWordSettings=this.windows.get('editor')?.panel.preserveCloseSelection?.();
    this.openManagement('settings');
  }
  openManagement(page: ManagementPage = 'home', section?: SettingsSection): void {
    this.railMore?.close();
    if (!this.management) {
      this.managementReturn = document.activeElement instanceof HTMLElement ? document.activeElement : undefined;
      this.management = createManagement(this, () => this.closeManagement());
      slab.inert = true;
      document.body.append(this.management.root);
      this.account.setExpanded(true);
    }
    this.management.show(page, section);
  }
  private closeManagement(): void {
    this.popups.closeAll();
    this.management?.dispose();
    this.management = undefined;
    slab.inert = false;
    this.account.setExpanded(false);
    const saved = this.managementReturn;
    this.managementReturn = undefined;
    if (saved?.isConnected) saved.focus({ preventScroll: true });
    else this.account.railButton().focus({ preventScroll: true });
    const restore=this.restoreWordSettings;
    this.restoreWordSettings=undefined;
    restore?.();
  }
  windowLabel(window: WindowKind): string {
    if (growthWindow(window)) return growthView(this, window.slice(7))?.label ?? this.tr('extensions');
    const entry = windowEntries.find(item => item.id === window);
    return entry ? this.tr(entry.label) : window;
  }
  private availableWindows() {
    const enabled = new Set<string>(availableViews(this.state).map(view => view.id));
    const extensions = this.growthViews().length;
    return windowEntries.filter(entry => {
      if (entry.id === 'growth') return Boolean(extensions);
      if (entry.id === 'browser' && !this.nativeBrowser) return false;
      if (entry.id === 'approvals') return this.state?.available.actions.includes('approval.revoke');
      return enabled.has(entry.feature);
    });
  }
  openFiles(): void { this.mutate({ type: 'show', window: 'files' }) }
  private activateRail(window: WindowKind): void {
    const current = displayedDocks(this.layout, this.compact).find(dock => dock.window === window);
    this.mutate(current ? { type: 'hide', docks: [current.id] } : { type: 'show', window });
  }
  private dockChoices(window: WindowKind): MenuAction[] {
    return dockNumbers.map(id => {
      const occupant = this.layout.docks[id - 1]?.window;
      return {
        label: this.tr('dockNumber', { number: id }) + (occupant ? ' · ' + this.windowLabel(occupant) : ''),
        ...(id === this.layout.assignments[window] ? { icon: 'check' } : {}),
        run: () => this.mutate({ type: 'show', dock: id, window }),
      };
    });
  }
  private renderActivity(): void {
    const entries = this.availableWindows();
    const key = [this.language, ...entries.map(entry => entry.id),
      ...this.growthViews('navigation').map(view => view.resource + view.label)].join('/');
    // Keep the rail, its scroll position and the open strip intact across live session updates.
    if (this.railKey !== key) {
      this.mountActivity(entries);
      this.railKey = key;
    }
    const shown = new Set(displayedDocks(this.layout, this.compact).map(dock => dock.window));
    for (const [id, control] of this.railControls) {
      const visible = String(shown.has(id));
      control.dataset.selected = visible;
      control.setAttribute('aria-pressed', visible);
    }
    if (this.railMore) this.railMore.trigger.dataset.selected = String([...shown].some(id => extraRailWindows.has(id)));
  }
  private mountActivity(entries: typeof windowEntries[number][]): void {
    this.railMore?.close();
    const previous = document.activeElement instanceof HTMLElement ? document.activeElement.dataset.railView : undefined;
    const navigation = element('div', 'rail-main');
    const utility = element('div', 'rail-utility');
    const more = createRailMore(this.tr('more'));
    this.railControls.clear();
    for (const entry of entries) {
      const control = button(this.tr(entry.label), () => this.activateRail(entry.id), entry.icon);
      this.railControls.set(entry.id, control);
      control.dataset.railView = entry.id;
      const extra = extraRailWindows.has(entry.id);
      const menu = (anchor: Anchor) => {
        more.close();
        this.popups.menu(extra && anchor === control ? more.trigger : anchor, this.dockChoices(entry.id), { caption: this.tr('moveToDock') });
      };
      control.addEventListener('contextmenu', event => { event.preventDefault(); menu(cursor(event)) });
      control.addEventListener('keydown', event => {
        if (event.key === 'ContextMenu' || event.shiftKey && event.key === 'F10') { event.preventDefault(); menu(control) }
      });
      if (!extra && (entry.id === 'files' || entry.id === 'editor')) navigation.append(element('div', 'rail-separator'));
      (extra ? more.strip : navigation).append(control);
    }
    for (const view of this.growthViews('navigation')) {
      const key = 'growth:' + view.resource;
      const control = button(view.label, () => {
        if (growthWindow(key) && displayedDocks(this.layout, this.compact).some(dock => dock.window === key)) this.activateRail(key);
        else view.open();
      }, 'puzzle');
      if (growthWindow(key)) {
        control.dataset.railView = key;
        this.railControls.set(key, control);
      }
      navigation.append(control);
    }
    utility.append(this.account.railButton());
    this.railMore = more.strip.childElementCount ? more : undefined;
    if (this.railMore) utility.append(more.root);
    activity.replaceChildren(navigation, utility);
    if (previous) activity.querySelector<HTMLElement>('[data-rail-view="' + CSS.escape(previous) + '"]')?.focus({ preventScroll: true });
  }

  private renderStatus(): void {
    const offline = this.offline || this.target?.online === false;
    document.documentElement.toggleAttribute('data-runtime-offline', offline);
    const label = this.target ? this.tr(offline ? 'runtimeRemoteOffline' : 'runtimeRemote', { host: this.target.host })
      : this.state && !offline ? this.tr('runtimeLocal') : this.tr(this.state ? 'disconnected' : 'awaitingConnection');
    const target = this.state || this.target
      ? button(label, () => this.openManagement('runtime'), undefined, 'runtime-status-button')
      : element('span', '', label);
    status.replaceChildren(element('span', 'dot' + (offline ? ' offline' : !this.state ? ' idle' : '')), target,
      ...this.growthViews('status').map(view => button(view.label, () => view.open(), 'puzzle', 'runtime-status-button')));
    if (!offline && this.state?.extensions.restart?.ids.length) {
      status.append(button(this.tr('growthRestartNow'), () => this.openManagement('growths'), 'refresh-cw', 'runtime-status-button'));
    }
    if (!offline && this.state?.extensions.updates?.length) {
      status.append(button(this.tr('growthReviewUpdates'), () => this.openManagement('growths'), 'package', 'runtime-status-button'));
    }
  }
  private splitPicker(dock: OccupiedDock, direction: Direction, anchor: Anchor): void {
    const shown = new Set(occupiedDocks(this.layout).map(item => item.window));
    this.popups.menu(anchor, this.availableWindows().filter(entry => entry.id !== dock.window).map(entry => ({
      label: this.tr(entry.label), disabled: shown.size >= dockNumbers.length && !shown.has(entry.id),
      run: () => this.act(() => this.mutate({ type: 'split', dock: dock.id, direction, window: entry.id })),
    })));
  }
  private toggleDockSize(dock: OccupiedDock): void {
    this.mutate({ type: 'maximize', dock: dock.id });
  }
  private dockMenu(dock: OccupiedDock, anchor: Anchor): void {
    const maximized = this.layout.maximized === dock.id;
    const actions: MenuAction[] = [];
    if (growthWindow(dock.window)) {
      const tab = this.windowContent(dock.window);
      actions.push({ label: this.tr('growthOpenTab'), run: () => this.openGrowth(tab, 'editor') },
        { label: this.tr('growthFloat'), run: () => this.openGrowth(tab, 'floating') });
      if (window.mokrew?.reserveGrowthWindow) actions.push({
        label: this.tr('growthWindow'), run: () => this.openGrowth(tab, 'window'),
      });
      actions.push({ label: this.tr('close'), run: () => this.mutate({ type: 'hide', docks: [dock.id] }) });
    }
    this.popups.menu(anchor, [
      ...actions,
      { label: this.tr('moveToDock'), run: () => {}, children: this.dockChoices(dock.window) },
      { label: this.tr(maximized ? 'restoreDockSize' : 'maximize'), icon: maximized ? 'minimize-2' : 'maximize-2',
        run: () => this.toggleDockSize(dock) },
    ], { caption: this.tr('dockNumber', { number: dock.id }) });
  }
  private removeTabs(tabs: Tab[], discarded: boolean): void {
    const keys = new Set(tabs.map(tabKey));
    const mounted = this.windows.get('editor');
    if (mounted && keys.has(mounted.panel.key)) {
      mounted.panel.dispose?.();
      this.windows.delete('editor');
    }
    for (const editor of Object.values(this.content.editors)) {
      const index = editor.files.findIndex(file => tabKey(file) === editor.activeFile);
      const active:WordFileTab|undefined=editor.files[index];
      const origin=active && !active.path && !active.localFile && wordTab(active) ? active.wordDraftOrigin : undefined;
      editor.files = editor.files.filter(file => !keys.has(tabKey(file)));
      if (editor.activeFile && keys.has(editor.activeFile)) {
        const parent=origin ? editor.files.find(file=>tabKey(file)===origin) : undefined;
        const next = parent ?? editor.files[Math.min(Math.max(0, index), editor.files.length - 1)];
        setOptionalField(editor, 'activeFile', next && tabKey(next));
      }
    }
    for (const key of keys) { this.pinnedPresentations.delete(key); this.dirtyDocuments.delete(key); this.editorLocations.delete(key) }
    this.popups.closeAll();
    this.saveContent();
    this.render();
    for (const tab of tabs) if (tab.type === 'editor') {
      const key = tabKey(tab);
      const draft = this.editorBuffer(key);
      if (draft && (discarded || draft.text === draft.original)) void this.saveEditor(key, null);
    }
  }
  publishWordTabs(ready?:Tab){
    if(!this.localRuntime||!window.mokrew?.wordWorkspace)return;
    const tabs=this.openDocumentTabs().filter(wordTab);
    const tab=ready??this.activeEditorFile();
    const active=tab&&tabs.includes(tab)&&(ready||this.windows.get('editor')?.panel.key===tabKey(tab))?tab.resource:undefined;
    const binding=JSON.stringify([active,tabs]);
    if(this.wordBinding===binding||!this.wordBinding&&!tabs.length)return;
    this.wordBinding=binding;
    void window.mokrew.wordWorkspace('bind',{...optionalField('active', active),tabs}).catch((error: unknown)=>this.report(error));
  }
  private closeWordWindow(){
    this.act(async()=>{
      await this.flushWorkbench();
      await window.mokrew?.wordWorkspace?.('close');
    });
  }
  closeWordTab(tab:Tab){
    if(this.editorTabs(tab)?.files.includes(tab)&&!pinnedWordTab(tab))this.closeTabs([tab]);
  }
  wordMoveAction(tab:Tab):MenuAction {
    const allowed=()=>this.localRuntime&&!!window.mokrew?.wordWorkspace&&!!tab.localFile&&
      this.openDocumentTabs().includes(tab)&&this.openDocumentTabs().filter(wordTab).length>1;
    return {label:this.language==='en'?'Move to new document window':'在新文稿窗口中打开',icon:'external-link',
      disabled:!allowed(),run:()=>{this.act(()=>this.moveWordTab(tab))}};
  }
  async moveWordTab(tab:Tab) {
    const invoke=window.mokrew?.wordWorkspace;
    if(!invoke||!tab.resource||this.movingWord||this.wordMoveAction(tab).disabled)return;
    this.movingWord=true;
    const inert=board.inert;
    try {
      const panel=this.windows.get('editor')?.panel;
      if(panel?.key===tabKey(tab))await panel.flushEdits?.();
      if(tab.resource)await this.pendingOfficeEdits.get(tab.resource);
      if(this.wordMoveAction(tab).disabled)return;
      const position=panel?.wordWindowPosition?.(tab);
      board.inert=true;
      await invoke('move',{resource:tab.resource,...optionalField('position', position)});
      this.removeTabs([tab],false);
    } finally {board.inert=inert;this.movingWord=false}
  }
  closePresentationTab(tab:Tab):void { this.closeTabs([tab]) }
  presentationWindows() {
    const editor=this.editorTabs();
    if(!editor)return [];
    return editor.files.map(file=>({
      label:file.name,checked:tabKey(file)===editor.activeFile,run:()=>this.selectEditorTab(editor,file),
    }));
  }
  private selectEditorTab(editor:EditorTabs,file:Tab) {
    this.nextNavigation();
    this.act(async()=>{
      const key=tabKey(file);
      if (editor.activeFile !== key) await this.windows.get('editor')?.panel.flushEdits?.('tab');
      if (this.editorTabs() !== editor || !editor.files.includes(file)) return;
      editor.activeFile = key;
      this.rememberWorkbook(file);
      this.saveContent();
      this.popups.closeAll();
      this.render();
    });
  }
  private closeTabs(tabs: Tab[], onClosed?: () => void): void {
    if (!tabs.length) return;
    this.nextNavigation();
    if (tabs.length > 1 && tabs.some(wordTab)) {
      // Each decision applies to one file. Cancel (including Save As) and
      // failures deliberately don't advance to the next dirty document.
      const pending = tabs.filter(file=>!pinnedWordTab(file));
      const advance = () => {
        let next = pending.shift();
        while (next && !this.editorTabs(next)?.files.includes(next)) next = pending.shift();
        if (next) this.closeTabs([next], advance);
        else onClosed?.();
      };
      advance();
      return;
    }
    const finish = (discarded:boolean) => {
      this.removeTabs(tabs,discarded);
      if(this.officeWindow?.kind==='word'&&!this.editorTabs()?.files.length)this.closeWordWindow();
      onClosed?.();
    };
    if (!tabs.some(tab => tab.type === 'editor' || tab.type === 'document')) { finish(false); return }
    this.act(async () => {
      const panel = this.windows.get('editor')?.panel;
      const closing = panel && tabs.some(tab => tabKey(tab) === panel.key) ? panel : undefined;
      const restore = closing?.preserveCloseSelection?.();
      if (closing) await closing.flushEdits?.('close');
      const items = await Promise.all(tabs.map(async tab => {
        if (wordTab(tab) && tab.resource) await this.pendingOfficeEdits.get(tab.resource);
        const scope = this.documentScope(tab);
        const document = await documentForClose(tab, !!this.documents, () =>
          this.api('document.status', { ...scope, keepDraft: !canOpenDocument(tab.name) }).then(readRecoveryDocument));
        const draft = tab.type === 'editor' ? this.editorBuffer(tabKey(tab)) : undefined;
        const drafts = document?.format === 'pptx' && tab.resource
          ? (await loadDocumentClient('pptx')).slideDraftsFor(this) : undefined;
        const slideDrafts = drafts && tab.resource ? drafts.list(tab.resource) : [];
        return { tab, scope, document, draft, drafts, slideDrafts };
      }));
      const dirty = items.filter(({ document, draft, slideDrafts }) => document?.dirty || draft && draft.text !== draft.original || slideDrafts.length);
      if (!dirty.length) {
        finish(false);
        for (const { tab, scope, document: status } of items) {
          if (!status || !tab.localFile || !tab.resource) continue;
          const client = this.pptxEditors.get(tab.localFile);
          if (!client || Object.values(this.content.editors).some(editor =>
            editor.files.some(file => file.resource === tab.resource))) continue;
          this.pptxEditors.delete(tab.localFile);
          // Let the host inspect current editor lists. A reopen gets a new lease.
          const writes = Object.keys(this.content.editors).map(key => this.writes.get('editors:' + key));
          void Promise.all(writes).then(() => this.api('document.releasePptxEditor', {
            ...scope, client, revision: status.revision,
          })).catch(() => undefined);
        }
        return;
      }
      if (document.querySelector('.editor-close-dialog[open]')) return;
      const word = dirty.length===1 && dirty[0]?.document?.format==='docx';
      const dialog = element('dialog', 'editor-close-dialog');
      dialog.setAttribute('aria-label', this.tr('unsavedChanges'));
      const dismiss = () => { dialog.close(); dialog.remove() };
      const list = element('ul');
      for (const { tab } of dirty) list.append(element('li', '', tab.name));
      const buttons = element('div', 'actions');
      const cancelClose = () => {
        dismiss();
        if (closing === this.windows.get('editor')?.panel) restore?.();
      };
      const cancel = button(this.tr('cancel'), cancelClose, undefined, 'flat-button');
      cancel.autofocus = !word;
      const workbooks = dirty.every(item => workbookTab(item.tab));
      const chinese = this.language.startsWith('zh');
      const discard = button(word || workbooks ? (chinese?'不保存':"Don't Save") : this.tr('discard'), () => {
        dismiss();
        this.act(async () => {
          for (const item of dirty) {
            if (item.document?.dirty) await this.api('document.discard', { ...item.scope, revision: item.document.revision });
            for (const draft of item.slideDrafts) item.drafts?.discard(draft);
          }
          finish(true);
        });
      }, undefined, 'flat-button');
      const saveNext = async (index: number): Promise<void> => {
        const item = dirty[index];
        if (!item) {
          const changed = dirty.find(({ draft }) => draft && draft.original !== draft.text);
          if (changed) throw new Error(changed.tab.name + ' · ' + this.tr('unsavedChanges'));
          finish(false);
          return;
        }
        if (item.document?.dirty) {
          const { format, revision } = item.document;
          const save = async (path?: string) => {
            const prepare=item.scope.id&&this.worksheetBeforeSave.get(item.scope.id);
            if(prepare)await prepare();
            await this.api('document.save', { ...item.scope, path, ...(format === 'pptx' || format === 'docx' ? { revision } : {}) });
            await saveNext(index + 1);
          };
          if (format === 'docx') {
            const { wordTabDestination, saveWordAs } = await loadDocumentClient('docx');
            const destination = await wordTabDestination(this, item.scope, { ...item.document, name: item.tab.name });
            if (destination) {
              saveWordAs(this, item.scope, destination, () => saveNext(index + 1));
              return;
            }
          }
          if (item.document.path) await save();
          else this.saveDocumentAs(item.scope, { name: item.tab.name, format, revision }, () => saveNext(index + 1));
          return;
        }
        const draft = item.draft;
        if (!draft) throw new Error(this.tr('resourceUnavailable'));
        const content = draft.text;
        if (content === draft.original) { await saveNext(index + 1); return }
        const result = await invoke(this, 'file_write',
          { path: item.tab.resource, mode: 'replace', content, version: draft.version, encoding: draft.encoding }, item.tab.workspaceId);
        draft.original = content;
        draft.version = fileVersion(result);
        this.saveEditor(tabKey(item.tab), draft);
        this.markTabDirty(item.tab, draft.text !== draft.original);
        if (draft.text !== draft.original) throw new Error(item.tab.name + ' · ' + this.tr('unsavedChanges'));
        await saveNext(index + 1);
      };
      const save = button(this.tr(word||workbooks?'save':'saveAndClose'), () => {
        dismiss();
        this.act(() => saveNext(0));
      }, undefined, 'primary-button');
      const retained = dirty.some(item => item.slideDrafts.length > 0);
      save.disabled = retained;
      if (retained) dialog.append(element('p', 'muted', this.language === 'zh'
        ? '保存前，请在演示文稿状态栏恢复文字草稿。' : 'Recover the text drafts from the presentation status bar before saving.'));
      if (workbooks) {
        dialog.classList.add('sheet-close-dialog');
        const prompt = dirty.length === 1 && dirty[0]
          ? (chinese ? '是否保存对“' + dirty[0].tab.name + '”的更改？' : 'Save changes to “' + dirty[0].tab.name + '”?')
          : (chinese ? '是否保存对以下工作簿的更改？' : 'Save changes to these workbooks?');
        dialog.setAttribute('aria-label', prompt);
        const message = element('div');
        message.append(element('strong', '', prompt));
        if (dirty.length > 1) message.append(list);
        buttons.append(discard, cancel, save);
        message.append(buttons);
        dialog.append(icon('triangle-alert'), message);
      } else {
        if (word) {
          dialog.dataset.wordClose='';
          const close=button(this.tr('close'),cancelClose,'x','word-close-cancel');
          close.title=this.tr('close');
          dialog.append(close);
          save.autofocus=true;
          buttons.append(discard,cancel,save);
          dialog.addEventListener('keydown',event=>{
            if (event.key==='Enter' && event.target===dialog) { event.preventDefault(); save.click() }
            event.stopPropagation();
          });
        } else {
          buttons.append(cancel, discard);
          const only=tabs.length===1 ? dirty[0] : undefined;
          if(only?.document?.format==='pdf' && only.document.path) {
            const original=only.document.path;
            const name=only.tab.name.replace(/\.pdf$/iu,'')+'-copy.pdf';
            const label=this.language.startsWith('zh')?'保存副本并关闭':'Save a copy and close';
            buttons.append(button(label,()=>{
              dismiss();
              openPathPicker(this,{
                kind:'save',title:label,accept:this.tr('save'),...optionalField('workspace', only.scope.workspace),name,path:original,
                confirm:async ([path])=>{
                  if(!path || path===original) throw new Error(this.language.startsWith('zh')?'请为 PDF 副本选择不同路径。':'Choose a different path for the PDF copy.');
                  await this.api('document.save',{...only.scope,path});
                },
                accepted:()=>finish(false),
              });
            },undefined,'flat-button'));
          }
          buttons.append(save);
        }

        dialog.append(element('strong', '', this.tr('unsavedChanges')), list, buttons);
      }
      dialog.addEventListener('cancel', event => { event.preventDefault(); cancelClose() });
      document.body.append(dialog);
      dialog.showModal();
      if (word) save.focus();
    });
  }
  private async inspectWordTab(tab:Tab,page:'properties'|'history'):Promise<void> {
    if(tab.resource)await this.pendingOfficeEdits.get(tab.resource);
    const panel=this.windows.get('editor')?.panel;
    if (!panel) return;
    if (panel.key===tabKey(tab) && panel.inspectWordTab) return panel.inspectWordTab(page);
    // A background tab has no mounted editor. Read its own session without
    // selecting it, so the editor's draft and selection stay in place.
    const restore=panel.preserveCloseSelection?.();
    const scope=this.documentScope(tab);
    const { inspectBackgroundWord } = await loadDocumentClient('docx');
    const {document:source,content}=page==='properties'
      ? readDocumentPreview(await this.api('document.preview',{...scope,view:'workbench'}))
      : {document:readOpenDocument(await this.api('document.status',scope)),content:{}};
    if (source.format!=='docx' || source.id!==tab.resource || this.windows.get('editor')?.panel!==panel ||
        !this.editorTabs(tab)?.files.includes(tab) || document.querySelector('dialog[open]')) return;
    const controller=new AbortController();
    const modal = inspectBackgroundWord(this, scope, source, content, controller.signal, page,
      path => this.openPath(path, tab.workspaceId, undefined, tab));
    modal?.addEventListener('close',()=>{
      controller.abort();
      if (this.windows.get('editor')?.panel===panel && !document.querySelector('dialog[open]')) restore?.();
    },{once:true});
  }
  private async saveWordTab(tab:Tab,asCopy:boolean):Promise<boolean> {
    if(tab.resource)await this.pendingOfficeEdits.get(tab.resource);
    if(!this.editorTabs(tab)?.files.includes(tab))return false;
    const key=tabKey(tab);
    const panel=this.windows.get('editor')?.panel;
    if (panel?.key===key && panel.saveWordTab) return panel.saveWordTab(asCopy);
    const scope=this.documentScope(tab);
    const doc=readRecoveryDocument(await this.api('document.status',scope));
    if (doc.format!=='docx' || !this.editorTabs(tab)?.files.includes(tab)) return false;
    const { wordTabDestination, saveWordAs } = await loadDocumentClient('docx');
    const destination = await wordTabDestination(this, scope, doc, asCopy);
    if (!this.editorTabs(tab)?.files.includes(tab)) return false;
    if (destination) {
      saveWordAs(this, scope, destination, () => this.markTabDirty(tab, false));
      return false;
    }
    if (!doc.dirty) return true;
    const saved=readOpenDocument(await this.api('document.save',{...scope,revision:doc.revision}));
    this.markTabDirty(tab,saved.dirty);
    return saved.id===doc.id && !saved.dirty;
  }
  // An application quit does not close individual tabs. Keep the session and
  // other views intact until the user has decided about this window's drafts.
  async confirmWordExit():Promise<boolean> {
    const editor=this.windows.get('editor');
    if(!editor?.body.isConnected || !editor.body.getClientRects().length)return true;
    const keys=new Set([...board.querySelectorAll<HTMLElement>('.tab[data-file-tab]')].filter(el=>el.getClientRects().length).map(el=>el.dataset.tabKey));
    const tabs=this.editorTabs()?.files.filter(tab=>wordTab(tab)&&keys.has(tabKey(tab)))??[];
    if(!tabs.length)return true;
    const active=tabs.some(tab=>tabKey(tab)===editor.panel.key);
    const focus=document.activeElement;
    const control=active&&focus instanceof HTMLInputElement&&editor.body.contains(focus)?focus:undefined;
    const restore=control?()=>control.focus({preventScroll:true}):active?editor.panel.preserveCloseSelection?.():undefined;
    try {
      const pending=active?await editor.panel.pendingWordExit?.():undefined;
      if(pending==='composing')return false;
      const status=(tab:Tab)=>this.api('document.status',this.documentScope(tab)).then(readOpenDocument);
      const states=await Promise.all(tabs.map(async tab=>{
        if(tab.resource)await this.pendingOfficeEdits.get(tab.resource);
        const doc = await status(tab);
        const changed = doc.format==='docx' && (doc.dirty || pending==='draft' && tabKey(tab)===editor.panel.key);
        return {tab,doc,changed};
      }));
      const dirty=states.filter(state=>state.changed);
      if(!dirty.length)return true;
      if(document.querySelector('dialog[open]'))return false;
      const answer=await new Promise<'cancel'|'discard'|'save'>(resolve=>{
        const dialog=element('dialog','editor-close-dialog word-close-dialog');
        dialog.dataset.wordExit='';
        dialog.setAttribute('aria-label',this.tr('unsavedChanges'));
        const list=element('ul');
        for(const {tab} of dirty)list.append(element('li','',tab.name));
        const choose=(choice:'cancel'|'discard'|'save')=>{dialog.close();dialog.remove();resolve(choice)};
        const actions=element('div','actions');
        const cancel=button(this.tr('cancel'),()=>choose('cancel'),undefined,'flat-button');
        const discard=button(this.language==='en'?"Don't Save":'不保存',()=>choose('discard'),undefined,'flat-button');
        const save=button(this.tr('save'),()=>choose('save'),undefined,'primary-button');
        actions.append(discard,cancel,save);
        dialog.addEventListener('cancel',e=>{e.preventDefault();choose('cancel')});
        dialog.addEventListener('keydown',e=>e.stopPropagation());
        dialog.append(element('strong','',this.tr('unsavedChanges')),list,actions);
        document.body.append(dialog);dialog.showModal();cancel.focus();
      });
      if(answer==='cancel'){restore?.();return false}
      const current = (tab:Tab) => this.windows.get('editor')===editor && !!this.editorTabs()?.files.includes(tab)
        && !document.querySelector('dialog[open]');
      const save = answer==='save' ? (tab:Tab) => this.saveWordTab(tab,false) : undefined;
      if(!await finishDocumentExit(states,current,status,save))return false;
      if(active && save && editor.panel.pendingWordExit && await editor.panel.pendingWordExit()!=='ready')return false;
      return tabs.every(current);
    }catch(error){this.report(error);restore?.();return false}
  }
  wordFileCommands(tab:Tab):MenuAction[] {
    const files=this.editorTabs(tab)?.files.filter(wordTab)??[];
    if(!files.includes(tab))return [];
    const closable=files.filter(file=>!pinnedWordTab(file));
    return [
      {label:this.tr('close'),disabled:pinnedWordTab(tab),run:()=>this.closeTabs([tab])},
      {label:this.language==='en'?'Close all documents':'关闭所有文档',disabled:!closable.length,
        run:()=>this.closeTabs(closable)},
      {label:this.language==='en'?'Save all documents':'保存所有文档',run:()=>this.act(async()=>{
        // A draft opens a picker. Leave it active instead of stacking pickers.
        const failed:string[]=[];
        for(const file of [...files].sort((a,b)=>Number(!!b.path)-Number(!!a.path))){
          if(!this.editorTabs(tab)?.files.includes(file))continue;
          try {if(!await this.saveWordTab(file,false))break}
          catch(error) {failed.push(file.name+' · '+errorText(error))}
          if(!file.path || document.querySelector('dialog[open]'))break;
        }
        if(failed.length)throw new Error(failed.join('\n'));
      })},
    ];
  }
  private toggleWordPin(tab: WordFileTab): void {
    if (!wordTab(tab) || !this.editorTabs(tab)?.files.includes(tab)) return;
    if (tab.wordPinned) delete tab.wordPinned;
    else tab.wordPinned=true;
    this.saveContent();
    this.render();
  }
  private wordTabLocation(tab:Tab):MenuAction|undefined {
    const reveal=window.mokrew?.revealWordFile;
    if(!this.localRuntime || !reveal)return;
    return {
      label:this.language==='en'?'Show in folder':'打开文件位置',icon:'folder-open',
      run:()=>this.act(async()=>{
        if(!tab.resource || !this.editorTabs(tab)?.files.includes(tab))return;
        const result=await reveal(tab.resource);
        if(result==='unsaved')this.alert(this.language==='en'?'Save this document before showing its location.':'请先保存这份文稿，再打开文件位置。');
        if(result==='missing')this.alert(this.language==='en'?'The file has moved or is no longer accessible.':'文件已移走或无法读取。');
      }),
    };
  }
  private tabMenu(tab: EditorFile, anchor: Anchor): void {
    const open = this.editorTabs(tab)?.files ?? [];
    // The file strip can also contain the repository, editors and media.
    // Document batch actions must never close those unrelated tabs.
    const files = wordTab(tab) ? open.filter(item=>item.type==='document') : open;
    const closable = files.filter(file=>!pinnedWordTab(file));
    const others = closable.filter(file => tabKey(file) !== tabKey(tab) && !this.pinnedPresentations.has(tabKey(file)));
    if (workbookTab(tab)) {
      const right = files.slice(files.indexOf(tab) + 1);
      this.act(async () => {
        const { showSheetTabMenu } = await loadDocumentClient('xlsx');
        if (!files.includes(tab)) return;
        showSheetTabMenu(this, tab, anchor, {
          pinned: !!tab.pinned, others: !!others.length, right: !!right.length,
          togglePin: () => {
            const index = files.indexOf(tab);
            if (index < 0) return;
            files.splice(index, 1);
            tab.pinned = !tab.pinned;
            const firstFree = files.findIndex(file => !file.pinned);
            files.splice(firstFree < 0 ? files.length : firstFree, 0, tab);
            this.saveContent();
            this.render();
          },
          run: action => this.act(async () => {
            if (!files.includes(tab)) return;
            if (this.activeEditorFile() !== tab) await this.openEditorTab(tab);
            const panel = this.windows.get('editor')?.panel;
            if (panel?.key === tabKey(tab)) await panel.runSheetAction?.(action);
          }),
          openWindow: () => this.act(async () => {
            const panel = this.windows.get('editor')?.panel;
            if (panel?.key === tabKey(tab)) await panel.flushEdits?.();
            if (files.includes(tab)) await window.mokrew?.sheetWindow?.('open', tab);
          }),
          close: which => this.closeTabs(which === 'self' ? [tab] : which === 'others' ? others : which === 'right' ? right.filter(file=>!pinnedWordTab(file)) : [...closable]),
        });
      });
      return;
    }
    if (wordTab(tab)) {
      const right=files.slice(files.findIndex(file=>tabKey(file)===tabKey(tab))+1).filter(file=>!pinnedWordTab(file));
      const pin=pinnedWordTab(tab);
      const panel=this.windows.get('editor')?.panel;
      const images=panel?.exportWordTabImages;
      const location=this.wordTabLocation(tab);
      const conversion:MenuAction[]=[];
      if(images&&window.mokrew?.wordPrintPdf){
        const exportPages=()=>{
          if(panel===this.windows.get('editor')?.panel&&this.editorTabs(tab)?.files.includes(tab))images(tab);
        };
        conversion.push({label:this.language==='en'?'Convert and export':'输出转换',icon:'image-down',hoverOpen:true,
          run:exportPages,children:[{label:this.language==='en'?'Convert to images':'转换为图片',icon:'image',run:exportPages}]});
      }
      this.popups.menu(anchor,[
        {label:this.tr('save'),icon:'save',sample:()=>element('span','word-tab-save'),run:()=>this.act(()=>this.saveWordTab(tab,false))},
        {label:this.tr('saveAs'),icon:'save-all',sample:()=>element('span','word-tab-save-as'),run:()=>this.act(()=>this.saveWordTab(tab,true))},
        ...(location?[location]:[]),
        ...conversion,
        {label:this.language==='en'?'Version history':'历史版本',icon:'history',run:()=>this.act(()=>this.inspectWordTab(tab,'history'))},
        {label:this.language==='en'?'Properties':'属性',icon:'info',run:()=>this.act(()=>this.inspectWordTab(tab,'properties'))},
        {label:this.language==='en'?(pin?'Unpin':'Pin tab'):(pin?'取消固定':'固定标签'),icon:'pin',run:()=>this.toggleWordPin(tab)},
        this.wordMoveAction(tab),
        {label:this.tr('close'),icon:'x',separated:true,disabled:pin,run:()=>this.closeTabs([tab])},
        {label:this.language==='en'?'Close others':'关闭其他',disabled:!others.length,run:()=>this.closeTabs(others)},
        {label:this.language==='en'?'Close to the right':'关闭右侧',disabled:!right.length,run:()=>this.closeTabs(right)},
        {label:this.language==='en'?'Close all':'关闭全部',disabled:!closable.length,run:()=>this.closeTabs(closable)},
      ],{caption:tab.name});
      return;
    }
    const key=tabKey(tab);
    const presentation=presentationTab(tab);
    const extra:MenuAction[]=this.growthViews('context').map(view => ({ label: view.label, icon: 'puzzle', run: () => view.open(tab) }));
    if (presentation) {
      const t=(zh:string,en:string)=>this.language.startsWith('zh')?zh:en;
      const pinned=this.pinnedPresentations.has(key);
      const position=files.indexOf(tab);
      const following=files.slice(position+1).filter(f=>!this.pinnedPresentations.has(tabKey(f)));
      const path=tab.path;
      const locate=t('打开文件位置','Show file location');
      if (path) extra.push({label:locate,icon:'folder-open',run:()=>openPathPicker(this,{
        kind:'file',title:locate,...optionalField('workspace', tab.workspaceId),initialDirectory:path,accept:this.tr('confirm'),
        confirm:async([chosen])=>this.openPath(chosen,tab.workspaceId,undefined,tab),
      })});
      const panel=this.windows.get('editor')?.panel;
      if (this.editorTabs()?.activeFile === key) extra.push(...panel?.fileTabActions?.() ?? []);
      extra.push({label:pinned?t('取消固定标签','Unpin tab'):t('固定标签','Pin tab'),icon:'pin',run:()=>{
        if (position<0 || files[position]!==tab) return;
        if (pinned) this.pinnedPresentations.delete(key);
        else this.pinnedPresentations.add(key);
        files.sort((a,b)=>Number(this.pinnedPresentations.has(tabKey(b)))-Number(this.pinnedPresentations.has(tabKey(a))));
        this.saveContent();
        this.render();
      }});
      extra.push({label:t('关闭右侧标签','Close tabs to the right'),separated:true,
        disabled:!following.length,run:()=>this.closeTabs(following)});
    }
    this.popups.menu(anchor, [
      ...extra,
      { label: this.tr('close'), icon: 'x', run: () => this.closeTabs([tab]) },
      { label: this.tr('closeOtherFiles'), disabled: !others.length, run: () => this.closeTabs(others) },
      { label: this.tr('closeAllFiles'), disabled: !closable.length, run: () => this.closeTabs(closable) },
    ]);
  }
  private place(node: HTMLElement, rect: Rect): void {
    node.style.left = rect.x / 100 + '%';
    node.style.top = rect.y / 100 + '%';
    node.style.width = rect.width / 100 + '%';
    node.style.height = rect.height / 100 + '%';
  }
  private clearPreview(): void {
    this.preview?.remove(); this.preview = undefined;
    for (const region of board.querySelectorAll('.fold-preview')) region.remove();
  }
  private enableDrop(node: HTMLElement, dock: OccupiedDock): void {
    node.addEventListener('dragover', event => {
      if (!this.draggedWindow || this.draggedWindow === dock.window) return;
      event.preventDefault();
      if (event.dataTransfer) event.dataTransfer.dropEffect = 'move';
      if (this.preview?.dataset.target === String(dock.id)) return;
      this.clearPreview();
      this.preview = element('div', 'drop');
      this.preview.dataset.target = String(dock.id);
      this.place(this.preview, dock.rect);
      board.append(this.preview);
    });
    node.addEventListener('dragleave', event => {
      if (!(event.relatedTarget instanceof Node && node.contains(event.relatedTarget))) this.clearPreview();
    });
    node.addEventListener('drop', event => {
      const window = this.draggedWindow;
      if (!window) return;
      event.preventDefault();
      this.clearPreview(); this.draggedWindow = undefined;
      if (window !== dock.window) this.act(() => this.mutate({ type: 'show', window, dock: dock.id }));
    });
  }
  private handle(node: HTMLElement, dock: OccupiedDock, direction: 'right' | 'down'): void {
    const edge = element('div', 'handle ' + direction);
    edge.tabIndex = 0;
    edge.setAttribute('role', 'separator');
    edge.setAttribute('aria-orientation', direction === 'right' ? 'vertical' : 'horizontal');
    const horizontal = direction === 'right';
    const axis = (event: PointerEvent) => horizontal ? event.clientX : event.clientY;
    const scale = () => extent / Math.max(1, horizontal ? board.clientWidth : board.clientHeight);
    edge.addEventListener('keydown', event => {
      if (event.key === 'Enter') { event.preventDefault(); this.splitPicker(dock, direction, edge); return }
      if (horizontal ? event.key === 'ArrowLeft' || event.key === 'ArrowRight' : event.key === 'ArrowUp' || event.key === 'ArrowDown') {
        event.preventDefault();
        this.mutate({ type: 'resize', dock: dock.id, direction, delta: event.key === 'ArrowLeft' || event.key === 'ArrowUp' ? -150 : 150, minimum: 700 });
      }
    });
    edge.addEventListener('pointerdown', event => {
      if (event.button !== 0 || this.dividerDrag) return;
      event.preventDefault(); event.stopPropagation();
      if (event.altKey) { this.splitPicker(dock, direction, edge); return }
      this.popups.closeAll();
      const drag = this.dividerDrag = new AbortController();
      const checkpoint = this.layout;
      const initial = axis(event);
      let preview = checkpoint;
      let folded: OccupiedDock[] = [];
      const move = (next: PointerEvent) => {
        const delta = (axis(next) - initial) * scale();
        folded = shrinkingDocks(occupiedDocks(checkpoint), dock, direction, delta, 300);
        this.clearPreview();
        preview = folded.length ? checkpoint
          : changeWindowLayout(checkpoint, { type: 'resize', dock: dock.id, direction, delta, minimum: 600 });
        for (const item of occupiedDocks(preview)) {
          const view = board.querySelector<HTMLElement>('[data-dock="' + item.id + '"]');
          if (view) this.place(view, item.rect);
        }
        for (const item of folded) {
          const overlay = element('div', 'drop fold-preview', this.tr('foldPreview') + ' · ' + this.windowLabel(item.window));
          this.place(overlay, item.rect);
          board.append(overlay);
        }
      };
      trackPointer(event, drag.signal, move, released => {
        this.dividerDrag = undefined;
        this.clearPreview();
        if (drag.signal.aborted || this.layout !== checkpoint) return;
        if (!released) { this.render(); return }
        this.layout = folded.length
          ? changeWindowLayout(checkpoint, { type: 'hide', docks: folded.map(item => item.id) }) : preview;
        this.saveLayout(); this.render();
      });
    });
    node.append(edge);
  }

  private fileContext(tab: Tab): string {
    const duplicate = this.editorTabs(tab)?.files.some(item => item.name === tab.name && tabKey(item) !== tabKey(tab));
    if (!duplicate) return '';
    const workspace = this.state?.workspaces.find(item => item.id === tab.workspaceId);
    const path = (tab.path ?? (tab.type === 'editor' ? tab.resource : undefined))?.replaceAll('\\', '/');
    const root = workspace?.path?.replaceAll('\\', '/').replace(/\/$/, '');
    const relative = path && root && path.startsWith(root + '/') ? path.slice(root.length + 1) : path;
    const folder = relative?.split('/').slice(0, -1).join('/');
    return [workspace?.name, folder].filter(Boolean).join(' / ') || this.tr('unassignedWorkspace');
  }
  private windowHandle(heading: HTMLElement, dock: OccupiedDock): void {
    heading.draggable = true;
    heading.ondblclick = event => {
      const target = event.target;
      if (event.defaultPrevented || event.button !== 0 || !(target instanceof Element)) return;
      if (target !== heading && !target.matches('.window-title, .tabs')) return;
      event.preventDefault();
      this.toggleDockSize(dock);
    };
    heading.oncontextmenu = event => { event.preventDefault(); this.dockMenu(dock, cursor(event)) };
    heading.onkeydown = event => {
      if (event.defaultPrevented) return;
      if (event.key === 'ContextMenu' || event.shiftKey && event.key === 'F10') {
        event.preventDefault();
        this.dockMenu(dock, heading);
      }
    };
    heading.ondragstart = event => {
      this.draggedWindow = dock.window;
      event.dataTransfer?.setData('text/plain', this.windowLabel(dock.window));
      if (event.dataTransfer) event.dataTransfer.effectAllowed = 'move';
    };
    heading.ondragend = () => { this.draggedWindow = undefined; this.clearPreview() };
  }
  private windowMenuButton(dock: OccupiedDock): HTMLButtonElement {
    return button(this.tr('more'), event => this.dockMenu(dock, eventElement(event)), 'ellipsis', 'dock-nav-menu');
  }
  private editorHeader(dock: OccupiedDock): HTMLElement {
    const editor: EditorTabs = this.editorTabs() ?? { files: [] };
    const row = element('div', 'tabrow');
    row.setAttribute('data-editor-tabs', '');
    this.windowHandle(row, dock);
    const tabs = element('div', 'tabs');
    const select = (file: Tab) => this.selectEditorTab(editor,file);
    for (const file of editor.files) {
      const key = tabKey(file);
      const active = key === editor.activeFile;
      const tab = element('div', 'tab');
      tab.dataset.active = String(active);
      tab.dataset.tabKey = key;
      tab.dataset.fileTab = 'true';
      if (file.type === 'document' && file.resource) tab.dataset.documentId = file.resource;
      const context = this.fileContext(file);
      const label = button(file.name, () => select(file), undefined, 'title');
      label.title = file.path ?? (file.type === 'editor' ? file.resource ?? file.name : file.name);
      const copy = element('span', 'tab-copy');
      copy.append(element('span', 'tab-name', file.name));
      if (context) {
        copy.append(element('span', 'tab-context', context));
        label.setAttribute('aria-label', file.name + ' · ' + context);
      }
      if (file.pinned) tab.dataset.pinned = 'true';
      const pinned=this.pinnedPresentations.has(key);
      if(pinned)tab.dataset.presentationPinned='true';
      label.replaceChildren(pinned || file.pinned?icon('pin'):resourceIcon(file.name), copy);
      if (active) label.setAttribute('aria-current', 'true');
      const pinnedWord=pinnedWordTab(file);
      if (pinnedWord) tab.dataset.wordPinned='true';
      const close = pinnedWord
        ? button(this.language==='en'?'Unpin':'取消固定',()=>this.toggleWordPin(file),'pin','word-tab-unpin')
        : button(this.tr('close'), () => this.closeTabs([file]), 'x', 'tab-close');
      if (active && file.type === 'document') close.addEventListener('mousedown', event => {
        const current = this.windows.get('editor')?.panel;
        if (event.button === 0 && current?.key === key && current.preserveCloseSelection) event.preventDefault();
      });
      const dirty = element('span', 'tab-dirty');
      dirty.title = this.tr('unsavedChanges');
      dirty.setAttribute('role', 'img');
      dirty.setAttribute('aria-label', dirty.title);
      const buffer = file.type === 'editor' ? this.editorBuffer(key) : undefined;
      dirty.hidden = !(this.dirtyDocuments.has(key) || buffer && buffer.text !== buffer.original);
      tab.append(label);
      const location=active && wordTab(file) ? this.wordTabLocation(file) : undefined;
      if(location){
        const path=file.localFile??file.path;
        const hint=path??(this.language==='en'?'This draft has not been saved':'新稿尚未保存');
        const control=button(this.language==='en'?'Document location':'文稿位置',()=>{
          const restore=this.windows.get('editor')?.panel.preserveCloseSelection?.();
          control.setAttribute('aria-expanded','true');
          this.popups.menu(control,[{...location,disabled:!path,...(!path && {disabledReason:hint})}],{
            caption:hint,onClose:()=>{control.setAttribute('aria-expanded','false');restore?.()},
          });
        },path?'monitor':'file-plus','word-tab-location');
        control.setAttribute('aria-haspopup','menu');
        control.setAttribute('aria-expanded','false');
        control.dataset.hint=hint;
        control.setAttribute('aria-description',hint);
        control.onmousedown=event=>{if(event.button===0)event.preventDefault()};
        tab.append(control);
      }
      tab.append(dirty,close);
      tab.addEventListener('contextmenu', event => { event.preventDefault(); event.stopPropagation(); this.tabMenu(file, cursor(event)) });
      label.addEventListener('keydown', event => {
        if (event.key === 'ContextMenu' || event.shiftKey && event.key === 'F10') {
          event.preventDefault(); this.tabMenu(file, label);
        }
      });
      tab.draggable = true;
      tab.addEventListener('dragstart', event => {
        event.stopPropagation();
        this.draggedFile = key;
        event.dataTransfer?.setData('text/plain', file.name);
        if (event.dataTransfer) event.dataTransfer.effectAllowed = 'move';
      });
      tab.addEventListener('dragend', () => { this.draggedFile = undefined });
      tab.addEventListener('dragover', event => { if (this.draggedFile) event.preventDefault() });
      tab.addEventListener('drop', event => {
        if (!this.draggedFile) return;
        event.preventDefault(); event.stopPropagation();
        const from = editor.files.findIndex(item => tabKey(item) === this.draggedFile);
        const to = editor.files.indexOf(file);
        this.draggedFile = undefined;
        const moved = editor.files[from];
        if (!moved || from === to || !!moved.pinned !== !!file.pinned) return;
        if (this.pinnedPresentations.has(tabKey(moved)) !== pinned) return;
        editor.files.splice(from, 1);
        editor.files.splice(to, 0, moved);
        this.saveContent();
        this.render();
      });
      tabs.append(tab);
    }
    const currentWord=editor.files.find(file=>tabKey(file)===editor.activeFile && wordTab(file));
    if(currentWord){
      const plus=button(this.language==='en'?'New Word document':'新建文字文稿',()=>this.act(()=>this.newWordDraft(currentWord)),'plus','word-new-draft');
      plus.dataset.wordNewDraft='';
      const choices=button(this.language==='en'?'New document options':'新建文稿选项',()=>{
        const restore=this.windows.get('editor')?.panel.preserveCloseSelection?.();
        choices.setAttribute('aria-expanded','true');
        const template=this.windows.get('editor')?.panel.wordTemplateChoice?.();
        this.popups.menu(choices,[{label:this.language==='en'?'Word document':'文字',icon:'file-text',
          run:()=>this.act(()=>this.newWordDraft(currentWord))},...(template?[template]:[])],{initialFocus:0,onClose:()=>{
          choices.setAttribute('aria-expanded','false');
          restore?.();
        }});
      },'chevron-down','word-draft-options');
      choices.setAttribute('aria-haspopup','menu');
      for(const control of [plus,choices])control.addEventListener('mousedown',event=>{
        if (event.button===0) event.preventDefault();
      });
      tabs.append(plus,choices);
    }
    if (!editor.files.length) tabs.append(element('h2', 'window-title', this.tr('editor')));
    const step = (direction: number) => tabs.scrollBy({ left: direction * Math.max(65, tabs.clientWidth * .75), behavior: 'instant' });
    const list = currentWord ? button(this.language==='en'?'Browse tabs':'访问标签页', event=>{
      const anchor = eventElement(event);
      this.act(async () => {
        const { openWordTabList } = await loadDocumentClient('docx');
        if (!anchor.isConnected || this.editorTabs() !== editor) return;
        const restore = this.windows.get('editor')?.panel.preserveDockLayout?.();
        openWordTabList(this,anchor,editor.files.map(file=>{
        const key=tabKey(file),buffer=file.type==='editor'?this.editorBuffer(key):undefined;
        return {name:file.name,...optionalField('location', file.localFile??file.path),active:key===editor.activeFile,
          changed:this.dirtyDocuments.has(key)||!!buffer&&buffer.text!==buffer.original,
          pinned:pinnedWordTab(file)||!!file.pinned||this.pinnedPresentations.has(key),
          select:()=>select(file),close:()=>{if(this.editorTabs()===editor && editor.files.includes(file))this.closeTabs([file])},
        };
        }),restore);
      });
    },'list','word-tab-access window-action') : button(this.tr('openFiles'), event => this.popups.menu(eventElement(event),
      editor.files.map(file => {
        const context = this.fileContext(file);
        return { label: file.name + (context ? ' · ' + context : ''), ...(tabKey(file) === editor.activeFile ? { icon: 'check' } : {}),
          run: () => select(file) };
      })), 'list', 'tab-pagination');
    if(currentWord)list.onmousedown=event=>{if(event.button===0)event.preventDefault()};
    list.setAttribute('aria-haspopup',currentWord?'dialog':'menu');
    row.append(button(this.tr('previousTabs'), () => step(-1), 'chevron-left', 'tab-pagination'), tabs,
      button(this.tr('nextTabs'), () => step(1), 'chevron-right', 'tab-pagination'), list, this.windowMenuButton(dock));
    tabs.addEventListener('scroll', () => updateTabOverflow(tabs), { passive: true });
    tabs.addEventListener('wheel', event => {
      if (event.ctrlKey || event.metaKey || tabs.scrollWidth <= tabs.clientWidth || Math.abs(event.deltaX) >= Math.abs(event.deltaY)) return;
      event.preventDefault();
      tabs.scrollLeft += event.deltaY * (event.deltaMode === 1 ? 16 : event.deltaMode === 2 ? tabs.clientWidth : 1);
    }, { passive: false });
    return row;
  }
  private windowContent(window: WindowKind): Tab {
    const session = this.activeSession();
    if (window === 'editor') {
      return this.activeEditorFile() ?? { ...viewTab('editor-empty', this.language), ...this.toolOwner };
    }
    if (window === 'session') {
      return { type: 'session', name: session?.name ?? this.tr('sessionHome'), ...optionalField('resource', session?.id) };
    }
    if (window === 'terminal' || window === 'browser') {
      const owner = this.toolOwner;
      return { type: window, name: this.windowLabel(window), ...optionalField('workspaceId', session?.workspaceId ?? owner.homeWorkspaceId), ...owner };
    }
    if (growthWindow(window)) {
      return { ...this.content.panels?.[window], type: 'growth', resource: window.slice(7), name: this.windowLabel(window) };
    }
    return { type: window, name: this.windowLabel(window) };
  }
  private mount(window: WindowKind, tab: Tab): MountedWindow {
    const home = this.sessionHome();
    const key = window === 'session' && !tab.resource ? this.homeDraftKey(home)
      : growthWindow(window) ? JSON.stringify([tabKey(tab), tab.path, tab.readOnly]) : tabKey(tab);
    const growth = growthWindow(window) || tab.type === 'growth-editor'
      ? JSON.stringify([growthView(this, tab.resource)?.evidence, this.state?.cursor.boot]) : undefined;
    const language = growth || window === 'editor' && wordTab(tab) ? this.language : undefined;
    const previous = this.windows.get(window);
    if (previous?.panel.key === key && previous.language === language && previous.growth === growth) return previous;
    previous?.panel.dispose?.();
    const body = element('div', 'view');
    const panel = window === 'sessions' ? createTreeView(this, body)
      : window === 'session' ? createSessionView(this, tab, body) : createPanel(this, tab, body);
    panel.key = key;
    const mounted = { body, panel, ...optionalField('growth', growth), ...(language !== undefined && { language }) };
    this.windows.set(window, mounted);
    return mounted;
  }

  render(rebuild = false): void {
    if (!this.state) return;
    this.dividerDrag?.abort();
    const focused = document.activeElement instanceof HTMLElement && board.contains(document.activeElement) ? document.activeElement : undefined;
    const restoreEditor = rebuild ? undefined : this.windows.get('editor')?.panel.preserveDockLayout?.();
    if (rebuild) {
      for (const window of this.windows.values()) window.panel.dispose?.();
      this.windows.clear();
    }
    this.compact = innerWidth < compactWidth;
    const docks = displayedDocks(this.layout, this.compact);
    for (const [key, mounted] of this.windows) {
      if (mounted.growth && !docks.some(dock => dock.window === key)) {
        mounted.panel.dispose?.();
        this.windows.delete(key);
      }
    }
    const composerScope = docks.some(dock => dock.window === 'session') ? this.content.session ?? this.homeDraftKey() : undefined;
    if (composerScope !== this.composerScope) {
      const old = this.composerScope ? this.drafts.get(this.composerScope) : undefined;
      if (old) delete old.feedback;
      this.composerScope = composerScope;
      if (!composerScope) this.sessionDiagnostics.open(undefined, this.state);
    }
    this.renderActivity(); this.renderStatus();
    const nodes = document.createDocumentFragment();
    let restoreEditorViewport: (() => void) | undefined;
    if (!docks.length) nodes.append(element('p', 'empty-dock-actions muted', this.tr('showWorkbenchWindow')));
    for (const dock of docks) {
      const node = element('section', 'dock');
      const tab = this.windowContent(dock.window);
      const { body, panel } = this.mount(dock.window, tab);
      if (dock.window === 'editor') restoreEditorViewport = panel.preserveViewport?.();
      node.dataset.dock = String(dock.id);
      node.dataset.focused = String(dock.id === this.layout.focus);
      node.dataset.window = dock.window;
      node.dataset.view = tab.type;
      node.setAttribute('aria-label', this.tr('dockNumber', { number: dock.id }) + ' · ' + this.windowLabel(dock.window));
      this.place(node, dock.rect);
      this.enableDrop(node, dock);
      const navigator = body.querySelector<HTMLElement>('.navigator-head');
      if (dock.window === 'editor') node.append(this.editorHeader(dock));
      else {
        const heading = panel.header ?? navigator ?? element('div', 'tabrow window-header');
        if (panel.header) node.append(heading);
        else if (!navigator) {
          heading.append(element('h2', 'window-title', tab.name));
          if (panel.headerAction) heading.append(panel.headerAction);
          if (growthWindow(dock.window)) heading.append(button(this.tr('close'),
            () => this.mutate({ type: 'hide', docks: [dock.id] }), 'x', 'window-action'));
          node.append(heading);
        }
        heading.querySelector('.dock-nav-menu')?.remove();
        heading.append(this.windowMenuButton(dock));
        this.windowHandle(heading, dock);
      }
      node.append(body);
      node.addEventListener('pointerdown', () => this.updateFocus(dock));
      if (!this.compact && !this.layout.maximized) {
        if (dock.rect.x + dock.rect.width < extent) this.handle(node, dock, 'right');
        if (dock.rect.y + dock.rect.height < extent) this.handle(node, dock, 'down');
      }
      nodes.append(node);
    }
    const sessionPanel = this.windows.get('session');
    const hidingSession = sessionPanel?.body.isConnected && !docks.some(dock => dock.window === 'session');
    board.replaceChildren(nodes);
    if (hidingSession) sessionPanel.panel.update?.();
    restoreEditor?.();
    // Chromium can clear nested scroll positions while a dock moves through the staging fragment.
    for (const dock of docks) this.windows.get(dock.window)?.panel.restoreViewport?.();
    restoreEditorViewport?.();
    this.scheduleFileObservation();
    for (const strip of board.querySelectorAll<HTMLElement>('.tabs')) updateTabOverflow(strip, true);
    for (const dock of docks) this.windows.get(dock.window)?.panel.update?.();
    if (focused?.isConnected && !this.management) focused.focus({ preventScroll: true });
    else if (!this.management && document.activeElement===document.body && docks.some(dock=>dock.window==='editor')) {
      this.windows.get('editor')?.panel.restoreLayoutFocus?.();
    }
    this.management?.update();
  }
}

const standalone = new URLSearchParams(location.search).get('terminal');
if (standalone) {
  void showTerminalWindow(standalone).catch((error: unknown) => { notice.textContent = errorText(error) });
} else {
  const workbench = new Workbench();
  window.flushMokrewWorkbench = restart => workbench.flushWorkbench(restart);
  window.confirmMokrewWordExit = () => workbench.confirmWordExit();
  workbench.connect();
}
