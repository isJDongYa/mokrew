import type { editor as Monaco, languages as MonacoLanguages } from 'monaco-editor';
import { textEncodings } from '@mokrew/contracts/file-encodings';
import type { TextEncoding } from '@mokrew/contracts/file-encodings';
import type { PromptTemplateVariable, ToolResult } from '@mokrew/contracts/schema';
import { CORE_THEME_PALETTES } from '@mokrew/workbench/theme/palettes';
import { getMonacoThemeColors } from '@mokrew/workbench/theme/monacoColors';
import { buildMonacoSyntaxRules } from '@mokrew/workbench/theme/monacoSyntax';
import { editorThemeName } from '@mokrew/workbench/theme/theme';
import { say } from '@mokrew/workbench/workbench-ui';
import { tabKey } from '@mokrew/workbench/workbench';
import type { Tab } from '@mokrew/workbench/workbench';
import { button, element, updateIconButton } from './dom.js';
import { csvDecorations } from './csv-alignment.js';
import { renderMarkdown } from './markdown-renderer.js';
import type { RenderedMarkdown } from './markdown-renderer.js';
import { invoke, output, vendorModules } from './panels.js';
import type { Panel } from './panels.js';
import type { Workbench } from './web.js';
import type { ConversationReference, TextPoint } from '@mokrew/contracts/references';
import { fontFamily, loadFont } from './typography.js';

export interface EditorState {
  original: string;
  text: string;
  version?: string;
  encoding?: TextEncoding;
  encodingOverride?: TextEncoding;
  view?: Monaco.ICodeEditorViewState | null;
  selection?: { start: number; end: number };
  preview?: boolean;
  previewScroll?: number;
  wrap?: boolean;
  csvAligned?: boolean;
}

type SavedEditor = Omit<EditorState, 'original' | 'text'> & {
  original?: string;
  text?: string;
  draft?: { base: string; start: number; end: number; replacement: string };
};

export function restoreEditorState(value: unknown): EditorState {
  const { draft, original, text, ...view } = value as SavedEditor;
  if (draft) return { ...view, original: draft.base,
    text: draft.base.slice(0, draft.start) + draft.replacement + draft.base.slice(draft.end) };
  return { ...view, original: original ?? '', text: text ?? original ?? '' };
}

export function editorStateForStorage({ original, text, ...view }: EditorState): SavedEditor {
  if (original === text) return view;
  let start = 0;
  const length = Math.min(original.length, text.length);
  while (start < length && original[start] === text[start]) start += 1;
  let end = original.length;
  let changedEnd = text.length;
  while (end > start && changedEnd > start && original[end - 1] === text[changedEnd - 1]) {
    end -= 1;
    changedEnd -= 1;
  }
  return { ...view, draft: { base: original, start, end, replacement: text.slice(start, changedEnd) } };
}
export interface EditorLocation { line: number; column: number; length?: number; endLine?: number; endColumn?: number;
  version?: string; excerpt?: string }

interface MonacoApi { editor: typeof Monaco; languages: typeof MonacoLanguages }
const readingExtensions = new Set(['txt', 'text', 'md', 'markdown', 'rst', 'log', 'latex', 'tex', 'asciidoc', 'adoc']);
const codeNames = new Set(['dockerfile', 'makefile', 'jakefile']);
let configuredMonaco: Promise<MonacoApi> | undefined;
function monaco(): Promise<MonacoApi> {
  return configuredMonaco ??= vendorModules(['vs/editor/editor.main']).then(() => {
    const monaco = (window as Window & { monaco?: MonacoApi }).monaco;
    if (!monaco) throw new Error(say(document.documentElement.lang, 'loadEditor'));
    for (const theme of ['dark', 'light'] as const) monaco.editor.defineTheme(editorThemeName(theme), {
      base: theme === 'dark' ? 'vs-dark' : 'vs', inherit: true,
      rules: buildMonacoSyntaxRules(CORE_THEME_PALETTES[theme]), colors: getMonacoThemeColors(theme),
    });
    return monaco;
  });
}

const languages: Record<string, [string, string]> = {
  ts: ['typescript', 'TypeScript'], tsx: ['typescript', 'TypeScript JSX'], js: ['javascript', 'JavaScript'],
  jsx: ['javascript', 'JavaScript JSX'], mjs: ['javascript', 'JavaScript'], cjs: ['javascript', 'JavaScript'],
  py: ['python', 'Python'], rs: ['rust', 'Rust'], json: ['json', 'JSON'], jsonc: ['json', 'JSON with Comments'],
  md: ['markdown', 'Markdown'], markdown: ['markdown', 'Markdown'], html: ['html', 'HTML'], css: ['css', 'CSS'],
  scss: ['scss', 'SCSS'], sh: ['shell', 'Shell'], bash: ['shell', 'Shell'], yaml: ['yaml', 'YAML'], yml: ['yaml', 'YAML'],
  toml: ['ini', 'TOML'], ini: ['ini', 'INI'], go: ['go', 'Go'], java: ['java', 'Java'], xml: ['xml', 'XML'], svg: ['xml', 'SVG'],
  sql: ['sql', 'SQL'], swift: ['swift', 'Swift'], c: ['c', 'C'], cpp: ['cpp', 'C++'],
};
function registeredLanguage(path: string, installed: MonacoLanguages.ILanguageExtensionPoint[]) {
  const lower = path.replaceAll('\\', '/').toLowerCase();
  const name = lower.split('/').at(-1)!;
  const exact = installed.find(language => language.filenames?.some(filename => filename.toLowerCase() === name));
  if (exact) return exact;
  for (const language of installed) for (const pattern of language.filenamePatterns ?? []) {
    const source = pattern.toLowerCase().replace(/[.+^$(){}|[\]\\]/gu, '\\$&').replaceAll('*', '.*').replaceAll('?', '.');
    if (new RegExp('^' + source + '$', 'u').test(pattern.includes('/') ? lower : name)) return language;
  }
  let best: MonacoLanguages.ILanguageExtensionPoint | undefined;
  let longest = 0;
  for (const language of installed) for (const extension of language.extensions ?? []) {
    if (extension.length <= longest || !lower.endsWith(extension.toLowerCase())) continue;
    best = language;
    longest = extension.length;
  }
  return best;
}

function wrapOptions(wrapped: boolean): Monaco.IEditorOptions {
  return {
    wordWrap: wrapped ? 'on' : 'off',
    wrappingStrategy: wrapped ? 'advanced' : 'simple',
    scrollbar: { horizontal: wrapped ? 'hidden' : 'auto' },
  };
}

export function createEditorPanel(app: Workbench, tab: Tab, host: HTMLElement): Panel {
  const path = tab.resource!;
  const key = tabKey(tab);
  const name = tab.name.toLowerCase();
  const suffix = name.lastIndexOf('.');
  const extension = suffix >= 0 ? name.slice(suffix + 1) : '';
  let [language, languageName] = languages[extension] ?? ['plaintext', app.tr('text')];
  let wrapByDefault = (suffix > 0 && readingExtensions.has(extension)) || (suffix < 0 && !codeNames.has(name));
  const isCsv = extension === 'csv';
  const previewFormat = extension === 'svg' ? 'svg' : language === 'markdown' ? 'markdown' : undefined;
  const previewLabel = previewFormat === 'svg' ? 'svgPreview' : previewFormat === 'markdown' ? 'markdownPreview' : undefined;
  host.classList.add('editor-pane');
  const root = element('div', 'editorHost');
  const preview = element('div', 'editor-preview');
  const bar = element('div', 'actions panel-toolbar editor-toolbar');
  const status = element('div', 'editor-status');
  const languageLabel = element('span', '', languageName);
  const encoding = button(app.tr('reopenEncoding'), () => chooseEncoding(), undefined, 'editor-encoding');
  const cursor = element('span', 'editor-position');
  const sourceStatus = element('span', 'editor-source-status');
  sourceStatus.setAttribute('role', 'status');
  sourceStatus.hidden = true;
  status.append(languageLabel, encoding, cursor, sourceStatus);
  const showSourceStatus = (message = '') => {
    sourceStatus.hidden = !message;
    sourceStatus.textContent = sourceStatus.title = message;
  };
  status.title = path;
  const tools = element('div', 'editor-tools');
  const wrap = button(app.tr('wordWrap'), () => {
    if (!buffer) return;
    buffer.wrap = !wrapped();
    editor?.updateOptions(wrapOptions(buffer.wrap));
    if (fallback) fallback.wrap = buffer.wrap ? 'soft' : 'off';
    updateControls();
    remember();
  }, 'wrap-text');
  const show = button(app.tr(previewLabel ?? 'markdownPreview'), () => {
    if (!buffer) return;
    setPreview(!buffer.preview);
    if (previewFormat && !tab.readOnly) app.rememberEditorMode(previewFormat, buffer.preview ? 'read' : 'edit');
    if (!buffer.preview) {
      if (editor) editor.focus();
      else fallback?.focus();
    }
  }, 'eye');
  show.hidden = !previewLabel;
  const store = button(app.tr('save'), save, 'save');
  const variables = button(app.tr('templateVariables'), event => showTemplateVariables(event.currentTarget as HTMLElement),
    'braces', 'prompt-variables-button');
  variables.setAttribute('aria-haspopup', 'dialog');
  variables.hidden = !app.state?.templates.some(item => item.variants?.some(variant => variant.path === path));
  const align = button(app.tr('csvAlignment'), () => {
    if (!buffer) return;
    buffer.csvAligned = !buffer.csvAligned;
    updateAlignment();
    remember();
  }, 'table-properties');
  align.hidden = !isCsv;
  tools.append(wrap, align, show, variables, store);
  bar.append(status, tools);
  preview.hidden = true;
  preview.tabIndex = 0;
  host.append(root, preview, bar);
  let editor: Monaco.IStandaloneCodeEditor | undefined;
  let editorTheme = app.theme;
  let editorEngine: MonacoApi | undefined;
  let fontPreferences = app.fonts;
  let currentFont: ReturnType<typeof displayFont> | undefined;
  let fallback: HTMLTextAreaElement | undefined;
  let buffer: EditorState | undefined;
  let rendered: RenderedMarkdown | undefined;
  let disposed = false;
  let reopening = false;
  let checkedEncoding = false;
  let alignment: Monaco.IEditorDecorationsCollection | undefined;
  let alignTimer: number | undefined;
  type Read = { version: string; encoding: TextEncoding; bom?: boolean };

  function displayFont() {
    const role = extension === 'txt' || extension === 'text' ? 'reading'
      : ['csv', 'tsv', 'log'].includes(extension) ? 'terminal' : 'editor';
    const { editorSize, editorLigatures } = app.fonts;
    return { fontFamily: fontFamily(role), fontSize: editorSize, lineHeight: Math.round(editorSize * 1.5),
      fontLigatures: role === 'editor' && editorLigatures };
  }
  function styleFallback(font: ReturnType<typeof displayFont>): void {
    if (!fallback) return;
    const oldHeight = Number.parseFloat(fallback.style.lineHeight);
    const scroll = fallback.scrollTop;
    fallback.style.fontFamily = font.fontFamily;
    fallback.style.fontSize = font.fontSize + 'px';
    fallback.style.lineHeight = font.lineHeight + 'px';
    fallback.style.fontVariantLigatures = font.fontLigatures ? 'normal' : 'none';
    if (oldHeight) fallback.scrollTop = scroll * font.lineHeight / oldHeight;
  }
  function measureFont(font: ReturnType<typeof displayFont>): void {
    if (!editor || document.fonts.check(`${font.fontSize}px ${font.fontFamily}`, 'A汉')) return;
    const instance = editor;
    void loadFont(font.fontFamily, font.fontSize).then(() => {
      if (disposed || editor !== instance || currentFont?.fontFamily !== font.fontFamily) return;
      const state = instance.saveViewState();
      editorEngine?.editor.remeasureFonts();
      instance.restoreViewState(state);
    });
  }
  function updateFont(): void {
    if (fontPreferences === app.fonts) return;
    fontPreferences = app.fonts;
    if (!editor && !fallback) return;
    const font = displayFont();
    if (currentFont && font.fontFamily === currentFont.fontFamily && font.fontSize === currentFont.fontSize
      && font.fontLigatures === currentFont.fontLigatures) return;
    currentFont = font;
    const state = editor?.saveViewState();
    editor?.updateOptions(font);
    if (state) editor?.restoreViewState(state);
    styleFallback(font);
    measureFont(font);
  }

  function showTemplateVariables(anchor: HTMLElement): void {
    app.act(async () => {
      const items = await app.api<PromptTemplateVariable[]>('template.variables', { language: app.language });
      if (disposed || !anchor.isConnected) return;
      const panel = element('div', 'menu prompt-variable-catalogue');
      panel.setAttribute('role', 'dialog');
      panel.setAttribute('aria-label', app.tr('templateVariables'));
      const heading = element('div', 'prompt-variable-heading');
      heading.append(element('strong', '', app.tr('templateVariables')),
        button(app.tr('close'), () => app.popups.close(true), 'x'));
      const list = element('dl', 'prompt-variable-list');
      for (const item of items) {
        const label = element('dt');
        label.append(element('code', '', '{{ ' + item.name + ' }}'), element('span', 'muted', item.type));
        const detail = element('dd');
        detail.append(element('span', '', item.description),
          element('span', 'muted', app.tr('templateVariableExample', { value: item.example })));
        list.append(label, detail);
      }
      const syntax = element('div', 'prompt-variable-syntax');
      syntax.append(element('strong', '', app.tr('templateConditional')),
        element('code', '', '{{#if workspace.virtual}} … {{else}} … {{/if}}'));
      panel.append(heading, list, syntax);
      app.popups.open(anchor, panel);
    });
  }

  function wrapped(): boolean {
    return buffer?.wrap ?? wrapByDefault;
  }
  function position(): void {
    const point = editor?.getPosition();
    if (point) {
      cursor.textContent = app.tr('editorPosition', { line: point.lineNumber, column: point.column });
      return;
    }
    if (!fallback) return;
    const before = fallback.value.slice(0, fallback.selectionStart);
    const lines = before.split('\n');
    cursor.textContent = app.tr('editorPosition', { line: lines.length, column: (lines.at(-1)?.length ?? 0) + 1 });
  }
  function updateControls(): void {
    show.disabled = !buffer;
    wrap.hidden = !wrapByDefault && buffer?.wrap === undefined;
    wrap.disabled = !buffer || Boolean(buffer.preview);
    wrap.setAttribute('aria-pressed', String(wrapped()));
    cursor.hidden = Boolean(buffer?.preview);
    show.disabled = !buffer;
    store.disabled = Boolean(tab.readOnly) || !buffer || buffer.text === buffer.original;
    align.disabled = !editor;
    align.setAttribute('aria-pressed', String(Boolean(buffer?.csvAligned)));
    encoding.disabled = !checkedEncoding || reopening;
    position();
  }
  function updateAlignment(): void {
    if (alignTimer !== undefined) window.clearTimeout(alignTimer);
    alignTimer = undefined;
    const model = editor?.getModel();
    if (!isCsv || !model) return;
    if (!buffer?.csvAligned) { alignment?.clear(); return }
    alignment ??= editor!.createDecorationsCollection();
    alignment.set(csvDecorations(model));
  }
  function encodingLabel(value: Read): void {
    encoding.textContent = (textEncodings[value.encoding] ?? value.encoding.toUpperCase())
      + (value.bom && value.encoding === 'utf-8' ? ' BOM' : '');
  }
  function remember(): void {
    if (!buffer) return;
    if (!disposed) {
      buffer.text = editor?.getValue() ?? fallback?.value ?? buffer.text;
      if (editor && !root.hidden) buffer.view = editor.saveViewState();
      if (fallback) buffer.selection = { start: fallback.selectionStart, end: fallback.selectionEnd };
      if (!preview.hidden) buffer.previewScroll = preview.scrollTop;
      updateControls();
    }
    app.saveEditor(key, buffer);
    app.markTabDirty(tab, buffer.text !== buffer.original);
  }
  function renderPreview(): void {
    if (!buffer) return;
    rendered?.dispose();
    if (extension === 'svg') {
      const surface = element('div', 'editor-svg-preview');
      const image = element('img');
      const url = URL.createObjectURL(new Blob([buffer.text], { type: 'image/svg+xml' }));
      image.alt = tab.name;
      image.addEventListener('error', () => surface.replaceChildren(element('span', 'muted', app.tr('svgPreviewFailed'))), { once: true });
      image.src = url;
      surface.append(image);
      rendered = { element: surface, dispose: () => URL.revokeObjectURL(url) };
    } else {
      rendered = renderMarkdown(app, buffer.text, { variant: 'preview', file: tab });
    }
    preview.replaceChildren(rendered.element);
    preview.scrollTop = buffer.previewScroll ?? 0;
  }
  function setPreview(active: boolean): void {
    if (!buffer || !previewLabel) return;
    remember();
    buffer.preview = active;
    root.hidden = active;
    preview.hidden = !active;
    if (active) renderPreview();
    else {
      rendered?.dispose();
      rendered = undefined;
      preview.replaceChildren();
      editor?.layout();
    }
    updateIconButton(show, app.tr(active ? 'markdownSource' : previewLabel), active ? 'code-xml' : 'eye');
    show.setAttribute('aria-pressed', String(active));
    remember();
  }
  async function addTextReference(start: TextPoint, end: TextPoint): Promise<void> {
    if (!buffer?.version) return;
    const { text, original, version, encodingOverride } = buffer;
    let draftVersion: string | undefined;
    if (text !== original) {
      const [saved, hash] = await Promise.all([app.saveEditor(key, buffer), crypto.subtle.digest('SHA-256', new TextEncoder().encode(text))]);
      if (!saved || disposed) return;
      draftVersion = Array.from(new Uint8Array(hash), byte => byte.toString(16).padStart(2, '0')).join('');
    }
    await app.addConversationReferences([{ kind: 'text', path, workspaceId: tab.workspaceId,
      version, encoding: encodingOverride, draftVersion, start, end }]);
  }
  function textOffset(text: string, line: number, column: number): number {
    const rows = text.split('\n');
    const row = Math.min(Math.max(1, line), rows.length) - 1;
    return rows.slice(0, row).reduce((total, value) => total + value.length + 1, 0)
      + Math.min(Math.max(0, column - 1), rows[row]!.length);
  }
  function jump(location: EditorLocation): void {
    setPreview(false);
    const { line, column, length } = location;
    const content = editor?.getValue() ?? fallback?.value;
    if (content !== undefined && location.version && location.excerpt !== undefined && location.endLine && location.endColumn) {
      const before = textOffset(content, line, column);
      const after = textOffset(content, location.endLine, location.endColumn);
      if (location.version !== buffer?.version || content.slice(before, after) !== location.excerpt) {
        const reference: ConversationReference = { kind: 'text', path, workspaceId: tab.workspaceId, version: location.version,
          start: { line, column }, end: { line: location.endLine, column: location.endColumn }, excerpt: location.excerpt };
        app.showReferenceExcerpt(reference, true);
        return;
      }
    }
    if (editor) {
      const model = editor.getModel();
      if (!model) return;
      const point = model.validatePosition({ lineNumber: line, column });
      const end = location.endLine !== undefined && location.endColumn !== undefined
        ? model.validatePosition({ lineNumber: location.endLine, column: location.endColumn })
        : model.validatePosition({ lineNumber: point.lineNumber, column: point.column + (length ?? 0) });
      editor.setSelection({
        selectionStartLineNumber: end.lineNumber,
        selectionStartColumn: end.column,
        positionLineNumber: point.lineNumber,
        positionColumn: point.column,
      });
      editor.revealPositionInCenterIfOutsideViewport(point);
      editor.focus();
    } else if (fallback) {
      const lines = fallback.value.split('\n');
      const row = Math.min(Math.max(1, line), lines.length) - 1;
      const start = textOffset(fallback.value, line, column);
      fallback.focus();
      const end = location.endLine && location.endColumn ? textOffset(fallback.value, location.endLine, location.endColumn) : start + (length ?? 0);
      fallback.setSelectionRange(start, end, 'backward');
      fallback.scrollTop = Math.max(0, row * (currentFont?.lineHeight ?? displayFont().lineHeight) - fallback.clientHeight / 2);
    }
    remember();
  }
  function reveal(): boolean {
    if (!editor && !fallback) return false;
    const location = app.takeEditorLocation(key);
    if (!location) return false;
    jump(location);
    return true;
  }
  async function open(result: ToolResult, choice?: TextEncoding): Promise<void> {
    const value = output<Read>(result);
    const saved = app.editorBuffer(key);
    buffer = saved ?? { original: result.text, text: result.text };
    if (buffer.text === buffer.original) Object.assign(buffer, { original: result.text, text: result.text, version: value.version,
      encoding: value.encoding, encodingOverride: choice });
    buffer.encoding ??= value.encoding;
    app.editors.set(key, buffer);
    encodingLabel(value);
    try {
      const engine = editorEngine = await monaco();
      if (disposed) return;
      const registered = registeredLanguage(path, engine.languages.getLanguages());
      if (registered && !['svg', 'md', 'markdown', 'jsonc', 'toml'].includes(extension)) {
        language = registered.id;
        languageName = registered.aliases?.find(alias => /[A-Z]/u.test(alias)) ?? registered.id;
        languageLabel.textContent = languageName;
        if (suffix < 0 && language !== 'plaintext') wrapByDefault = false;
      }
      const scrollSize = Number.parseFloat(getComputedStyle(root).getPropertyValue('--scrollbar-size'));
      const wrapping = wrapOptions(wrapped());
      editorTheme = app.theme;
      fontPreferences = app.fonts;
      currentFont = displayFont();
      editor = engine.editor.create(root, {
        value: buffer.text, language, theme: editorThemeName(editorTheme), automaticLayout: true,
        readOnly: Boolean(tab.readOnly),
        ...wrapping, ...currentFont, minimap: { enabled: false },
        scrollbar: { ...wrapping.scrollbar, verticalScrollbarSize: scrollSize, horizontalScrollbarSize: scrollSize, useShadows: false },
        lineNumbers: 'on', padding: { top: 8 }, renderWhitespace: 'selection',
        detectIndentation: false, tabSize: 2, insertSpaces: true, scrollBeyondLastLine: false,
      });
      if (buffer.view) editor.restoreViewState(buffer.view);
      measureFont(currentFont);
      editor.onDidChangeModelContent(() => {
        remember();
        if (!buffer?.csvAligned) return;
        if (alignTimer !== undefined) window.clearTimeout(alignTimer);
        alignTimer = window.setTimeout(updateAlignment, 85);
      });
      editor.onDidChangeCursorPosition(position);
      editor.addAction({ id: 'mokrew.reference-selection', label: app.tr('addToConversation'), contextMenuGroupId: 'navigation',
        precondition: 'editorHasSelection', run(instance) {
          const range = instance.getSelection();
          if (range && !range.isEmpty()) app.act(() => addTextReference(
            { line: range.startLineNumber, column: range.startColumn }, { line: range.endLineNumber, column: range.endColumn }));
        } });
      updateAlignment();
    } catch {
      if (disposed) return;
      fallback = element('textarea', 'fallback-editor');
      fallback.readOnly = Boolean(tab.readOnly);
      fallback.setAttribute('aria-label', tab.name);
      fallback.value = buffer.text;
      fallback.wrap = wrapped() ? 'soft' : 'off';
      fontPreferences = app.fonts;
      currentFont = displayFont();
      styleFallback(currentFont);
      if (buffer.selection) fallback.setSelectionRange(buffer.selection.start, buffer.selection.end);
      fallback.addEventListener('input', remember);
      fallback.addEventListener('selectionchange', position);
      fallback.addEventListener('contextmenu', event => {
        if (!fallback || fallback.selectionStart === fallback.selectionEnd) return;
        event.preventDefault();
        const value = fallback.value;
        const point = (offset: number) => {
          const rows = value.slice(0, offset).split('\n');
          return { line: rows.length, column: rows.at(-1)!.length + 1 };
        };
        const start = fallback.selectionStart, end = fallback.selectionEnd;
        app.popups.menu({ x: event.clientX, y: event.clientY, width: 0, height: 0 }, [{ label: app.tr('addToConversation'), icon: 'link',
          run: () => app.act(() => addTextReference(point(start), point(end))) }]);
      });
      root.append(fallback);
    }
    if (!reveal() && previewFormat) setPreview(buffer.preview ?? (tab.readOnly || app.editorMode(previewFormat) === 'read'));
    else remember();
  }
  async function read(choice?: TextEncoding) {
    const result = await app.fileText({ path, encoding: choice }, { workspace: tab.workspaceId });
    return { ...result, text: result.text.replace(/\r\n|\r/g, '\n') };
  }
  function applyRead(result: ToolResult, choice?: TextEncoding): void {
    if (!buffer) return;
    const value = output<Read>(result);
    showSourceStatus();
    encodingLabel(value);
    buffer.original = buffer.text = result.text;
    buffer.version = value.version;
    buffer.encoding = value.encoding;
    buffer.encodingOverride = choice;
    const view = editor?.saveViewState();
    editor?.setValue(result.text);
    if (editor && view) editor.restoreViewState(view);
    if (fallback) fallback.value = result.text;
    if (buffer.preview && previewLabel) renderPreview();
    remember();
  }
  function chooseEncoding(): void {
    remember();
    if (buffer && buffer.text !== buffer.original) { app.alert(app.tr('saveBeforeReopen')); return }
    const reopen = (choice?: TextEncoding) => app.act(async () => {
      const before = buffer?.version;
      reopening = true;
      updateControls();
      try {
        const result = await read(choice);
        if (disposed) return;
        remember();
        if (buffer && (buffer.original !== buffer.text || buffer.version !== before)) throw new Error(app.tr('saveBeforeReopen'));
        if (buffer) applyRead(result, choice);
        else { root.replaceChildren(); await open(result, choice) }
      } finally { reopening = false; updateControls() }
    });
    const current = buffer?.encodingOverride;
    app.popups.menu(encoding, [
      { label: app.tr('autoEncoding'), icon: current ? undefined : 'check', run: () => reopen() },
      ...(Object.entries(textEncodings) as [TextEncoding, string][]).map(([id, label]) => ({
        label, icon: id === current ? 'check' : undefined, run: () => reopen(id),
      })),
    ], { caption: app.tr('reopenEncoding') });
  }
  function save(): void {
    if (tab.readOnly) return;
    remember();
    const value = buffer;
    if (!value || value.text === value.original) return;
    const content = value.text;
    app.act(async () => {
      const result = await invoke(app, 'file_write', { path, mode: 'replace', content, version: value.version, encoding: value.encoding }, tab.workspaceId);
      value.version = output<{ version: string }>(result).version;
      value.original = content;
      showSourceStatus();
      remember();
    });
  }
  const load = async () => {
    const saved = app.editorBuffer(key);
    const choice = saved?.encodingOverride;
    try {
      const result = await read(choice);
      if (disposed) return;
      await open(result, choice);
    } catch (error) {
      if (disposed) return;
      if (saved && saved.original !== saved.text && !editor && !fallback) {
        await open({ ok: true, text: saved.original, value: { version: saved.version, encoding: saved.encoding ?? 'utf-8' } }, choice);
      } else root.replaceChildren(element('div', 'editor-empty muted', error instanceof Error ? error.message : String(error)));
    } finally {
      checkedEncoding = !disposed;
      updateControls();
    }
  };
  host.addEventListener('keydown', event => {
    if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 's') { event.preventDefault(); save() }
  }, true);
  updateControls();
  const loading = Promise.resolve().then(load);
  app.act(() => loading);
  return {
    key,
    update: () => {
      if (editor && editorTheme !== app.theme) {
        editorTheme = app.theme;
        editor.updateOptions({ theme: editorThemeName(editorTheme) });
      }
      updateFont();
    },
    dispose: () => {
      remember(); disposed = true; rendered?.dispose(); editor?.dispose();
      if (alignTimer !== undefined) window.clearTimeout(alignTimer);
    },
    reveal,
    refreshFiles: async paths => {
      if (!paths.has(path)) return;
      await loading;
      if (disposed) return;
      const previous = buffer;
      const version = previous?.version;
      try {
        if (previous && previous.original !== previous.text) {
          const report = await invoke(app, 'file_inspect', { path, sha256: true }, tab.workspaceId);
          if (!disposed && buffer?.version === version) {
            showSourceStatus(output<{ sha256?: string }>(report).sha256 === version ? '' : app.tr('fileChangedOnDisk'));
          }
          return;
        }
        const result = await read(previous?.encodingOverride);
        if (disposed || buffer !== previous || buffer?.version !== version) return;
        if (!previous) {
          root.replaceChildren();
          await open(result);
        } else if (output<Read>(result).version === version) showSourceStatus();
        else if (previous.original !== previous.text) showSourceStatus(app.tr('fileChangedOnDisk'));
        else applyRead(result, previous.encodingOverride);
      } catch (error) {
        if (disposed || buffer?.version !== version) return;
        if (error instanceof Error && 'code' in error && (error.code === 'ENOENT' || error.code === 'ENOTDIR')) {
          showSourceStatus(app.tr('fileMissingOnDisk'));
        } else showSourceStatus(error instanceof Error ? error.message : String(error));
      }
    },
  };
}
