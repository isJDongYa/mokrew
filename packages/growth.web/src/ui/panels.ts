import type { Template, TemplateSummary, ToolResult } from '@mokrew/contracts/schema';
import type { FileKind } from '@mokrew/contracts/file-format';
import { say } from '@mokrew/workbench/workbench-ui';
import type { Tab } from '@mokrew/workbench/workbench';
import { tabKey, toolOwnerKey } from '@mokrew/workbench/workbench';
import { button, element, icon } from './dom.js';
import type { Anchor } from './dom.js';
import { createDocumentView } from './document-view.js';
import { createEditorPanel } from './editor.js';
import { createFilePanel, createSearchPanel } from './explorer.js';
import { createApprovalsPanel } from './approvals-panel.js';
import { skillPanel } from './skills-panel.js';
import { createBrowserView, createTerminalView } from './hosted-views.js';
import { createImageView, unsupportedFile } from './image-view.js';
import type { Workbench } from './web.js';

export interface Panel {
  key: string;
  header?: HTMLElement;
  headerAction?: HTMLButtonElement;
  update?: () => void;
  flushEdits?: () => Promise<void>;
  dispose?: () => void;
  refreshFiles?: (paths: Set<string>) => Promise<void>;
  reveal?: () => void;
  selectPage?: (id: string) => void;
}
export const documentFormats = /\.(doc|docx|docm|dotx|dotm|xlsx|ppt|pptx|pptm|potx|potm|ppsx|ppsm|pdf)$/i;

export async function invoke(app: Workbench, name: string, params: Record<string, unknown>, workspace?: string,
  signal?: AbortSignal): Promise<ToolResult> {
  const report = await app.api<ToolResult>('tool.invoke', { name, input: params, workspace }, signal);
  if (!report.ok) throw new Error(report.text);
  return report.detailResource ? app.resultDetails<ToolResult>(report.detailResource, workspace, signal) : report;
}
export function output<T>(report: ToolResult): T {
  return report.value as T;
}
function script(url: string): Promise<void> {
  return new Promise((resolve, reject) => {
    const entry = element('script');
    entry.src = url;
    entry.addEventListener('load', () => resolve(), { once: true });
    entry.addEventListener('error', () => reject(new Error(say(document.documentElement.lang, 'loadComponent', { url }))), { once: true });
    document.head.append(entry);
  });
}
interface ModuleLoader {
  (ids: string[], loaded: (...modules: unknown[]) => void, failed: (error: unknown) => void): void;
  config(options: { paths: Record<string, string> }): void;
}
let moduleLoader: Promise<ModuleLoader> | undefined;
export async function vendorModules<T extends unknown[]>(ids: string[]): Promise<T> {
  const require = await (moduleLoader ??= script('/vendor/monaco/vs/loader.js').then(() => {
    const require = (window as typeof window & { require?: ModuleLoader }).require;
    if (typeof require?.config !== 'function') throw new Error(say(document.documentElement.lang, 'loadEditor'));
    require.config({ paths: { vs: '/vendor/monaco/vs' } });
    return require;
  }));
  return new Promise((resolve, reject) => require(ids, (...modules) => resolve(modules as T), reject));
}

function archivedPanel(app: Workbench, host: HTMLElement): Panel {
  const body = element('div', 'panel library-panel'); host.append(body);
  let stamp = '';
  const update = () => {
    const list = app.state?.sessions.filter(item => item.archive) ?? [];
    const next = JSON.stringify(list);
    if (next === stamp) return;
    stamp = next;
    body.replaceChildren();
    for (const session of list) {
      const card = element('details', 'archive-entry');
      const head = element('summary', '', session.name);
      const toolbar = element('div', 'actions');
      toolbar.append(button(app.tr('restore'), () => app.act(async () => {
        await app.api('session.archive.restore', { id: session.id }); await app.refresh(); app.openSession(session.id);
      }), 'archive-restore'), button(app.tr('delete'), event => {
        app.popups.menu(event.currentTarget as HTMLElement, [
          { label: app.tr('delete') + ' ' + session.name, danger: true,
            run: () => app.act(() => app.api('session.archive.delete', { id: session.id })) },
          { label: app.tr('cancel'), run: () => {} },
        ]);
      }, 'trash-2'));
      const reading = element('div', 'archive-reading');
      reading.append(...session.turns.map(turn => element('p', '', turn.input.text + '\n'
        + turn.steps.flatMap(step => step.kind === 'assistant' ? [step.text] : [step.input.text]).join('\n'))));
      card.append(head, toolbar, reading);
      body.append(card);
    }
    if (!list.length) body.textContent = app.tr('none');
  };
  return { key: '', update };
}

export function templatesPanel(app: Workbench, host: HTMLElement, beforeOpen?: () => void): Panel {
  const body = element('div', 'file-panel prompt-panel');
  const rows = element('div', 'file-list');
  host.append(body);
  body.append(rows);

  function open(path: string, readOnly: boolean): void {
    const owner = app.toolOwner;
    beforeOpen?.();
    app.act(() => app.openPath(path, undefined, undefined, owner, readOnly));
  }
  function create(anchor: Anchor, item?: TemplateSummary): void {
    app.form(anchor, [
      ...(item ? [] : [
        { id: 'name', label: app.tr('name') },
        { id: 'category', label: app.tr('templateCategory') },
      ]),
      { id: 'language', label: app.tr('language'), value: item ? '' : app.language },
      { id: 'body', type: 'textarea', label: app.tr('systemPrompt') },
    ], async fields => {
      if (item && (!fields.language || item.variants?.some(variant => variant.language?.toLowerCase() === fields.language!.trim().toLowerCase()))) {
        throw new Error(app.tr('duplicatePromptLanguage'));
      }
      const saved = await app.api<Template>('template.save', {
        id: item?.id ?? crypto.randomUUID(), name: fields.name,
        category: fields.category?.trim() || undefined, language: fields.language?.trim(), body: fields.body,
        createLanguageOnly: Boolean(item),
      });
      await app.refresh();
      if (saved.path) open(saved.path, false);
    });
  }
  const add = button(app.tr('addTemplate'), event => create(event.currentTarget as HTMLElement), 'plus', 'window-action');
  let stamp = '';
  return { key: '', update: () => {
    const templates = app.state?.templates ?? [];
    const next = JSON.stringify([app.language, templates]);
    if (stamp === next) return;
    stamp = next;
    rows.replaceChildren();
    for (const source of ['bundled', 'user'] as const) {
      const items = templates.filter(item => (item.source ?? 'user') === source);
      if (!items.length && source === 'bundled') continue;
      const section = element('section', 'prompt-group');
      const heading = element('div', 'skill-entry-line prompt-group-heading', app.tr(source === 'bundled' ? 'bundledPrompts' : 'customPrompts'));
      if (source === 'user') heading.append(add);
      section.append(heading);
      for (const item of items) {
        const row = element('div', 'prompt-entry');
        row.dataset.promptId = item.id;
        const variants = item.variants ?? [];
        const locale = app.language.toLowerCase();
        const preferred = variants.find(variant => variant.language?.toLowerCase() === locale)
          ?? variants.find(variant => variant.language?.split('-')[0] === locale.split('-')[0])
          ?? variants.find(variant => variant.language?.split('-')[0] === 'en') ?? variants[0];
        const title = item.id === 'mokrew-default' ? app.tr('defaultPrompt') : item.name;
        const label = button(title, () => { if (preferred) open(preferred.path, source === 'bundled') }, undefined, 'skill-entry-open');
        label.replaceChildren(icon('file-text'), element('strong', 'skill-entry-name', title));
        label.disabled = !preferred;
        const line = element('div', 'skill-entry-line');
        line.append(label);
        if (source === 'user') line.append(button(app.tr('more'), event => {
          const anchor = event.currentTarget as HTMLElement;
          app.popups.menu(anchor, [
            { label: app.tr('addPromptLanguage'), run: () => create(anchor, item) },
            { label: app.tr('delete') + ' ' + item.name, danger: true, run: () => app.act(async () => {
              await app.api('template.remove', { id: item.id, version: item.entryVersion });
              await app.refresh();
            }) },
          ]);
        }, 'ellipsis', 'window-action'));
        const versions = element('div', 'prompt-versions');
        for (const variant of variants) {
          const name = variant.language ?? app.tr('unknownPromptLanguage');
          const control = button(name, () => open(variant.path, source === 'bundled'), undefined, 'tool-file-link');
          control.title = variant.name;
          versions.append(control);
        }
        row.append(line, versions);
        section.append(row);
      }
      if (!items.length) section.append(element('div', 'navigator-feedback muted', app.tr('none')));
      rows.append(section);
    }
  } };
}

function emptySessionTool(app: Workbench, host: HTMLElement): Panel {
  host.append(element('div', 'editor-empty muted', app.tr('selectCurrentSession')));
  return { key: '' };
}

function createWorkspaceFilePanel(app: Workbench, tab: Tab, host: HTMLElement): Panel {
  const key = tabKey(tab);
  const draft = app.editorBuffer(key);
  if (draft && draft.original !== draft.text) return createEditorPanel(app, tab, host);
  let panel: Panel | undefined;
  let disposed = false;
  let pending = Promise.resolve();
  const open = async () => {
    const result = await invoke(app, 'file_inspect', { path: tab.resource, preview: true }, tab.workspaceId);
    if (disposed) return;
    const file = output<FileKind & { base64?: string }>(result);
    host.replaceChildren();
    switch (file.kind) {
      case 'document':
        await app.openDetectedDocument(tab, () => !disposed);
        break;
      case 'image': {
        if (!file.base64) { host.append(unsupportedFile(app, tab.name)); break }
        const bytes = Uint8Array.from(atob(file.base64), byte => byte.charCodeAt(0));
        const image = new Blob([bytes], { type: file.mime });
        panel = createImageView(app, tab, host, async () => image);
        break;
      }
      case 'text':
        panel = createEditorPanel(app, tab, host);
        break;
      case 'unsupported':
        host.append(unsupportedFile(app, tab.name));
        break;
    }
  };
  pending = Promise.resolve().then(open);
  app.act(() => pending);
  return {
    key,
    reveal: () => panel?.reveal?.(),
    refreshFiles: async paths => { await pending; await panel?.refreshFiles?.(paths) },
    dispose: () => { disposed = true; panel?.dispose?.() },
  };
}

export function createPanel(app: Workbench, tab: Tab, host: HTMLElement): Panel {
  switch (tab.type) {
    case 'growth': {
      if (!tab.resource) {
        const list = element('div', 'panel library-panel');
        for (const entry of app.state?.extensions.entries ?? []) for (const view of entry.views) {
          list.append(button(view.label, () => app.open({ type: 'growth', resource: entry.id + '/' + view.id, name: view.label }),
            undefined, 'library-link'));
        }
        host.append(list);
        return { key: '' };
      }
      const [growth, action] = tab.resource?.split('/') ?? [];
      const body = element('pre', 'panel');
      const load = () => app.act(async () => {
        try {
          const result = await app.api('growth.invoke', { growth, action });
          body.textContent = typeof result === 'string' ? result : JSON.stringify(result, null, 2);
        } catch (error) { body.textContent = error instanceof Error ? error.message : String(error) }
      });
      host.append(button(app.tr('reload'), load, 'refresh-cw'), body);
      load();
      return { key: '' };
    }
    case 'files': return createFilePanel(app, tab, host);
    case 'search': return createSearchPanel(app, tab, host);
    case 'approvals': return createApprovalsPanel(app, tab, host);
    case 'terminal': return tab.sessionId || tab.homeWorkspaceId ? createTerminalView(app, tab, host) : emptySessionTool(app, host);
    case 'browser': return toolOwnerKey(tab) ? createBrowserView(app, tab, host) : emptySessionTool(app, host);
    case 'archived': return archivedPanel(app, host);
    case 'templates': return templatesPanel(app, host);
    case 'skills': return skillPanel(app, host);
    case 'editor': return createWorkspaceFilePanel(app, tab, host);
    case 'editor-empty': {
      const body = element('div', 'editor-empty');
      const open = button(app.tr('editorOpenFromTree'), () => app.openFiles(), undefined, 'editor-empty-action');
      open.replaceChildren(icon('file-code-2'), app.tr('editorEmpty'));
      body.append(open);
      host.append(body);
      return { key: '' };
    }
    case 'document': return createDocumentView(app, tab, host);
    case 'image': return createImageView(app, tab, host, signal => app.resourceBlob(tab.resource!, signal));
    default: host.textContent = tab.name; return { key: '' };
  }
}
