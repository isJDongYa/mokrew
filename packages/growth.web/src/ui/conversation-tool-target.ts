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
import { optionalField } from '@mokrew/contracts/field-values';
import { documentToolView, isTerminalRun, toolSession } from '@mokrew/workbench/tool-ui';
import { array, integer, obj, str } from '@mokrew/contracts/json-values';
import type { ResultView, Session, ToolCall } from '@mokrew/contracts/schema';
import { button, element } from '@mokrew/workbench/ui/elements';
import { workspacePathLabel } from './file-search-hit.js';
import type { Workbench } from './web.js';

export interface ToolDisplay {
  app: Workbench;
  session: Session;
  root?: string;
}

type FileLocation = { line: number; column: number; length?: number };
type Operation = { icon: string; color: 'read' | 'create' | 'change' | 'move' | 'remove' | 'run' };

export function toolOperation({ name, input, readOnly }: ToolCall): Operation {
  if (name === 'ask_user') return { icon: 'message-circle-question-mark', color: 'read' };
  if (name === 'file_write') return input.mode === 'create'
    ? { icon: 'file-plus', color: 'create' } : { icon: 'file-pen-line', color: 'change' };
  if (name === 'file_replace' || name === 'file_replace_all') return { icon: 'file-pen-line', color: 'change' };
  if (name === 'file_delete' || name.endsWith('_delete')) return { icon: 'trash-2', color: 'remove' };
  if (name === 'file_move') return { icon: 'arrow-right-left', color: 'move' };
  if (name === 'file_mkdir') return { icon: 'folder-plus', color: 'create' };
  if (name === 'file_list') return { icon: 'folder-open', color: 'read' };
  if (name === 'video_watch') return { icon: 'film', color: 'read' };
  if (name === 'audio_listen' || name === 'audio_generate') return { icon: 'audio-lines', color: name === 'audio_listen' ? 'read' : 'create' };
  if (name === 'image_generate') return { icon: 'image', color: 'create' };
  if (name === 'image_view') return { icon: 'image', color: 'read' };
  if (name.startsWith('file_')) return { icon: name === 'file_search' ? 'search' : 'file-text', color: 'read' };
  if (name.startsWith('document_')) return { icon: 'file-text',
    color: name === 'document_create' ? 'create' : name === 'document_edit' || name === 'document_save' ? 'change' : 'read' };
  if (name === 'terminal_run' || name.includes('_terminal_')) return { icon: 'square-terminal', color: 'run' };
  if (name.startsWith('web_') || name.includes('_browser_')) return { icon: 'globe', color: 'read' };
  if (name.startsWith('computer_')) return { icon: 'monitor', color: readOnly === false ? 'run' : 'read' };
  if (/^(skill|prompt)_/u.test(name)) return { icon: 'book-open',
    color: name.endsWith('_create') ? 'create' : name.endsWith('_edit') ? 'change' : 'read' };
  if (name.startsWith('mcp')) return { icon: 'plug',
    color: name.endsWith('_create') ? 'create' : name.endsWith('_edit') ? 'change' : readOnly === false ? 'run' : 'read' };
  return { icon: /^(session|subtask)_/u.test(name) ? 'messages-square' : 'wrench', color: 'run' };
}

export function fileTarget(display: ToolDisplay, path: string, options: {
  directory?: boolean; inactive?: boolean; label?: string; location?: FileLocation; readOnly?: boolean; className?: string;
} = {}): HTMLElement {
  const { app, session, root } = display;
  const label = options.label ?? (path === root ? '.' : workspacePathLabel(path, root));
  const target = options.inactive ? element('span', 'tool-target-text', label)
    : button(label, () => app.act(() => options.directory
      ? app.openConversationReference({ kind: 'directory', path, ...optionalField('workspaceId', session.workspaceId) }, session)
      : app.openPath(path, session.workspaceId, options.location, { sessionId: session.id }, options.readOnly)),
    undefined, options.className ?? 'tool-file-link');
  const separator = Math.max(label.lastIndexOf('/'), label.lastIndexOf('\\'));
  if (!options.inactive && !options.className && separator >= 0 && separator + 1 < label.length) {
    target.classList.add('tool-path-link');
    target.replaceChildren(element('span', 'tool-path-prefix', label.slice(0, separator + 1)),
      element('span', 'tool-path-basename', label.slice(separator + 1)));
  }
  target.title = path;
  return target;
}

export function resourceTarget(display: ToolDisplay, id: string, name: string): HTMLButtonElement {
  return button(name, () => display.app.act(() => display.app.openResource(id, display.session)), undefined, 'tool-file-link');
}

export function resultTarget(display: ToolDisplay, view: ResultView): HTMLElement {
  if (view.type === 'file') return fileTarget(display, view.resource);
  const { app, session } = display;
  if (view.type === 'webpage' && !app.state?.browser.some(page => page.id === view.resource && page.sessionId === session.id)) {
    const unavailable = element('span', 'tool-target-text', view.name);
    unavailable.title = app.tr('toolUnavailablePage');
    return unavailable;
  }
  return button(view.name, () => app.act(() => app.openResult(view, session.workspaceId, session.id)), undefined, 'tool-file-link');
}

export function webTarget(url: string, text = url): HTMLElement {
  const match = /^https?:\/\//iu.test(url);
  if (!match) return element('span', 'tool-target-text', text);
  const link = element('a', 'tool-file-link', text);
  link.href = url;
  link.title = url;
  link.target = '_blank';
  link.rel = 'noopener noreferrer';
  return link;
}

export function toolTarget(display: ToolDisplay, tool: ToolCall, defaultTarget: string): Node[] {
  const { app, session, root } = display;
  const { name, input, result } = tool;
  const value = obj(result?.value);
  const view = result?.views?.[0];
  const resource = str(input.resource);
  const attachment = resource ? app.state?.resources.find(entry => entry.id === resource) : undefined;
  if (resource && name === 'file_read' && !attachment?.sourcePath) {
    return [element('span', 'tool-target-text', attachment?.name ?? app.tr('toolOutput'))];
  }
  if (name === 'file_move') {
    const from = str(value.from ?? input.path);
    const to = str(value.to ?? input.to);
    if (from && to) {
      const directory = (value.kind ?? tool.authorization?.targets[0]?.kind) === 'directory';
      return [fileTarget(display, from, { directory, inactive: Boolean(result?.ok) }),
        element('span', 'tool-target-connector', '→'), fileTarget(display, to, { directory, inactive: !result?.ok })];
    }
  }
  if (/^(file_|image_view$)/u.test(name) || name === 'document_create') {
    const path = (view?.type === 'file' ? view.resource : undefined) ?? str(value.path ?? attachment?.sourcePath ?? input.path);
    if (path) {
      const search = name === 'file_search' || name === 'file_replace_all';
      const fileScope = search && array(value.paths).some(item => typeof item === 'string'
        && (item === path || workspacePathLabel(item, root) === path));
      const directory = value.kind === 'directory' || tool.authorization?.targets[0]?.kind === 'directory'
        || name === 'file_list' || name === 'file_mkdir' || search && !fileScope;
      const line = result?.page?.fromLine ?? integer(input.from);
      const target = fileTarget(display, path, { directory,
        inactive: result?.ok === true && name === 'file_delete'
          || !result?.ok && (name === 'file_mkdir' || name === 'document_create' || name === 'file_write' && input.mode === 'create'),
        ...((line && name === 'file_read') && { location: { line, column: 1 } }) });
      const query = str(input.query);
      return query ? [element('span', 'tool-target-text', query), element('span', 'tool-target-connector', '·'), target] : [target];
    }
  }
  const terminal = name.includes('_terminal_')
    ? app.state?.terminals.find(entry => entry.id === input.id && entry.sessionId === session.id) : undefined;
  if (isTerminalRun(name) && typeof input.command === 'string') {
    const number = integer(value.number ?? result?.summary?.number) ?? terminal?.number;
    const command = element('code', 'tool-target-text tool-command-target', input.command.split('\n')[0]);
    command.title = str(value.cwd ?? result?.summary?.cwd ?? input.cwd) ?? terminal?.cwd ?? root ?? '';
    return number ? [element('span', 'tool-target-connector', app.tr('terminalTab', { number })), command] : [command];
  }
  const related = toolSession(app.state, tool);
  if (related && related.id !== session.id) {
    return [button(related.name, () => app.act(() => app.openSession(related.id)), undefined, 'tool-file-link')];
  }
  if (view) return [resultTarget(display, view)];
  if (name.startsWith('document_')) {
    const document = obj(value.document);
    const path = str(document.path ?? value.path ?? input.path);
    if (path) return [fileTarget(display, path)];
    const known = documentToolView(session, tool);
    if (known) return [resultTarget(display, known)];
  }
  if (/^(skill|prompt)_/u.test(name)) {
    const path = str(value.path);
    if (path && name !== 'skill_delete' && name !== 'prompt_delete') {
      return [fileTarget(display, path, { ...optionalField('label', str(value.directoryName ?? value.name)),
        readOnly: value.builtin === true || value.source === 'builtin' || value.source === 'bundled' })];
    }
  }
  if (name.includes('_browser_') || name === 'web_read') {
    const urls = array(input.urls);
    const address = str(value.url ?? input.url ?? urls[0]);
    if (address) return [webTarget(address), ...(urls.length > 1 ? [element('span', 'tool-target-connector', '+' + (urls.length - 1))] : [])];
  }
  if (terminal && !terminal.number) return [element('span', 'tool-target-text', terminal.title ?? workspacePathLabel(terminal.cwd, root))];
  return defaultTarget ? [element('span', 'tool-target-text', defaultTarget.split('\n')[0])] : [];
}
