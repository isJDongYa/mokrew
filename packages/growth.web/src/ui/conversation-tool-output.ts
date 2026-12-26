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
import { optionalField, isObject, isList } from '@mokrew/contracts/field-values';
import { array, integer, obj, str, parseJson } from '@mokrew/contracts/json-values';
import type { ToolCall, ToolResult } from '@mokrew/contracts/schema';
import { describeTool, terminalShellStatus } from '@mokrew/workbench/tool-ui';
import { button, element, icon, resourceIcon } from '@mokrew/workbench/ui/elements';
import { fileTarget, resultTarget, webTarget } from './conversation-tool-target.js';
import type { ToolDisplay } from './conversation-tool-target.js';
import { highlightSearch, searchHitRow, workspacePathLabel } from './file-search-hit.js';
import { renderResultChart } from './markdown-renderer.js';

const previewLimit = 200;

type Fields = [string, string | number | HTMLElement | undefined][];
type Markdown = (text: string, path?: string) => HTMLElement;

export function toolFields(fields: Fields): HTMLElement | undefined {
  const list = element('dl', 'tool-fields');
  for (const [label, value] of fields) {
    if (value === undefined || value === '') continue;
    const entry = element('dd');
    entry.append(typeof value === 'number' ? String(value) : value);
    list.append(element('dt', '', label), entry);
  }
  return list.childElementCount ? list : undefined;
}

function textOutput(text: string): HTMLElement { return element('pre', 'tool-output', text) }

function statusText(display: ToolDisplay, value: unknown): string | undefined {
  const { app } = display;
  switch (value) {
    case 'running': return app.tr('running');
    case 'starting': return app.tr('toolTerminalJobStarting');
    case 'uncertain': return app.tr('uncertain');
    case 'waiting': return app.tr('toolWaiting');
    case 'ready': case 'idle': return app.tr('toolIdle');
    case 'complete': case 'completed': case 'exited': return app.tr('completed');
    case 'queued': return app.tr('queued');
    case 'failed': return app.tr('failed');
    case 'stopped': return app.tr('toolCancelled');
    case 'interrupted': return app.tr('toolInterrupted');
    case 'connected': return app.tr('externalConnected');
    case 'disconnected': return app.tr('externalDisconnected');
    default: return str(value);
  }
}

function itemsView<T>(display: ToolDisplay, entries: readonly T[], present: (entry: T) => HTMLElement,
  total = entries.length, title?: string): HTMLElement {
  const output = element('div', 'tool-structured');
  const items = element('ul', 'tool-result-list');
  for (const entry of entries.slice(0, previewLimit)) {
    const item = element('li');
    item.append(present(entry));
    items.append(item);
  }
  const { app } = display;
  output.append(element('p', 'tool-output-note', title ?? app.tr('toolItems', { count: total })));
  if (items.childElementCount) output.append(items);
  if (total > items.childElementCount) {
    output.append(element('p', 'tool-output-note', app.tr('toolItemsLimited', { shown: items.childElementCount, count: total })));
  }
  return output;
}

function fileItem(display: ToolDisplay, path: string, kind?: string, label?: string): HTMLElement {
  const item = fileTarget(display, path, { directory: kind === 'directory', ...(label !== undefined && { label }), className: 'tool-item-link' });
  item.replaceChildren(kind === 'directory' ? icon('folder') : kind === 'link' ? icon('link-2') : resourceIcon(path),
    element('span', '', item.textContent ?? path));
  return item;
}

function catalogueItem(title?: string, subtitle?: string, description?: string): HTMLElement {
  const item = element('div', 'tool-catalog-item');
  if (title) item.append(element('strong', '', title));
  if (subtitle && subtitle !== title) item.append(element('small', 'tool-item-meta', subtitle));
  if (description) item.append(element('p', '', description));
  return item;
}

function catalogue(display: ToolDisplay, entries: unknown[], present?: (entry: Record<string, unknown>) => HTMLElement): HTMLElement {
  return itemsView(display, entries.map(obj), present ?? (entry => catalogueItem(
    str(entry.title ?? entry.directoryName ?? entry.name ?? entry.uri ?? entry.id),
    str(entry.uri ?? entry.language ?? entry.status), str(entry.description ?? entry.purpose))));
}

function fileOutput(display: ToolDisplay, tool: ToolCall, result: ToolResult, markdown: Markdown): HTMLElement | undefined {
  const { app, session, root } = display;
  const value = obj(result.value);
  const { input, name } = tool;
  if (name === 'file_read') {
    const attachment = app.state?.resources.find(item => item.id === input.resource);
    const source = str(value.path) ?? result.views?.find(view => view.type === 'file')?.resource ?? attachment?.sourcePath;
    const extension = source ?? attachment?.name ?? str(input.path) ?? '';
    const output = element('div', 'tool-structured');
    const page = result.page;
    if (page && result.text) {
      const lines = result.text.replace(/(?:\r\n|[\r\n])$/u, '').split(/\r\n|[\r\n]/u).length;
      output.append(element('p', 'tool-output-note', app.tr('toolReadSelection', { from: page.fromLine, to: page.fromLine + lines - 1 })));
    }
    if (result.text) output.append(/\.(?:md|markdown)$/iu.test(extension) || attachment?.mime === 'text/markdown'
      ? markdown(result.text, source) : textOutput(result.text));
    return output.childElementCount ? output : undefined;
  }
  if (name === 'file_list') {
    const entries = array(result.value).map(obj).flatMap(({ path, name, kind }) =>
      typeof path === 'string' && typeof name === 'string' ? [{ path, name, kind: str(kind) }] : []);
    const total = integer(result.summary?.total) ?? entries.length;
    return itemsView(display, entries, entry => fileItem(display, entry.path, entry.kind, entry.name), total,
      total ? undefined : app.tr('emptyFolder'));
  }
  if (name === 'file_search' && isList(value.hits)) {
    const query = str(input.query) ?? '';
    const matcher = highlightSearch(query, input.caseSensitive !== true);
    const hits = value.hits.flatMap(hit => {
      const entry = obj(hit);
      const path = str(entry.path);
      const text = str(entry.text);
      const line = integer(entry.line);
      if (!path || text === undefined || !line) return [];
      return [{ path, line, text, column: integer(entry.column) || Math.max(0, text.indexOf(query)) + 1,
        length: integer(entry.length) ?? query.length }];
    });
    const total = integer(value.rows) ?? hits.length;
    const count = integer(value.count) ?? hits.length;
    const files = isList(value.paths) ? value.paths.length : new Set(hits.map(hit => hit.path)).size;
    return itemsView(display, hits, hit => searchHitRow(hit, workspacePathLabel(hit.path, root) + ':' + hit.line,
      app.tr('editorPosition', { line: hit.line, column: hit.column }), matcher,
      () => app.act(() => app.openPath(hit.path, session.workspaceId, hit, { sessionId: session.id })), { contextBefore: 120 }),
    total, count ? app.tr('searchCount', { count, files }) : app.tr('noMatch'));
  }
  if (name === 'file_replace' || name === 'file_replace_all') {
    const output = element('div', 'tool-structured');
    const paths = array(value.paths).filter((path): path is string => typeof path === 'string');
    if (name === 'file_replace_all' && paths.length) {
      const count = integer(value.count);
      output.append(itemsView(display, paths, path => fileItem(display, path), paths.length,
        count === undefined ? undefined : app.tr('toolChangedFiles', { count, files: paths.length })));
    }
    const changes = element('div', 'tool-changes');
    for (const [label, text, style] of [
      [app.tr('toolChangeBefore'), str(input.search ?? input.query), 'before'],
      [app.tr('toolChangeAfter'), str(input.replacement), 'after'],
    ]) {
      if (text === undefined) continue;
      const change = element('section', 'tool-change');
      change.dataset.change = style;
      change.append(element('h4', 'tool-section-title', label), textOutput(text || app.tr('toolEmptyReplacement')));
      changes.append(change);
    }
    if (changes.childElementCount) output.append(changes);
    return output;
  }
  if (name === 'file_inspect') {
    const bytes = integer(value.size);
    return toolFields([[app.tr('fileFormat'), str(value.mime ?? value.kind)],
      [app.tr('fileSize'), bytes === undefined ? undefined : app.tr('byteCount', { count: bytes })],
      [app.tr('toolEncoding'), str(value.encoding)], [app.tr('toolLineCount'), integer(value.lines)], ['SHA-256', str(value.sha256)]]);
  }
  if (name === 'file_write') return typeof input.content === 'string' ? textOutput(input.content || app.tr('toolEmptyReplacement')) : undefined;
  if (name === 'file_move') {
    const from = str(value.from);
    const to = str(value.to);
    return toolFields([[app.tr('toolSource'), from], [app.tr('toolDestination'),
      to ? fileTarget(display, to, { directory: (value.kind ?? tool.authorization?.targets[0]?.kind) === 'directory' }) : undefined]]);
  }
  if (name === 'file_mkdir' || name === 'file_delete' || name === 'image_view') {
    return toolFields([[app.tr('toolPath'), str(value.path ?? input.path)], [app.tr('fileFormat'), str(value.mime)]]);
  }
  return undefined;
}

function documentOutput(display: ToolDisplay, tool: ToolCall, result: ToolResult): HTMLElement | undefined {
  const { app } = display;
  const value = obj(result.value);
  const info = Object.keys(obj(value.document)).length ? obj(value.document) : value;
  const page = integer(tool.input.page ?? value.page);
  const path = str(info.path ?? tool.input.path);
  const format = str(info.format ?? result.summary?.format) ?? path?.match(/\.(docx|xlsx|pptx|pdf)$/iu)?.[1];
  const fields = toolFields([[app.tr('name'), str(info.name ?? result.summary?.name) ?? (path ? workspacePathLabel(path, display.root) : undefined)],
    [app.tr('fileFormat'), format?.toUpperCase()], [app.tr('page'), page],
    [app.tr('toolRevision'), integer(info.revision ?? obj(value.document).revision)]]);
  if (tool.name !== 'document_read') return fields;
  const section = element('div', 'tool-structured');
  if (fields) section.append(fields);
  const summary = Object.fromEntries(Object.entries(value).filter(([key]) => !['document', 'page', 'path', 'format', 'name', 'revision'].includes(key)));
  const content = readableValue(display, summary);
  if (content) section.append(content);
  return section.childElementCount ? section : undefined;
}

function webOutput(display: ToolDisplay, tool: ToolCall, result: ToolResult): HTMLElement | undefined {
  const value = obj(result.value);
  const { app } = display;
  if (tool.name === 'web_search') return catalogue(display, array(value.results), row => {
    const item = element('div', 'tool-catalog-item');
    const title = str(row.title ?? row.url) ?? '';
    const url = str(row.url);
    item.append(url ? webTarget(url, title) : element('strong', '', title));
    if (url) item.append(element('small', 'tool-item-meta', url));
    const description = str(row.snippet ?? row.summary ?? row.description);
    if (description) item.append(element('p', '', description));
    return item;
  });
  if (tool.name === 'web_read') return itemsView(display, array(value.pages).map(obj), page => {
    const section = element('div', 'tool-catalog-item');
    const url = str(page.url ?? page.requestedUrl);
    if (url) section.append(webTarget(url, str(page.title) ?? url));
    if (typeof page.error === 'string') section.append(element('p', 'tool-error', page.error));
    if (typeof page.text === 'string' && page.text) section.append(textOutput(page.text));
    return section;
  }, undefined, app.tr('toolPageCount', { count: array(value.pages).length }));
  const page = str(value.url) ? value : obj(value.page);
  if (tool.name.endsWith('_browser_list')) {
    const pages = [...array(value.tabs ?? value.pages ?? result.value)];
    for (const connection of array(value.connections).map(obj)) {
      for (const window of array(connection.windows).map(obj)) pages.push(...array(window.tabs));
    }
    return catalogue(display, pages, row => {
      const url = str(row.url);
      const title = str(row.title ?? row.name);
      if (typeof row.id !== 'string' || !title) return catalogueItem(title, url);
      const item = catalogueItem(undefined, url);
      item.prepend(resultTarget(display, { type: 'webpage', resource: row.id, name: title }));
      return item;
    });
  }
  const url = str(page.url ?? tool.input.url);
  const fields = toolFields([[app.tr('name'), str(page.title)], [app.tr('url'), url ? webTarget(url) : undefined],
    [app.tr('toolSelector'), str(tool.input.selector)]]);
  const content = str(page.text);
  if (!content) return fields;
  const view = element('div', 'tool-structured');
  if (fields) view.append(fields);
  view.append(textOutput(content));
  return view;
}

function terminalOutput(display: ToolDisplay, tool: ToolCall, result: ToolResult): HTMLElement | undefined {
  const { app } = display;
  const value = { ...result.summary, ...obj(result.value) };
  const location = value.presentation ?? tool.input.placement;
  const shellStatus = (row: Record<string, unknown>) => terminalShellStatus(row, (key, args) => app.tr(key, args))
    ?? statusText(display, row.status);
  const placement = location === 'dock' ? app.tr('toolTerminalDockLocation') : location === 'window' ? app.tr('terminalWindow')
    : location === 'external' ? app.tr('toolTerminalExternalLocation') : str(location);
  const fields = toolFields([[app.tr('toolWorkingDirectory'), str(value.cwd ?? tool.input.cwd)],
    [app.tr('toolShell'), str(value.shell)], [app.tr('toolHost'), str(value.host)],
    [app.tr('toolPlacement'), placement], [app.tr('toolStatus'), tool.input.runId && tool.name.endsWith('_read')
      ? describeTool(app.state, display.session, { ...tool, result }, (key, args) => app.tr(key, args)).statusText
      : shellStatus(value)],
    [app.tr('name'), str(value.application)]]);
  if (tool.name.endsWith('_list')) {
    return catalogue(display, array(value.terminals ?? result.value), row => catalogueItem(
      typeof row.number === 'number' ? app.tr('terminalTab', { number: row.number }) + ' · ' + str(row.cwd) : str(row.title ?? row.cwd),
      str(row.shell), shellStatus(row)));
  }
  if (!tool.name.endsWith('_read') || !result.text) return fields;
  const output = element('div', 'tool-structured');
  if (fields) output.append(fields);
  output.append(textOutput(result.text));
  return output;
}

function packageOutput(display: ToolDisplay, tool: ToolCall, result: ToolResult, markdown: Markdown): HTMLElement | undefined {
  const { app } = display;
  const value = obj(result.value);
  if (tool.name === 'prompt_variables') return catalogue(display, array(result.value), entry =>
    catalogueItem(str(entry.name), str(entry.type), str(entry.description)));
  if (tool.name === 'prompt_list') return catalogue(display, array(result.value), entry => {
    const readOnly = entry.source === 'bundled';
    const record = catalogueItem(str(entry.directoryName ?? entry.name ?? entry.id),
      app.tr(readOnly ? 'bundledPrompts' : 'customPrompts'), str(entry.purpose));
    const versions = element('ul', 'tool-result-list');
    for (const variant of array(entry.variants).map(obj)) {
      const path = str(variant.path);
      if (!path) continue;
      const item = element('li');
      item.append(fileTarget(display, path, { ...optionalField('label', str(variant.language ?? variant.name)), readOnly }));
      versions.append(item);
    }
    if (versions.childElementCount) record.append(versions);
    return record;
  });
  if (tool.name.endsWith('_list')) {
    return catalogue(display, array(result.value), entry => {
      const path = str(entry.path);
      const title = str(entry.directoryName ?? entry.name ?? entry.id);
      const record = catalogueItem(path ? undefined : title, str(entry.source), str(entry.description ?? entry.purpose));
      if (path) record.prepend(fileTarget(display, path, { ...optionalField('label', title), readOnly: entry.source === 'builtin' }));
      return record;
    });
  }
  const path = str(value.path);
  if (tool.name.endsWith('_read') && result.text && !result.resources?.length) {
    if (tool.name === 'prompt_read') {
      const output = element('div', 'tool-structured');
      const fields = toolFields([[app.tr('language'), str(value.language)]]);
      if (fields) output.append(fields);
      output.append(markdown(result.text, path));
      return output;
    }
    return !tool.input.path || /\.(?:md|markdown)$/iu.test(path ?? '')
      ? markdown(result.text, path) : textOutput(result.text);
  }
  return toolFields([[app.tr('name'), str(value.directoryName ?? value.name ?? tool.input.id)],
    [app.tr('language'), str(value.language ?? tool.input.language)], [app.tr('toolPath'), path]]);
}

function serviceOutput(display: ToolDisplay, tool: ToolCall, result: ToolResult): HTMLElement | undefined {
  const { app } = display;
  const value = obj(result.value);
  if (tool.name === 'mcp_tool_search' || tool.name === 'mcp_resource_list' || tool.name === 'mcp_prompts_list') {
    return catalogue(display, array(value.tools ?? value.resources ?? value.resourceTemplates ?? value.prompts));
  }
  const server = (entry: Record<string, unknown>) => str(entry.title ?? entry.name ?? entry.id);
  if (tool.name === 'mcp_server_list') return catalogue(display, array(result.value), entry => catalogueItem(server(entry),
    str(entry.transport), statusText(display, entry.status)));
  if (tool.name.startsWith('mcp_server_')) return toolFields([[app.tr('name'), server(value) ?? str(tool.input.id)],
    [app.tr('toolMcpTransport'), str(value.transport)], [app.tr('url'), str(value.url)], [app.tr('toolStatus'), statusText(display, value.status)],
    [app.tr('toolCommand'), str(value.command)], [app.tr('toolWorkingDirectory'), str(value.cwd)]]);
  return undefined;
}

function collaborationOutput(display: ToolDisplay, tool: ToolCall, result: ToolResult, markdown: Markdown): HTMLElement | undefined {
  const { app } = display;
  const value = obj(result.value);
  if (tool.name === 'session_tree' || tool.name === 'session_search' || tool.name === 'subtask_list') {
    return catalogue(display, array(value.sessions ?? result.value), row => {
      const label = str(row.name);
      const id = str(row.id ?? row.sessionId);
      const updated = str(row.updatedAt);
      const meta = tool.name === 'session_search' ? [str(row.workspaceName), updated && new Date(updated).toLocaleString(app.language)].filter(Boolean).join(' · ')
        : statusText(display, row.status);
      if (id && label && app.state?.sessions.some(session => session.id === id && !session.archive)) {
        const entry = catalogueItem(undefined, meta, str(row.summary));
        entry.prepend(button(label, () => app.act(() => app.openSession(id)), undefined, 'tool-file-link'));
        return entry;
      }
      return catalogueItem(label, meta, str(row.summary));
    });
  }
  if (tool.name.endsWith('_read_turns')) return itemsView(display, array(value.turns).map(obj), turn => {
    const output = element('div', 'tool-structured');
    const number = integer(turn.number);
    if (number !== undefined) output.append(element('h4', 'tool-section-title', app.tr('toolRoundNumber', { count: number })));
    for (const item of [obj(turn.input), ...array(turn.steps).map(obj)]) {
      if (typeof item.text === 'string' && item.text.trim()) output.append(markdown(item.text));
    }
    return output;
  }, integer(value.total));
  const replies = array(value.replies).filter((reply): reply is string => typeof reply === 'string' && Boolean(reply.trim()));
  if (replies.length) {
    const output = element('div', 'tool-structured');
    for (const reply of replies) output.append(markdown(reply));
    return output;
  }
  const text = str(tool.input.text);
  if (text && /_(?:send|create)$/u.test(tool.name)) return markdown(text);
  return toolFields([[app.tr('name'), str(value.name)], [app.tr('toolStatus'), statusText(display, value.turnStatus ?? value.status)],
    [app.tr('toolOutput'), str(value.error)]]);
}

function desktopOutput(display: ToolDisplay, tool: ToolCall, result: ToolResult): HTMLElement | undefined {
  const { app } = display;
  const value = obj(result.value);
  if (tool.name === 'computer_windows') return catalogue(display, array(value.windows ?? result.value), row => catalogueItem(
    str(row.title ?? row.app), str(row.app)));
  if (tool.name === 'computer_status') {
    const fields: Fields = [[app.tr('toolHost'), str(value.platform)]];
    for (const [title, key] of [['computerCapture', 'capture'], ['computerInput', 'input'],
      ['computerWindows', 'windowList'], ['computerAccessibility', 'accessibility']] as const) {
      if (typeof value[key] === 'boolean') fields.push([app.tr(title), app.tr(value[key] ? 'computerAvailable' : 'computerUnavailable')]);
    }
    return toolFields(fields);
  }
  if (tool.name === 'computer_inspect') return readableValue(display, value);
  const width = integer(value.pixelWidth ?? value.width);
  const height = integer(value.pixelHeight ?? value.height);
  const text = str(tool.input.text);
  const keys = array(tool.input.keys).filter((key): key is string => typeof key === 'string');
  return toolFields([[app.tr('name'), str(value.title ?? obj(value.window).title ?? tool.authorization?.targets[0]?.label)],
    [app.tr('toolDisplaySize'), width && height ? width + ' × ' + height : undefined],
    [app.tr('toolDesktopKeys'), keys.length ? keys.join(' + ') : undefined], [app.tr('text'), text]]);
}

function displayName(key: string): string {
  return key.replace(/[_-]+/gu, ' ').replace(/([a-z0-9])([A-Z])/gu, '$1 $2').replace(/^./u, first => first.toUpperCase());
}

function readableValue(display: ToolDisplay, value: unknown, depth = 0): HTMLElement | undefined {
  if (typeof value === 'string' && value) return element('div', 'tool-value-text', value.slice(0, 12_000));
  if (typeof value === 'number') return element('span', '', value.toLocaleString(display.app.language));
  if (typeof value === 'boolean') return element('span', '', display.app.tr(value ? 'toolYes' : 'toolNo'));
  if (!value || typeof value !== 'object' || depth >= 4) return undefined;
  if (isList(value)) {
    if (!value.length) return undefined;
    const items = element('ul', 'tool-value-list');
    const shown = value.slice(0, 20);
    for (const item of shown) {
      const view = readableValue(display, item, depth + 1);
      if (view) { const entry = element('li'); entry.append(view); items.append(entry) }
    }
    if (!items.childElementCount) return undefined;
    if (value.length > shown.length) items.append(element('li', 'tool-output-note',
      display.app.tr('toolItemsLimited', { shown: shown.length, count: value.length })));
    return items;
  }
  if (!isObject(value)) return undefined;
  const fields: Fields = [];
  for (const [key, entry] of Object.entries(value)) {
    if (/^(?:id|binding|token|secret|password|api.?key|authorization|headers|base64|bytesRaw|imageData|version|cursor|nextCursor)$/iu.test(key)) continue;
    const part = readableValue(display, entry, depth + 1);
    if (part) fields.push([displayName(key), part]);
    if (fields.length >= 20) break;
  }
  return toolFields(fields);
}

export function formattedText(display: ToolDisplay, text: string): HTMLElement | undefined {
  const source = text.trim();
  if (!source) return undefined;
  if (source.startsWith('{') || source.startsWith('[')) {
    try { return readableValue(display, parseJson(source)) } catch { /* A plain-text result can begin with braces. */ }
  }
  return textOutput(text);
}

export function toolOutput(display: ToolDisplay, tool: ToolCall, result: ToolResult, markdown: Markdown): HTMLElement | undefined {
  const { name } = tool;
  if (result.detailResource) {
    if (name === 'file_search') {
      const count = integer(result.summary?.count);
      if (count !== undefined) return element('p', 'tool-output-note', display.app.tr('toolItems', { count }));
    }
    return undefined;
  }
  if (name === 'web_read') return webOutput(display, tool, result);
  if (!result.ok) {
    const error = formattedText(display, result.text);
    error?.classList.add('tool-error');
    return error;
  }
  const chart = renderResultChart(result.value);
  if (chart) return chart;
  if (name.startsWith('file_') || name === 'image_view') return fileOutput(display, tool, result, markdown);
  if (name.startsWith('document_')) return documentOutput(display, tool, result);
  if (name.startsWith('web_') || name.includes('_browser_')) return webOutput(display, tool, result)
    ?? readableValue(display, result.value);
  if (name.includes('_terminal_')) return terminalOutput(display, tool, result);
  if (/^(skill|prompt)_/u.test(name)) return packageOutput(display, tool, result, markdown);
  if (name.startsWith('mcp_') && !name.startsWith('mcp__')) {
    const service = serviceOutput(display, tool, result);
    if (service) return service;
  }
  if (/^(session|subtask)_/u.test(name)) {
    const output = collaborationOutput(display, tool, result, markdown);
    if (output) return output;
  }
  if (name.startsWith('computer_')) return desktopOutput(display, tool, result) ?? formattedText(display, result.text);
  const data = readableValue(display, result.value);
  return data ?? formattedText(display, result.text);
}
