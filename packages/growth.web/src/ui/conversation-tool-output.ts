import { array, integer, obj, str } from '@mokrew/contracts/json-values';
import type { Session, ToolCall, ToolResult } from '@mokrew/contracts/schema';
import { button, element, icon, resourceIcon } from './dom.js';
import { highlightSearch, searchHitRow, workspacePathLabel } from './file-search-hit.js';
import type { Workbench } from './web.js';

const previewLimit = 200;

export function toolFields(fields: [string, string | undefined][]): HTMLElement | undefined {
  const list = element('dl', 'tool-fields');
  for (const [label, value] of fields) {
    if (value !== undefined) list.append(element('dt', '', label), element('dd', '', value));
  }
  return list.childElementCount ? list : undefined;
}

export function structuredToolOutput(app: Workbench, session: Session, tool: ToolCall, result: ToolResult): HTMLElement | undefined {
  const value = obj(result.value);
  const root = app.state?.workspaces.find(workspace => workspace.id === session.workspaceId)?.path;
  const open = (path: string, location?: { line: number; column: number; length?: number }) =>
    app.act(() => app.openPath(path, session.workspaceId, location, { sessionId: session.id }));
  const output = element('div', 'tool-structured');
  const items = element('ul', 'tool-result-list');
  const item = (contents: HTMLElement) => {
    const entry = element('li');
    entry.append(contents);
    items.append(entry);
  };
  const file = (path: string, kind: string, label: string) => {
    const row = kind === 'file' ? button(label, () => open(path), undefined, 'tool-item-link') : element('span', 'tool-item-static');
    row.replaceChildren(kind === 'directory' ? icon('folder') : kind === 'link' ? icon('link-2') : resourceIcon(path), element('span', '', label));
    row.title = path;
    item(row);
  };
  let total = 0;
  if (!result.ok) return undefined;

  if (tool.name === 'file_search' && (Array.isArray(result.value) || Array.isArray(value.hits))) {
    const query = str(tool.input.query) ?? '';
    const matcher = highlightSearch(query, tool.input.details === true);
    const hits = array(value.hits ?? result.value).flatMap(hit => {
      const entry = obj(hit);
      const path = str(entry.path);
      const text = str(entry.text);
      const line = integer(entry.line);
      if (!path || text === undefined || !line) return [];
      return [{ path, line, text, column: integer(entry.column) || Math.max(0, text.indexOf(query)) + 1,
        length: integer(entry.length) ?? query.length }];
    });
    total = integer(value.rows) ?? hits.length;
    const count = integer(value.count) ?? hits.length;
    const files = Array.isArray(value.paths) ? value.paths.length : new Set(hits.map(hit => hit.path)).size;
    output.append(element('div', 'tool-output-note', count ? app.tr('searchCount', { count, files }) : app.tr('noMatch')));
    for (const hit of hits.slice(0, previewLimit)) {
      const path = workspacePathLabel(hit.path, root) + ':' + hit.line;
      item(searchHitRow(hit, path, app.tr('editorPosition', { line: hit.line, column: hit.column }), matcher, () => open(hit.path, hit)));
    }
  } else if (tool.name === 'file_list' && Array.isArray(result.value)) {
    const entries = result.value.map(obj).filter(entry => str(entry.path) && str(entry.name));
    total = entries.length;
    output.append(element('div', 'tool-output-note', total ? app.tr('toolItems', { count: total }) : app.tr('emptyFolder')));
    for (const entry of entries.slice(0, previewLimit)) file(str(entry.path)!, str(entry.kind) ?? '', str(entry.name)!);
  } else if (tool.name === 'file_replace_all' && Array.isArray(value.paths)) {
    const paths = value.paths.flatMap(path => typeof path === 'string' && path ? [path] : []);
    total = paths.length;
    if (result.text) output.append(element('div', 'tool-output-note', result.text));
    for (const path of paths.slice(0, previewLimit)) file(path, 'file', workspacePathLabel(path, root));
  } else if (['browser_open', 'browser_navigate', 'browser_read'].includes(tool.name) && str(value.url)) {
    const fields = toolFields([[app.tr('name'), str(value.title)], [app.tr('url'), str(value.url)]]);
    if (fields) output.append(fields);
    if (typeof value.text === 'string' && value.text.trim()) output.append(element('pre', 'tool-output', value.text));
  } else if (['document_open', 'document_read', 'document_save'].includes(tool.name)) {
    let documentInfo = value;
    if (tool.name === 'document_read') {
      try { documentInfo = obj(obj(JSON.parse(result.text)).document) }
      catch { return undefined }
    }
    if (!str(documentInfo.name)) return undefined;
    const page = integer(tool.input.page);
    const fields = toolFields([[app.tr('name'), str(documentInfo.name)], [app.tr('fileFormat'), str(documentInfo.format)?.toUpperCase()],
      [app.tr('toolPath'), str(documentInfo.path)], [app.tr('page'), page ? String(page) : undefined]]);
    if (fields) output.append(fields);
  } else if (tool.name === 'mcp_tool_list' || tool.name === 'mcp_resource_list') {
    const entries = tool.name === 'mcp_tool_list' ? value.tools : value.resources;
    if (!Array.isArray(entries)) return undefined;
    total = entries.length;
    output.append(element('div', 'tool-output-note', app.tr('toolItems', { count: total })));
    for (const entry of entries.slice(0, previewLimit).map(obj)) {
      const row = element('div', 'tool-catalog-item', str(entry.title ?? entry.name ?? entry.uri));
      const description = str(entry.description);
      if (description) row.append(element('small', '', description));
      item(row);
    }
  } else if (tool.name === 'file_inspect' && str(value.kind)) {
    const size = integer(value.size);
    const fields = toolFields([[app.tr('fileFormat'), str(value.mime) ?? str(value.kind)],
      [app.tr('fileSize'), size === undefined ? undefined : app.tr('byteCount', { count: size })]]);
    if (fields) output.append(fields);
  } else return undefined;

  if (items.childElementCount) output.append(items);
  if (total > items.childElementCount) {
    output.append(element('div', 'tool-output-note', app.tr('toolItemsLimited', { shown: items.childElementCount, count: total })));
  }
  return output.childElementCount ? output : undefined;
}
