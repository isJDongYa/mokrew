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
import { readPathListing } from '@mokrew/contracts/action-results';
import { itemAt, finite, isObject } from '@mokrew/contracts/field-values';
import type { PathEntry, PathListing, PathLocation } from '@mokrew/contracts/paths';
import type { Label } from '../workbench-ui.js';
import { button, element, field, icon, input, resourceIcon } from './elements.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

// A secondary confirmation can leave the current picker open with its selection intact.
export const keepPathPickerOpen = Symbol('keepPathPickerOpen');

interface PickerOptions {
  title: string;
  accept: string;
  workspace?: string;
  initialDirectory?: string;
  confirm(paths: [string, ...string[]]): Promise<unknown>;
  accepted?(): void | Promise<void>;
  cancelled?(): void;
}
export type PathPickerOptions = PickerOptions & (
  { kind: 'directory' }
  | { kind: 'file'; multiple?: boolean; extra?: HTMLElement; path?: string; extensions?:readonly string[]; accepts?(name: string): boolean }
  | { kind: 'save'; name: string; path?: string; notice?: string; nativePresentation?: boolean }
);

const locationLabels = {
  home: ['pickerHome', 'house'], desktop: ['pickerDesktop', 'monitor'], documents: ['pickerDocuments', 'file-text'],
  downloads: ['pickerDownloads', 'download'], drive: ['pickerDrive', 'hard-drive'], workspace: ['workspace', 'folder'],
} as const satisfies Record<PathLocation['kind'], [Label, string]>;

interface PickerSize { width: number; height: number }
const pickerSizeKey = 'mokrew-path-picker-size';
const pickerSizeSteps: Record<string, [number, number]> = {
  ArrowLeft: [-24, 0], ArrowRight: [24, 0], ArrowUp: [0, -24], ArrowDown: [0, 24],
};

function resizePicker(dialog: HTMLDialogElement, handle: HTMLButtonElement): () => boolean {
  let preferred: PickerSize | undefined;
  try {
    const saved:unknown = JSON.parse(localStorage.getItem(pickerSizeKey) ?? 'null');
    if (isObject(saved) && finite(saved.width) && saved.width > 0 && finite(saved.height) && saved.height > 0)
      preferred = {width:saved.width,height:saved.height};
  } catch { /* The default size works without saved preferences. */ }

  const apply = (size?: PickerSize) => {
    dialog.style.inlineSize = size ? Math.max(1, size.width) + 'px' : '';
    dialog.style.blockSize = size ? Math.max(1, size.height) + 'px' : '';
  };
  const read = (): PickerSize => {
    const { width, height } = dialog.getBoundingClientRect();
    return { width, height };
  };
  const remember = () => {
    preferred = read();
    apply(preferred);
    try { localStorage.setItem(pickerSizeKey, JSON.stringify(preferred)) } catch { /* Resizing still works in this view. */ }
  };
  apply(preferred);

  let drag: { pointer: number; x: number; y: number; bounds: PickerSize; moved: boolean } | undefined;
  const finish = (save: boolean): boolean => {
    if (!drag) return false;
    const { pointer, moved } = drag;
    drag = undefined;
    if (handle.hasPointerCapture(pointer)) handle.releasePointerCapture(pointer);
    dialog.removeAttribute('data-resizing');
    if (save && moved) remember();
    else apply(preferred);
    return true;
  };
  handle.addEventListener('pointerdown', event => {
    if (event.button !== 0 || drag) return;
    event.preventDefault();
    drag = { pointer: event.pointerId, x: event.clientX, y: event.clientY, bounds: read(), moved: false };
    dialog.setAttribute('data-resizing', '');
    handle.setPointerCapture(event.pointerId);
  });
  dialog.addEventListener('pointermove', event => {
    if (event.pointerId !== drag?.pointer) return;
    if (!event.buttons) { finish(true); return }
    const x = event.clientX - drag.x;
    const y = event.clientY - drag.y;
    if (!drag.moved && x === 0 && y === 0) return;
    drag.moved = true;
    // Each opposite edge moves the same distance so the dialog stays centered.
    apply({ width: drag.bounds.width - 2 * x, height: drag.bounds.height - 2 * y });
  });
  dialog.addEventListener('pointerup', event => { if (event.pointerId === drag?.pointer) finish(true) });
  dialog.addEventListener('pointercancel', event => { if (event.pointerId === drag?.pointer) finish(false) });
  handle.addEventListener('keydown', event => {
    if (drag) return;
    const change = pickerSizeSteps[event.key];
    if (!change) return;
    event.preventDefault();
    const { width, height } = read();
    apply({ width: width + change[0], height: height + change[1] });
    remember();
  });
  return () => finish(false);
}

export function openPathPicker(app: Workbench, options: PathPickerOptions): boolean {
  if (document.querySelector('.path-picker[open]')) return false;
  app.popups.closeAll();
  const dialog = element('dialog', 'path-picker');
  dialog.setAttribute('aria-label', options.title);
  const grip = element('button', 'path-picker-grip');
  grip.type = 'button';
  grip.title = app.tr('pickerResize');
  grip.setAttribute('aria-label', grip.title);
  grip.setAttribute('aria-keyshortcuts', 'ArrowLeft ArrowRight ArrowUp ArrowDown');
  const cancelResize = resizePicker(dialog, grip);
  const header = element('header', 'path-picker-header');
  const title = element('h2', 'path-picker-title');
  title.append(icon(options.kind === 'directory' ? 'folder-open' : options.kind === 'save' ? 'save' : 'file'),
    element('span', '', options.title));
  const host = element('span', 'path-picker-host');
  host.hidden = true;
  const close = button(app.tr('close'), dismiss, 'x', 'path-picker-icon');
  header.append(title, host, close);

  const toolbar = element('form', 'path-picker-toolbar');
  const up = button(app.tr('pickerParent'), () => {
    if (listing?.parent) void navigate(listing.parent);
  }, 'arrow-up', 'path-picker-icon');
  const address = input(app.tr('pickerPath'));
  address.spellcheck = false;
  address.autocomplete = 'off';
  const go = element('button', 'icon-button path-picker-icon');
  go.type = 'submit';
  go.setAttribute('aria-label', app.tr('pickerGo'));
  go.append(icon('arrow-right'));
  const refresh = button(app.tr('reload'), () => { void navigate(listing?.path) }, 'refresh-cw', 'path-picker-icon');
  for (const action of [close, up, go, refresh]) {
    action.title = action.getAttribute('aria-label') ?? action.textContent;
    delete action.dataset.hint;
  }
  toolbar.append(up, address, go, refresh);
  toolbar.addEventListener('submit', event => {
    event.preventDefault();
    if (address.value.trim()) void navigate(address.value);
  });
  address.addEventListener('input', sync);

  const body = element('div', 'path-picker-body');
  const locations = element('aside', 'path-picker-locations');
  locations.setAttribute('aria-label', app.tr('pickerLocations'));
  const main = element('div', 'path-picker-main');
  const error = element('div', 'path-picker-error');
  error.setAttribute('role', 'alert');
  error.hidden = true;
  const list = element('div', 'path-picker-list');
  const multiple = options.kind === 'file' && options.multiple;
  list.setAttribute('role', 'listbox');
  list.setAttribute('aria-label', app.tr('pickerContents'));
  if (multiple) list.setAttribute('aria-multiselectable', 'true');
  list.tabIndex = 0;
  const empty = element('div', 'path-picker-empty');
  if (options.kind === 'save' && options.notice) {
    const notice = element('div', 'path-picker-notice', options.notice);
    notice.id = 'path-picker-notice';
    dialog.setAttribute('aria-describedby', notice.id);
    main.append(notice);
  }
  main.append(error, list, empty);
  body.append(locations, main);

  const footer = element('footer', 'path-picker-footer');
  const details = element('div', 'path-picker-details');
  const selection = element('span', 'path-picker-selection');
  const filename = options.kind === 'save' ? input(app.tr('pickerFilename'), options.name) : undefined;
  if (filename) {
    filename.spellcheck = false;
    filename.addEventListener('input', sync);
    filename.addEventListener('keydown', event => {
      if (event.key === 'Enter' && !event.isComposing) { event.preventDefault(); void commit() }
    });
    details.append(field(app.tr('pickerFilename'), filename));
  } else details.append(selection);
  const extra = options.kind === 'file' ? options.extra : undefined;
  if (extra) details.append(extra);
  if (options.kind === 'file' && options.accepts) {
    extra?.addEventListener('change', () => {
      if (listing && !saving) drawEntries(listing);
    });
  }
  const cancel = button(app.tr('cancel'), dismiss, undefined, 'path-picker-action');
  const accept = button(options.accept, () => { void commit() }, undefined, 'path-picker-action path-picker-accept');
  const actions = element('div', 'path-picker-actions');
  const chooseNative = options.kind === 'save' && options.nativePresentation ? window.mokrew?.presentationSavePath : undefined;
  const native = chooseNative ? button(app.language === 'zh' ? '系统另存为…' : 'System Save As…',
    () => { void commit(true) }, undefined, 'path-picker-action path-picker-native-save') : undefined;
  if (native) actions.append(native);
  actions.append(cancel, accept);
  footer.append(details, actions);
  dialog.append(grip, header, toolbar, body, footer);

  let listing: PathListing | undefined;
  let request: AbortController | undefined;
  let saving = false;
  let confirmed = false;
  let active: PathEntry | undefined;
  let rangeStart: PathEntry | undefined;
  let entries: PathEntry[] = [];
  const selected = new Set<string>();
  const rows = new Map<string, HTMLElement>();
  const placeRows = new Map<HTMLButtonElement, string>();
  const busy = () => Boolean(request) || saving;

  function report(message?: unknown): void {
    error.hidden = message === undefined;
    error.textContent = message instanceof Error ? message.message : String(message ?? '');
  }
  function choices(): string[] {
    if (!listing) return [];
    if (options.kind === 'directory') return [selected.values().next().value ?? listing.path];
    if (options.kind === 'file') return [...selected];
    if (!filename) return [];
    const name = filename.value;
    if (!name.trim() || name === '.' || name === '..' || name.includes('/')
      || (listing.separator === '\\' && /[\\<>:"|?*]/u.test(name))) return [];
    const prefix = listing.path.endsWith(listing.separator) ? listing.path : listing.path + listing.separator;
    return [prefix + name];
  }
  function sync(): void {
    const paths = choices();
    const changed = address.value !== (listing?.path ?? '');
    go.hidden = !changed;
    go.disabled = saving || !address.value.trim();
    address.disabled = saving;
    up.disabled = busy() || !listing?.parent;
    refresh.disabled = busy();
    accept.disabled = busy() || changed || !paths.length;
    if (native) native.disabled = accept.disabled || !app.localRuntime;
    close.disabled = cancel.disabled = saving;
    if (filename) filename.disabled = saving;
    if (extra) extra.inert = saving;
    list.setAttribute('aria-busy', String(busy()));
    for (const [place, path] of placeRows) {
      place.disabled = saving;
      if (path === listing?.path) place.setAttribute('aria-current', 'location');
      else place.removeAttribute('aria-current');
    }
    selection.title = paths.length === 1 ? itemAt(paths, 0) : '';
    selection.textContent = paths.length > 1 ? app.tr('pickerSelected', { count: paths.length }) : paths[0] ?? '';
    empty.hidden = rows.size > 0 || !error.hidden;
    empty.textContent = request && !listing ? app.tr('pickerLoading') : app.tr('pickerEmpty');
  }
  function updateRows(scroll = false): void {
    for (const [path, row] of rows) {
      if (row.hasAttribute('aria-disabled')) continue;
      row.setAttribute('aria-selected', String(selected.has(path)));
      row.toggleAttribute('data-current', path === active?.path);
    }
    const row = active && rows.get(active.path);
    if (row) {
      list.setAttribute('aria-activedescendant', row.id);
      if (scroll) row.scrollIntoView({ block: 'nearest' });
    } else list.removeAttribute('aria-activedescendant');
    sync();
  }
  function select(entry: PathEntry, event?: KeyboardEvent | MouseEvent): void {
    active = entry;
    if (options.kind === 'file' && entry.kind === 'file') {
      if (multiple && event?.shiftKey && rangeStart) {
        const start = entries.indexOf(rangeStart);
        const end = entries.indexOf(entry);
        selected.clear();
        for (const item of entries.slice(Math.min(start, end), Math.max(start, end) + 1)) {
          if (item.kind === 'file') selected.add(item.path);
        }
      } else {
        const extend = multiple && (event?.metaKey || event?.ctrlKey || (event instanceof KeyboardEvent && event.key === ' '));
        if (extend && selected.has(entry.path)) selected.delete(entry.path);
        else { if (!extend) selected.clear(); selected.add(entry.path) }
        rangeStart = entry;
      }
    } else {
      selected.clear();
      rangeStart = undefined;
      if (options.kind === 'directory') selected.add(entry.path);
    }
    updateRows(event instanceof KeyboardEvent);
  }
  function enter(entry: PathEntry): void {
    if (entry.kind === 'directory') { void navigate(entry.path); return }
    if (!selected.has(entry.path)) select(entry);
    void commit();
  }
  function drawEntries(next: PathListing): void {
    entries = [];
    active = rangeStart = undefined;
    selected.clear();
    rows.clear();
    const fragment = document.createDocumentFragment();
    for (const [index, entry] of next.entries.entries()) {
      const directory = entry.kind === 'directory';
      if (!directory && options.kind === 'file' && options.accepts && !options.accepts(entry.name)) continue;
      if(!directory&&options.kind==='file'&&options.extensions?.length&&!options.extensions.includes(entry.name.split('.').pop()?.toLowerCase()??''))continue;
      const row = element('div', 'path-picker-row');
      row.id = 'path-picker-entry-' + index;
      row.dataset.path = row.title = entry.path;
      row.setAttribute('role', 'option');
      row.append(directory ? icon('folder') : resourceIcon(entry.name), element('span', '', entry.name));
      if (directory || options.kind === 'file') {
        entries.push(entry);
        row.addEventListener('click', event => {
          if (busy()) return;
          list.focus({ preventScroll: true });
          select(entry, event);
        });
        row.addEventListener('dblclick', () => { if (!busy()) enter(entry) });
      } else row.setAttribute('aria-disabled', 'true');
      rows.set(entry.path, row);
      fragment.append(row);
    }
    list.replaceChildren(fragment);
    list.scrollTop = 0;
    const file = options.kind === 'file' && entries.find(item => item.path === next.file);
    if (file) {
      active = rangeStart = file;
      selected.add(file.path);
    }
    updateRows(Boolean(file));
  }
  function drawLocations(places: PathLocation[]): void {
    locations.replaceChildren();
    placeRows.clear();
    for (const [label, group] of [
      ['pickerLocations', places.filter(place => place.kind !== 'workspace')],
      ['pickerWorkspaces', places.filter(place => place.kind === 'workspace')],
    ] as const) {
      if (!group.length) continue;
      const section = element('section', 'path-picker-location-group');
      section.append(element('h3', '', app.tr(label)));
      for (const place of group) {
        const [label, glyph] = locationLabels[place.kind];
        const name = place.name ?? app.tr(label);
        const row = button(name, () => { void navigate(place.path) }, undefined, 'path-picker-place');
        row.title = place.path;
        row.replaceChildren(icon(glyph), element('span', '', name));
        placeRows.set(row, place.path);
        section.append(row);
      }
      locations.append(section);
    }
  }
  async function navigate(path?: string): Promise<void> {
    if (saving) return;
    request?.abort();
    const current = new AbortController();
    request = current;
    report();
    sync();
    try {
      const next = readPathListing(await app.api('workspace.browse', {
        path, base: listing?.path, workspace: options.workspace,
        parentOf: options.kind !== 'directory' && !path ? options.path : undefined, locations: !listing,
      }, current.signal));
      if (current.signal.aborted) return;
      if (next.file && options.kind !== 'file') throw new Error(app.tr('pickerNeedsFolder'));
      listing = next;
      address.value = address.title = next.path;
      if (next.locations) drawLocations(next.locations);
      if (next.host) { host.replaceChildren(icon('server'), element('span', '', next.host)); host.title = next.host; host.hidden = false }
      drawEntries(next);
    } catch (failure) {
      if (!current.signal.aborted) report(failure);
    } finally {
      if (request === current) { request = undefined; sync() }
    }
  }
  async function commit(useNative = false): Promise<void> {
    if (accept.disabled || busy()) return;
    const [first, ...rest] = choices();
    if (!first) return;
    saving = true;
    report();
    sync();
    try {
      let target = first;
      if (useNative) {
        if (!chooseNative || !filename || !app.localRuntime) return;
        const choice = await chooseNative(first, app.language === 'zh');
        if (!choice || !dialog.open || !app.localRuntime) return;
        if (choice.directory !== listing?.path) {
          const next = readPathListing(await app.api('workspace.browse', { path: choice.directory, workspace: options.workspace }));
          if (!dialog.open || !app.localRuntime) return;
          if (next.file) throw new Error(app.tr('pickerNeedsFolder'));
          listing = next;
          address.value = address.title = next.path;
          drawEntries(next);
        }
        filename.value = choice.name;
        const [selectedPath] = choices();
        if (!selectedPath) return;
        target = selectedPath;
      }
      if (await options.confirm([target, ...rest]) === keepPathPickerOpen) return;
    }
    catch (failure) { report(failure); return }
    finally { saving = false; sync() }
    confirmed = true;
    dismiss();
    if (options.accepted) app.act(options.accepted);
  }
  function dismiss(): void {
    if (saving) return;
    cancelResize();
    request?.abort();
    dialog.close();
    dialog.remove();
    if (!confirmed) options.cancelled?.();
  }
  list.addEventListener('keydown', event => {
    if (event.isComposing || busy() || !entries.length) return;
    if (event.key === 'Enter' && active) { event.preventDefault(); enter(active); return }
    if (event.key === ' ' && active) { event.preventDefault(); select(active, event); return }
    const index = active ? entries.indexOf(active) : -1;
    const positions: Record<string, number> = { ArrowUp: index < 0 ? entries.length - 1 : Math.max(0, index - 1),
      ArrowDown: Math.min(entries.length - 1, index + 1), Home: 0, End: entries.length - 1 };
    const target = positions[event.key];
    if (target === undefined) return;
    event.preventDefault();
    select(itemAt(entries, target), event);
  });
  dialog.addEventListener('cancel', event => { event.preventDefault(); if (!cancelResize()) dismiss() });
  document.body.append(dialog);
  dialog.showModal();
  if (filename) { filename.focus(); filename.select() }
  else list.focus();
  void navigate(options.initialDirectory ?? (options.kind === "file" ? options.path : undefined));
  return true;
}
