import { getTerminalThemePalette } from '@mokrew/workbench/theme/terminalTheme';
import { browserSearchEngines, browserSearchUrl } from '@mokrew/contracts/browser-search';
import type { BrowserSearchEngine } from '@mokrew/contracts/browser-search';
import { button, element, field, icon, input } from './dom.js';
import { openPathPicker } from './path-picker.js';
import { vendorModules } from './panels.js';
import type { Panel } from './panels.js';
import { toolOwnerArgs, toolOwnerKey } from '@mokrew/workbench/workbench';
import type { Tab } from '@mokrew/workbench/workbench';
import type { Workbench } from './web.js';

interface XTerminal {
  cols: number;
  rows: number;
  open(root: HTMLElement): void;
  reset(): void;
  write(value: string): void;
  onData(handler: (data: string) => void): { dispose(): void };
  loadAddon(addon: { fit(): void }): void;
  dispose(): void;
}
interface TerminalModel {
  id: string; cwd: string; active: boolean; offset: number; data: string;
}
type TerminalModules = [
  { Terminal: new (options: Record<string, unknown>) => XTerminal },
  { FitAddon: new () => { fit(): void } },
];
let terminalScripts: Promise<TerminalModules> | undefined;

export function createTerminalView(app: Workbench, tab: Tab, host: HTMLElement): Panel {
  const scope = toolOwnerArgs(tab);
  host.classList.add('terminal-pane');
  const header = element('div', 'tabrow terminal-header');
  const tabs = element('div', 'tabs terminal-tabs');
  tabs.setAttribute('aria-label', app.tr('terminal'));
  const root = element('div', 'terminal-body');
  const empty = element('div', 'terminal-empty muted', app.tr('noTerminals'));
  const theme = getTerminalThemePalette(app.theme);
  host.style.backgroundColor = theme.background;
  let term: XTerminal | undefined;
  let fit: { fit(): void } | undefined;
  const selection = app.storage(':terminal-selection:' + toolOwnerKey(tab));
  let selected = localStorage.getItem(selection) ?? undefined;
  let items: NonNullable<Workbench['state']>['terminals'] = [];
  let rendered = '';
  let terminalSize = '';
  let offset = 0;
  let reading = false;
  let readAgain = false;
  let disposed = false;
  let observer: ResizeObserver | undefined;
  const start = (cwd?: string) => app.act(async () => {
    if (add.disabled) return;
    add.disabled = restore.disabled = true;
    try {
      const item = await app.api<TerminalModel>('terminal.start', { ...scope, cwd });
      await app.refresh();
      select(item.id);
      update();
    } finally { add.disabled = restore.disabled = false }
  });
  const add = button(app.tr('newTerminal'), () => start(), 'plus', 'window-action');
  const restore = button(app.tr('restore'), () => start(app.savedLocation(tab, 'terminal')), 'history', 'window-action terminal-restore');
  restore.hidden = true;
  header.append(tabs, restore, add);
  host.append(root, empty);
  tabs.addEventListener('wheel', event => {
    if (event.ctrlKey || event.metaKey || tabs.scrollWidth <= tabs.clientWidth || Math.abs(event.deltaX) >= Math.abs(event.deltaY)) return;
    event.preventDefault();
    tabs.scrollLeft += event.deltaY * (event.deltaMode === 1 ? 16 : event.deltaMode === 2 ? tabs.clientWidth : 1);
  }, { passive: false });

  const select = (id?: string) => {
    selected = id;
    if (id) localStorage.setItem(selection, id); else localStorage.removeItem(selection);
    offset = 0;
    terminalSize = '';
    if (!disposed) term?.reset();
  };
  const resize = () => {
    const id = selected;
    if (!root.isConnected || !root.clientWidth || !root.clientHeight || !term || !id) return;
    fit?.fit();
    const { cols, rows } = term;
    const measured = id + ':' + cols + ':' + rows;
    if (terminalSize === measured || cols < 2 || rows < 2 || !items.some(item => item.id === id && item.active)) return;
    terminalSize = measured;
    app.act(() => app.api('terminal.resize', { ...scope, id, cols, rows }));
  };
  async function updateText(): Promise<void> {
    const id = selected;
    if (!id || !term || !root.isConnected) return;
    if (reading) { readAgain = true; return }
    reading = true;
    try {
      const view = await app.api<TerminalModel>('terminal.read', { ...scope, id });
      if (disposed || id !== selected || !term) return;
      if (offset < view.offset) term.reset();
      const chunk = view.data.slice(Math.max(0, offset - view.offset));
      if (chunk) term.write(chunk);
      offset = view.offset + view.data.length;
    } catch (error) {
      if (!disposed && items.some(item => item.id === id)) app.alert(error);
    } finally {
      reading = false;
      if (!disposed && (readAgain || id !== selected)) { readAgain = false; void updateText() }
    }
  }

  const update = () => {
    if (disposed) return;
    items = (app.state?.terminals ?? []).filter(item =>
      item.sessionId === tab.sessionId && item.homeWorkspaceId === tab.homeWorkspaceId);
    if (!items.some(item => item.id === selected) && selected !== items.at(-1)?.id) select(items.at(-1)?.id);
    const current = items.find(item => item.id === selected);
    if (current) app.rememberLocation(tab, 'terminal', current.cwd);
    const saved = app.savedLocation(tab, 'terminal');
    restore.hidden = Boolean(current) || !saved;
    if (saved) restore.title = saved;
    const key = JSON.stringify([selected, items.map(({ id, cwd, active, exit }) => [id, cwd, active, exit?.code])]);
    if (key !== rendered) {
      rendered = key;
      const nodes = items.map((item, index) => {
        const label = app.tr('terminalTab', { number: index + 1 });
        const terminal = element('div', 'tab terminal-tab');
        terminal.dataset.terminalId = item.id;
        terminal.dataset.active = String(item.id === selected);
        const focus = button(label, () => { select(item.id); update() }, undefined, 'title');
        focus.prepend(icon('square-terminal'));
        focus.title = item.cwd + (item.active ? '' : ' · ' + app.tr('terminalExited', { code: item.exit?.code ?? '—' }));
        if (item.id === selected) focus.setAttribute('aria-current', 'true');
        const close = button(app.tr('close'), () => app.act(async () => {
          await app.api('terminal.close', { ...scope, id: item.id });
          await app.refresh();
        }), 'x', 'tab-close');
        terminal.append(focus, close);
        return terminal;
      });
      tabs.replaceChildren(...(nodes.length ? nodes : [element('h2', 'window-title', app.tr('terminal'))]));
      tabs.querySelector('.terminal-tab[data-active="true"]')?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
      root.hidden = !selected;
      empty.hidden = Boolean(selected);
      resize();
    }
    void updateText();
  };
  app.act(async () => {
    terminalScripts ??= vendorModules<TerminalModules>(['/vendor/xterm.js', '/vendor/fit.js']);
    const [{ Terminal }, { FitAddon }] = await terminalScripts;
    if (disposed) return;
    term = new Terminal({
      cursorBlink: !matchMedia('(prefers-reduced-motion: reduce)').matches, fontSize: 13, lineHeight: 1.25, theme,
    });
    fit = new FitAddon();
    term.loadAddon(fit);
    term.open(root);
    term.onData(data => {
      const id = selected;
      if (id && items.some(item => item.id === id && item.active)) app.act(() => app.api('terminal.write', { ...scope, id, input: data }));
    });
    observer = new ResizeObserver(resize);
    observer.observe(root);
    update(); resize();
  });
  return { key: '', header, update, dispose: () => { disposed = true; observer?.disconnect(); term?.dispose() } };
}

type Page = NonNullable<Workbench['state']>['browser'][number];

function addressUrl(text: string, engine: BrowserSearchEngine): string {
  const value = text.trim();
  if (!value || value === 'about:blank') return 'about:blank';
  if (/^https?:/iu.test(value)) return value;
  if (!/\s/u.test(value)) {
    try {
      const address = new URL('https://' + value);
      const host = address.hostname;
      const authority = value.split(/[/?#]/u, 1)[0]!;
      const local = host === 'localhost' || host.endsWith('.localhost') || host.startsWith('[')
        || /^\d+(?:\.\d+){3}$/u.test(host) && authority.includes('.') || host.endsWith('.local');
      if (!address.username && !address.password && (local || host.includes('.') && authority.includes('.'))) {
        if (local) address.protocol = 'http:';
        return address.href;
      }
    } catch { /* Text that is not a web address is sent to the selected search engine. */ }
  }
  return browserSearchUrl(engine, value);
}

export function createBrowserView(app: Workbench, tab: Tab, host: HTMLElement): Panel {
  const owner = toolOwnerKey(tab);
  const scope = toolOwnerArgs(tab);
  const api = <T>(action: string, args: Record<string, unknown> = {}, signal?: AbortSignal) => app.api<T>(action, { ...args, ...scope }, signal);
  const sessionPages = () => (app.state?.browser ?? []).filter(page => !page.externalBrowser && toolOwnerKey(page) === owner);
  host.classList.add('browser-view');
  const header = element('div', 'tabrow browser-header');
  const tabs = element('div', 'tabs browser-tabs');
  tabs.setAttribute('role', 'tablist');
  tabs.setAttribute('aria-label', app.tr('browserTabs'));
  const root = element('div', 'browser-panel');
  const form = element('form', 'panel-toolbar browser-address');
  const path = input(app.tr('browserAddress'));
  path.autocomplete = 'off';
  path.spellcheck = false;
  const address = element('label', 'tool-field browser-omnibox');
  address.append(icon('globe'), path);
  const home = element('div', 'browser-home');
  const search = element('form', 'browser-home-search');
  const query = input('', '', 'search');
  query.autocomplete = 'off';
  const find = element('button', 'icon-button');
  find.type = 'submit';
  find.setAttribute('aria-label', app.tr('search'));
  find.append(icon('search'));
  search.append(query, find);
  home.append(search);
  const native = element('div', 'browser-native');
  const stage = element('div', 'browser-stage');
  const image = element('img', 'preview-image browser-preview');
  stage.append(image);
  image.tabIndex = 0;
  image.setAttribute('aria-label', app.tr('browser'));
  const selection = app.storage(':browser-page:' + owner);
  let selected = localStorage.getItem(selection) ?? undefined;
  let placed: { id: string; stamp: string } | undefined;
  let placementFrame = 0;
  let lastTabs = '';
  let displayed: string | undefined;
  let reading = false;
  let opening = false;
  let closed = false;
  let cssWidth = 0;
  let cssHeight = 0;

  const activePage = () => sessionPages().find(page => page.id === selected);
  const mode = (page = activePage()) => !page || page.url === 'about:blank' ? 'home'
    : page.backend === 'embedded' && app.nativeBrowser ? 'native' : 'preview';
  function remember(id?: string): void {
    if (id !== selected) image.removeAttribute('src');
    selected = id;
    if (id) localStorage.setItem(selection, id); else localStorage.removeItem(selection);
  }
  function hideNative(): void {
    if (!placed) return;
    const id = placed.id;
    placed = undefined;
    void window.mokrew?.presentBrowser(id).catch(() => {});
  }
  function positionNative(): void {
    placementFrame = 0;
    const id = selected;
    if (closed || !id || !root.isConnected || native.hidden || document.hidden
      || document.querySelector('.management, dialog[open], #overlays .backdrop, #docks > .drop')) {
      hideNative();
      return;
    }
    const rectangle = native.getBoundingClientRect();
    const clip = host.getBoundingClientRect();
    const x = Math.max(rectangle.left, clip.left, 0);
    const y = Math.max(rectangle.top, clip.top, 0);
    const width = Math.min(rectangle.right, clip.right, innerWidth) - x;
    const height = Math.min(rectangle.bottom, clip.bottom, innerHeight) - y;
    if (width <= 1 || height <= 1) { hideNative(); return }
    const stamp = JSON.stringify([id, x, y, width, height, devicePixelRatio]);
    if (placed?.stamp === stamp) return;
    placed = { id, stamp };
    void window.mokrew?.presentBrowser(id, { x, y, width, height }).catch(() => { if (placed?.stamp === stamp) placed = undefined });
  }
  function schedulePosition(): void {
    if (app.nativeBrowser && !placementFrame && !closed) placementFrame = requestAnimationFrame(positionNative);
  }

  const screenshot = async () => {
    if (!root.isConnected || reading || !selected || closed || mode() !== 'preview') return;
    const id = selected;
    reading = true;
    try {
      const state = await api<{ width?: number; height?: number; url: string; title: string }>('browser.read', { id });
      if (id !== selected || closed) return;
      const reply = await api<{ base64: string }>('browser.screenshot', { id });
      if (id !== selected || closed) return;
      image.src = 'data:image/png;base64,' + reply.base64;
      image.alt = state.title || state.url;
      cssWidth = state.width ?? image.naturalWidth;
      cssHeight = state.height ?? image.naturalHeight;
      if (document.activeElement !== path) path.value = state.url === 'about:blank' ? '' : state.url;
    } catch (error) {
      if (id !== selected || closed) return;
      image.removeAttribute('src');
      image.alt = error instanceof Error ? error.message : String(error);
    } finally { reading = false }
  };
  const refresh = () => { void screenshot() };
  const selectedAction = (action: string, args: Record<string, unknown> = {}) => {
    const id = selected;
    if (id) app.act(async () => { await api(action, { id, ...args }); refresh() });
  };
  const navigate = (url: string) => {
    const id = selected;
    app.act(async () => {
      if (!id && opening) return;
      if (!id) opening = true;
      try {
        const page = await api<Page>(id ? 'browser.navigate' : 'browser.open', { id, url });
        if (closed) return;
        if (id === selected || page.id === selected) {
          remember(page.id);
          path.value = page.url === 'about:blank' ? '' : page.url;
          query.value = '';
        }
        await app.refresh();
        update();
      } finally { if (!id) opening = false }
    });
  };
  const add = button(app.tr('browserNewTab'), () => app.act(async () => {
    if (opening || add.disabled) return;
    opening = true;
    add.disabled = true;
    try {
      if (!sessionPages().length) await api('browser.open', { url: 'about:blank' });
      const page = await api<Page>('browser.open', { url: 'about:blank' });
      await app.refresh();
      if (closed) return;
      remember(page.id);
      update();
      path.focus();
    } finally { opening = add.disabled = false }
  }), 'plus', 'window-action browser-new-tab');
  const restore = button(app.tr('restore'), () => navigate(app.savedLocation(tab, 'browser') ?? 'about:blank'),
    'history', 'window-action browser-restore');
  restore.hidden = true;
  header.append(tabs, restore, add);
  tabs.addEventListener('wheel', event => {
    if (event.ctrlKey || event.metaKey || tabs.scrollWidth <= tabs.clientWidth || Math.abs(event.deltaX) >= Math.abs(event.deltaY)) return;
    event.preventDefault();
    tabs.scrollLeft += event.deltaY * (event.deltaMode === 1 ? 16 : event.deltaMode === 2 ? tabs.clientWidth : 1);
  }, { passive: false });

  const back = button(app.tr('browserBack'), () => selectedAction('browser.history', { direction: 'back' }), 'chevron-left');
  const forward = button(app.tr('browserForward'), () => selectedAction('browser.history', { direction: 'forward' }), 'chevron-right');
  const reload = button(app.tr('reload'), () => selectedAction('browser.reload'), 'refresh-cw');
  const tools = button(app.tr('browserPageActions'), event => {
    const id = selected;
    if (!id) return;
    const anchor = event.currentTarget as HTMLElement;
    app.popups.menu(anchor, [
      { label: app.tr('downloadLink'), icon: 'download', run: () => app.form(anchor, [{ id: 'url', label: app.tr('url') }], async values => {
        const asset = await api<{ id: string; name: string }>('browser.download', {
          id, url: values.url, workspace: tab.workspaceId,
        });
        await app.refresh();
        const link = element('a');
        const url = await app.objectUrl(asset.id);
        link.href = url; link.download = asset.name;
        link.click();
        setTimeout(() => URL.revokeObjectURL(url), 5000);
      }) },
      { label: app.tr('upload'), icon: 'upload', run: () => {
        const workspace = tab.workspaceId;
        const selector = input(app.tr('selector'), 'input[type=file]');
        openPathPicker(app, { kind: 'file', title: app.tr('pickerFile'), accept: app.tr('upload'), workspace,
          extra: field(app.tr('selector'), selector),
          confirm: ([path]) => api('browser.upload', { id, workspace, path, selector: selector.value }),
          accepted: refresh });
      } },
    ]);
  }, 'wrench');
  tools.setAttribute('aria-haspopup', 'menu');
  form.append(back, forward, reload, address, tools);

  function renderTabs(list: Page[]): void {
    const activeId = selected;
    const hadFocus = tabs.contains(document.activeElement);
    const entries: (Page | undefined)[] = list.length ? list : [undefined];
    tabs.replaceChildren(...entries.map((page, index) => {
      const id = page?.id;
      const active = id === activeId;
      const name = !page || page.url === 'about:blank' ? app.tr('browserEmptyTab') : page.title || page.url || app.tr('browserEmptyTab');
      const item = element('div', 'tab browser-tab');
      item.dataset.active = String(active);
      if (id) item.dataset.pageId = id;
      const tabButton = button(name, () => { remember(id); update() }, undefined, 'title');
      tabButton.title = page?.url && page.url !== 'about:blank' ? page.url : name;
      tabButton.setAttribute('role', 'tab');
      tabButton.setAttribute('aria-selected', String(active));
      tabButton.tabIndex = active ? 0 : -1;
      tabButton.replaceChildren(icon('globe'), element('span', 'browser-tab-name', name));
      tabButton.addEventListener('keydown', event => {
        const position = ({ ArrowLeft: index - 1, ArrowRight: index + 1, Home: 0, End: entries.length - 1 } as Record<string, number>)[event.key];
        if (position === undefined) return;
        event.preventDefault();
        remember(entries[(position + entries.length) % entries.length]?.id);
        update();
      });
      item.append(tabButton);
      if (page) item.append(button(app.tr('close'), () => app.act(async () => {
        await api('browser.close', { id });
        if (id === selected) remember(list[index + 1]?.id ?? list[index - 1]?.id);
        await app.refresh();
        update();
      }), 'x', 'tab-close'));
      return item;
    }));
    const current = tabs.querySelector<HTMLButtonElement>('[aria-selected="true"]');
    if (hadFocus) current?.focus({ preventScroll: true });
    current?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }

  const line = element('form', 'panel-toolbar browser-input');
  const text = input(app.tr('pageInput'));
  const send = element('button', 'flat-button', app.tr('send')); send.type = 'submit';
  line.append(text, send);
  line.addEventListener('submit', event => {
    event.preventDefault();
    const id = selected;
    if (id) app.act(async () => {
      await api('browser.type', { id, text: text.value });
      text.value = ''; refresh();
    });
  });
  form.addEventListener('submit', event => {
    event.preventDefault();
    navigate(addressUrl(path.value, app.searchEngine));
  });
  search.addEventListener('submit', event => {
    event.preventDefault();
    const text = query.value.trim();
    if (text) navigate(browserSearchUrl(app.searchEngine, text));
  });
  image.addEventListener('click', event => {
    const box = image.getBoundingClientRect();
    const x = (event.clientX - box.x) * (cssWidth || image.naturalWidth) / box.width;
    const y = (event.clientY - box.y) * (cssHeight || image.naturalHeight) / box.height;
    selectedAction('browser.click', { x, y });
  });
  image.addEventListener('wheel', event => {
    if (!selected) return;
    event.preventDefault();
    selectedAction('browser.scroll', { delta: event.deltaY });
  }, { passive: false });
  root.append(form, line, home, native, stage); host.append(root);

  const resize = app.nativeBrowser ? new ResizeObserver(schedulePosition) : undefined;
  const changes = app.nativeBrowser ? new MutationObserver(schedulePosition) : undefined;
  if (changes && resize) {
    resize.observe(host);
    resize.observe(native);
    changes.observe(document.body, { childList: true });
    for (const node of [document.querySelector('#overlays'), document.querySelector('#docks')]) {
      if (node) changes.observe(node, { childList: true });
    }
    window.addEventListener('resize', schedulePosition);
    document.addEventListener('scroll', schedulePosition, true);
    document.addEventListener('visibilitychange', schedulePosition);
  }
  function update(): void {
    if (closed) return;
    const list = sessionPages();
    const fallback = list.at(-1)?.id;
    if (selected !== fallback && !list.some(page => page.id === selected)) remember(fallback);
    const value = JSON.stringify([list, selected]);
    const page = list.find(entry => entry.id === selected);
    if (page && /^https?:/iu.test(page.url) && (page.backend === 'embedded' || page.backend === 'managed')) {
      app.rememberLocation(tab, 'browser', page.url);
    }
    const saved = app.savedLocation(tab, 'browser');
    restore.hidden = Boolean(page) || !saved;
    if (saved) restore.title = saved;
    const display = mode(page);
    const searchLabel = app.tr('browserSearchWith', { engine: browserSearchEngines[app.searchEngine].name });
    if (query.placeholder !== searchLabel) {
      query.placeholder = searchLabel;
      query.setAttribute('aria-label', searchLabel);
    }
    schedulePosition();
    if (value === lastTabs) return;
    lastTabs = value;
    renderTabs(list);
    home.hidden = display !== 'home';
    line.hidden = stage.hidden = display !== 'preview';
    native.hidden = display !== 'native';
    back.disabled = forward.disabled = reload.disabled = !page;
    tools.hidden = display === 'home';
    if (displayed !== selected || document.activeElement !== path) {
      path.value = page?.url === 'about:blank' ? '' : page?.url ?? '';
    }
    displayed = selected;
    refresh();
  }
  const tick = window.setInterval(refresh, 1100);
  update();
  return {
    key: '', header, update,
    selectPage: id => app.act(async () => {
      if (!sessionPages().some(page => page.id === id)) await app.refresh();
      if (closed) return;
      if (!sessionPages().some(page => page.id === id)) throw new Error(app.tr('resourceUnavailable'));
      remember(id); update();
    }),
    dispose: () => {
      closed = true;
      clearInterval(tick);
      cancelAnimationFrame(placementFrame);
      hideNative();
      resize?.disconnect(); changes?.disconnect();
      window.removeEventListener('resize', schedulePosition);
      document.removeEventListener('scroll', schedulePosition, true);
      document.removeEventListener('visibilitychange', schedulePosition);
    },
  };
}
