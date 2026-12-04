import { button, element } from './dom.js';
import { mountDocumentPages } from './document-pages.js';
import { officeLabel } from './office-ribbon.js';
import type { Caption } from './office-ribbon.js';
import type { Workbench } from './web.js';
import { wordPageWindow } from './word-page-window.js';

type PairMode = 'primary' | 'secondary' | 'both';
type Asset = { mime: string; base64: string };

export function createWordPairedView(app: Workbench, center: HTMLElement, primary: HTMLElement, key: string, handlers: {
  render: (viewport: HTMLElement) => HTMLElement[];
  readAsset: (resource: string, signal: AbortSignal) => Promise<Asset>;
  available: () => boolean;
  changed: () => void;
}) {
  const local = (caption: Caption) => officeLabel(app,caption);
  const section = element('section','word-paired-view');
  const tools = element('div','word-paired-toolbar office-page-tools');
  const label = element('span','word-paired-label',local(['第二视图','Second view']));
  const controls = element('div','word-paired-controls');
  const viewport = element('div','document-body word-paired-body');
  viewport.setAttribute('role','document');
  viewport.setAttribute('aria-label',local(['第二视图','Second view']));
  viewport.dataset.wordSecondary = '';
  tools.append(label,controls);
  section.append(tools,viewport);
  section.hidden = true;
  center.append(section);

  let enabled = localStorage.getItem(key + ':enabled') === 'true';
  const saved = localStorage.getItem(key + ':layout');
  let layout: PairMode = enabled && (saved === 'secondary' || saved === 'both') ? saved : 'primary';
  let applied: PairMode = 'primary';
  let request: AbortController | undefined;
  let mounted = false;
  let primaryScroll = 0;
  let secondaryScroll = Number(localStorage.getItem(key+':scroll')) || 0;
  let frame = 0;

  const active = () => layout !== 'primary' && handlers.available();
  function refresh(): void {
    if (!enabled || !active()) return;
    request?.abort();
    const controller = new AbortController();
    request = controller;
    viewport.replaceChildren();
    controls.replaceChildren();
    const pages = handlers.render(viewport);
    const page = Math.max(1, Number(localStorage.getItem(key+':page')) || 1);
    const papers = pages.map(paper => ({ width:parseFloat(paper.style.inlineSize), height:parseFloat(paper.style.minBlockSize), label:paper.dataset.pageLabel }));
    let stream: ReturnType<typeof wordPageWindow> | undefined;
    mountDocumentPages(app,viewport,controls,pages,{
      initial:page, signal:controller.signal, modeKey:key+':page-mode', papers,
      select(index) {
        localStorage.setItem(key+':page',String(index));
        stream?.select(index);
        section.dataset.wordSecondaryPage = String(index);
      },
    });
    stream = wordPageWindow(pages,viewport,undefined,handlers.readAsset,app.tr('retryDocumentPage'),controller.signal);
    stream.select(Number(section.dataset.wordSecondaryPage) || 1);
    mounted = true;
    if (secondaryScroll) {
      const saved = secondaryScroll;
      frame = requestAnimationFrame(() => { if (!controller.signal.aborted && !section.hidden) viewport.scrollTop = saved });
    }
  }
  function visibility(remember = true): void {
    const shown = active() ? layout : 'primary';
    if (applied === shown) { if (shown !== 'primary' && !mounted) refresh(); return }
    applied = shown;
    if (remember) {
      if (!primary.hidden && primary.clientHeight > 0) primaryScroll = primary.scrollTop;
      if (!section.hidden && viewport.clientHeight > 0) secondaryScroll = viewport.scrollTop;
    }
    center.dataset.wordPairedLayout = shown;
    primary.hidden = shown === 'secondary';
    section.hidden = shown === 'primary';
    if (!section.hidden && !mounted) refresh();
    cancelAnimationFrame(frame);
    frame = requestAnimationFrame(() => {
      if (!primary.hidden) primary.scrollTop = primaryScroll;
      if (!section.hidden) viewport.scrollTop = secondaryScroll;
    });
  }
  function set(mode: PairMode): void {
    if (mode !== 'primary') enabled = true;
    layout = mode;
    localStorage.setItem(key+':enabled',String(enabled));
    localStorage.setItem(key+':layout', layout);
    visibility();
    handlers.changed();
  }
  function close(): void {
    enabled = false;
    set('primary');
    request?.abort();
    mounted = false;
    viewport.replaceChildren();
    controls.replaceChildren();
    localStorage.removeItem(key+':scroll');
    secondaryScroll = 0;
  }
  function open(anchor: HTMLElement): void {
    app.popups.menu(anchor, [
      { label: local(['原视图','Primary view']), icon: layout === 'primary' ? 'check' : 'panel-left', run: () => set('primary') },
      { label: local([enabled ? '第二视图' : '打开第二视图', enabled ? 'Second view' : 'Open second view']),
        icon: layout === 'secondary' ? 'check' : 'panel-right', run: () => set('secondary') },
      { label: local(['并排查看','View side by side']), icon: layout === 'both' ? 'check' : 'columns-2', run: () => set('both') },
      ...(enabled ? [{label:local(['关闭第二视图','Close second view']), icon:'x', separated:true, run:close}] : []),
    ]);
  }
  viewport.addEventListener('scroll',() => {
    if (section.hidden || !viewport.clientHeight) return;
    secondaryScroll=viewport.scrollTop;
    localStorage.setItem(key+':scroll',String(secondaryScroll));
  },{passive:true});

  return {
    open,
    paired: () => enabled,
    rebuild() {
      request?.abort();
      mounted=false;
      visibility(false);
      if (!section.hidden && !mounted) refresh();
    },
    stop() {
      cancelAnimationFrame(frame);
      request?.abort();
    },
    button() {
      return button(local(['文档视图','Document views']),event => open(event.currentTarget as HTMLElement),'columns-2');
    },
  };
}
