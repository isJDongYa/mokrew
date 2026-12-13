import type { Tab } from '@mokrew/workbench/workbench';
import { button, element } from './dom.js';
import { mountDocumentPages } from './document-pages.js';
import { officeLabel } from './office-ribbon.js';
import type { Caption, Fields } from './office-ribbon.js';
import type { Workbench } from './web.js';
import { wordPageWindow } from './word-page-window.js';
import { wordSourceOffset } from './word/render/word-paragraph-flow.js';

type PairMode = 'primary' | 'secondary' | 'both' | 'split' | 'compare';
type Asset = { mime: string; base64: string };
type Caret = { paragraph: string; offset: number };
type Position = { top: number; left: number };
type Comparison = {
  left: Tab;
  right: Tab;
  linked: boolean;
  positions: Map<Tab,Position>;
  caret?: Caret;
};
// Only currently open tabs participate. A comparison never reopens a file from disk.
const comparisons = new WeakMap<Tab,Comparison>();
const position = (view: HTMLElement) => ({ top:view.scrollTop, left:view.scrollLeft });
const restore = (view: HTMLElement, at?: Position) => {
  if (at) view.scrollTo({ ...at, behavior:'instant' });
};

export function createWordPairedView(app: Workbench, center: HTMLElement, primary: HTMLElement, key: string, tab: Tab, handlers: {
  render: (viewport: HTMLElement, other?: Fields) => HTMLElement[];
  readOther: (other: Tab, signal: AbortSignal) => Promise<Fields>;
  readAsset: (resource: string, signal: AbortSignal, other?: Tab) => Promise<Asset>;
  available: () => boolean;
  place: (paragraph: string, offset: number) => void;
  prepare: () => Promise<void>;
  changed: () => void;
}) {
  const local = (caption: Caption) => officeLabel(app,caption);
  const section = element('section','word-paired-view');
  const tools = element('div','word-paired-toolbar office-page-tools');
  const label = element('span','word-paired-label');
  const controls = element('div','word-paired-controls');
  const viewport = element('div','document-body word-paired-body');
  viewport.setAttribute('role','document');
  viewport.dataset.wordSecondary = '';
  const activate = button(local(['切换窗口','Switch window']),()=>swap(),'arrow-left-right');
  const dismiss = button(local(['关闭第二视图','Close second view']),close,'x');
  tools.append(activate,label,controls,dismiss);
  section.append(tools,viewport);
  section.hidden = true;
  const divider = element('div','word-split-bar');
  divider.hidden = true;
  divider.tabIndex = 0;
  divider.setAttribute('role','separator');
  divider.setAttribute('aria-label',local(['调整拆分窗口高度','Resize split panes']));
  divider.setAttribute('aria-orientation','horizontal');
  divider.setAttribute('aria-valuemin','20');
  divider.setAttribute('aria-valuemax','80');
  center.append(divider,section);

  const peers = () => app.openDocumentTabs().filter(t => t.resource !== tab.resource && /\.docx$/iu.test(t.name));
  let pair = comparisons.get(tab);
  const peer = () => pair && (pair.left===tab ? pair.right : pair.left);
  function forget(comparison?: Comparison) {
    if (!comparison) return;
    comparisons.delete(comparison.left);
    comparisons.delete(comparison.right);
  }
  if (pair && !peers().includes(peer()!)) { forget(pair); pair = undefined }
  let enabled = !!pair || localStorage.getItem(key + ':enabled') === 'true';
  const saved = localStorage.getItem(key + ':layout');
  let layout: PairMode = pair ? 'compare' : enabled && (saved === 'secondary' || saved === 'both') ? saved : 'primary';
  let applied: PairMode = 'primary';
  let request: AbortController | undefined;
  let mounted = false;
  let primaryScroll = 0;
  let secondaryScroll = Number(localStorage.getItem(key+':scroll')) || 0;
  let frame = 0;
  let ready = 0;
  let stopped = false;
  let reversed = pair?.right === tab;
  let ratio = 50;
  let drag: { id: number; initial: number } | undefined;
  let restoring = !!pair;
  const active = () => layout !== 'primary' && handlers.available();
  const dual = () => layout === 'split' || layout === 'compare';
  const align = () => {
    center.toggleAttribute('data-word-paired-reverse',dual() && reversed);
    center.style.setProperty('--word-split-height',ratio+'%');
    divider.setAttribute('aria-valuenow',String(ratio));
  };
  function resize(next: number) {
    ratio = Math.round(Math.max(20,Math.min(80,next)));
    align();
  }
  divider.addEventListener('pointerdown',event=>{
    if (event.button!==0 || drag) return;
    event.preventDefault();
    divider.focus({preventScroll:true});
    drag={id:event.pointerId,initial:ratio};
    divider.setPointerCapture(event.pointerId);
  });
  divider.addEventListener('pointermove',event=>{
    if (drag?.id===event.pointerId) resize(100*(event.clientY-center.getBoundingClientRect().top)/Math.max(1,center.clientHeight));
  });
  function finish(cancel=false) {
    if (!drag) return;
    if (cancel) resize(drag.initial);
    if (divider.hasPointerCapture(drag.id)) divider.releasePointerCapture(drag.id);
    drag=undefined;
  }
  divider.addEventListener('pointerup',()=>finish());
  divider.addEventListener('lostpointercapture',()=>finish());
  divider.addEventListener('pointercancel',()=>finish(true));
  divider.addEventListener('keydown',event=>{
    if (event.key==='Escape' && drag) finish(true);
    else if (event.key==='ArrowUp' || event.key==='ArrowDown') resize(ratio+(event.key==='ArrowUp'?-5:5));
    else return;
    event.preventDefault();
    event.stopPropagation();
  });

  // Only the active side owns the editor, document commands and native history.
  function swap(caret?: Caret) {
    if (!dual()) return;
    const before = layout;
    const other = peer();
    app.act(async()=>{
      await handlers.prepare();
      if (stopped || before!==layout || other!==peer()) return;
      if (pair && other) {
        if (!peers().includes(other)) { close(); return }
        pair.positions.set(tab,position(primary));
        pair.positions.set(other,position(viewport));
        pair.caret=caret;
        app.open(other);
        return;
      }
      const current = position(primary), target = position(viewport);
      reversed=!reversed;
      align();
      restore(viewport,current);
      restore(primary,target);
      secondaryScroll=viewport.scrollTop;
      if (caret) handlers.place(caret.paragraph,caret.offset);
      else primary.focus({preventScroll:true});
      handlers.changed();
    });
  }
  viewport.addEventListener('click',event=>{
    if (!dual() || !(event.target instanceof Element) || event.target.closest('button,input,select,a,textarea')) return;
    const p = event.target.closest<HTMLElement>('p[data-paragraph]');
    const range = document.caretRangeFromPoint(event.clientX,event.clientY);
    swap(p?.dataset.paragraph && range && p.contains(range.startContainer)
      ? {paragraph:p.dataset.paragraph,offset:wordSourceOffset(p,{node:range.startContainer,offset:range.startOffset})} : undefined);
  });
  const mirrored = new WeakMap<HTMLElement,number>();
  function follow(from: HTMLElement, to: HTMLElement) {
    if (!pair?.linked || restoring || !mounted || !from.clientHeight || !to.clientHeight) return;
    const expected = mirrored.get(from);
    mirrored.delete(from);
    if (expected!==undefined && Math.abs(expected-from.scrollTop)<1) return;
    const progress = from.scrollTop/Math.max(1,from.scrollHeight-from.clientHeight);
    const next = progress*(to.scrollHeight-to.clientHeight);
    if (Math.abs(to.scrollTop-next)<1) return;
    to.scrollTop=next;
    mirrored.set(to,to.scrollTop);
  }
  const onPrimary = () => follow(primary,viewport);
  primary.addEventListener('scroll',onPrimary,{passive:true});
  viewport.addEventListener('scroll',() => {
    if (section.hidden || !viewport.clientHeight || !mounted) return;
    secondaryScroll=viewport.scrollTop;
    if (!dual()) localStorage.setItem(key+':scroll',String(secondaryScroll));
    follow(viewport,primary);
  },{passive:true});

  function refresh() {
    if (!enabled || !active()) return;
    request?.abort();
    const controller = new AbortController();
    const {signal} = controller;
    request = controller;
    const other = peer();
    const target = other ? pair?.positions.get(other) : undefined;
    viewport.replaceChildren();
    controls.replaceChildren();
    label.textContent = other?.name ?? local(['第二视图','Second view']);
    label.title = other?.path ?? label.textContent;
    viewport.setAttribute('aria-label',label.textContent);
    activate.hidden = !dual();
    const mount = (source?: Fields) => {
      if (signal.aborted) return;
      const pages = handlers.render(viewport,source);
      const page = dual() ? 1 : Math.max(1, Number(localStorage.getItem(key+':page')) || 1);
      const papers = pages.map(paper => ({ width:parseFloat(paper.style.inlineSize), height:parseFloat(paper.style.minBlockSize), label:paper.dataset.pageLabel }));
      let stream: ReturnType<typeof wordPageWindow> | undefined;
      mountDocumentPages(app,viewport,controls,pages,{
        initial:page,signal,modeKey:key+(dual()?':pane-mode':':page-mode'),papers,
        select(index) {
          if (!dual()) localStorage.setItem(key+':page',String(index));
          stream?.select(index);
          section.dataset.wordSecondaryPage = String(index);
        },
      });
      stream = wordPageWindow(pages,viewport,undefined,(resource,abort)=>handlers.readAsset(resource,abort,other),app.tr('retryDocumentPage'),signal);
      stream.select(Number(section.dataset.wordSecondaryPage) || 1);
      const top = secondaryScroll;
      mounted = true;
      cancelAnimationFrame(ready);
      ready = requestAnimationFrame(() => {
        if (signal.aborted || section.hidden) return;
        if (target) restore(viewport,target);
        else if (top) viewport.scrollTop=top;
        if (pair && restoring) {
          restore(primary,pair.positions.get(tab));
          const caret=pair.caret;
          pair.caret=undefined;
          if (caret) handlers.place(caret.paragraph,caret.offset);
          restoring=false;
        }
        if (pair?.linked) onPrimary();
      });
    };
    if (!other) mount();
    else app.act(async()=>{
      try { mount(await handlers.readOther(other,signal)) }
      catch (error) {
        if (!signal.aborted) { close(); throw error }
      }
    });
  }
  function visibility(remember = true) {
    const shown = active() ? layout : 'primary';
    if (applied === shown) { if (shown !== 'primary' && !mounted) refresh(); return }
    applied = shown;
    if (remember) {
      if (!primary.hidden && primary.clientHeight > 0) primaryScroll = primary.scrollTop;
      if (!section.hidden && viewport.clientHeight > 0 && !dual()) secondaryScroll = viewport.scrollTop;
    }
    center.dataset.wordPairedLayout = shown;
    primary.hidden = shown === 'secondary';
    section.hidden = shown === 'primary';
    divider.hidden = shown !== 'split';
    align();
    if (!section.hidden && !mounted) refresh();
    cancelAnimationFrame(frame);
    if (shown!=='compare') frame = requestAnimationFrame(() => {
      if (!primary.hidden) primary.scrollTop = primaryScroll;
      if (!section.hidden) viewport.scrollTop = secondaryScroll;
    });
  }
  function set(mode: PairMode) {
    if (dual() || mode==='split' || mode==='compare') {
      request?.abort();
      mounted=false;
      if (mode!=='compare') { forget(pair); pair=undefined }
      if (mode!=='split') reversed=false;
      secondaryScroll=0;
      restoring=false;
    }
    if (mode !== 'primary') enabled = true;
    layout = mode;
    localStorage.setItem(key+':enabled',String(enabled && !dual()));
    localStorage.setItem(key+':layout',dual() ? 'primary' : layout);
    visibility();
    handlers.changed();
  }
  function close() {
    const at=position(primary);
    const wasDual=dual();
    enabled = false;
    set('primary');
    request?.abort();
    mounted = false;
    viewport.replaceChildren();
    controls.replaceChildren();
    localStorage.removeItem(key+':scroll');
    secondaryScroll = 0;
    if (wasDual) { restore(primary,at); primary.focus({preventScroll:true}) }
  }
  function split() {
    if (layout==='split') { close(); return }
    reversed=true;
    set('split');
  }
  function compare(anchor: HTMLElement) {
    if (pair) { close(); return }
    const others=peers();
    const start=(other:Tab)=>{
      if (!peers().includes(other)) return;
      forget(comparisons.get(other));
      pair={left:tab,right:other,positions:new Map(),linked:false};
      comparisons.set(tab,pair);
      comparisons.set(other,pair);
      set('compare');
    };
    if (others.length===1) start(others[0]!);
    else if (others.length) app.popups.menu(anchor,others.map(other=>({label:other.path??other.name,run:()=>start(other)})));
  }
  function sync() {
    if (!pair) return;
    pair.linked=!pair.linked;
    mirrored.delete(primary);
    mirrored.delete(viewport);
    if (pair.linked) onPrimary();
    handlers.changed();
  }
  function open(anchor: HTMLElement) {
    app.popups.menu(anchor, [
      { label: local(['原视图','Primary view']), icon: layout === 'primary' ? 'check' : 'panel-left', run: () => set('primary') },
      { label: local([enabled ? '第二视图' : '打开第二视图', enabled ? 'Second view' : 'Open second view']),
        icon: layout === 'secondary' ? 'check' : 'panel-right', run: () => set('secondary') },
      { label: local(['并排查看','View side by side']), icon: layout === 'both' ? 'check' : 'columns-2', run: () => set('both') },
      { label: local(['拆分窗口','Split window']), icon: layout==='split'?'check':'panels-top-left',run:split },
      { label: local(['并排比较','Compare side by side']), icon: pair?'check':'columns-2', disabled:!peers().length,run:()=>compare(anchor) },
      { label: local(['同步滚动','Synchronous scrolling']), icon: pair?.linked?'check':'arrow-down-up',disabled:!pair,run:sync },
      ...(enabled ? [{label:local(['关闭第二视图','Close second view']), icon:'x', separated:true, run:close}] : []),
    ]);
  }
  let otherCount=peers().length;
  return {
    open,split,compare,sync,swap,
    splitting:()=>layout==='split',
    comparing:()=>!!pair,
    linked:()=>!!pair?.linked,
    canCompare:()=>peers().length>0,
    paired: () => enabled,
    checkTabs() {
      const others=peers();
      if (otherCount!==others.length) { otherCount=others.length; handlers.changed() }
      if (pair && !others.includes(peer()!)) close();
    },
    rebuild() {
      if (mounted && pair && peer()) pair.positions.set(peer()!,position(viewport));
      request?.abort();
      mounted=false;
      visibility(false);
    },
    stop() {
      if (pair && peer() && mounted && primary.isConnected && primary.clientHeight) {
        pair.positions.set(tab,position(primary));
        pair.positions.set(peer()!,position(viewport));
      }
      stopped=true;
      primary.removeEventListener('scroll',onPrimary);
      cancelAnimationFrame(ready);
      cancelAnimationFrame(frame);
      request?.abort();
    },
    button() {
      return button(local(['文档视图','Document views']),event => open(event.currentTarget as HTMLElement),'columns-2');
    },
  };
}
