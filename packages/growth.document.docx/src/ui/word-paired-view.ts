import type { Tab } from '@mokrew/workbench/workbench';
import { button, element } from '@mokrew/workbench/ui/elements';
import { mountWordPages } from './word-pages.js';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import type { WordSettingsDraft, WordSettingsSwitch } from './word-settings.js';
import { wordPageWindow } from './word-page-window.js';
import { wordSourceOffset } from './word/render/word-paragraph-flow.js';

type PairMode = 'primary' | 'secondary' | 'both' | 'split' | 'compare';
type Asset = { mime: string; base64: string };
type Caret = { paragraph: string; offset: number };
type Pages = ReturnType<typeof mountWordPages>;
type Position = { top: number; left: number; anchor?: ReturnType<Pages['location']> };
type Comparison = {
  left: Tab;
  right: Tab;
  linked: boolean;
  positions: Map<Tab,Position>;
  caret?: Caret;
  paragraphDrafts?: Map<Tab,{target:string;draft:WordSettingsDraft}>;
};
// Only currently open tabs participate. A comparison never reopens a file from disk.
const comparisons = new WeakMap<Tab,Comparison>();
export function createWordPairedView(app: Workbench, center: HTMLElement, primary: HTMLElement, key: string, tab: Tab, handlers: {
  render: (viewport: HTMLElement, other?: Fields) => HTMLElement[];
  mountWebSplit: (viewport: HTMLElement, signal: AbortSignal) => boolean;
  readOther: (other: Tab, signal: AbortSignal) => Promise<Fields>;
  readAsset: (resource: string, signal: AbortSignal, other?: Tab) => Promise<Asset>;
  available: () => boolean;
  place: (paragraph: string, offset: number) => void;
  prepare: () => Promise<void>;
  paragraphTarget: () => string | undefined;
  history: (direction:'undo'|'redo')=>void;
  editableText:(id:string)=>string|undefined;
  replaceText:(id:string,before:string,after:string)=>Promise<void>;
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
  const stale = () => local(['原文档窗口已关闭或编辑目标已更改，请重新打开段落设置。',
    'The original window closed or the selection changed. Reopen Paragraph settings.']);
  function forget(comparison?: Comparison) {
    if (!comparison) return;
    if (comparison.paragraphDrafts?.size) {
      comparison.paragraphDrafts.clear();
      app.alert(stale());
    }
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
  // Switching sides exchanges two renderers whose paper scales can differ.
  // Save an address in the document, then place it in the receiving renderer.
  let primaryPages: Pages | undefined;
  let secondaryPages: Pages | undefined;
  const pager = (view: HTMLElement) => view === primary ? primaryPages : view === viewport ? secondaryPages : undefined;
  const position = (view: HTMLElement): Position => ({
    left: view.scrollLeft, top: view.scrollTop, anchor: pager(view)?.location(),
  });
  function restore(view: HTMLElement, at?: Position) {
    if (!at) return;
    const pages = pager(view);
    if (at.anchor && pages) {
      view.scrollLeft = at.left;
      pages.restoreLocation(at.anchor);
    } else view.scrollTo({ top:at.top, left:at.left, behavior:'instant' });
  }
  let frame = 0;
  let ready = 0;
  let stopped = false;
  let reversed = pair?.right === tab;
  let ratio = 50;
  let splitAxis:'horizontal'|'vertical'='horizontal';
  const vertical=()=>layout==='compare'||splitAxis==='vertical';
  let drag: { id: number; initial: number } | undefined;
  let restoring = !!pair;
  const active = () => layout !== 'primary' && handlers.available();
  const dual = () => layout === 'split' || layout === 'compare';
  const align = () => {
    center.toggleAttribute('data-word-paired-reverse',dual() && reversed);
    center.style.setProperty('--word-split-height',ratio+'%');
    if (dual() && applied!=='primary') center.dataset.wordSplitAxis=vertical()?'vertical':'horizontal';
    else delete center.dataset.wordSplitAxis;
    divider.setAttribute('aria-orientation',vertical()?'vertical':'horizontal');
    divider.setAttribute('aria-label',local(vertical()?['调整窗格宽度','Resize pane widths']:['调整拆分窗口高度','Resize split panes']));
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
    if (drag?.id!==event.pointerId) return;
    const rect=center.getBoundingClientRect();
    resize(100*(vertical()?(event.clientX-rect.left)/Math.max(1,rect.width):(event.clientY-rect.top)/Math.max(1,rect.height)));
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
  divider.addEventListener('dblclick',()=>resize(50));
  divider.addEventListener('keydown',event=>{
    if (event.key==='Escape' && drag) finish(true);
    else if (event.key===(vertical()?'ArrowLeft':'ArrowUp')) resize(ratio-5);
    else if (event.key===(vertical()?'ArrowRight':'ArrowDown')) resize(ratio+5);
    else if (event.key==='Home'||event.key==='End') resize(event.key==='Home'?20:80);
    else return;
    event.preventDefault();
    event.stopPropagation();
  });

  // Only the active side owns the editor, document commands and native history.
  function swap(caret?: Caret, suspend?:()=>boolean) {
    if (!dual()) {
      if(app.wordWindows.length>1)activateWindow('next');
      return;
    }
    const before = layout;
    const other = peer();
    app.act(async()=>{
      await handlers.prepare();
      if (stopped || before!==layout || other!==peer()) return;
      if (pair && other) {
        if (!peers().includes(other)) { close(); return }
        if (suspend && !suspend()) return;
        pair.positions.set(tab,position(primary));
        pair.positions.set(other,position(viewport));
        pair.caret=caret;
        app.open(other);
        return;
      }
      // A quick handoff can precede the pending mount/resize frame. The
      // active pane now owns its scroll position, so do not replay that frame.
      cancelAnimationFrame(frame);
      cancelAnimationFrame(ready);
      const current = position(primary), target = position(viewport);
      reversed=!reversed;
      align();
      restore(viewport,current);
      restore(primary,target);
      primaryScroll=primary.scrollTop;
      secondaryScroll=viewport.scrollTop;
      if (caret) handlers.place(caret.paragraph,caret.offset);
      else primary.focus({preventScroll:true});
      handlers.changed();
    });
  }
  // Remount from plain draft data only. An old panel's dispatch function belongs to a disposed editor.
  let resumeParagraph: ((draft:WordSettingsDraft)=>void) | undefined;
  function paragraphSettings(open:(owner:HTMLElement,windows?:WordSettingsSwitch)=>void, enabled:boolean) {
    const launch = (owner:HTMLElement, resume?:WordSettingsDraft) => {
      const active = pair;
      const target = active && handlers.paragraphTarget();
      if (!active || !target) {
        if (resume) app.alert(stale());
        else open(owner);
        return;
      }
      open(owner,{
        resume,
        validate:()=>{
          if (stopped || pair!==active || comparisons.get(tab)!==active || handlers.paragraphTarget()!==target) throw new Error(stale());
        },
        switchWindow:take=>swap(undefined,()=>{
          const draft=take();
          if (!draft) return false;
          (active.paragraphDrafts ??= new Map()).set(tab,{target,draft});
          return true;
        }),
      });
    };
    resumeParagraph = enabled ? draft=>launch(primary,draft) : undefined;
    return (owner:HTMLElement)=>launch(owner);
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

  function refresh(previous?: Position) {
    if (!enabled || !active()) return;
    request?.abort();
    const controller = new AbortController();
    const {signal} = controller;
    request = controller;
    const other = peer();
    const target = other ? pair?.positions.get(other) : undefined;
    secondaryPages = undefined;
    viewport.replaceChildren();
    controls.replaceChildren();
    label.textContent = other?.name ?? local(['第二视图','Second view']);
    label.title = other?.path ?? label.textContent;
    viewport.setAttribute('aria-label',label.textContent);
    activate.hidden = !dual();
    const mount = (source?: Fields) => {
      if (signal.aborted) return;
      if (layout==='split' && handlers.mountWebSplit(viewport,signal)) {
        section.dataset.wordSecondaryPage = '1';
      } else {
        const pages = handlers.render(viewport,source);
        const page = dual() ? 1 : Math.max(1, Number(localStorage.getItem(key+':page')) || 1);
        const papers = pages.map(paper => ({ width:parseFloat(paper.style.inlineSize), height:parseFloat(paper.style.minBlockSize), label:paper.dataset.pageLabel }));
        let stream: ReturnType<typeof wordPageWindow> | undefined;
        secondaryPages = mountWordPages(app,viewport,controls,pages,{
          initial:page,signal,modeKey:key+(dual()?':pane-mode':':page-mode'),papers,
          select(index) {
            if (!dual()) localStorage.setItem(key+':page',String(index));
            stream?.select(index);
            section.dataset.wordSecondaryPage = String(index);
          },
        });
        stream = wordPageWindow(pages,viewport,undefined,(resource,abort)=>handlers.readAsset(resource,abort,other),app.tr('retryDocumentPage'),signal);
        stream.select(Number(section.dataset.wordSecondaryPage) || 1);
      }
      // Page mounting initially scrolls to its first page. Restore before
      // enabling the scroll listener so an immediate second edit cannot
      // adopt that transient location as the inactive pane's position.
      const top = secondaryScroll;
      if (layout==='split') viewport.scrollTop=top;
      mounted = true;
      cancelAnimationFrame(ready);
      // A second update can rebuild this pane before the first frame runs.
      // Install its page address immediately so that the next capture is valid.
      if (previous && !other) {
        restore(viewport, previous);
        secondaryScroll = viewport.scrollTop;
        return;
      }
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
          const pending = pair.paragraphDrafts?.get(tab);
          if (pending) {
            pair.paragraphDrafts?.delete(tab);
            if (resumeParagraph && handlers.paragraphTarget()===pending.target) resumeParagraph(pending.draft);
            else app.alert(stale());
          }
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
    divider.hidden = shown !== 'split' && shown !== 'compare';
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
    secondaryPages = undefined;
    if (wasDual) {
      cancelAnimationFrame(frame);
      restore(primary,at);
      primary.focus({preventScroll:true});
    }
  }
  function splitAs(axis:'horizontal'|'vertical') {
    finish();
    splitAxis=axis;
    ratio=50;
    if (layout==='split') {
      align();
      handlers.changed();
      return;
    }
    reversed=true;
    set('split');
  }
  function split() {
    if (layout==='split') { close(); return }
    splitAs('horizontal');
  }
  function splitCommands() {
    return [
      {label:local(['水平拆分','Split horizontally']),icon:'rows-2',checked:layout==='split'&&!vertical(),run:()=>splitAs('horizontal')},
      {label:local(['垂直拆分','Split vertically']),icon:'columns-2',checked:layout==='split'&&vertical(),run:()=>splitAs('vertical')},
      {label:local(['取消拆分','Remove split']),separated:true,disabled:layout!=='split',run:close},
    ];
  }
  function splitOptions(anchor:HTMLElement) {
    app.popups.menu(anchor,splitCommands());
  }
  function compare(anchor?: HTMLElement) {
    if (pair) { close(); return }
    const others=peers();
    const start=(other:Tab)=>{
      if (!peers().includes(other)) return;
      forget(comparisons.get(other));
      ratio=50;
      pair={left:tab,right:other,positions:new Map(),linked:false};
      comparisons.set(tab,pair);
      comparisons.set(other,pair);
      set('compare');
    };
    if (anchor && others.length===1) start(others[0]!);
    else if (others.length) {
      // A native command has no ribbon anchor. Place its chooser within the
      // current document, even while the corresponding ribbon tab is hidden.
      const bounds=center.getBoundingClientRect();
      const target=anchor??new DOMRect(bounds.left+bounds.width/2,bounds.top,0,0);
      const labels=others.map(other=>other.name);
      app.popups.menu(target,others.map(other=>({
        label:labels.indexOf(other.name)===labels.lastIndexOf(other.name)?other.name:other.localFile??other.path??other.name,
        run:()=>start(other),
      })));
    }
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
  type ChildView={
    child:Window; frame:string; body:HTMLElement; controller?:AbortController; other?:Tab; zoom:number;
    heading: HTMLElement; composing: boolean;
  };
  let detached:ChildView|undefined;
  // A submitted child edit belongs to this document even if the child closes.
  // Never refresh from an intermediate revision while the next input still
  // references the text of the previous keystroke.
  let writing: Promise<void> | undefined;
  async function flushWindow() {
    while (writing) await writing;
    if (detached?.composing) throw new Error(local(['请先完成第二窗口中的输入。', 'Finish composing in the second window first.']));
  }
  // The native window owns its DOM and caret. Its edits use the main document's
  // command queue and history, never a second document model or a file write.
  function childCaret(body:HTMLElement) {
    const doc=body.ownerDocument;
    const selection=doc.getSelection();
    if (!selection?.rangeCount || !body.contains(selection.focusNode)) return;
    const range=selection.getRangeAt(0);
    const start=range.startContainer;
    const block=(start.nodeType===1?start as HTMLElement:start.parentElement)?.closest<HTMLElement>('[data-word-child-editor]');
    if (!block?.dataset.paragraph || !block.contains(range.endContainer)) return;
    const prefix=doc.createRange();
    prefix.selectNodeContents(block);
    prefix.setEnd(start,range.startOffset);
    return {paragraph:block.dataset.paragraph,offset:prefix.toString().length,length:range.toString().length};
  }
  function restoreChildCaret(body:HTMLElement,caret:ReturnType<typeof childCaret>){
    if (!caret) return;
    const p=body.querySelector<HTMLElement>('[data-word-child-editor][data-paragraph="'+CSS.escape(caret.paragraph)+'"]');
    if (!p) return;
    const doc=body.ownerDocument;
    const point=(offset:number):[Node,number]=>{
      const texts=doc.createTreeWalker(p,4);
      while(texts.nextNode()) {
        const node=texts.currentNode as Text;
        if(offset<=node.length)return [node,offset];
        offset-=node.length;
      }
      return [p,p.childNodes.length];
    };
    p.focus({preventScroll:true});
    doc.getSelection()?.setBaseAndExtent(...point(caret.offset),...point(caret.offset+caret.length));
  }
  function prepareChildText(state:ChildView,signal:AbortSignal) {
    if (state.other) return;
    for(const block of state.body.querySelectorAll<HTMLElement>('p[data-paragraph]')) {
      const id=block.dataset.paragraph!;
      let current=handlers.editableText(id);
      // Read-only fallback for a split paragraph or an object-bearing run. A
      // double click there routes to the full editor with its inline handlers.
      if(current===undefined || block.textContent!==current || block.hasAttribute('data-word-fragment-start')
          || block.closest('.word-page-story,.word-page-notes,[data-word-repeated-header]') ||
          block.querySelector('a,button,input,img,br,[data-word-inline-length]')) continue;
      block.dataset.wordChildEditor='';
      block.contentEditable='plaintext-only';
      const commit=()=>{
        const after=block.textContent??'';
        if (signal.aborted || state.composing || current===after || current===undefined) return;
        const before=current;
        current=after;
        const task = (writing ?? Promise.resolve()).then(() => handlers.replaceText(id, before, after)).finally(() => {
          if (writing !== task) return;
          writing = undefined;
          refreshWindow();
        });
        writing = task;
        app.act(() => task);
      };
      block.addEventListener('compositionstart',()=>{state.composing=true},{signal});
      block.addEventListener('compositionend',()=>{state.composing=false;commit()},{signal});
      block.addEventListener('beforeinput',event=>{
        if (event.inputType==='historyUndo'||event.inputType==='historyRedo') {
          event.preventDefault();
          handlers.history(event.inputType==='historyUndo'?'undo':'redo');
        } else if (['insertParagraph','insertLineBreak','insertFromDrop','deleteByDrag'].includes(event.inputType) ||
            event.inputType==='insertFromPaste' && /[\r\n]/u.test(event.dataTransfer?.getData('text/plain')??event.data??'')) event.preventDefault();
      },{signal});
      block.addEventListener('input',commit,{signal});
    }
  }
  let pendingWindow=false;
  const native=window.mokrew?.wordWindow;
  const hasWindow=()=>!!detached&&!detached.child.closed;
  function refreshWindow(){
    const state=detached;
    if(!state||state.child.closed||writing||state.composing||stopped||!handlers.available())return;
    state.controller?.abort();
    const controller=state.controller=new AbortController();
    const {signal}=controller;
    app.act(async()=>{
      const source=state.other?await handlers.readOther(state.other,signal):undefined;
      if(signal.aborted||state.child.closed)return;
      const body=state.body;
      const at=position(body);
      const caret=childCaret(body);
      const pages=handlers.render(body,source);
      for (const page of pages) page.style.zoom=String(state.zoom/100);
      body.replaceChildren(...pages);
      prepareChildText(state,signal);
      const stream=wordPageWindow(pages,body,undefined,(resource,abort)=>handlers.readAsset(resource,abort,state.other),app.tr('retryDocumentPage'),signal);
      const selected=caret?pages.findIndex(p=>p.querySelector('[data-paragraph="'+CSS.escape(caret.paragraph)+'"]')):-1;
      stream.select(selected<0?1:selected+1);
      restore(body,at);
      restoreChildCaret(body,caret);
      state.child.document.documentElement.dataset.theme=document.documentElement.dataset.theme??'';
      state.heading.textContent = (state.other ?? tab).name;
      state.child.document.title = state.heading.textContent + ' · 2';
    });
  }
  function closeWindow(){
    detached?.controller?.abort();
    if(detached&&!detached.child.closed)detached.child.close();
    detached=undefined;
  }
  async function openWindow(other?:Tab){
    if(!native||pendingWindow)return;
    if(detached&&!detached.child.closed&&other===detached.other){detached.child.focus();return}
    pendingWindow=true;
    try {
      await handlers.prepare();
      const frame=await native('reserve');
      if(stopped)return;
      closeWindow();
      const child=window.open('about:blank',frame);
      if(!child)throw new Error(local(['未能打开文档窗口。','Unable to open a document window.']));
      const doc=child.document;
      doc.documentElement.lang=document.documentElement.lang;
      // Keep the DOCX stylesheet in cascade order without sharing its lifetime with the source tab.
      for(const original of document.head.querySelectorAll<HTMLLinkElement | HTMLStyleElement>(
        'link[rel="stylesheet"], style[data-document-ui="docx"]')){
        const copy=doc.importNode(original,true);
        if(original instanceof HTMLLinkElement)copy.setAttribute('href',original.href);
        doc.head.append(copy);
      }
      for(const font of document.fonts)doc.fonts.add(font);
      const frameNode=element('main','document-pane word-native-view');
      const header=element('div','panel-toolbar');
      const heading = element('strong', '', (other ?? tab).name);
      header.append(heading,element('span','spacer'));
      const body=element('div','document-body word-paired-body');
      body.dataset.wordSecondary='';
      const state:ChildView={child,frame,body,heading,other,zoom:100,composing:false};
      const zoomLevel=button('100%',()=>zoom(100));
      const zoom=(value:number)=>{
        const next=Math.min(400,Math.max(10,value));
        const scale=next/state.zoom;
        const top=body.scrollTop*scale;
        state.zoom=next;
        for (const page of body.querySelectorAll<HTMLElement>('.office-page')) page.style.zoom=String(next/100);
        body.scrollTop=top;
        zoomLevel.textContent=next+'%';
        zoomLevel.setAttribute('aria-label',local(['还原为 100%','Reset zoom to 100%']));
      };
      header.append(button(local(['缩小','Zoom out']),()=>zoom(state.zoom-10),'minus'),zoomLevel,
        button(local(['放大','Zoom in']),()=>zoom(state.zoom+10),'plus'));
      if(!other){
        const history=(label:Caption,direction:'undo'|'redo')=>button(local(label),()=>handlers.history(direction),direction==='undo'?'undo-2':'redo-2');
        header.append(history(['撤销','Undo'],'undo'),history(['重做','Redo'],'redo'));
        body.addEventListener('dblclick',event=>{
          const caret=doc.caretRangeFromPoint(event.clientX,event.clientY);
          const p=caret?.startContainer.parentElement?.closest<HTMLElement>('p[data-paragraph]');
          if(p?.dataset.paragraph&&caret&&!p.hasAttribute('data-word-child-editor')){
            const offset=wordSourceOffset(p,{node:caret.startContainer,offset:caret.startOffset});
            window.focus();handlers.place(p.dataset.paragraph,offset);
          }
        });
      }
      header.append(button(local(['关闭窗口','Close window']),()=>child.close(),'x'));
      frameNode.append(header,body);
      doc.body.replaceChildren(frameNode);
      detached=state;
      child.addEventListener('pagehide',()=>{
        if(detached?.child!==child)return;
        detached.controller?.abort();detached=undefined;
        if(!stopped)handlers.changed();
      },{once:true});
      refreshWindow();handlers.changed();
    }finally{pendingWindow=false}
  }
  function tile(action:'tile'|'stack'|'cascade'|'reset',other?:Tab){
    app.act(async()=>{
      if(!hasWindow()||other&&detached?.other!==other)await openWindow(other);
      if(detached&&native)await native(action,detached.frame);
    });
  }
  function activateWindow(action:'vertical'|'horizontal'|'cascade'|'reset'|'next'|'previous'|'focus',id?:number){
    app.act(async()=>{
      await handlers.prepare();
      if(!stopped)await window.mokrew?.wordWorkspace?.(action,id);
    });
  }
  const modes=[['tile','vertical',['垂直平铺','Tile vertically']],['stack','horizontal',['水平平铺','Tile horizontally']],['cascade','cascade',['层叠','Cascade']]] as const;
  const workspaceLayouts=()=>modes.map(([,action,name])=>({label:local(name),run:()=>activateWindow(action),disabled:app.wordWindows.length<2}));
  function arrange(anchor:HTMLElement){
    const others=peers();
    const items=(other?:Tab)=>modes.map(([action,,name])=>({label:local(name),run:()=>tile(action,other)}));
    app.popups.menu(anchor,[...(app.wordWindows.length>1?workspaceLayouts():items(detached?.other)),...others.filter(other=>other!==detached?.other).map(other=>({
      label:other.name,children:items(other),run:()=>{},
    }))]);
  }
  function reset(){
    if(app.wordWindows.some(w=>w.current&&w.arranged))activateWindow('reset');
    else if(hasWindow())tile('reset');
    if(dual()){reversed=pair?.right===tab;resize(50)}
  }
  let otherCount=peers().length;
  return {
    get composing() { return !!detached?.composing },
    get pending() { return writing },
    flushWindow,
    open,split,splitOptions,splitCommands,compare,sync,swap,arrange,reset,paragraphSettings,canReset:()=>dual()||hasWindow()||app.wordWindows.some(w=>w.current&&w.arranged),
    workspaceCommands(){
      if(!native||!window.mokrew?.wordWorkspace)return [];
      return [
        {label:local(['新建窗口','New window']),run:()=>app.act(()=>openWindow())},
        {label:local(['关闭窗口','Close window']),run:()=>app.closeWordTab(tab),
          disabled:app.wordFileCommands(tab)[0]?.disabled},
        {label:local(['显示上一个窗口','Previous window']),disabled:app.wordWindows.length<2,run:()=>activateWindow('previous')},
        {label:local(['显示下一个窗口','Next window']),disabled:app.wordWindows.length<2,run:()=>activateWindow('next')},
        app.wordMoveAction(tab),...workspaceLayouts(),
        ...app.wordWindows.map((w,i)=>({label:(i+1)+' '+w.title,checked:w.current,separated:i===0,run:()=>activateWindow('focus',w.id)})),
      ];
    },
    newWindow:native?()=>app.act(()=>openWindow()):undefined,
    hasWindow,closeWindow:()=>{closeWindow();handlers.changed()},
    splitting:()=>layout==='split',
    comparing:()=>!!pair,
    linked:()=>!!pair?.linked,
    canCompare:()=>peers().length>0,
    paired: () => enabled,
    checkTabs() {
      const others=peers();
      if (otherCount!==others.length) { otherCount=others.length; handlers.changed() }
      if (pair && !others.includes(peer()!)) close();
      if (detached?.other && !others.includes(detached.other)) {closeWindow();handlers.changed()}
    },
    setPrimaryPages(pages?: Pages) { primaryPages = pages },
    rebuild() {
      if(hasWindow())requestAnimationFrame(refreshWindow);
      const previous = mounted && viewport.clientHeight ? position(viewport) : undefined;
      if (previous && pair && peer()) pair.positions.set(peer()!,previous);
      request?.abort();
      mounted=false;
      if (previous && layout === 'split' && applied === layout && active()) refresh(previous);
      else visibility(false);
    },
    stop() {
      if (pair && peer() && mounted && primary.isConnected && primary.clientHeight) {
        pair.positions.set(tab,position(primary));
        pair.positions.set(peer()!,position(viewport));
      }
      stopped=true;closeWindow();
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
