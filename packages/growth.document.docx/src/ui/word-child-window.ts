import type { Tab } from '@mokrew/workbench/workbench';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { button, element } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import { wordPageWindow } from './word-page-window.js';
import { wordSourceOffset } from './word/render/word-paragraph-flow.js';

async function installWindowStyles(source: Document, child: Window): Promise<boolean> {
  const doc = child.document;
  const events = new AbortController();
  const pending: Promise<boolean>[] = [];
  const options = { once: true, signal: events.signal };
  try {
    // Copy in cascade order. Each view keeps its own sheet when the source
    // is unmounted or another format becomes active.
    for (const original of source.head.querySelectorAll<HTMLLinkElement | HTMLStyleElement>(
      'link[rel="stylesheet"], style[data-document-ui="docx"]')) {
      const copy = doc.importNode(original, true);
      if (original instanceof HTMLLinkElement) {
        copy.setAttribute('href', original.href);
        pending.push(new Promise(resolve => {
          copy.addEventListener('load', () => resolve(true), options);
          copy.addEventListener('error', () => resolve(false), options);
        }));
      }
      doc.head.append(copy);
    }
    const hidden = new Promise<boolean>(resolve =>
      child.addEventListener('pagehide', () => resolve(false), options));
    return await Promise.race([hidden, Promise.all(pending).then(values => values.every(Boolean))]);
  } finally {
    events.abort();
  }
}

type TextSpan = { start: number; end: number };
type Asset = { mime: string; base64: string };

export type WordWindowHandlers = {
  render: (viewport: HTMLElement, other?: Fields) => HTMLElement[];
  readOther: (other: Tab, signal: AbortSignal) => Promise<Fields>;
  readAsset: (resource: string, signal: AbortSignal, other?: Tab) => Promise<Asset>;
  available: () => boolean;
  place: (paragraph: string, offset: number) => void;
  prepare: () => Promise<void>;
  history: (direction:'undo'|'redo')=>void;
  editableText:(id:string)=>string|undefined;
  replaceText(id: string, before: string, after: string, target?: TextSpan): Promise<void>;
  changed: () => void;
};

// A native edit can remove or replace one of several identical glyphs.
// Only editable, unsplit paragraphs with a 1:1 mapping to text reach here.
function childTextSpan(block: HTMLElement, target?: AbstractRange): TextSpan | undefined {
  const doc = block.ownerDocument;
  const selection = doc.getSelection();
  const range = target ?? (selection?.rangeCount ? selection.getRangeAt(0) : undefined);
  if (!range || !block.contains(range.startContainer) || !block.contains(range.endContainer)) return;
  const prefix = doc.createRange();
  prefix.selectNodeContents(block);
  prefix.setEnd(range.startContainer, range.startOffset);
  const start = prefix.toString().length;
  if (range.collapsed) return { start, end: start };
  prefix.setEnd(range.endContainer, range.endOffset);
  return { start, end: prefix.toString().length };
}

export function wordChildWindow(app: Workbench, tab: Tab, handlers: WordWindowHandlers) {
  const local = (caption: Caption) => officeLabel(app, caption);
  let stopped = false;
  type ChildView={
    child:Window; frame:string; body:HTMLElement; controller?:AbortController; other?:Tab; zoom:number;
    heading: HTMLElement; composing: boolean; ready: boolean;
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
    const span = childTextSpan(block, range);
    if (span) return { paragraph: block.dataset.paragraph, offset: span.start, length: span.end - span.start };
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
      let target: TextSpan | undefined;
      const commit = () => {
        if (signal.aborted || state.composing) return;
        const after = block.textContent ?? '';
        let span = target;
        target = undefined;
        if (current === after || current === undefined) return;
        const before = current;
        current = after;
        // Some native commands report only input. The resulting caret still
        // identifies a pure deletion, even with adjacent equal characters.
        if ((!span || span.start === span.end) && after.length < before.length) {
          const caret = childTextSpan(block);
          if (caret && caret.start === caret.end) span = { start: caret.start, end: caret.start + before.length - after.length };
        }
        const task = (writing ?? Promise.resolve()).then(() => handlers.replaceText(id, before, after, span)).finally(() => {
          if (writing !== task) return;
          writing = undefined;
          refreshWindow();
        });
        writing = task;
        app.act(() => task);
      };
      block.addEventListener('compositionstart', () => {
        target = childTextSpan(block);
        state.composing = true;
      }, { signal });
      block.addEventListener('compositionend',()=>{state.composing=false;commit()},{signal});
      block.addEventListener('beforeinput',event=>{
        if (!state.composing) target = undefined;
        if (event.inputType==='historyUndo'||event.inputType==='historyRedo') {
          event.preventDefault();
          handlers.history(event.inputType==='historyUndo'?'undo':'redo');
        } else if (['insertParagraph','insertLineBreak','insertFromDrop','deleteByDrag'].includes(event.inputType) ||
            event.inputType==='insertFromPaste' && /[\r\n]/u.test(event.dataTransfer?.getData('text/plain')??event.data??'')) event.preventDefault();
        else if (!state.composing) target = childTextSpan(block, event.getTargetRanges()[0]);
      },{signal});
      block.addEventListener('input',commit,{signal});
    }
  }
  let pendingWindow=false;
  const native=window.mokrew?.wordWindow;
  const hasWindow=()=>!!detached&&!detached.child.closed;
  function refreshWindow(){
    const state=detached;
    if(!state||!state.ready||state.child.closed||writing||state.composing||stopped||!handlers.available())return;
    state.controller?.abort();
    const controller=state.controller=new AbortController();
    const {signal}=controller;
    app.act(async()=>{
      const source=state.other?await handlers.readOther(state.other,signal):undefined;
      if(signal.aborted||state.child.closed)return;
      const body=state.body;
      const { scrollLeft, scrollTop } = body;
      const caret=childCaret(body);
      const pages=handlers.render(body,source);
      for (const page of pages) page.style.zoom=String(state.zoom/100);
      body.replaceChildren(...pages);
      prepareChildText(state,signal);
      const stream=wordPageWindow(pages,body,undefined,(resource,abort)=>handlers.readAsset(resource,abort,state.other),app.tr('retryDocumentPage'),signal);
      const selected=caret?pages.findIndex(p=>p.querySelector('[data-paragraph="'+CSS.escape(caret.paragraph)+'"]')):-1;
      stream.select(selected<0?1:selected+1);
      body.scrollTo({ left: scrollLeft, top: scrollTop, behavior: 'instant' });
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
      const frameNode=element('main','document-pane word-native-view');
      const header=element('div','panel-toolbar');
      const heading = element('strong', '', (other ?? tab).name);
      header.append(heading,element('span','spacer'));
      const body=element('div','document-body word-paired-body');
      body.dataset.wordSecondary='';
      const state:ChildView={child,frame,body,heading,other,zoom:100,composing:false,ready:false};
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
      detached=state;
      child.addEventListener('pagehide',()=>{
        if(detached?.child!==child)return;
        detached.controller?.abort();detached=undefined;
        if(!stopped)handlers.changed();
      },{once:true});
      // The browser can expose the child before its links have loaded. In
      // particular panels.css constrains the scroll container. Publishing
      // pages before it is applied loses the initial caret and scroll offset.
      const loaded = await installWindowStyles(document, child);
      if (stopped || child.closed || detached !== state) return;
      if (!loaded) {
        closeWindow();
        throw new Error(local(['未能载入第二窗口的样式。', 'Unable to load the second window styles.']));
      }
      for (const font of document.fonts) doc.fonts.add(font);
      doc.body.replaceChildren(frameNode);
      state.ready = true;
      refreshWindow();
      handlers.changed();
    }finally{pendingWindow=false}
  }
  function tile(action:'tile'|'stack'|'cascade'|'reset',other?:Tab){
    app.act(async()=>{
      if(!hasWindow()||other&&detached?.other!==other)await openWindow(other);
      if(detached?.ready && native)await native(action,detached.frame);
    });
  }

  return {
    hasWindow, openWindow, closeWindow, tile, flushWindow, refresh: refreshWindow,
    available: !!native,
    get other() { return detached?.other },
    get composing() { return !!detached?.composing },
    get pending() { return writing },
    stop() { stopped = true; closeWindow() },
  };
}
