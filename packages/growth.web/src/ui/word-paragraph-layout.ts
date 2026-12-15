import { wordParagraphInsets } from './word/render/word-paragraph-width.js';
import { button, element, input } from './dom.js';
import { numeric, object, records, stringValue } from './office-ribbon.js';
import type { Caption, Fields, OfficeTab, OfficeTools } from './office-ribbon.js';

type LayoutState = { id: string; block: Fields; siblings: Fields[]; selected: Fields[]; word: Fields; grid: boolean };
type Side = 'spaceBefore' | 'spaceAfter' | 'leftIndent' | 'rightIndent' | 'firstLineIndent' | 'hangingIndent';
const labels: Record<Side, Caption> = {
  spaceBefore: ['段前距','Space before'], spaceAfter: ['段后距','Space after'],
  leftIndent: ['整体左缩进','Left indent'], rightIndent: ['右缩进','Right indent'],
  firstLineIndent: ['首行缩进','First line indent'], hangingIndent: ['悬挂缩进','Hanging indent'],
};
const alignment = [
  ['left','左对齐','Left','align-left'], ['center','居中','Center','align-center'],
  ['right','右对齐','Right','align-right'], ['justify','两端对齐','Justify','align-justify'],
  ['distribute','分散对齐','Distributed','move-horizontal'],
] as const;

function measureParagraph(block:Fields) {
  const props = object(block.paragraphFormat);
  const rtl = props.bidi === true;
  const start = props.startIndent !== undefined || props.startChars!==undefined ? 'startIndent' : rtl ? 'rightIndent' : 'leftIndent';
  const end = props.endIndent !== undefined || props.endChars!==undefined ? 'endIndent' : rtl ? 'leftIndent' : 'rightIndent';
  const size = numeric(records(block.runs)[0]?.fontSize) || 11;
  const {start:left,end:right,first}=wordParagraphInsets(props,size);
  const leading = props.lineRule==='exact' ? numeric(props.lineSpacing) :
    props.lineRule==='atLeast' ? Math.max(size*1.2,numeric(props.lineSpacing)) : size*1.2*(numeric(props.lineSpacing)||1);
  const signed = (n:number) => n < 0 ? {hangingIndent:-n} : {firstLineIndent:n};
  const key = (side:Side) => side==='leftIndent' ? rtl?end:start : side==='rightIndent' ? rtl?start:end : side;
  const value = (side:Side) => {
    if (side==='firstLineIndent') return first;
    if (side==='hangingIndent') return left;
    if(side==='leftIndent')return rtl?right:left;
    if(side==='rightIndent')return rtl?left:right;
    if (side.startsWith('space') && typeof props[side+'Lines']==='number') return numeric(props[side+'Lines'])*leading;
    return numeric(props[key(side)]);
  };
  const format = (side:Side,n:number):Fields => {
    if (side==='firstLineIndent') return signed(n);
    if (side==='hangingIndent') return {[start]:n,...signed(left+first-n)};
    return {[key(side)]:n};
  };
  return {rtl, first, start:left, value, format};
}

export function wordStyleShortcuts(word: Fields): { id: string; name: string; level?: number; format: Fields }[] {
  const definitions = records(object(word.styleSheet).styles);
  const styles = records(word.styles).filter(item => item.type === 'paragraph' && item.id).flatMap(item => {
    const definition = definitions.find(style => style.id === item.id);
    if (definition?.hidden === true || definition?.locked === true) return [];
    const id = stringValue(item.id), name = stringValue(item.name) || id;
    const match = /^(?:heading|标题)\s*([1-9])$/iu.exec(name) ?? /^heading([1-9])$/iu.exec(id);
    const level = match ? Number(match[1]) - 1 : typeof item.outlineLevel === 'number' ? item.outlineLevel : undefined;
    return [{ id, name, level, format: object(definition?.runFormat) }];
  });
  const rank = (item: typeof styles[number]) => /^(?:normal|正文)$/iu.test(item.name) || item.id === 'Normal' ? -1 : item.level ?? 10;
  return styles.sort((a,b) => rank(a) - rank(b));
}

const wordStylePages = new WeakMap<OfficeTools,{id:string;page:number}>();
export function wordStyleStrip(tools: OfficeTools, word: Fields, current: string, apply?: (value: string) => void,
  update?: (anchor: HTMLElement) => void, gallery?: HTMLElement) {
  const strip = element('div', 'word-quick-styles');
  const ordered = wordStyleShortcuts(word);
  if (!ordered.length) return gallery;
  const samples = element('div','word-style-samples');
  const pages = element('div','word-style-pages');
  const pageSize = 5;
  // Keep Normal and the first four headings in place when a custom style is selected.
  const active = ordered.find(item => item.id === current);
  const pinned = active && ordered.indexOf(active) >= pageSize ? active : undefined;
  const choices = ordered.filter(style => style !== pinned);
  let page = 0;
  const previous = button(tools.label(['上一组样式','Previous styles']), () => show(page-1), 'chevron-up');
  const next = button(tools.label(['下一组样式','Next styles']), () => show(page+1), 'chevron-down');
  pages.append(previous, next);
  if (gallery) {
    gallery.classList.add('word-icon-only');
    pages.append(gallery);
  }
  strip.append(samples,pages);
  function show(index: number) {
    page = Math.max(0, Math.min(Math.ceil(choices.length / pageSize) - 1, index));
    wordStylePages.set(tools,{id:current,page});
    previous.disabled = !page;
    next.disabled = (page+1)*pageSize >= choices.length;
    const visible = choices.slice(page*pageSize,(page+1)*pageSize);
    if (pinned) visible.push(pinned);
    samples.replaceChildren(...visible.map(tileFor));
  }
  function tileFor(style: typeof ordered[number]) {
    const heading = style.level !== undefined && /^heading|^标题/iu.test(style.name);
    const name = heading ? tools.label(['标题 '+(style.level!+1),'Heading '+(style.level!+1)]) :
      /^Normal$/iu.test(style.name) ? tools.label(['正文','Normal']) : style.name;
    const tile = button(name, () => apply?.(style.id));
    tile.title = style.name;
    tile.setAttribute('aria-pressed', String(current === style.id));
    tile.disabled = !apply;
    tile.dataset.wordStyleTile = style.id;
    if (current === style.id && apply && update) {
      tile.setAttribute('aria-haspopup','menu');
      tile.title += ' · ' + tools.label(['右键根据选区更新样式','Right-click to update from selection']);
      tile.addEventListener('contextmenu', event => { event.preventDefault(); event.stopPropagation(); update(tile) });
      tile.addEventListener('keydown', event => {
        if (event.key === 'F10' && event.shiftKey) { event.preventDefault(); update(tile) }
      });
    }
    tile.addEventListener('pointerdown', event => event.preventDefault());
    if (style.format.fontFamily) tile.style.fontFamily = stringValue(style.format.fontFamily);
    if (style.format.italic) tile.style.fontStyle = 'italic';
    if (style.format.bold) tile.style.fontWeight = '700';
    const color = stringValue(style.format.color);
    if (/^#?[a-f0-9]{6}$/iu.test(color)) tile.style.color = '#' + color.replace(/^#/u, '');
    tile.style.fontSize = Math.max(11, Math.min(21, numeric(style.format.fontSize) || 13)) + 'px';
    return tile;
  }
  const last=wordStylePages.get(tools);
  show(last?.id===current?last.page:0);
  strip.setAttribute('aria-label', tools.label(['常用段落样式','Quick paragraph styles']));
  return strip;
}

// The controls are siblings of the editor. They never become editable content, copied text or printed marks.
export function createWordParagraphLayout(host: HTMLElement, root: HTMLElement, tools: OfficeTools, signal: AbortSignal,
  refresh: (activate: boolean) => void, go: (id: string) => void) {
  const caption: Caption = ['段落布局', 'Paragraph layout'];
  const layer = element('div', 'word-paragraph-overlay');
  layer.hidden = true;
  let state: LayoutState | undefined;
  let active = false;
  let request = 0;
  let cancelDrag: (() => void) | undefined;
  const label = (name: Caption) => tools.label(name);
  const close = () => {
    cancelDrag?.();
    if (!active) return;
    active = false;
    layer.hidden = true;
    refresh(false);
    root.focus({ preventScroll:true });
  };
  const start = () => {
    if (!state) return;
    tools.app.popups.close();
    active = true;
    refresh(true);
  };
  const patch = (values: Fields) => {
    if (!state) return;
    const targets = state.selected.length ? state.selected : [state.block];
    const commands = targets.map(p => ({ kind:'word.setParagraphFormat', paragraphId:p.id, paragraphFormat:values }));
    tools.app.act(async () => {
      await tools.dispatch(commands.length===1 ? commands[0]! : {kind:'document.batch', commands});
      schedule();
    });
  };
  const grip = button(label(['段落快捷操作','Paragraph quick actions']), () => {
    if (!state) return;
    const target = state.id;
    const strip = element('div', 'menu word-paragraph-actions');
    const styles = wordStyleShortcuts(state.word);
    const change = (format: Fields) => {
      tools.app.popups.close();
      if (target === state?.id) patch(format);
    };
    for (const level of [-1,0,1,2,3]) {
      const style = styles.find(item => level === -1 ? item.id === 'Normal' || /^(normal|正文)$/iu.test(item.name) : item.level === level);
      const key = level < 0 ? 'T' : 'H' + (level + 1);
      const chip = button(key, () => change(style ? { styleId:style.id } : { outlineLevel:level < 0 ? 9 : level }));
      chip.dataset.hint = style?.name ?? (level < 0 ? label(['正文','Body text']) : label(['大纲级别','Outline level']) + (level + 1));
      chip.setAttribute('aria-pressed', String(level===-1 && !state.block.styleId && state.block.outlineLevel===undefined ||
        (style ? state.block.styleId === style.id : state.block.outlineLevel === level)));
      strip.append(chip);
    }
    for (const [id,zh,en,glyph] of alignment) {
      const chip = button(label([zh,en]), () => change({alignment:id}), glyph, 'icon-button');
      chip.setAttribute('aria-pressed', String((object(state.block.paragraphFormat).alignment ?? (object(state.block.paragraphFormat).bidi ? 'right' : 'left')) === id));
      strip.append(chip);
    }
    strip.append(button(label(caption), start));
    strip.addEventListener('pointerdown', event => event.preventDefault());
    tools.app.popups.toolbar(() => state?.id === target && grip.isConnected && !layer.hidden ? grip.getBoundingClientRect() : undefined,
      strip, undefined, grip, root);
  }, 'grip-vertical', 'word-paragraph-grip');
  const band = element('div','word-paragraph-band');
  const otherBands:HTMLElement[] = [];
  const fragmentsOf = (id:string) => [...root.querySelectorAll<HTMLElement>('p[data-paragraph="' + CSS.escape(id) + '"]')]
    .filter(p=>!p.closest('[data-word-repeated-header], [hidden]'));
  const exit = button(label(['关闭段落布局','Close paragraph layout']),close,'x','word-layout-exit');
  const value = element('output','word-layout-value');
  value.hidden = true;
  layer.append(grip, band, exit, value);
  layer.addEventListener('pointerdown', event => event.preventDefault());
  function anchor() {
    if (!state) return;
    const view = root.getBoundingClientRect();
    const fragments = fragmentsOf(state.id);
    const visible = fragments.filter(node => {
      const r = node.getBoundingClientRect();
      return r.height && r.bottom > view.top && r.top < view.bottom && r.right > view.left && r.left < view.right;
    });
    const focus=root.ownerDocument.getSelection()?.focusNode;
    return visible.find(node=>focus && node.contains(focus)) ??
      visible.find(node => node.classList.contains('office-active-object')) ?? visible[0];
  }
  const handles = new Map<Side,HTMLButtonElement>();
  const vals = () => object(state?.block.paragraphFormat);
  for (const side of Object.keys(labels) as Side[]) {
    const vertical = side.startsWith('space');
    const handle = button(label(labels[side]), () => undefined, undefined, 'word-layout-grip');
    handle.replaceChildren();
    handle.dataset.wordLayoutHandle = side;
    handles.set(side,handle);
    layer.append(handle);
    handle.addEventListener('keydown', event => {
      const direction = ['ArrowDown','ArrowRight'].includes(event.key) ? 1 : ['ArrowUp','ArrowLeft'].includes(event.key) ? -1 : 0;
      if (!direction) return;
      event.preventDefault();
      if (!state) return;
      const measure = measureParagraph(state.block);
      const reverse = side==='rightIndent' || measure.rtl && (side==='firstLineIndent'||side==='hangingIndent');
      const next = measure.value(side) + direction * (reverse?-1:1) * (event.shiftKey?10:1);
      patch(measure.format(side,Math.max(side==='firstLineIndent'?-measure.start:0,next)));
    });
    handle.addEventListener('pointerdown', event => {
      const paragraph = anchor();
      if (!paragraph || !state || event.button !== 0) return;
      event.preventDefault();
      cancelDrag?.();
      const measure = measureParagraph(state.block);
      const startValue = measure.value(side);
      const fragments = fragmentsOf(state.id).map(p=>({p,indent:p.style.textIndent,left:p.style.marginLeft,right:p.style.marginRight,
        start:p.style.marginInlineStart,end:p.style.marginInlineEnd}));
      const following = vertical ? [...paragraph.parentElement?.children ?? []].filter((item): item is HTMLElement =>
        item instanceof HTMLElement && item.matches('p[data-paragraph],table[data-word-table]') &&
        (item === paragraph ? side === 'spaceBefore' : Boolean(paragraph.compareDocumentPosition(item) & Node.DOCUMENT_POSITION_FOLLOWING)))
        .map(node => ({node, translate:node.style.translate})) : [];
      const bounds = paragraph.getBoundingClientRect();
      const scale = bounds.width / Math.max(1,paragraph.offsetWidth) / .75;
      const max = vertical ? 720 : Math.max(startValue, bounds.width / scale - 8 + startValue);
      const start = vertical ? event.clientY : event.clientX;
      const reverse = side === 'rightIndent' || measure.rtl && (side==='firstLineIndent'||side==='hangingIndent') ? -1 : 1;
      const controller = new AbortController();
      const opts = { signal:controller.signal };
      const owner = state.id;
      let result = startValue;
      handle.setPointerCapture(event.pointerId);
      const preview = (e: PointerEvent) => {
        if (e.pointerId !== event.pointerId) return;
        const delta = (vertical ? e.clientY : e.clientX) - start;
        result = Math.min(max,Math.max(side==='firstLineIndent'?-measure.start:0,Math.round((startValue + reverse * delta / scale) * 20) / 20));
        const offset = (result - startValue) * scale * reverse;
        handle.style.translate = vertical ? '0 ' + offset + 'px' : offset + 'px 0';
        if (vertical) {
          for (const {node} of following) node.style.translate = '0 ' + offset / (scale*.75) + 'px';
          band.style.paddingBottom = side === 'spaceAfter' ? Math.max(0,offset) + 'px' : '';
          band.style.transform = side === 'spaceBefore' ? 'translateY(' + offset + 'px)' : '';
        } else {
          for (const {p} of fragments) {
            if (side === 'firstLineIndent' || side === 'hangingIndent') {
              if (!p.dataset.wordFragmentStart) p.style.textIndent = (side==='firstLineIndent'?result:measure.first+measure.start-result)+'pt';
            }
            if (side === 'hangingIndent') p.style.marginInlineStart=result+'pt';
            if (side === 'leftIndent' || side === 'rightIndent') {
              if ((side==='rightIndent')===measure.rtl) p.style.marginInlineStart=result+'pt';
              else p.style.marginInlineEnd=result+'pt';
            }
          }
        }
        value.hidden = false;
        value.textContent = label(labels[side]) + ' ' + result.toFixed(1) + ' pt';
        value.style.left = Math.max(0,e.clientX - layer.getBoundingClientRect().left - 40) + 'px';
        value.style.top = Math.max(0,e.clientY - layer.getBoundingClientRect().top - 32) + 'px';
      };
      const cancel = () => {
        controller.abort();
        cancelDrag = undefined;
        if (handle.hasPointerCapture(event.pointerId)) handle.releasePointerCapture(event.pointerId);
        handle.style.translate = '';
        if (!vertical) for(const {p,indent,left,right,start,end} of fragments) Object.assign(p.style,
          {textIndent:indent,marginLeft:left,marginRight:right,marginInlineStart:start,marginInlineEnd:end});
        for (const {node,translate} of following) node.style.translate = translate;
        band.style.paddingBottom = band.style.transform = '';
        value.hidden = true;
        schedule();
      };
      cancelDrag = cancel;
      handle.addEventListener('pointermove',preview,opts);
      handle.addEventListener('pointerup', e => {
        if (e.pointerId !== event.pointerId) return;
        preview(e);
        cancel();
        if (state?.id === owner && Math.abs(result-startValue) > .01) patch(measure.format(side,result));
      },opts);
      handle.addEventListener('lostpointercapture',cancel,opts);
      handle.addEventListener('pointercancel',cancel,opts);
      window.addEventListener('blur',cancel,opts);
    });
  }
  const locate = (item: HTMLElement, x: number, y: number) => {
    item.style.left = Math.round(x) + 'px';
    item.style.top = Math.round(y) + 'px';
  };
  function paint() {
    request = 0;
    if (cancelDrag) return;
    const paragraph = anchor();
    layer.hidden = !paragraph;
    if (!paragraph) return;
    const view = root.getBoundingClientRect();
    if (!layer.isConnected) host.append(layer);
    const parent = layer.offsetParent?.getBoundingClientRect() ?? host.getBoundingClientRect();
    locate(layer,view.left-parent.left,view.top-parent.top);
    layer.style.width = root.clientWidth + 'px';
    layer.style.height = root.clientHeight + 'px';
    const box = paragraph.getBoundingClientRect();
    const x = box.left-view.left, y = box.top-view.top, right = x+box.width, bottom = y+box.height;
    const mid = x + box.width / 2;
    const scale = box.width / Math.max(1,paragraph.offsetWidth) / .75;
    const measure = measureParagraph(state!.block);
    const extra = active ? fragmentsOf(state!.id).filter(p=>p!==paragraph && p.getClientRects().length) : [];
    while (otherBands.length>extra.length) otherBands.pop()?.remove();
    for (const [i,node] of extra.entries()) {
      const mark = otherBands[i] ??= element('div','word-paragraph-band');
      if (!mark.isConnected) layer.prepend(mark);
      const rect=node.getBoundingClientRect();
      locate(mark,rect.x-view.x,rect.y-view.y);
      mark.style.width=rect.width+'px';
      mark.style.height=rect.height+'px';
    }
    grip.hidden = active;
    // Keep the cell's entry point outside the row-selection band and resize handles.
    const table = paragraph.closest('table');
    const fold = paragraph.querySelector<HTMLElement>('[data-word-paper-heading-toggle]')?.getBoundingClientRect();
    // The disclosure scales with the page. Leave its entire hit box and the line-selection strip free.
    const edge = table ? table.getBoundingClientRect().left - view.left - 55 :
      fold?.width ? Math.min(x - 33, fold.left - view.left - 24) : x - 33;
    const flow = !table && paragraph.closest('.word-section-flow');
    let handleX = edge;
    if (flow && [...flow.querySelectorAll<HTMLElement>(':scope > .word-section-column-divider')].some(divider=>{
      const r = divider.getBoundingClientRect();
      return edge + view.left < r.right + 2 && edge + view.left + 21 > r.left - 2;
    })) {
      // Leave the entire gutter available for resizing, including narrow inner columns.
      const band = flow.getBoundingClientRect();
      const start=band.left-view.left-33, end=band.right-view.left+10;
      handleX=end+22<=root.clientWidth && (start<1 || mid>(band.left+band.right)/2-view.left) ? end : start;
    }
    locate(grip, Math.max(1, handleX), y);
    if (table?.hasAttribute('data-word-floating-table')) {
      // Text can flow on either side of a floating table. Use the paper margin.
      const page = table.closest<HTMLElement>('.office-page')!;
      const rect = page.getBoundingClientRect();
      const factor = rect.width / Math.max(1,page.offsetWidth);
      const left = rect.left - view.left + parseFloat(getComputedStyle(page).paddingLeft)*factor - 28;
      const right = rect.right - view.left - parseFloat(getComputedStyle(page).paddingRight)*factor + 6;
      locate(grip, Math.max(1,Math.min(root.clientWidth-22,left<1 ? right : left)),y);
    } else if ((table || fold) && edge < 1) {
      const outer = table ? table.getBoundingClientRect().right - view.left + 18 : right + 4;
      locate(grip, Math.min(root.clientWidth - 22, outer), y);
    }
    for (const item of [exit,band,...handles.values()]) item.hidden = !active;
    if (!active) return;
    locate(band,x,y);
    band.style.width = box.width + 'px';
    band.style.height = box.height + 'px';
    locate(exit, Math.min(root.clientWidth-22,right+4), y-15);
    for (const [side,handle] of handles) {
      const v = measure.value(side);
      handle.title = label(labels[side]) + ' ' + v.toFixed(1) + ' pt';
      if (side === 'spaceAfter') locate(handle,mid,bottom + 3);
      if (side === 'spaceBefore') locate(handle,mid,y - 3);
      if (side === 'firstLineIndent') locate(handle,measure.rtl ? right-v*scale : x+v*scale,y - 5);
      if (side === 'hangingIndent') locate(handle,measure.rtl ? right : x,bottom + 5);
      if (side === 'leftIndent') locate(handle,x-7,(y+bottom)/2);
      if (side === 'rightIndent') locate(handle,right+7,(y+bottom)/2);
    }
  }
  function schedule() {
    if (!request && !signal.aborted) request = requestAnimationFrame(paint);
  }
  const observer = new ResizeObserver(schedule);
  observer.observe(root);
  root.addEventListener('scroll',schedule,{signal,capture:true});
  host.addEventListener('keydown', event => {
    if (event.key !== 'Escape' || !active || event.isComposing || event.defaultPrevented ||
        event.target instanceof HTMLInputElement || event.target instanceof HTMLSelectElement) return;
    event.preventDefault();
    event.stopPropagation();
    if (cancelDrag) cancelDrag(); else close();
  },{signal,capture:true});
  signal.addEventListener('abort',() => {
    cancelDrag?.();
    cancelAnimationFrame(request);
    observer.disconnect();
    layer.remove();
  },{once:true});
  return {
    leave() { if (active) close() },
    update(next?: LayoutState): OfficeTab | undefined {
      if (state?.id !== next?.id) {
        cancelDrag?.();
        // Disarm the old hit area until the new paragraph has been measured.
        layer.hidden = true;
      }
      state = next;
      schedule();
      if (!state) active = false;
      if (!state || !active) return;
      const {id,block,siblings,grid} = state;
      const adjacent = siblings.filter(item => item.type === 'paragraph');
      const index = adjacent.findIndex(item => item.id === id);
      const progress = element('span','word-layout-progress',label([
        '第 '+(index+1)+' / '+adjacent.length+' 段', 'Paragraph '+(index+1)+' of '+adjacent.length,
      ]));
      progress.setAttribute('role','status');
      progress.dataset.wordLayoutParagraph = id;
      const nav = (by: number, name: Caption) => {
        const other = adjacent[index+by];
        return tools.action(name,by === 1 ? 'chevron-down' : 'chevron-up',() => go(stringValue(other?.id)),{disabled:!other});
      };
      const props = vals();
      const measure = measureParagraph(block);
      const bindNumber = (node:HTMLInputElement, change:(value:number)=>Fields) => {
        const original = node.value;
        node.addEventListener('keydown',event=>{
          if (event.isComposing || !['Escape','Enter'].includes(event.key)) return;
          event.preventDefault();
          event.stopPropagation();
          if (event.key === 'Escape') node.value = original;
          node.blur();
        });
        node.addEventListener('change',()=>{
          if (!active || state?.id !== id || !node.value || !node.checkValidity()) { node.value=original; return }
          if (original === '' || Number(original)!==node.valueAsNumber) patch(change(node.valueAsNumber));
        });
      };
      const distance = (side:Side) => {
        const node = input(label(labels[side])+' (pt)',String(Number(measure.value(side).toFixed(2))),'number');
        node.className = 'word-layout-distance';
        node.step='any';
        node.min=side==='firstLineIndent'?String(-measure.start):'0';
        node.max=side.startsWith('space')?'720':'1584';
        bindNumber(node,n=>measure.format(side,n));
        const row=element('label','word-layout-number',label(labels[side]));
        row.append(node);
        return row;
      };
      const spacing = props.lineRule === 'auto' || !props.lineRule ? numeric(props.lineSpacing) || 1 : 1;
      const amount = input(label(['多倍行距','Multiple line spacing']),String(Math.round(spacing*100)/100),'number');
      const mixed = new Set(state.selected.map(p => {
        const format = object(p.paragraphFormat);
        return [format.lineRule ?? 'auto',format.lineSpacing ?? 1].join('/');
      })).size>1;
      if (mixed || props.lineRule && props.lineRule!=='auto') {
        amount.value = '';
        amount.placeholder = mixed ? label(['混合','Mixed']) : numeric(props.lineSpacing)+' pt';
        amount.title = mixed ? amount.placeholder : label(props.lineRule==='exact'?['固定值','Exact']:['最小值','At least']) + ' ' + amount.placeholder;
      }
      amount.min = '0.1'; amount.step = '0.01'; amount.max = '100';
      bindNumber(amount,lineSpacing=>({lineSpacing,lineRule:'auto'}));
      const line = (name:Caption, glyph:string, v:number) => tools.action(name,glyph,() =>
        patch({lineSpacing:Math.min(100,Math.max(.1,Math.round(v*100)/100)),lineRule:'auto'}),
        {compact:true,disabled:!mixed && (v<spacing ? spacing<=.1 : spacing>=100)});
      const displayGrid=tools.action(['显示网格线','Show document grid'],'grid-3x3',anchor=>{
        anchor.setAttribute('aria-pressed',String(root.toggleAttribute('data-word-show-grid')));
      },{disabled:!grid,pressed:grid && root.hasAttribute('data-word-show-grid')});
      const snap=tools.action(['与网格对齐','Snap to grid'],'grid-3x3',() => patch({snapToGrid:props.snapToGrid === false}),
        {disabled:!grid,pressed:grid && props.snapToGrid !== false});
      if (!grid) for (const action of [displayGrid,snap]) {
        const reason=label(['当前节未启用文档网格，请先在页面设置中启用。','Enable the document grid for this section in Page setup.']);
        action.dataset.hint=action.title=reason;
        action.setAttribute('aria-description',reason);
      }
      const levels = Array.from({length:9},(_,i) => [String(i),[String(i+1),String(i+1)]] as const);
      return { ...tools.tab('paragraph-layout',caption,
        tools.group(['布局','Layout'],tools.primary(tools.action(['关闭段落布局','Close paragraph layout'],'x',close)),
          tools.rows([progress],[nav(-1,['上一段','Previous paragraph']),nav(1,['下一段','Next paragraph'])])),
        tools.group(['段落间距','Paragraph spacing'],tools.rows([
          line(['减小行距','Decrease spacing'],'minus',spacing-.1),amount,line(['增大行距','Increase spacing'],'plus',spacing+.1),
        ],[tools.action(['紧凑','Compact'],'chevrons-down-up',() => patch({spaceBefore:0,spaceAfter:0,lineSpacing:1,lineRule:'auto'})),
           tools.action(['宽松','Relaxed'],'chevrons-up-down',() => patch({spaceBefore:6,spaceAfter:6,lineSpacing:1.5,lineRule:'auto'}))])),
        tools.group(['缩进和段距（磅）','Indent and spacing (pt)'],tools.rows([
          distance('leftIndent'),distance('rightIndent'),distance('firstLineIndent')],
          [distance('spaceBefore'),distance('spaceAfter'),distance('hangingIndent')])),
        tools.group(['大纲与网格','Outline and grid'],tools.select(['大纲级别','Outline level'],String(block.outlineLevel ?? 9),
          [['9',['普通文本','Body text']], ...levels], level => patch({outlineLevel:Number(level)})),
          displayGrid,snap),
        tools.group(['对齐','Alignment'],...alignment.map(([a,zh,en,glyph]) =>
          tools.action([zh,en],glyph,() => patch({alignment:a}),{compact:true,pressed:props.alignment === a})))
      ), contextual:true };
    },
  };
}
