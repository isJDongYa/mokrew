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
import type { JsonValue } from '@mokrew/contracts/json-values';
import { itemAt } from '@mokrew/contracts/field-values';
import { button, element, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Granularity = 'word' | 'character';
type Span = { start: number; end: number };
type Side = { id?: string; text: string };
type Change = {
  id: string; kind: string; row: number; left?: Span; right?: Span;
  before: string; after: string; mergeable: boolean; areas?: string[];
  properties?: { name: string; before?: JsonValue; after?: JsonValue }[];
};
export type WordComparison = {
  document: { name: string; revision: number };
  reference: { name: string; revision: number; version?: string };
  content: { hasRevisions?: boolean; rows: { left?: Side; right?: Side; kind: string }[]; changes: Change[] };
};

const structure:Caption = ['文档结构', 'Document structure'];
const names: Record<string, Caption> = {
  text: ['文字', 'Text'],
  'insert-paragraph': ['新增段落', 'Inserted paragraph'],
  'delete-paragraph': ['删除段落', 'Deleted paragraph'],
  'move-paragraph': ['移动段落', 'Moved paragraph'],
  'run-format': ['文字格式', 'Character formatting'],
  'paragraph-format': ['段落格式', 'Paragraph formatting'],
  structure,
};

const properties: Record<string, Caption> = {
  bold: ['粗体', 'Bold'], italic: ['斜体', 'Italic'], strike: ['删除线', 'Strikethrough'],
  underlineStyle: ['下划线', 'Underline'], color: ['文字颜色', 'Text color'], fontFamily: ['字体', 'Font'], fontSize: ['字号', 'Size'],
  verticalAlign: ['上下标', 'Vertical position'], highlightName: ['高亮', 'Highlight'], characterSpacing: ['字距', 'Character spacing'],
  alignment: ['对齐', 'Alignment'], spaceBefore: ['段前间距', 'Space before'], spaceAfter: ['段后间距', 'Space after'],
  leftIndent: ['左缩进', 'Left indent'], rightIndent: ['右缩进', 'Right indent'], firstLineIndent: ['首行缩进', 'First-line indent'],
  hangingIndent: ['悬挂缩进', 'Hanging indent'], lineSpacing: ['行距', 'Line spacing'],
  lineRule: ['行距规则', 'Line spacing rule'], keepWithNext: ['与下段同页', 'Keep with next'], keepLines: ['段中不分页', 'Keep lines together'],
  widowControl: ['孤行控制', 'Widow control'], pageBreakBefore: ['段前分页', 'Page break before'],
};

export function openWordComparison(app: Workbench, options: {
  editable: () => boolean;
  read: (granularity: Granularity, signal: AbortSignal, reversed: boolean) => Promise<WordComparison>;
  allowSwap?: boolean;
  createReport?: (text:string)=>Promise<void>;
  merge?: (comparison: WordComparison, ids: string[], granularity: Granularity) => Promise<void>;
  title?: Caption;
  columns?: readonly [Caption, Caption];
  action?: { caption: Caption; run: () => void };
}) {
  const local = (caption: Caption) => officeLabel(app, caption);
  const dialog = element('dialog', 'word-compare-dialog');
  const title = local(options.title ?? ['比对 DOCX', 'Compare DOCX']);
  dialog.setAttribute('aria-label', title);
  const heading = element('header', 'word-compare-heading');
  heading.append(element('strong', '', title),
    button(local(['关闭比对', 'Close comparison']), () => dialog.close(), 'x'));
  const toolbar = element('div', 'word-compare-toolbar');
  const mode = element('select', 'office-select');
  mode.setAttribute('aria-label', local(['比对粒度', 'Comparison granularity']));
  mode.append(new Option(local(['按词', 'Words']), 'word'), new Option(local(['按字符', 'Characters']), 'character'));
  const previous = button(local(['上一处差异', 'Previous difference']), () => step(-1), 'chevron-up');
  const next = button(local(['下一处差异', 'Next difference']), () => step(1), 'chevron-down');
  const reload = button(local(['重新比对', 'Compare again']), () => { void load() }, 'refresh-cw');
  mode.addEventListener('change', () => { void load() });
  const filter = element('select','office-select');
  filter.setAttribute('aria-label',local(['差异类型','Difference type']));
  filter.append(new Option(local(['全部差异','All differences']),'all'),new Option(local(['仅格式','Formatting only']),'format'),
    new Option(local(['不含格式','Exclude formatting']),'text'));
  filter.addEventListener('change',()=>{
    selection.clear();
    active=changes()[0]?.id??'';
    render();
  });
  let reversed = false;
  const swap = button(local(['互换原稿与修订稿', 'Swap original and revised documents']), () => {
    reversed = !reversed;
    void load();
  }, 'arrow-left-right');
  toolbar.append(mode, filter, previous, next, reload);
  const categories: Record<string, Caption> = {
    insertions: ['插入和删除','Insertions and deletions'], tables:['表格','Tables'], comments:['批注','Comments'],
    notes:['脚注和尾注','Footnotes and endnotes'], boxes:['文本框','Text boxes'], matchCase:['区分大小写','Match case'],
    fields:['域','Fields'], stories:['页眉和页脚','Headers and footers'],
  };
  const disabledAreas=new Set<string>();
  const settings=element('div','word-compare-options');
  settings.hidden=true;
  const expand=button(local(['更多','More']),()=>{
    settings.hidden=!settings.hidden;
    expand.setAttribute('aria-expanded',String(!settings.hidden));
  },'chevron-down');
  expand.setAttribute('aria-expanded','false');
  for(const [key,caption] of Object.entries(categories)){
    const input=element('input');
    input.type='checkbox';
    input.name=key;
    input.checked=true;
    input.disabled=key==='insertions';
    input.addEventListener('change',()=>{
      if(input.checked)disabledAreas.delete(key);
      else disabledAreas.add(key);
      selection.clear();
      active=changes()[0]?.id??'';
      render();
    });
    const label=element('label');
    label.append(input,local(caption));
    settings.append(label);
  }
  if (options.allowSwap) {
    toolbar.prepend(swap);
    toolbar.append(expand,settings);
  }

  const area = element('div', 'word-compare-area');
  const combined = element('div','word-compare-result');
  const mergedText = element('div','word-compare-combined');
  combined.append(element('header','',local(['比较结果文档','Comparison result'])), mergedText);
  const display=element('select','office-select');
  display.setAttribute('aria-label',local(['结果视图','Results view']));
  display.append(new Option(local(['比较结果和源稿','Result and sources']),'result'),
    new Option(local(['并排查看','Side by side']),'parallel'));
  display.value=options.allowSwap && window.innerWidth>=1100 ? 'result':'parallel';
  const sources=element('select','office-select');
  sources.setAttribute('aria-label',local(['显示源文档','Show source documents']));
  sources.append(new Option(local(['显示两份源文档','Show both sources']),'both'),
    new Option(local(['仅显示原稿','Show original']),'original'),
    new Option(local(['仅显示修订稿','Show revised']),'revision'),
    new Option(local(['隐藏源文档','Hide sources']),'none'));
  if(options.allowSwap)previous.before(display,sources);
  sources.onchange=()=>{
    area.dataset.sources=sources.value;
    if(active)pick(active,part);
  };
  display.onchange=()=>render();
  const documents = element('div', 'word-compare-documents');
  const columns = element('header', 'word-compare-columns');
  const excerpts = element('div', 'word-compare-excerpts');
  documents.append(columns, excerpts);
  const differences = element('aside', 'word-compare-list');
  const listHeading = element('div', 'word-compare-list-heading');
  listHeading.hidden = !options.merge;
  const list = element('div', 'word-compare-changes');
  const all = element('input');
  all.type = 'checkbox';
  const allLabel = element('label');
  allLabel.append(all, element('span', '', local(['全选可合并差异', 'Select mergeable differences'])));
  listHeading.append(allLabel);
  differences.append(listHeading, list);
  area.append(combined, documents, differences);
  const notice=element('section','word-compare-warning');
  notice.setAttribute('role','alertdialog');
  notice.hidden=true;
  let pending:WordComparison|undefined;
  const acknowledged=new Set<string>();
  const revisions=(v:WordComparison)=>JSON.stringify([v.document,v.reference].map(x=>[x.name,x.revision]).sort());
  const cancel=button(local(['取消','Cancel']),()=>dialog.close(),undefined,'flat-button');
  const proceed=button(local(['继续比较','Continue comparison']),()=>{
    if(!pending)return;
    acknowledged.add(revisions(pending));
    comparison=pending;
    pending=undefined;
    notice.hidden=true;
    active='';
    render();
    mode.focus();
  },undefined,'primary-button');
  notice.append(element('strong','',local(['文稿含有修订','Tracked changes detected'])),
    element('p','',local(['比较时将现有修订视为已接受。两份文稿中的修订记录会保留。','The comparison treats existing changes as accepted. Both documents retain their revisions.'])),cancel,proceed);
  area.append(notice);

  const footer = element('div', 'word-compare-footer');
  const state = element('span', 'word-compare-status muted');
  state.setAttribute('role', 'status');
  const error = element('span', 'word-compare-error');
  error.setAttribute('role', 'alert');
  const merge = textButton(local(['合并所选差异', 'Merge selected differences']), () => { void apply() }, 'git-merge');
  merge.hidden = !options.merge;
  footer.append(state, error);
  const report=textButton(local(['新建差异报告','New comparison report']),()=>{void createReport()},'file-plus');
  if(options.createReport)footer.append(report);
  footer.append(merge);
  if (options.action) footer.append(textButton(local(options.action.caption), options.action.run, 'save-all'));
  dialog.append(heading, toolbar, area, footer);

  let comparison: WordComparison | undefined;
  let stateError = '';
  let active = '';
  let part: 'del'|'ins'|undefined;
  let controller: AbortController | undefined;
  let merging = false;
  let granularity: Granularity = 'word';
  const selection = new Set<string>();
  const changes = () => (comparison?.content.changes ?? []).filter(change => {
    if(change.areas?.some(tag=>disabledAreas.has(tag)))return false;
    if(disabledAreas.has('matchCase')&&change.before!==change.after&&change.before.toLowerCase()===change.after.toLowerCase()
      && (change.kind==='text'||change.kind==='structure'))return false;
    return filter.value==='all'||(filter.value==='format')===['run-format','paragraph-format'].includes(change.kind);
  });
  const scope = () => changes().filter(change => change.mergeable);
  const label = (change: Change) => local((change.kind==='structure'&&change.areas?.[0]&&categories[change.areas[0]])
    || names[change.kind] || structure);
  const formatValue = (value: unknown) => value === undefined || value === null ? local(['默认', 'Default'])
    : typeof value === 'boolean' ? local(value ? ['开启', 'On'] : ['关闭', 'Off'])
    : String(value);

  function controls(): void {
    const busy = Boolean(controller) || merging || Boolean(pending);
    display.disabled=busy;
    sources.disabled=busy||!comparison||display.value!=='result';
    toolbar.inert=footer.inert=Boolean(pending);
    notice.hidden=!pending;
    documents.inert=differences.inert=Boolean(pending);
    const eligible = scope();
    swap.disabled = expand.disabled = busy;
    report.disabled=busy||!comparison||!changes().length;
    for(const control of settings.querySelectorAll('input'))control.disabled=busy||control.name==='insertions';
    swap.setAttribute('aria-pressed', String(reversed));
    merge.hidden = listHeading.hidden = reversed || !options.merge;
    all.checked = eligible.length > 0 && eligible.every(change => selection.has(change.id));
    all.indeterminate = selection.size > 0 && !all.checked;
    all.disabled = reversed || busy || !options.editable() || !eligible.length;
    merge.disabled = reversed || busy || !options.editable() || !selection.size;
    previous.disabled = next.disabled = busy || !changes().length;
    reload.disabled = mode.disabled = filter.disabled = busy;
    error.textContent = stateError;
    if (pending) {
      state.textContent='';
      cancel.focus();
    } else if (busy) {
      state.textContent = merging ? local(['正在合并…', 'Merging…']) : local(['正在比对…', 'Comparing…']);
    } else if (reversed && comparison) {
      state.textContent = changes().length + ' ' + local(['处差异 · 互换后只能查看，换回原稿可合并', 'differences · Swap back to merge into the open document']);
    } else if (!options.merge && comparison && changes().length) {
      state.textContent = changes().length + ' ' + local(['处差异', 'differences']);
    } else if (!options.editable() && changes().length) {
      state.textContent = local(['进入编辑标记视图后可合并', 'Switch to editing in All markup to merge']);
    } else if (comparison) {
      state.textContent = changes().length
        ? changes().length + ' ' + local(['处差异', 'differences']) + ' · ' + selection.size + ' ' + local(['项已选', 'selected'])
        : local(['没有发现差异', 'No differences found']);
    } else {
      state.textContent = '';
    }
  }

  function pick(id: string, fragment?:'del'|'ins'): void {
    const choice = changes().find(change => change.id === id);
    if (!choice) return;
    active = id;
    part=fragment;
    if(part)state.dataset.fragment=part;
    else delete state.dataset.fragment;
    state.dataset.position=String(changes().findIndex(change=>change.id===id)+1);
    for (const row of list.querySelectorAll<HTMLElement>('[data-word-compare-change]')) {
      row.dataset.active = String(row.dataset.wordCompareChange === id);
    }
    for (const mark of excerpts.querySelectorAll<HTMLElement>('[data-word-comparison-mark]')) {
      mark.dataset.active = String((mark.dataset.wordComparisonMark ?? '').split(' ').includes(id));
    }
    for(const row of area.querySelectorAll('[data-word-compare-row="'+choice.row+'"]'))row.scrollIntoView({block:'nearest'});
    for(const entry of mergedText.querySelectorAll<HTMLElement>('[data-change]')) {
      const on=entry.dataset.change===id && (!fragment || entry.localName===fragment);
      entry.dataset.active=String(on);
      if(on&&fragment)entry.scrollIntoView({block:'nearest'});
    }
    list.querySelector('[data-word-compare-change="' + CSS.escape(id) + '"]')?.scrollIntoView({ block: 'nearest' });
  }

  function step(delta: -1 | 1): void {
    // Navigate the two revision marks separately. Their merge operation and
    // history entry remain atomic so one half cannot lose the original text.
    const stops: {id:string;fragment?:'del'|'ins'}[]=[];
    for(const item of changes()){
      if(display.value==='result' && item.kind==='text' && item.before && item.after)
        stops.push({id:item.id,fragment:'del'},{id:item.id,fragment:'ins'});
      else stops.push({id:item.id});
    }
    if(!stops.length)return;
    const matches=(stop:typeof stops[number])=>stop.id===active && (!part || stop.fragment===part);
    const selected=delta===1?stops.findLastIndex(matches):stops.findIndex(matches);
    const index=selected<0?(delta===1?0:stops.length-1):(selected+delta+stops.length)%stops.length;
    const stop=itemAt(stops, index);
    pick(stop.id,stop.fragment);
  }

  function column(side: Side | undefined, items: Change[], key: 'left' | 'right'): HTMLElement {
    const cell = element('div', 'word-compare-excerpt');
    if (!side) return cell;
    const spans = items.flatMap(item => {
      const position = item[key] ?? { start: 0, end: side.text.length };
      return position.start < position.end ? [{ ...position, id: item.id }] : [];
    });
    const bounds = [...new Set([0, side.text.length, ...spans.flatMap(span => [span.start, span.end])])].sort((a, b) => a - b);
    for (const [i, start] of bounds.slice(0, -1).entries()) {
      const end = itemAt(bounds, i + 1);
      const text = side.text.slice(start, end);
      const ids = spans.filter(span => span.start <= start && end <= span.end).map(span => span.id);
      if (!ids.length) cell.append(text);
      else {
        const mark = element('mark', 'word-compare-mark ' + key, text);
        mark.dataset.wordComparisonMark = ids.join(' ');
        mark.addEventListener('click', () => pick(ids.includes(active) ? active : itemAt(ids, 0)));
        cell.append(mark);
      }
    }
    return cell;
  }

  function resultRow(left:Side|undefined,right:Side|undefined,items:Change[],index:number) {
    const row=element('div','word-compare-excerpt');
    row.dataset.wordCompareRow=String(index);
    const text=right?.text??'';
    let cursor=0;
    function mark(kind:'del'|'ins'|'span',value:string,item:Change) {
      const node=element(kind,'',value);
      node.dataset.change=item.id;
      node.onclick=()=>pick(item.id,kind==='span'?undefined:kind);
      row.append(node);
    }
    for(const item of items) {
      if(item.kind==='structure'||item.kind==='paragraph-format'||item.kind==='move-paragraph')continue;
      const start=item.right?.start??0;
      if(start<cursor)continue;
      row.append(text.slice(cursor,start));
      if(item.kind==='run-format')mark('span',item.after,item);
      else {
        if(item.before)mark('del',item.before,item);
        if(item.after)mark('ins',item.after,item);
      }
      cursor=item.right?.end??text.length;
    }
    row.append(text.slice(cursor));
    for(const item of items) {
      if(item.kind!=='structure'&&item.kind!=='paragraph-format'&&item.kind!=='move-paragraph')continue;
      mark('span',' · '+label(item)+(item.kind==='structure'&&left?.text?' · '+left.text:''),item);
    }
    return row;
  }

  function render(): void {
    const stacked=display.value==='result' && Boolean(comparison);
    area.dataset.view=stacked?'result':'parallel';
    area.dataset.sources=stacked?sources.value:'both';
    combined.hidden=!stacked;
    mergedText.replaceChildren();
    if (!comparison) {
      columns.replaceChildren();
      excerpts.replaceChildren();
      list.replaceChildren();
      controls();
      return;
    }
    const { document: original, reference, content } = comparison;
    const left = element('span', '', local(options.columns?.[0] ?? ['原稿', 'Original']) + ' · ' + original.name);
    const right = element('span', '', local(options.columns?.[1] ?? ['对照稿', 'Revised']) + ' · ' + reference.name
      + (reference.version ? ' · ' + reference.version.slice(0, 12) : ''));
    if (reference.version) right.title = reference.version;
    if (options.merge && !reversed) left.append(' · '+local(['合并到此稿','Merge destination']));
    columns.replaceChildren(left, right);
    const byRow = new Map<number, Change[]>();
    for (const item of changes()) {
      const previous = byRow.get(item.row) ?? [];
      previous.push(item);
      byRow.set(item.row, previous);
    }
    if(stacked){
      const original=element('div','word-compare-source');
      const revision=element('div','word-compare-source');
      content.rows.forEach(({left,right},index)=>{
        const items=byRow.get(index)??[];
        mergedText.append(resultRow(left,right,items,index));
        for(const [parent,key,side] of [[original,'left',left],[revision,'right',right]] as const){
          const cell=column(side,items,key);
          cell.dataset.wordCompareRow=String(index);
          parent.append(cell);
        }
      });
      excerpts.replaceChildren(original,revision);
    } else excerpts.replaceChildren(...content.rows.map(({ left, right, kind }, index) => {
      const row = element('div', 'word-compare-row');
      row.dataset.wordCompareRow = String(index);
      row.dataset.kind = kind;
      const items = byRow.get(index) ?? [];
      row.append(column(left, items, 'left'), column(right, items, 'right'));
      return row;
    }));
    list.replaceChildren(...changes().map(item => {
      const row = element('div', 'word-compare-change');
      row.dataset.wordCompareChange = item.id;
      row.dataset.kind = item.kind;
      row.dataset.mergeable = String(!reversed && Boolean(options.merge) && item.mergeable);
      const checkbox = element('input');
      checkbox.type = 'checkbox';
      checkbox.hidden = reversed || !options.merge;
      checkbox.checked = selection.has(item.id);
      checkbox.disabled = reversed || !item.mergeable || !options.editable();
      checkbox.setAttribute('aria-label', local(['选择差异', 'Select difference']) + ' · ' + label(item) + ' · ' + (item.after || item.before).slice(0, 100));
      checkbox.addEventListener('change', () => {
        if (checkbox.checked) selection.add(item.id);
        else selection.delete(item.id);
        pick(item.id);
        controls();
      });
      const heading = button(label(item), () => pick(item.id), undefined, 'word-compare-locate');
      heading.dataset.wordCompareLocate = item.id;
      if (!item.mergeable) heading.title = local(['此差异可查看', 'This difference can be reviewed']);
      const beforeAfter = element('div', 'word-compare-description');
      if (item.before) beforeAfter.append(element('span', 'word-compare-before', item.before));
      if (item.after && item.after !== item.before) beforeAfter.append(element('span', 'word-compare-after', item.after));
      for (const { name, before, after } of item.properties ?? []) {
        beforeAfter.append(element('span', 'word-compare-property', local(properties[name] ?? [name, name]) + ' · '
          + formatValue(before) + ' → ' + formatValue(after)));
      }
      heading.append(beforeAfter);
      row.append(checkbox, heading);
      return row;
    }));
    delete state.dataset.position;
    delete state.dataset.fragment;
    part=undefined;
    if (active) pick(active);
    controls();
  }

  all.addEventListener('change', () => {
    selection.clear();
    if (all.checked) for (const change of scope()) selection.add(change.id);
    for (const row of list.querySelectorAll<HTMLElement>('[data-word-compare-change]')) {
      const control = row.querySelector('input');
      if (control) control.checked = selection.has(row.dataset.wordCompareChange ?? '');
    }
    controls();
  });

  async function load(): Promise<void> {
    controller?.abort();
    const loading = new AbortController();
    controller = loading;
    granularity = mode.value === 'character' ? 'character' : 'word';
    comparison = undefined;
    active = '';
    selection.clear();
    stateError = '';
    render();
    try {
      const value = await options.read(granularity, loading.signal, reversed);
      if (controller !== loading || loading.signal.aborted) return;
      if(options.allowSwap&&value.content.hasRevisions&&!acknowledged.has(revisions(value)))pending=value;
      else comparison = value;
      active = options.allowSwap ? '' : changes()[0]?.id ?? '';
    } catch (reason) {
      if (!loading.signal.aborted) stateError = reason instanceof Error ? reason.message : String(reason);
    } finally {
      if (controller === loading) {
        controller = undefined;
        render();
      }
    }
  }

  async function createReport():Promise<void>{
    if(!comparison||!options.createReport||merging||controller)return;
    const visible=changes();
    if(!visible.length)return;
    const lines=[
      local(['文档比较','Document comparison'])+' · '+visible.length,
      local(['原稿','Original'])+' · '+comparison.document.name,
      local(['修订稿','Revised'])+' · '+comparison.reference.name,
    ];
    for(const [index,item] of visible.entries()){
      const details=(item.properties??[]).map(p=>local(properties[p.name]??[p.name,p.name])+' '+formatValue(p.before)+' → '+formatValue(p.after));
      lines.push((index+1)+'. '+label(item)+' · '+(item.before||'∅')+' → '+(item.after||'∅')+
        (details.length?'  ('+details.join(', ')+')':''));
    }
    const draft=lines.map(line=>line.replace(/[\r\n]+/gu,' ↵ ')).join('\n');
    if(lines.length>1000||draft.length>5_000_000){
      stateError=local(['差异过多，请先筛选差异。','Filter the differences before creating this report.']);
      controls();
      return;
    }
    merging=true;
    stateError='';
    controls();
    state.textContent=local(['正在创建报告…','Creating report…']);
    try {
      await options.createReport(draft);
      if(dialog.open)dialog.close();
    } catch(reason) {
      stateError=reason instanceof Error?reason.message:String(reason);
    } finally {
      merging=false;
      if(dialog.isConnected)render();
    }
  }

  async function apply(): Promise<void> {
    if (reversed || !options.merge || !comparison || !selection.size || !options.editable() || merging) return;
    stateError = '';
    merging = true;
    controls();
    for (const input of list.querySelectorAll('input')) input.disabled = true;
    try {
      await options.merge(comparison, [...selection], granularity);
      dialog.close();
    } catch (reason) {
      stateError = reason instanceof Error ? reason.message : String(reason);
    } finally {
      merging = false;
      if (dialog.isConnected) render();
    }
  }

  dialog.addEventListener('close', () => {
    controller?.abort();
    dialog.remove();
  }, { once: true });
  document.body.append(dialog);
  dialog.showModal();
  void load();
  return { dispose: () => dialog.close() };
}
