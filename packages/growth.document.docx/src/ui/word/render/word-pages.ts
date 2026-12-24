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
import { cloneWordElement } from '../../word-dom.js';
import { omitUndefined, optionalField, object, records as items, itemAt } from '@mokrew/contracts/field-values';
import { balanceDocxColumns, docxOrphanLines, docxConstraintOrigins, docxFloatFeedback, sameDocxFloatPositions, docxContinuationLimit, type DocxLayoutProfile, exactLineExtent, exactLineGrid, fragmentRoom, paragraphPlacement, reflowKeys, docxCheckpointIdentity, resumeDocxPageCheckpoint, saveDocxPageCheckpoint, type DocxTableCursor } from '@mokrew/docx-shared/reflow';
import { continueNote, continueParagraph, continueTable, noteCursor, tableCursor, type WordPageState, type WordPageTransfer } from './word-continuation.js';
import { wordFragmentStart, planWordParagraphSplit } from './word-paragraph-flow.js';
import { pageNumberText } from '@mokrew/docx-shared/note-numbering';
import { wordChapterNumbers } from '@mokrew/docx-shared/chapter-numbering';
import { startWordReflow, type WordReflowCache, type WordReflowPass } from './word-reflow.js';
import { recordWordBreak, recordWordPageUsage, wordDeviceScale } from './word-page-metrics.js';
import { paintWordDropCaps } from './word-typography-layout.js';
import { element } from '@mokrew/workbench/ui/elements';
import { paintWordPageMargins } from './word-page-margins.js';
import { fitWordFootnote, measureWordFootnoteStart } from './word-footnotes.js';
import { paintWordParagraphBorders } from './word-paragraph-surface.js';
import { captureWordInlineStyles, layoutWordTabs, paintWordTabBars, restoreWordInlineStyles } from './word-tabs.js';
import { expandWordTableMerges, measureWordTableContinuation, planWordTableRowSplit, wordTableFragment, wordTableGeometry, wordTableStartHeight } from './word-table-pagination.js';
import { floatingWordPlacements, paintFloatingWordObjects, type WordFloatingFrame, type WordFloatingPlacement } from './word-floating-layout.js';
import { planWordWrappedParagraph } from './word-wrapped-paragraph.js';
import { wordFloatingTableOrigin } from './word-floating-table.js';
import { wordPageFieldText } from '@mokrew/docx-shared/pagination';
import { paintWordReferencePageFields } from './word-field-pagination.js';
import { wordFootnoteCounter, wordFootnotesRestartByPage } from '@mokrew/docx-shared/note-numbering';

type Fields = Record<string, unknown>;
type RenderBlock = (block: Fields, story?: true) => HTMLElement;

const visibleBlocks = (value: unknown) => items(value).filter(block => block.inParagraph !== true);
const points = (value: unknown, fallback: number): number =>
  typeof value === 'number' && Number.isFinite(value) ? value : fallback;
const pixels = (point: number): number => point * 4 / 3;

type Break = 'page' | 'column';
type PageChunk = { block: Fields; before?: Break; breakOrdinal?: number; breakParagraph?: string; breakFormat?: boolean; continues?: boolean };
type Margin = { top: number; right: number; bottom: number; left: number };
type PageStories = { header?: HTMLElement; footer?: HTMLElement };
type Paper = { node: HTMLDivElement; section: Fields; margin: Margin; width: number; height: number; used: number;
  notes: HTMLElement[]; separator?: HTMLElement; reserved: number; stories: PageStories; first: boolean; blank: boolean };
type WordPageLayout = { papers: Paper[]; checkpoint?:WordPageState; revisedFootnoteLabels?: ReadonlyMap<string, string> };

// Spacing belongs to the logical neighbours. Resolve it once before
// measuring or splitting, including a table cell's outside edges.
export function applyWordContextSpacing(blocks: Fields[], nodes: HTMLElement[], cell=false) {
  for (let i=0;i<blocks.length;i++) {
    const block=itemAt(blocks, i);
    const node=nodes[i];
    if (block.type!=='paragraph'||!node) continue;
    const style=object(block.paragraphFormat);
    const sibling=(other?:Fields)=>other?.type==='paragraph' && other.styleId===block.styleId;
    if ((style.contextualSpacing===true && sibling(blocks[i-1])) ||
        (cell && i===0 && style.spaceBeforeAuto===true)) node.style.marginTop='0px';
    if ((style.contextualSpacing===true && sibling(blocks[i+1])) ||
        (cell && i===blocks.length-1 && style.spaceAfterAuto===true)) node.style.marginBottom='0px';
    const previous=nodes[i-1];
    if (previous && node.dataset.wordBorders && node.dataset.wordBorders===previous.dataset.wordBorders) {
      // Keep the collapsed paragraph gap inside the shared border and shading.
      const after=previous.style.marginBottom||'0px',before=node.style.marginTop||'0px';
      previous.style.paddingBottom='calc('+(previous.style.paddingBottom||'0px')+' + max('+after+', '+before+'))';
      previous.style.marginBottom=node.style.marginTop='0px';
    }
  }
}

function explicitPages(block: Fields, documentStart: boolean): PageChunk[] {
  let before: Break | undefined = object(block.paragraphFormat).pageBreakBefore === true ? 'page' : undefined;
  let breakFormat = before === 'page';
  let breakOrdinal: number | undefined;
  const breakParagraph = typeof block.id === 'string' && !block.wordAltChunkPath && !block.parentContentControlId ? block.id : undefined;
  const runs = items(block.runs);
  const hard = (run: Fields) => {
    const kind = object(run.break).kind;
    return kind === 'page' || kind === 'column' ? kind : undefined;
  };
  if (!runs.some(hard)) return [{ block, ...optionalField('before', before), breakFormat, ...optionalField('breakParagraph', breakParagraph) }];
  const pages: PageChunk[] = [];
  let chunk: Fields[] = [];
  let offset = 0;
  let chunkOffset = 0;
  function push(continues: boolean): void {
    // Even a zero-length fragment between two explicit breaks is an editable
    // position in the same AST paragraph. A stale renderer hint alone must
    // neither create a fragment nor prevent its normal empty-line placeholder.
    if (chunk.every(run => run.lastRenderedPageBreak === true)) chunk = [];
    pages.push({ block: { ...block, wordSourceParagraph: block,
      wordSourceOffset: chunkOffset, runs: chunk, text: chunk.map(run => run.text ?? '').join('') },
      ...optionalField('before', before), breakFormat, ...optionalField('breakOrdinal', breakOrdinal), ...optionalField('breakParagraph', breakParagraph), continues });
    chunk = [];
  }
  for (const run of runs) {
    offset += typeof run.text === 'string' ? run.text.length : 0;
    const kind = hard(run);
    if (!kind) chunk.push(run);
    else {
      push(true);
      before = kind;
      chunkOffset = offset;
      breakFormat = false;
      breakOrdinal = typeof run.hardBreakOrdinal === 'number' && !run.revision && !run.field ? run.hardBreakOrdinal : undefined;
    }
  }
  push(false);
  // At document start a leading hard page break explicitly creates a first
  // blank page. Elsewhere move the paragraph without a duplicate empty line.
  const firstPageBreak = documentStart && pages[1]?.before === 'page';
  if (!firstPageBreak && !pages[0]?.before && !items(pages[0]?.block.runs).length) pages.shift();
  return pages;
}

function paperMargin(layout: Fields, settings: Fields, index: number): { margin: Margin; gutterSide: keyof Margin } {
  const margins = object(layout.margins);
  const margin = { top: 0, right: 0, bottom: 0, left: 0 };
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    const value=points(margins[side],36);
    // A signed vertical margin fixes the body edge at the given distance.
    // Negative values opt out of expansion for a taller header or footer.
    margin[side]=pixels(side==='top'||side==='bottom' ? Math.abs(value) : Math.max(0,value));
  }
  const mirrored = settings.mirrorMargins === true && index % 2 === 0;
  if (mirrored) [margin.left, margin.right] = [margin.right, margin.left];
  const gutterSide = settings.gutterAtTop === true && !settings.mirrorMargins ? 'top'
    : mirrored !== (layout.rightToLeftGutter === true) ? 'right' : 'left';
  margin[gutterSide] += pixels(Math.max(0, points(layout.gutter, 0)));
  return { margin, gutterSide };
}

function columnsFor(layout: Fields, width: number) {
  const properties = object(layout.columns);
  const authored = items(properties.items);
  const count = Math.max(1, Math.min(45, Math.floor(points(properties.count, 1))));
  const equalGap = Math.max(0, pixels(points(properties.spacing, 36)));
  const equalWidth = Math.max(1, (width - equalGap * (count - 1)) / count);
  const columns = Array.from({ length: count }, (_, index) => ({
    width: Math.max(1, points(authored[index]?.width, equalWidth * 3 / 4) * 4 / 3),
    gap: index === count - 1 ? 0 : Math.max(0, points(authored[index]?.spacing, equalGap * 3 / 4) * 4 / 3),
  }));
  // A narrower paper or a larger margin can leave fixed-width columns outside
  // the text area. Fit them for this layout pass without rewriting their sizes.
  const content = columns.reduce((sum, column) => sum + column.width, 0);
  const gaps = columns.reduce((sum, column) => sum + column.gap, 0);
  if (content + gaps > width + .001) {
    const available = Math.max(1, width);
    const gapScale = gaps > available - count ? available / (content + gaps) : 1;
    const scale = (available - gaps * gapScale) / content;
    for (const column of columns) {
      column.width *= scale;
      column.gap *= gapScale;
    }
  }
  return columns;
}

// A vertical section consumes the column's width as paragraphs are added.
// Keep each editable paragraph and its source offsets intact. Only the
// pagination pass sees the strip as one block, bounded by each hard break.
function verticalBands(flow: (PageChunk & {node: HTMLElement})[], probe: HTMLElement, width: number, height: number) {
  const bands: typeof flow = [];
  for (const {node} of flow) {
    if (!node.dataset.wordVerticalFlow) continue;
    const before = node.style.marginTop;
    const after = node.style.marginBottom;
    node.style.margin = '0';
    node.style.marginBlockStart = before;
    node.style.marginBlockEnd = after;
    node.style.maxInlineSize = height + 'px';
  }
  const advances = flow.map(({node}) => {
    if (!node.dataset.wordVerticalFlow) return 0;
    const style = getComputedStyle(node);
    return node.getBoundingClientRect().width + (parseFloat(style.marginLeft) || 0) + (parseFloat(style.marginRight) || 0);
  });
  let band: HTMLElement | undefined;
  let used = 0;
  for (const [i, item] of flow.entries()) {
    const direction = item.node.dataset.wordVerticalFlow;
    if (!direction) {
      band = undefined;
      bands.push(item);
      continue;
    }
    const wrap = band && used + itemAt(advances, i) > width + .05;
    if (!band || item.before || wrap || direction !== band.dataset.wordVerticalBand) {
      band = element('div', 'word-vertical-band');
      band.dataset.wordVerticalBand = direction;
      band.style.display = 'flex';
      band.style.alignItems = 'flex-start';
      band.style.flexDirection = item.node.style.writingMode === 'vertical-rl' ? 'row-reverse' : 'row';
      bands.push(omitUndefined({...item, node:band, before:item.before ?? (wrap ? 'column' as const : undefined)}));
      used = 0;
    }
    item.node.style.flex = 'none';
    band.append(item.node);
    used += itemAt(advances, i);
  }
  probe.replaceChildren(...bands.map(item => item.node));
  return bands;
}

function blockSize(node: HTMLElement) {
  const style = getComputedStyle(node);
  const before = parseFloat(style.marginTop) || 0;
  const after = parseFloat(style.marginBottom) || 0;
  const rect=node.getBoundingClientRect();
  const available=rect.width-(parseFloat(style.textIndent)||0);
  const required=parseFloat(style.fontSize)||1;
  const equationWidth=node.hasAttribute('data-word-contains-math')?
    Array.from(node.querySelectorAll('math')).reduce((max,m)=>Math.max(max,m.scrollWidth,m.getBoundingClientRect().width,
      m.firstElementChild?.getBoundingClientRect().width??0),0):0;
  const exact = node.tagName==='P' && node.dataset.wordLineRule==='exact'
    && !node.querySelector('img,canvas,svg,math,video') && !parseFloat(style.paddingBlockStart)
    && !parseFloat(style.paddingBlockEnd) && !parseFloat(style.borderBlockStartWidth) && !parseFloat(style.borderBlockEndWidth);
  const pitch = node.style.lineHeight.endsWith('pt') ? pixels(parseFloat(node.style.lineHeight)) : parseFloat(style.lineHeight);
  const extent = exact ? exactLineExtent(rect.height,pitch,1/64) : rect.height;
  return { before, after, height: extent + before + after,
    ...(exact ? optionalField('lineGrid',exactLineGrid(rect.height,pitch,1/64)) : {}),
    ...(equationWidth>available+.5?{equationOverflow:{available,required:equationWidth}}:{}),
    ...(available<required && node.tagName==='P' ? {narrow:{available,required}} : {}) };
}

function paintNoteReferenceLabel(marker: HTMLAnchorElement, label: string): void {
  const current = marker.textContent ? ' ' + marker.textContent : '';
  const accessible = marker.getAttribute('aria-label') ?? '';
  const title = current && accessible.endsWith(current) ? accessible.slice(0, -current.length) : accessible;
  marker.textContent = label;
  marker.setAttribute('aria-label', label ? title + ' ' + label : title);
}

function repaintFootnoteLabels(papers: readonly Paper[], labels: ReadonlyMap<string, string>): void {
  for (const { node } of papers) {
    for (const marker of node.querySelectorAll<HTMLAnchorElement>('a[data-word-note-ref]')) {
      const label = marker.dataset.wordNoteRef && labels.get(marker.dataset.wordNoteRef);
      if (label !== undefined) paintNoteReferenceLabel(marker, label);
    }
    for (const entry of node.querySelectorAll<HTMLElement>('[data-word-note-key]')) {
      const label = entry.dataset.wordNoteKey && labels.get(entry.dataset.wordNoteKey);
      if (label !== undefined && entry.firstElementChild) entry.firstElementChild.textContent = label;
    }
  }
}

export function wordPages(word: Fields, viewport: HTMLElement, render: RenderBlock, editStories = false,
  frames = new Map<string, WordFloatingFrame>(), watermark?: (mark: Fields) => HTMLElement | undefined,
  borderImage?: (resource: string) => Promise<string>, hiddenBlocks?: ReadonlySet<number>,
  reflow?:{cache:WordReflowCache;view:Fields}, profile?:DocxLayoutProfile, transfer?:WordPageTransfer): HTMLElement[] {
  const fullLayout=docxContinuationLimit(word);
  if(fullLayout && transfer?.resume)throw Object.assign(new Error('此版式需要从头完整分页'),{code:'docx-checkpoint-stale'});
  if(fullLayout)transfer=undefined;
  // A first measurement discovers the actual font families. Bind a cursor
  // only once those families have been resolved, and verify before resuming.
  const identity=(job:WordPageTransfer)=>docxCheckpointIdentity(word,job.revision,[
    typeof job.environment==='function' ? job.environment() : job.environment,
    profile,editStories,window.devicePixelRatio,wordDeviceScale(),hiddenBlocks && [...hiddenBlocks]]);
  const resume=transfer?.resume ? resumeDocxPageCheckpoint(identity(transfer),transfer.resume) : undefined;
  let checkpoint:WordPageState|undefined;
  let active:WordReflowPass|undefined;
  let pinned:Map<string,number>|undefined;
  const layout = (floating:readonly WordFloatingPlacement[],labels:ReadonlyMap<string,string>) => {
    active=!fullLayout && !transfer && reflow && document.fonts.status==='loaded'
      ? startWordReflow(reflow.cache,word,{...reflow.view,noteLabels:[...labels],folded:hiddenBlocks && [...hiddenBlocks],layoutProfile:profile}) : undefined;
    const result=layoutWordPages(word,viewport,render,editStories,frames,floating,watermark,labels,hiddenBlocks,active,profile,resume,pinned?undefined:transfer?.after,
      transfer?.pause ? ()=>!!floating.length || ![...frames.values()].some(({picture})=>
        object(picture.anchor).wrap !== 'none') : undefined,pinned);
    checkpoint=result.checkpoint;
    return result;
  };
  let footnoteLabels: ReadonlyMap<string, string> = new Map<string, string>();
  function compose(floating: readonly WordFloatingPlacement[]): Paper[] {
    let result = layout(floating,footnoteLabels);
    // A restart can change the measured width of the reference and the note.
    for (let pass = 0; pass < 4 && result.revisedFootnoteLabels; pass++) {
      footnoteLabels = result.revisedFootnoteLabels;
      frames.clear();
      result = layout(floating,footnoteLabels);
    }
    if (result.revisedFootnoteLabels) {
      footnoteLabels = result.revisedFootnoteLabels;
      repaintFootnoteLabels(result.papers, footnoteLabels);
    }
    return result.papers;
  }
  let papers = compose(resume?.wrap??[]);
  if (frames.size) {
    let placements = floatingWordPlacements(papers, viewport, frames,resume?.completed);
    // Recompose floating objects with the measured anchors before adding margin decorations.
    const history:WordFloatingPlacement[][]=[];
    while (placements.some(item => item.anchor.wrap !== 'none')) {
      history.push(placements);
      frames.clear();
      papers = compose(placements);
      const next = floatingWordPlacements(papers, viewport, frames,resume?.completed);
      if(transfer?.pause && checkpoint)
        next.push(...placements.filter(item=>item.page>=papers.length));
      const result=docxFloatFeedback(history,next);
      placements=next;
      if(result.action==='continue')continue;
      if(result.action==='pin'){
        // Feedback crosses the proposed physical cut. Require a new complete
        // pass for this revision instead of publishing a speculative prefix.
        if(resume)throw Object.assign(new Error('浮动对象需要完整分页'),{code:'docx-checkpoint-stale'});
        pinned=new Map<string, number>();
        for(const item of result.pinned)if(result.changed.has(item.id)) {
          pinned.set(item.anchorParagraph,Math.max(pinned.get(item.anchorParagraph)??0,item.page));
        }
        frames.clear();
        papers=compose(result.pinned);
        placements=floatingWordPlacements(papers,viewport,frames);
        const fixed=sameDocxFloatPositions(result.pinned,placements);
        for(const item of placements)if(result.changed.has(item.id)){
          const node=itemAt(papers, item.page).node;
          recordWordBreak(node,result.reason,item.id,0,item.height,itemAt(papers, item.page).height-item.y);
          const frame=frames.get(item.id)?.frame;
          if(frame){
            frame.dataset.wordFloatResolution=fixed?'pinned':'limited';
            frame.dataset.wordFloatPeriod=String(result.period);
            if(!fixed)frame.title='绕排位置未收敛 / Object wrap did not stabilize';
          }
        }
      }
      break;
    }
    paintFloatingWordObjects(papers, placements, frames);
  }
  paintWordPageMargins(word, papers, viewport, borderImage, resume, checkpoint);
  if(checkpoint && transfer?.receive)transfer.receive(saveDocxPageCheckpoint(identity(transfer),checkpoint));
  if (active && papers.length) itemAt(papers, 0).node.dataset.wordReflow=active.finish();
  else if (reflow && !transfer) {
    reflow.cache.generation = (reflow.cache.generation ?? 0) + 1;
    delete reflow.cache.last;
  }
  if(fullLayout && papers[0])papers[0].node.dataset.wordFullLayout=fullLayout;
  return papers.map(paper => paper.node);
}

function layoutWordPages(word: Fields, viewport: HTMLElement, render: RenderBlock, editStories: boolean,
  frames: Map<string, WordFloatingFrame>, floating: readonly WordFloatingPlacement[], watermark: ((mark: Fields) => HTMLElement | undefined) | undefined,
  footnoteLabels: ReadonlyMap<string, string>, hiddenBlocks?: ReadonlySet<number>, reflow?:WordReflowPass,profile?:DocxLayoutProfile,
  resume?:WordPageState, checkpointAfter?:number, pause? : ()=>boolean, pinned?:ReadonlyMap<string,number>): WordPageLayout {
  const completed=resume?.completed??0;
  let checkpointState:WordPageState|undefined;
  const deviceScale = wordDeviceScale();
  const blocks = items(word.blocks);
  const originalSections = items(word.sections);
  const sections = originalSections.length ? originalSections : [{ startBlockIndex: 0, endBlockIndex: blocks.length, pageLayout: word.pageLayout }];
  const pages: Paper[] = [];
  const noteStories = new Map<string, Fields>();
  for (const type of ['footnote', 'endnote']) for (const note of items(word[type + 's'])) {
    if (typeof note.id === 'string') noteStories.set(type + ':' + note.id, note);
  }
  const labels = new Map<string, string>();
  const countFootnotes = wordFootnoteCounter(word);
  const footnoteSections = new Map<string, Fields>();
  const footnotePages = new Map<string, number>();
  const restartByPage = wordFootnotesRestartByPage(word, sections);
  const countEndnotes = wordFootnoteCounter(word,'endnote');
  const pendingEndnotes = new Map<string,Fields>();
  const customNotes = new Set<string>();
  const position = (section:Fields,type:string) => object(object(section.noteNumbering)[type]).position ??
    object(object(word.noteNumbering)[type]).position;
  const assignedFootnotes = new Set<string>(resume?.numbering.assigned);
  const owners=new Map<string,number>();
  if(resume){
    for(const [key,index] of resume.numbering.owners)if(index<resume.section){
      const source=itemAt(sections, index);
      countFootnotes({section:source});
      owners.set(key,index);
      if(restartByPage)footnoteSections.set(key,source);
    }
    for(const [key,n] of resume.numbering.pages)footnotePages.set(key,n);
    for(const [key,label] of resume.numbering.labels)if(owners.has(key))labels.set(key,label);
  }
  const specialNotes = items(word.noteSpecialStories);
  const settings = object(object(word.settings).flags);
  const officeSettings = object(object(word.settings).officeSettings);
  const reverseMirror = officeSettings.doNotFlipMirrorIndents === true;
  const wrapTableBreak = officeSettings.allowTextAfterFloatingTableBreak === true;
  function labelReference(marker: HTMLAnchorElement, section: Fields): void {
    const key = marker.dataset.wordNoteRef;
    if (!key || !noteStories.has(key)) return;
    let label = labels.get(key);
    if (label === undefined) {
      if (key.startsWith('endnote:')) pendingEndnotes.set(key,section);
      if (marker.dataset.wordCustomMark) {
        label=marker.dataset.wordCustomMark;
        customNotes.add(key);
      } else if (key.startsWith('footnote:')) {
        if(checkpointAfter!==undefined)owners.set(key,sections.indexOf(section));
        const { value, format } = countFootnotes({ section });
        label = footnoteLabels.get(key) ?? pageNumberText(value, format);
        if (restartByPage) footnoteSections.set(key, section);
      } else {
        const {value,format} = countEndnotes({section});
        label = pageNumberText(value,format);
      }
      if (marker.hasAttribute('data-word-note-brackets')) label='['+label+']';
      labels.set(key, label);
      marker.id = 'word-ref-' + key;
    }
    paintNoteReferenceLabel(marker, label);
    marker.href = '#word-note-' + key;
  }
  function noteBody(key: string): HTMLElement {
    const note = noteStories.get(key);
    const entry = element('div', 'word-note-entry');
    entry.dataset.wordNoteKey = key;
    if (!note) return entry;
    const marker = element('a', 'word-note-back', labels.get(key));
    marker.dataset.wordNoteBack = key;
    marker.id = 'word-note-' + key;
    marker.href = '#word-ref-' + key;
    let index = 0;
    const children = visibleBlocks(note.blocks).map(block => {
      const node = render(block);
      if (block.type === 'paragraph') node.dataset.wordNoteParagraph = String(index++);
      return node;
    });
    const content = element('div', 'word-note-content');
    content.append(...(children.length ? children : [element('p', '', String(note.text ?? ''))]));
    if (customNotes.has(key)) {
      const authored = content.querySelector<HTMLElement>('p span:first-child');
      if (authored?.textContent === marker.textContent) authored.hidden = true;
    }
    entry.append(marker, content);
    return entry;
  }
  function noteSeparator(continued: boolean, type: 'footnote'|'endnote'): HTMLElement {
    const kind = continued ? 'continuation-separator' : 'separator';
    const separator = element('div', 'word-note-separator');
    separator.dataset.wordNoteSeparator = kind;
    const stories = specialNotes.filter(story => story.noteType===type);
    const authored = visibleBlocks(stories.find(story => story.kind === kind)?.blocks);
    if (authored.length) separator.append(...authored.map(block => render(block)));
    else {
      const rule = element('span', 'word-note-rule');
      rule.dataset.noteSeparatorMark = kind;
      rule.setAttribute('aria-hidden', 'true');
      separator.append(rule);
    }
    if (continued) {
      const blocks = visibleBlocks(stories.find(story => story.kind==='continuation-notice')?.blocks);
      if (blocks.some(b=>b.text || b.type!=='paragraph')) {
        const notice=element('div','word-note-notice');
        notice.dataset.wordNoteNotice=type;
        notice.append(...blocks.map(block=>render(block)));
        separator.append(notice);
      }
    }
    return separator;
  }
  // The placement loops for rows, notes, columns and paragraphs meet at
  // advance(). Exit only after the current sheet has been sealed. Finish
  // its numbering and margin labels before handing off the logical cursor.
  const paused=Symbol('pause at a physical page boundary');
  try {
  for (const [sectionIndex, section] of sections.entries()) {
    if (resume && sectionIndex<resume.section)continue;
    const start=sectionIndex===resume?.section?resume:undefined;
    const layout = object(section.pageLayout);
    const paperWidth = Math.max(140, pixels(points(layout.width, 612)));
    const paperHeight = Math.max(140, pixels(points(layout.height, 792)));
    const sectionId = typeof section.id === 'string' ? section.id : '';
    if(start && start.sectionId!==sectionId)throw new Error('分页断点的节不匹配');
    const storySizes = new Map<string, { top: number; bottom: number }>();
    function makePaper(first: boolean, blank = false, measuring = false): Paper {
      const node = element('div', 'office-page');
      node.dataset.section = sectionId;
      node.dataset.wordSection = sectionId;
      node.style.setProperty('--word-device-scale', String(deviceScale));
      if (blank) node.dataset.blankSectionPage = '';
      node.style.inlineSize = paperWidth + 'px';
      node.style.minBlockSize = paperHeight + 'px';
      if (typeof word.pageBackground === 'string' && /^[0-9A-F]{6}$/iu.test(word.pageBackground)) {
        node.style.backgroundColor = '#' + word.pageBackground;
        const gradient=object(word.pageBackgroundGradient);
        if(typeof gradient.endColor==='string' && /^[0-9A-F]{6}$/iu.test(gradient.endColor)){
          node.style.backgroundImage='linear-gradient('+(180-Number(gradient.angle))+'deg,#'+word.pageBackground+',#'+gradient.endColor+')';
        }
      }
      const { margin, gutterSide } = paperMargin(layout, settings, completed + pages.length + 1);
      node.dataset.gutterSide = gutterSide;
      // 17.3.1.18 uses the physical page ordinal, including blank pages.
      // MS-DOCX 2.3.2 exchanges the authored inside and outside values.
      const insideAtEnd = (completed + pages.length + 1) % 2 === 1;
      if ((insideAtEnd !== reverseMirror) !== (layout.rightToLeftGutter === true)) {
        node.style.setProperty('--word-swap-indents', '1');
      }
      for (const side of ['top', 'bottom', 'left', 'right'] as const) {
        node.style.setProperty('--page-' + side, margin[side] + 'px');
      }
      const stories: PageStories = {};
      if (!blank && !measuring) {
        const type = first && section.differentFirstPage === true ? 'first'
          : (completed + pages.length + 1) % 2 === 0 && word.evenAndOddHeaders === true ? 'even' : 'default';
        node.dataset.wordStoryType = type;
        const watermarkStory = items(section.headers).find(header => header.type === type);
        const marks = watermark ? items(watermarkStory?.watermarks).map(watermark)
          .filter((node): node is HTMLElement => node !== undefined) : [];
        for (const [key, tag, offsets] of [
          ['headers', 'header', 'headerDistance'], ['footers', 'footer', 'footerDistance'],
        ] as const) {
          const story = items(section[key]).find(item => item.type === type);
          if (!story && !editStories) continue;
          const region = element(tag, 'word-page-story');
          const side = tag === 'header' ? 'top' : 'bottom';
          const distance = pixels(points(layout[offsets], 36));
          region.style[side] = distance + 'px';
          if (editStories) {
            region.dataset.wordStory = tag;
            region.dataset.wordStoryType = type;
            region.tabIndex = 0;
            if (!story) {
              region.dataset.empty = '';
              const hit = Math.min(20, Math.max(0, margin[side]));
              region.style[side] = Math.max(0, Math.min(distance, margin[side] - hit)) + 'px';
              region.style.blockSize = hit + 'px';
            }
          }
          region.append(...visibleBlocks(story?.blocks).map(block => render(block, true)));
          stories[tag] = region;
        }
        let minimum = storySizes.get(type);
        const hasTabs = stories.header?.querySelector('[data-word-tab]') || stories.footer?.querySelector('[data-word-tab]');
        if ((!minimum || hasTabs) && (stories.header || stories.footer)) {
          node.classList.add('word-measure');
          if (stories.header) node.append(stories.header);
          if (stories.footer) node.append(stories.footer);
          viewport.append(node);
          if (stories.header) layoutWordTabs(stories.header);
          if (stories.footer) layoutWordTabs(stories.footer);
          minimum = {
            top: stories.header && stories.header.dataset.empty === undefined
              ? parseFloat(stories.header.style.top) + blockSize(stories.header).height : 0,
            bottom: stories.footer && stories.footer.dataset.empty === undefined
              ? parseFloat(stories.footer.style.bottom) + blockSize(stories.footer).height : 0,
          };
          storySizes.set(type, minimum);
          node.remove();
          node.replaceChildren();
          node.classList.remove('word-measure');
        }
        if (minimum) for (const side of ['top', 'bottom'] as const) {
          if (points(object(layout.margins)[side], 36) < 0) continue;
          margin[side] = Math.max(margin[side], Math.ceil(minimum[side]));
          node.style.setProperty('--page-' + side, margin[side] + 'px');
        }
        if (marks.length) { node.style.isolation = 'isolate'; node.append(...marks) }
        const manuscript = object(object(layout.grid).manuscript);
        const rows = Number(manuscript.rows), columns = Number(manuscript.columns);
        const width = paperWidth-margin.left-margin.right, height = paperHeight-margin.top-margin.bottom;
        if ([rows,columns].every(n => Number.isInteger(n) && n >= 1 && n <= 100)
          && /^[0-9a-f]{6}$/iu.test(String(manuscript.color)) && width > 0 && height > 0) {
          // Real vector lines print even when browser background graphics are disabled.
          const ns = 'http://www.w3.org/2000/svg';
          const sheet = document.createElementNS(ns,'svg');
          sheet.setAttribute('aria-hidden','true');
          sheet.dataset.wordManuscriptGrid = columns+'x'+rows;
          sheet.setAttribute('width',String(width));
          sheet.setAttribute('height',String(height));
          Object.assign(sheet.style,{position:'absolute',pointerEvents:'none',zIndex:'-1',
            left:margin.left+'px',top:margin.top+'px',overflow:'visible'});
          const path = document.createElementNS(ns,'path');
          const lines: string[] = [];
          for(let x=0;x<=columns;x++) lines.push('M'+(x*width/columns)+' 0V'+height);
          for(let y=0;y<=rows;y++) lines.push('M0 '+(y*height/rows)+'H'+width);
          path.setAttribute('d',lines.join(' '));
          path.setAttribute('stroke','#'+manuscript.color);
          path.setAttribute('stroke-width','0.65');
          path.setAttribute('fill','none');
          sheet.append(path);
          node.style.isolation = 'isolate';
          node.append(sheet);
        }
      }
      return { node, section, margin, width: paperWidth, height: paperHeight, used: 0, notes: [], reserved: 0, stories, first, blank };
    }

    const firstBlock = points(section.startBlockIndex, 0);
    const painted = blocks.slice(firstBlock, points(section.endBlockIndex, blocks.length))
      .filter((block, index) => block.inParagraph !== true && !hiddenBlocks?.has(firstBlock + index))
      .flatMap(block => block.type === 'alt-chunk' && items(block.blocks).length
        ? items(block.blocks).map(child => ({ ...child, wordAltChunkPath: block.partPath })) : [block])
      .flatMap((block,index) => explicitPages(block, sectionIndex === 0 && index === 0)).map(item => {
        const node = render({ ...item.block, wordPageLayout: layout });
        // Publish a bounded AST span, including [n,n) for an editable blank.
        // Otherwise the previous page also exposes all text after the break.
        if (item.continues) node.dataset.wordContinues = '';
        if (item.before) {
          node.dataset.wordHardBreakBefore = item.before;
          if (item.breakParagraph && (item.breakFormat || item.breakOrdinal !== undefined)) {
            node.dataset.wordHardBreakParagraph = item.breakParagraph;
            if (item.breakOrdinal !== undefined) node.dataset.wordHardBreakOrdinal = String(item.breakOrdinal);
          }
        }
        return { ...item, node };
      });
    applyWordContextSpacing(painted.map(item=>item.block),painted.map(item=>item.node));
    const initials = paintWordDropCaps(painted.map(item => item.node));
    let flow = painted.filter(item => !initials.has(item.node));
    const previousSection = sections[sectionIndex - 1];
    if (previousSection && flow[0]) {
      flow[0].node.dataset.wordSectionBreakBefore = String(previousSection.id ?? '');
      flow[0].node.dataset.wordSectionStart = String(layout.sectionStart ?? 'nextPage');
    }
    const sample = makePaper(false, false, true);
    const probe = sample.node;
    probe.classList.add('word-measure');
    probe.style.minBlockSize = '0';
    const probeBody = element('div', 'word-column');
    probeBody.append(...flow.map(({ node }) => node));
    probe.append(probeBody);
    viewport.append(probe);
    const notes = new Map<string, { node: HTMLElement; height: number; start?: number }>();
    for (const marker of probe.querySelectorAll<HTMLAnchorElement>('a[data-word-note-ref]')) labelReference(marker, section);
    const noteProbe = element('div', 'word-notes');
    noteProbe.style.inlineSize = paperWidth - sample.margin.left - sample.margin.right + 'px';
    probe.append(noteProbe);
    function measureNote(node: HTMLElement): number {
      if (!probe.isConnected) viewport.append(probe);
      noteProbe.append(node);
      layoutWordTabs(node);
      const { height } = blockSize(node);
      node.remove();
      return height;
    }
    for (const marker of probe.querySelectorAll<HTMLAnchorElement>('a[data-word-note-ref]')) {
      const key = marker.dataset.wordNoteRef;
      if (!key?.startsWith('footnote:') || !labels.has(key) || notes.has(key)) continue;
      const node = noteBody(key);
      notes.set(key, { node, height: measureNote(node) });
    }
    const separators = [false, true].map(continued => {
      const node = noteSeparator(continued,'footnote');
      return { node, height: measureNote(node) };
    });
    const columns = columnsFor(layout, paperWidth - sample.margin.left - sample.margin.right);
    const widths = new Set(columns.map(column => column.width));
    const vertical = !!layout.textDirection && flow.some(({node}) => !!node.dataset.wordVerticalFlow);
    if (vertical) {
      flow = verticalBands(flow, probeBody, Math.min(...widths),
        Math.max(1, paperHeight - sample.margin.top - sample.margin.bottom));
    }
    // A measurement key includes the authored run/row content and all
    // computed block attributes. Notes, drop caps and live media are measured
    // in context. Distinct column widths never share an observation.
    // Width-specific measurements precede wrapping and can be reused even
    // when an anchor moves. Placement decisions depend on current obstacles.
    const pass=vertical || initials.size || start ? undefined : reflow;
    const identities = pass ? reflowKeys(flow.map(({node})=>node.dataset.paragraph)) : [];
    const sources = pass && flow.map(({block,node,before})=>
      node.querySelector('img,canvas,video,svg,[data-word-note-ref],[data-word-floating-origin],[data-word-scale]') ? undefined
        : JSON.stringify([block,before,node.className,node.style.cssText,node.textContent,
          Array.from(node.querySelectorAll<HTMLElement>('[data-word-font-revision]'),span=>
            [span.dataset.wordDeclaredFont,span.dataset.wordFontRevision])]));
    const remeasured = new Set<number>();
    const origins = pass ? docxConstraintOrigins(flow) : [];
    const dependencies = new Map<number,number[]>();
    const measured = [...widths].map(width => {
      probeBody.style.width = width + 'px';
      return [width, flow.map(({ node },index) => {
        let observed=false;
        const read = () => {
          observed=true;
          if (pass && !remeasured.has(index)) {
            remeasured.add(index);
            const origin=itemAt(origins, index);
            if (origin < index) {
              const group=dependencies.get(origin)??[];
              group.push(index);
              dependencies.set(origin,group);
            }
          }
          layoutWordTabs(node);
          const rows = node instanceof HTMLTableElement ? [...node.rows] : [];
          const heights = rows.map(row => row.getBoundingClientRect().height);
          return { ...blockSize(node), inlineStyles: captureWordInlineStyles(node), rowStyles: rows.map(captureWordInlineStyles),
            rows: heights,
            ...(rows.length ? { tableStart: wordTableStartHeight(rows, heights) } : {}),
            ...optionalField('tableGeometry',node instanceof HTMLTableElement ? wordTableGeometry(node) : undefined) };
        };
        const result = pass ? pass.measure(sectionIndex+'/'+width+'/'+identities[index],sources?.[index],read) : read();
        if (result.rows.length) pass?.rowCount(result.rows.length,observed);
        return result;
      })] as const;
    });
    const measurements = new Map(measured);
    function columnMeasurements(width: number) {
      const values = measurements.get(width);
      if (!values) throw new Error('缺少文档栏宽对应的排版测量结果');
      return values;
    }
    probeBody.replaceChildren();
    probe.remove();

    if (!start && (layout.sectionStart === 'oddPage' || layout.sectionStart === 'evenPage')) {
      const wantsOdd = layout.sectionStart === 'oddPage';
      if (Boolean((completed + pages.length + 1) % 2) !== wantsOdd) {
        const blank=makePaper(false,true);
        // A parity filler ends the preceding section. It consumes a physical
        // page and the old numbering sequence before the new restart.
        const previous=pages.at(-1);
        if(previous) {
          blank.section=previous.section;
          blank.node.dataset.wordSection=blank.node.dataset.section=previous.node.dataset.wordSection;
          blank.width=previous.width;
          blank.height=previous.height;
          blank.node.style.inlineSize=previous.width+'px';
          blank.node.style.minBlockSize=previous.height+'px';
          const prior=paperMargin(object(previous.section.pageLayout),settings,completed+pages.length+1);
          blank.margin=prior.margin;
          blank.node.dataset.gutterSide=prior.gutterSide;
          for (const side of ['left','top','right','bottom'] as const)
            blank.node.style.setProperty('--page-'+side,blank.margin[side]+'px');
        }
        pages.push(blank);
      }
    }
    const preceding = pages.at(-1);
    const shared = layout.sectionStart === 'continuous' && preceding && !preceding.blank
      && preceding.width === paperWidth && preceding.height === paperHeight
      && preceding.used + preceding.reserved < preceding.height - preceding.margin.top - preceding.margin.bottom;
    let page = shared ? preceding : makePaper(!start);
    if (!shared) pages.push(page);
    let offset = page.used;
    let column = 0;
    let used = 0;
    let tallest = 0;
    function makeBody(sharedPage: boolean) {
      const margin = sharedPage ? paperMargin(layout, settings, completed + pages.length).margin : page.margin;
      const capacity = Math.max(1, paperHeight - page.margin.top - Math.max(page.margin.bottom, margin.bottom) - offset);
      if (columns.length === 1 && !sharedPage) return { containers: [page.node], capacity };
      const band = element('div', 'word-section-flow');
      band.dataset.wordSection = sectionId;
      band.dataset.columns = String(columns.length);
      band.style.marginLeft = margin.left - page.margin.left + 'px';
      band.style.marginRight = margin.right - page.margin.right + 'px';
      const containers = columns.map(({ width, gap }) => {
        const node = element('div', 'word-column');
        node.style.inlineSize = width + 'px';
        node.style.marginInlineEnd = gap + 'px';
        if (object(layout.columns).separator === true && gap > 0) node.style.setProperty('--word-column-rule', gap / 2 + 'px');
        return node;
      });
      band.append(...containers);
      page.node.append(band);
      return { containers, capacity };
    }
    let { containers, capacity } = makeBody(Boolean(shared));
    // A split float can span several sheets before the following paragraph
    // has consumed any space. Reuse those sheets as the text catches up.
    const tablePages = new Map<number, ReturnType<typeof makeBody> & { page: Paper }>();
    let draftingFloat = false;
    let body = itemAt(containers, 0);
    let trailingMargin = 0;
    const remainingNotes: HTMLElement[] = [];
    const measure = (index: number) => itemAt(columnMeasurements(itemAt(columns, column).width), index);
    function footnotes(nodes: readonly HTMLElement[]): string[] {
      const keys = new Set<string>();
      for (const node of nodes) for (const marker of node.querySelectorAll<HTMLElement>('[data-word-note-ref]')) {
        const key = marker.dataset.wordNoteRef;
        if (key && notes.has(key) && !assignedFootnotes.has(key)) keys.add(key);
      }
      return [...keys];
    }
    function noteSpace(keys: readonly string[], anchorHeight: number): number {
      if (!keys.length) return 0;
      let reserved = page.separator ? 0 : itemAt(separators, 0).height;
      for (const key of keys) {
        const note = notes.get(key);
        if (!note) continue;
        if (reserved + note.height > capacity - anchorHeight) {
          // An oversized note can continue, but its first line still belongs
          // on the reference page, even when the authored line height is large.
          if (note.start === undefined) {
            try { note.start = measureWordFootnoteStart(note.node, measureNote) }
            finally { probe.remove() }
          }
          return reserved + note.start;
        }
        reserved += note.height;
      }
      return reserved;
    }
    function addNotes(keys: readonly string[]): void {
      for (const key of keys) {
        assignedFootnotes.add(key);
        if (restartByPage) footnotePages.set(key,completed + pages.length);
        const note = notes.get(key);
        if (note) remainingNotes.push(note.node);
      }
      if (remainingNotes.length) fillNotes();
    }
    function fillNotes(allowOversized = false): void {
      try {
        while (remainingNotes.length) {
          const entry = itemAt(remainingNotes, 0);
          const separator = page.separator ? undefined : separators[entry.hasAttribute('data-word-footnote-continuation') ? 1 : 0];
          const room = capacity - Math.max(tallest, used) - page.reserved - (separator?.height ?? 0);
          const fitted = room > 0 ? fitWordFootnote(entry, room, measureNote) : {};
          const part = fitted.part ?? (allowOversized && !page.notes.length ? entry : undefined);
          if (!part) break;
          if (separator) {
            page.separator = cloneWordElement(separator.node, HTMLElement, true);
            page.reserved += separator.height;
          }
          page.notes.push(part);
          page.reserved += fitted.height ?? measureNote(part);
          if (fitted.rest && part !== entry) {
            remainingNotes[0] = fitted.rest;
            break;
          }
          remainingNotes.shift();
        }
      } finally { probe.remove() }
    }
    function recordHeight(): void {
      page.used = offset + Math.max(tallest, used);
    }
    let nextIndex=0;
    let pendingRow:(()=>DocxTableCursor)|undefined;
    const anchor=(index:number)=>String(flow[index]?.block.id??flow[index]?.block.drawingId??'');
    if(start){
      if(start.next.block>flow.length || start.next.id!==anchor(start.next.block) || start.nextColumn!==0 ||
        start.widths.length!==columns.length || start.widths.some((width,i)=>width!==itemAt(columns, i).width))
        throw new Error('续排位置或栏宽已变，请重新分页。');
      for(const saved of start.notes){
        const entry=notes.get(saved.id);
        if(!entry)throw new Error('脚注续排引用缺失');
        remainingNotes.push(continueNote(entry.node,saved));
      }
      fillNotes(start.next.block===flow.length);
    }
    let recording:{key:string;input:string;advances:Break[]}|undefined;
    function advance(breakKind: Break = 'column'): void {
      recording?.advances.push(breakKind);
      if (!draftingFloat) recordHeight();
      trailingMargin = 0;
      if (breakKind === 'column' && column < columns.length - 1) {
        tallest = Math.max(tallest, used);
        used = 0;
        body = itemAt(containers, ++column);
      } else {
        // A physical break always begins in column zero. Preserve the prior
        // column for diagnostics, and each split cell's own source position.
        if(!draftingFloat && !tablePages.size && checkpointAfter===completed+pages.length && !vertical && !initials.size && !pendingEndnotes.size
          && !floating.some(item=>item.tableOrigin) && !items(word.fields).some(f=>!['PAGE','NUMPAGES'].includes(String(f.instruction)))) {
          const item=flow[nextIndex];
          checkpointState={
            completed:completed+pages.length,section:sectionIndex,sectionId,previousColumn:column,nextColumn:0,
            widths:columns.map(c=>c.width),
            next:{block:nextIndex,id:anchor(nextIndex),offset:item && item.node.tagName==='P'?wordFragmentStart(item.node):0},
            ...optionalField('table', pendingRow?.()),notes:remainingNotes.map(noteCursor),
            numbering:{nextLabel:0,assigned:[...assignedFootnotes],labels:[...labels],owners:[...owners],pages:[...footnotePages]},
            wrap:floating.filter(f=>f.page>=pages.length).map(({tableOrigin:_,...item})=>({...item,page:item.page-pages.length})),
          };
          if(pause?.())throw paused;
        }
        const staged = tablePages.get(pages.length);
        if (!draftingFloat) tablePages.delete(pages.length);
        page = staged?.page ?? makePaper(Boolean(shared) && page === preceding && tallest === 0 && used === 0);
        pages.push(page);
        offset = column = used = tallest = 0;
        ({ containers, capacity } = staged ?? makeBody(false));
        if (draftingFloat) tablePages.set(pages.length - 1, { page, containers, capacity });
        body = itemAt(containers, 0);
        if (!draftingFloat) fillNotes(breakKind === 'page' && remainingNotes.length > 0);
      }
    }
    function checkpoint(key:string,source:unknown,isRow:boolean) {
      if (!pass || floating.length || remainingNotes.length || !source) return;
      const input=JSON.stringify([pages.length,column,offset,used,tallest,capacity,trailingMargin,
        page.first,page.reserved,page.margin,Boolean(shared && page===preceding),
        page.notes.map(n=>n.id),[...assignedFootnotes],source]);
      const old=pass.lookup(sectionIndex+'/'+key,input,pages.length,isRow);
      if (!old) recording={key:sectionIndex+'/'+key,input,advances:[]};
      return old;
    }
    function complete() {
      if (!recording) return;
      pass?.store(recording.key,{input:recording.input,advances:recording.advances,used,trailing:trailingMargin});
      recording=undefined;
    }
    function invalidate() {
      if (recording) pass?.fallback();
      recording=undefined;
    }
    function decision(reason:string, node:HTMLElement, required:number) {
      invalidate();
      recordWordBreak(page.node,reason,node.dataset.paragraph ?? node.dataset.wordRow ?? node.dataset.wordTable ?? '',
        column,required,capacity-page.reserved-used);
    }
    function measureParagraph(node: HTMLElement) {
      probeBody.style.width = itemAt(columns, column).width + 'px';
      probeBody.append(node);
      viewport.append(probe);
      try { layoutWordTabs(node); return blockSize(node) } finally { node.remove(); probe.remove() }
    }
    function placeParagraph(index: number, block: Fields, node: HTMLElement): void {
      const style = object(block.paragraphFormat);
      const minimumLines = docxOrphanLines(style,profile);
      let split = index===start?.next.block && start.next.offset>wordFragmentStart(node);
      if(split && start)continueParagraph(node,start.next.offset);
      for (;;) {
        if (!split) restoreWordInlineStyles(node, measure(index).inlineStyles);
        const measuredSize = split ? measureParagraph(node) : measure(index);
        if (measuredSize.equationOverflow) {
          const {available,required}=measuredSize.equationOverflow;
          recordWordBreak(page.node,'equation-overflow',node.dataset.paragraph??'',column,required,available);
          node.dataset.wordEquationOverflow='';
          node.title='公式超出可用行宽 / Equation exceeds the available width';
        }
        if (measuredSize.narrow) {
          invalidate();
          recordWordBreak(page.node,'insufficient-line-width',node.dataset.paragraph??'',column,
            measuredSize.narrow.required,measuredSize.narrow.available);
        }
        const collapsed = Math.min(trailingMargin, measuredSize.before);
        const obstructions = floating.filter(item => item.page === pages.length - 1 && item.anchor.wrap !== 'none');
        let wrapped: ReturnType<typeof planWordWrappedParagraph>;
        if (obstructions.length) {
          const columnMargin = shared && page === preceding ? paperMargin(layout, settings, completed + pages.length).margin.left : page.margin.left;
          const area = { left: columnMargin + columns.slice(0, column).reduce((x, track) => x + track.width + track.gap, 0),
            top: page.margin.top + offset + used + measuredSize.before - collapsed, width: itemAt(columns, column).width, height: measuredSize.height };
          viewport.append(probe);
          try { wrapped = planWordWrappedParagraph(node, probeBody, area, obstructions) }
          finally { probe.remove() }
        }
        const shown = wrapped?.preview ?? node;
        const size = wrapped ? measureParagraph(shown) : measuredSize;
        const height = size.height - collapsed;
        const keys = footnotes([shown]);
        const reserved = noteSpace(keys, height);
        const emptyPageCapacity = paperHeight - sample.margin.top - sample.margin.bottom;
        const {chain, canAdvance, keep, fits, whole, relaxed} = paragraphPlacement(size, {
          capacity, fullHeight:emptyPageCapacity, offset, used, tallest, reserved:page.reserved,
          noteHeight:reserved, collapsed,
        }, style.keepLines === true, delta => {
          const next = index + delta;
          if (!flow[next] || flow[next].before || object(itemAt(flow, next - 1).block.paragraphFormat).keepWithNext !== true) return;
          return measure(next);
        });
        if (relaxed !== undefined) decision('keep-next-relaxed',node,relaxed);
        if (whole) {
          body.append(shown);
          used += height;
          trailingMargin = size.after;
          addNotes(keys);
          return;
        }
        if (keep) decision(chain > size.height ? 'keep-next' : 'keep-lines',node,chain+reserved);
        if (!keep) {
          if (style.keepLines === true && size.height > emptyPageCapacity) decision('keep-lines-relaxed',node,size.height);
          const width = itemAt(columns, column).width;
          function fitFragment(noteHeight: number) {
            const room = capacity - used - page.reserved - noteHeight - (size.before - collapsed);
            if (wrapped) return wrapped.prefix(room, minimumLines, canAdvance);
            viewport.append(probe);
            try {
              return planWordParagraphSplit(node, probe, width, fragmentRoom(room,size.lineGrid), minimumLines, canAdvance);
            } finally { probe.remove() }
          }
          let part = fitFragment(0);
          if (!part && reserved > 0) part = fitFragment(reserved);
          if (part) {
            let piece = measureParagraph(part.preview);
            let pieceNotes = footnotes([part.preview]);
            if (!fits(piece.height - collapsed, noteSpace(pieceNotes, piece.height - collapsed))) {
              part = fitFragment(noteSpace(pieceNotes, piece.height - collapsed));
              if (part) {
                piece = measureParagraph(part.preview);
                pieceNotes = footnotes([part.preview]);
              }
            }
            if (part && fits(piece.height - collapsed, noteSpace(pieceNotes, piece.height - collapsed))) {
              decision('paragraph-split',node,height+reserved);
              body.append(part.take());
              used += piece.height - collapsed;
              addNotes(pieceNotes);
              split = true;
              advance();
              continue;
            }
          }
        }
        if (!canAdvance) {
          decision('paragraph-overflow',node,height+reserved);
          body.append(shown);
          used += height;
          trailingMargin = size.after;
          addNotes(keys);
          return;
        }
        advance(offset > 0 && used === 0 && height + reserved > capacity ? 'page' : 'column');
      }
    }
    for (const [index, { block, before, node }] of flow.entries()) {
      if(start && index<start.next.block)continue;
      if(checkpointAfter!==undefined){nextIndex=index;pendingRow=undefined}
      if (before && (used > 0 || tallest > 0 || offset > 0)) advance(before);
      if(pinned && (pinned.get(String(block.id))??-1)>=pages.length && (used>0||tallest>0||offset>0))advance('page');
      if (node.tagName === 'P') {
        for (const source of dependencies.get(index)??[]) {
          pass?.dependency(pages.length,itemAt(identities, index),itemAt(identities, source),source-index+1);
        }
        // Keep chains depend on the following block. Split, wrapped and
        // note-bearing paragraphs always go through the full fitting path.
        const independent = object(block.paragraphFormat).keepWithNext !== true && sources?.[index];
        const old = independent && checkpoint('p/'+identities[index], independent, false);
        if (old) {
          for (const kind of old.advances) advance(kind);
          restoreWordInlineStyles(node,measure(index).inlineStyles);
          body.append(node);
          used=old.used;
          trailingMargin=old.trailing;
        } else {
          const first = pages.length;
          if (floating.length || !independent && remeasured.has(index)) pass?.replan(first);
          placeParagraph(index,block,node);
          if (remeasured.has(index) && pages.length !== first) pass?.replan(pages.length);
          complete();
        }
        continue;
      }
      let measurement = measure(index);
      const keys = footnotes([node]);
      const floatingTable = node.dataset.wordFloatingTableSource;
      const frame = floatingTable && !keys.length && !node.querySelector('[data-word-floating-origin]')
        ? frames.get(floatingTable) : undefined;
      const tableAnchor = object(frame?.picture.anchor);
      const y = object(tableAnchor.vertical);
      // Keep the logical anchor with the first usable row. A grip drag
      // changes the coordinate system to page-relative. It must not move
      // that anchor back onto the preceding column or sheet.
      while (frame && (used > 0 || offset > 0 || page.reserved > 0)
        && used + (measurement.tableStart ?? 0) + page.reserved > capacity + .05) {
        advance();
        measurement = measure(index);
      }
      const startY = pixels(points(y.offset, 0)) - (y.relativeFrom === 'page' ? page.margin.top : 0);
      const deltaY = y.relativeFrom === 'paragraph' ? startY : startY - used - offset;
      if (floatingTable && frame && measurement.height + Math.max(0, used + deltaY) <= capacity - page.reserved) {
        body.append(wordFloatingTableOrigin(floatingTable));
        continue;
      }
      let height = measurement.height - Math.min(trailingMargin, measurement.before);
      let noteHeight = noteSpace(keys, height);
      while (!(node instanceof HTMLTableElement) && (used > 0 || offset > 0 || page.reserved > 0)
        && page.reserved + noteHeight + Math.max(tallest, used + height) > capacity) {
        advance(offset > 0 && used === 0 && height + noteHeight > capacity ? 'page' : 'column');
        measurement = measure(index);
        height = measurement.height - Math.min(trailingMargin, measurement.before);
        noteHeight = noteSpace(keys, height);
      }
      const restoredTable=index===start?.next.block ? start.table : undefined;
      if (!(node instanceof HTMLTableElement) || !frame && !restoredTable &&
        (Math.max(tallest, used + height) + page.reserved + noteHeight <= capacity || !measurement.rows.length)) {
        if (remeasured.has(index)) pass?.replan(pages.length);
        if (used + height + noteHeight + page.reserved > capacity + .05)
          decision('block-overflow',node,height+noteHeight);
        restoreWordInlineStyles(node, measurement.inlineStyles);
        body.append(node);
        used += height;
        trailingMargin = measurement.after;
        addNotes(keys);
        continue;
      }
      const tableNode = node;
      const rows = [...tableNode.rows];
      const firstDataRow = rows.findIndex(row => !row.hasAttribute('data-word-repeat-header'));
      // An all-header table has no body to repeat over. If the headers
      // themselves exceed a full sheet, paginate the authored rows once.
      const repeat = firstDataRow < 0 ? (measurement.height > capacity + offset ? 0 : rows.length) : firstDataRow;
      // MS-DOCX §2.3.6. The same row planner fits both modes. By default
      // the text cursor stays at the table end. With wrapping enabled only
      // the zero-height origins remain in the normal text stream.
      const cursor = frame && wrapTableBreak && !remainingNotes.length
        ? { page, length: pages.length, containers, capacity, offset, column, used, tallest, body, trailingMargin } : undefined;
      draftingFloat = Boolean(cursor);
      let part = 0;
      let startHeight = used;
      let spacer: HTMLElement | undefined;
      if (frame) used += Math.max(0, deltaY);
      trailingMargin = 0;
      let table: HTMLTableElement | undefined;
      function finishFragment(last: boolean) {
        if (spacer) {
          // The row heights omit the outer collapsed borders. At the end
          // reserve those and the authored bottom distance before the text.
          if (last) {
            const origin = spacer.dataset.wordFloatingOrigin;
          const item = floating.find(f => f.id === origin && f.page === pages.length - 1);
            if (item?.tableOrigin) used = Math.max(used, startHeight + item.y - item.tableOrigin.y + item.height + item.distances.bottom);
          }
          spacer.style.height = Math.max(0, used - startHeight) + 'px';
        }
        spacer = table = undefined;
      }
      function nextFragment(kind?: Break) {
        finishFragment(false);
        advance(kind);
        startHeight = used;
        part++;
      }
      function openTable(repeatHeader: boolean): HTMLTableElement {
        if (table) return table;
        table = wordTableFragment(tableNode, measure(index).tableGeometry);
        if (frame && floatingTable) {
          const id = part ? floatingTable + ':part:' + part : floatingTable;
          const picture = part ? { anchor: { ...tableAnchor, vertical: { relativeFrom: 'paragraph', offset: 0 } } } : frame.picture;
          frames.set(id, { frame: table, picture });
          const origin = wordFloatingTableOrigin(id);
          body.append(origin);
          if (!draftingFloat) spacer = origin;
        } else body.append(table);
        if (repeatHeader) for (let header = 0; header < repeat; header++) {
          const clone = cloneWordElement(itemAt(rows, header), HTMLTableRowElement, true);
          clone.dataset.wordRepeatedHeader = '';
          restoreWordInlineStyles(clone, measure(index).rowStyles[header] ?? []);
          for (const marker of clone.querySelectorAll<HTMLElement>('[data-word-note-ref][id]')) marker.removeAttribute('id');
          table.append(clone);
          used += itemAt(measure(index).rows, header);
        }
        return table;
      }
      const headerHeight = () => measure(index).rows.slice(0, repeat).reduce((sum, height) => sum + height, 0);
      const rowSources=pass && items(block.rows);
      const canRestoreRows=pass && !frame && !floating.length && rowSources?.length===rows.length &&
        !node.querySelector('[data-word-note-ref],[data-word-floating-origin]');
      const expanded = new Set<HTMLTableRowElement>();
      const expansions:DocxTableCursor['expansions']=restoredTable?.expansions.slice()??[];
      if(restoredTable)continueTable(rows,restoredTable,expanded);
      rowGroups: for (let rowIndex = restoredTable?.row??0; rowIndex < rows.length;) {
        let end = rowIndex === 0 ? Math.min(rows.length, repeat + 1) : rowIndex + 1;
        // A single merged cell must stay with the continuation rows that belong to it.
        for (let row = rowIndex; row < end; row++) for (const cell of itemAt(rows, row).cells) {
          end = Math.min(rows.length, Math.max(end, row + cell.rowSpan));
        }
        const last = itemAt(rows, end - 1);
        if(checkpointAfter!==undefined)pendingRow=()=>tableCursor(rows,last.dataset.wordRowFragment==='continuation'?end-1:rowIndex,expansions);
        const individual = end - 1 >= repeat && (end === rowIndex + 1 || rowIndex === 0 && end === repeat + 1)
          && rows.slice(rowIndex, end).every((row, i) => [...row.cells].every(cell =>
            cell.rowSpan === 1 || rowIndex + i + cell.rowSpan <= repeat));
        // A row group is indivisible across vertical merges. A resumed
        // fragment has no checkpoint until its last continuation has landed.
        // Re-measure edited tables first, including auto-fit widths. If one
        // width changes, all affected group plans become invalid.
        const old=canRestoreRows && !expanded.has(last) && checkpoint('r/'+index+'/'+rowIndex,[
          Boolean(table),repeat,end,rowSources.slice(rowIndex,end),
          [...measurements.values()].map(rows=>{
            const m=itemAt(rows, index);
            return [m.tableGeometry,m.rows.slice(0,repeat),m.rows.slice(rowIndex,end)];
          }),
        ],true);
        if(old) {
          for(const kind of old.advances) {advance(kind);table=undefined}
          const fragment=openTable(!table && rowIndex>=repeat);
          for(let row=rowIndex;row<end;row++) {
            restoreWordInlineStyles(itemAt(rows, row),measure(index).rowStyles[row]??[]);
            fragment.append(itemAt(rows, row));
          }
          used=old.used;
          trailingMargin=old.trailing;
          rowIndex=end;
          continue;
        }
        let continued = rowIndex===restoredTable?.row && restoredTable.continued;
        for (;;) {
          const group = continued ? [last] : rows.slice(rowIndex, end);
          const repeatHeader = !table && (continued || rowIndex >= repeat);
          const repeated = repeatHeader ? headerHeight() : 0;
          const headerPrefix = individual && !continued && rowIndex === 0 ? headerHeight() : 0;
          const geometry = measure(index).tableGeometry ?? wordTableGeometry(tableNode);
          let total = measure(index).rows.slice(rowIndex, end).reduce((sum, height) => sum + height, 0);
          if (continued || expanded.has(last)) {
            // Native rowspan distributed its height over several tracks. Use
            // the actual content and the width of the destination column now.
            viewport.append(probe);
            try {
              total = measureWordTableContinuation(tableNode, last, geometry, probeBody)
                + (continued ? 0 : headerPrefix);
            } finally { probe.remove() }
          }
          const keys = footnotes(group);
          const fits = (bodyHeight: number, notesHeight: number) =>
            page.reserved + notesHeight + Math.max(tallest, used + repeated + bodyHeight) <= capacity + .05;
          const canAdvance = used > 0 || offset > 0 || page.reserved > 0;
          const mustBreak = !fits(total, noteSpace(keys, total));
          if (mustBreak && !canAdvance && !individual && end > repeat &&
              expandWordTableMerges(group, rowIndex === 0 ? repeat : 0)) {
            if(checkpointAfter!==undefined)expansions.push([rowIndex,end,rowIndex===0?repeat:0]);
            for (const row of group) expanded.add(row);
            pass?.splitRow();
            decision('merge-split', itemAt(group, 0), total + repeated);
            continue rowGroups;
          }
          if (mustBreak && individual && (last.dataset.wordCanSplit !== 'false' || !canAdvance)) {
            function fitPart(notesHeight: number) {
              viewport.append(probe);
              try {
                return planWordTableRowSplit(tableNode, last, geometry, probeBody,
                  capacity - used - page.reserved - repeated - headerPrefix - notesHeight - .75);
              } finally { probe.remove() }
            }
            let split = fitPart(0);
            let partNotes = split ? footnotes([...group.slice(0, -1), split.preview]) : [];
            if (split && !fits(headerPrefix + split.height, noteSpace(partNotes, headerPrefix + split.height))) {
              split = fitPart(noteSpace(partNotes, headerPrefix + split.height));
              partNotes = split ? footnotes([...group.slice(0, -1), split.preview]) : [];
            }
            if (split && fits(headerPrefix + split.height, noteSpace(partNotes, headerPrefix + split.height))) {
              const fragment = openTable(repeatHeader);
              if (!continued) for (const [position, header] of group.slice(0, -1).entries()) {
                restoreWordInlineStyles(header, measure(index).rowStyles[rowIndex + position] ?? []);
                fragment.append(header);
              }
              decision(last.dataset.wordCanSplit === 'false' ? 'cant-split-relaxed' : 'row-split',last,total);
              pass?.splitRow();
              fragment.append(split.take());
              used += headerPrefix + split.height;
              addNotes(partNotes);
              continued = true;
              nextFragment();
              continue;
            }
          }
          if (mustBreak && canAdvance) {
            nextFragment(offset > 0 && used === 0 && total > capacity ? 'page' : 'column');
            continue;
          }
          if (mustBreak) decision('row-overflow',last,total+repeated);
          const fragment = openTable(repeatHeader);
          for (const [relative, row] of group.entries()) {
            if (!continued) restoreWordInlineStyles(row, measure(index).rowStyles[rowIndex + relative] ?? []);
            fragment.append(row);
          }
          if (continued) layoutWordTabs(fragment);
          used += total;
          addNotes(keys);
          break;
        }
        complete();
        rowIndex = end;
      }
      finishFragment(true);
      if (cursor) {
        draftingFloat = false;
        pages.length = cursor.length;
        ({ page, containers, capacity, offset, column, used, tallest, body, trailingMargin } = cursor);
      }
    }
    nextIndex=flow.length;
    pendingRow=undefined;
    while (remainingNotes.length || tablePages.size) advance('page');
    if (section === sections.at(-1) || position(section,'endnote')==='sectEnd') {
      const endnotes = [...pendingEndnotes].filter(([,owner])=>section===sections.at(-1)||owner===section).map(([key])=>key);
      // docEnd chooses where to collect the notes, not a mandatory page break.
      // Try the space above this page's reserved footnotes before advancing.
      let started = false;
      for (const key of endnotes) {
        pendingEndnotes.delete(key);
        let entry: HTMLElement | undefined = noteBody(key);
        while (entry) {
          const continued:boolean=entry.hasAttribute('data-word-footnote-continuation');
          const separator = started ? undefined : noteSeparator(continued, 'endnote');
          const separatorHeight=separator ? measureNote(separator) : 0;
          const room=capacity-used-page.reserved-separatorHeight;
          const fit:ReturnType<typeof fitWordFootnote>=room>0 ? fitWordFootnote(entry,room,measureNote) : {};
          if (!fit.part && (used > 0 || tallest > 0 || offset > 0 || page.reserved > 0)) {
            advance('page');
            started=false;
            continue;
          }
          // An indivisible oversize object gets a sheet of its own.
          const part=fit.part ?? entry;
          if (separator) body.append(separator);
          const height=fit.height ?? measureNote(part);
          body.append(part);
          used+=height+separatorHeight;
          started=true;
          entry=fit.part ? fit.rest : undefined;
          if (entry) {
            advance('page');
            started=false;
          }
        }
      }
    }
    const continuous = layout.sectionStart === 'continuous' || object(sections[sectionIndex+1]?.pageLayout).sectionStart === 'continuous';
    // Equal columns share a measurement key but still need distinct cuts.
    if (continuous && columns.length>1 && !vertical && !initials.size && !floating.length && !page.reserved) {
      // Do not detach a split fragment, an explicit break or a keep chain.
      // The ordinary placement pass remains authoritative for these cases.
      const nodes=containers.flatMap(container=>[...container.children]);
      const start=flow.length-nodes.length,tail=flow.slice(start);
      if (nodes.length>=columns.length && start>=0 && tail.every(({node,block,before},i)=>
        node===nodes[i] && node.tagName==='P' && (!i||!before) && !wordFragmentStart(node)
        && !node.hasAttribute('data-word-continues') && object(block.paragraphFormat).keepWithNext!==true)) {
        const sizes=columns.map(({width})=>columnMeasurements(width).slice(start));
        const fit=balanceDocxColumns(sizes,capacity);
        if(fit?.length){
          for(const [i,part] of fit.entries())for(let j=part.start;j<part.end;j++){
            restoreWordInlineStyles(itemAt(tail, j).node,itemAt(itemAt(sizes, i), j).inlineStyles);
            itemAt(containers, i).append(itemAt(tail, j).node);
          }
          tallest=Math.max(...fit.map(p=>p.height));
          used=itemAt(fit,fit.length-1).height;
          const parent = itemAt(containers, 0).parentElement;
          if (parent) parent.dataset.wordBalanced=fit.map(item=>item.end).join(',');
        }
      }
    }
    recordHeight();
  }
  } catch(reason) {
    if(reason!==paused)throw reason;
  }
  let nextPageNumber = resume?.numbering.nextLabel??1;
  let chapter = resume?.numbering.chapter;
  let chapterOwner: Fields|undefined;
  let chapters:ReturnType<typeof wordChapterNumbers>;
  const labelFor=(section:Fields,node:HTMLElement,layout:Fields)=>{
    const number=pageNumberText(nextPageNumber++,layout.pageNumberFormat);
    if (section!==chapterOwner) {
      chapters=wordChapterNumbers(blocks,section,hiddenBlocks);
      chapterOwner=section;
    }
    if (!chapters) { chapter=undefined; return number }
    const id=String(section.id??'');
    const ids=Array.from(node.querySelectorAll<HTMLElement>('p[data-paragraph]'),p=>p.dataset.paragraph ?? '');
    const {current,next}=chapters(ids,chapter?.section===id?chapter.prefix:'');
    chapter={section:id,prefix:next};
    return number?current+number:'';
  };
  for (const [index, page] of pages.entries()) {
    const { node, section } = page;
    recordWordPageUsage(node,page.used,page.reserved);
    const layout = object(section.pageLayout);
    if (page.blank) { node.dataset.pageLabel = labelFor(section,node,layout); continue }
    // Resolve alignment only after pagination. The paper edge, margin rulers,
    // page borders and story anchors stay fixed while body content moves.
    const free=Math.max(0,page.height-page.margin.top-page.margin.bottom-page.used-page.reserved);
    const vertical=layout.verticalAlignment;
    const shift=vertical==='bottom'?free:vertical==='center'?free/2:0;
    let expanded=0;
    if (shift) node.style.paddingBlockStart=page.margin.top+shift+'px';
    if (vertical==='both' && free>0) {
      const flow=[...node.querySelectorAll<HTMLElement>(':scope > p, :scope > table, :scope > .word-section-flow')];
      if (flow.length>1) {
        expanded=free;
        // Relative offsets avoid collapsing authored paragraph margins.
        for (const [i,block] of flow.entries()) if (i) block.style.translate='0 '+free*i/(flow.length-1)+'px';
      }
    }
    if (page.notes.length) {
      const region = element('div', 'word-notes word-page-notes');
      if (page.separator) region.append(page.separator);
      region.append(...page.notes);
      if (position(section,'footnote')==='beneathText') {
        region.style.insetBlockEnd='auto';
        region.style.insetBlockStart=page.margin.top+page.used+shift+expanded+'px';
      }
      node.append(region);
      const occupied = page.used + page.reserved + page.margin.top + page.margin.bottom;
      if (occupied > page.height + .05) recordWordBreak(node,'note-overflow',node.dataset.wordSection ?? '',
        0,page.reserved,page.height-page.used-page.margin.top-page.margin.bottom);
    }
    if (page.stories.header) node.prepend(page.stories.header);
    if (page.stories.footer) node.append(page.stories.footer);
    if (page.first || index>0 && pages[index - 1]?.section !== section) nextPageNumber = points(layout.pageNumberStart, nextPageNumber);
    const number = labelFor(section,node,layout);
    node.dataset.pageLabel = number;
    if (checkpointState?.completed===completed+index+1) {
      checkpointState.numbering.nextLabel=nextPageNumber;
      if (chapter) checkpointState.numbering.chapter=chapter;
    }
    for (const marker of node.querySelectorAll<HTMLElement>('[data-word-page-field="PAGE"]'))
      marker.textContent = wordPageFieldText(marker.dataset.wordFieldInstruction??'',number);
    for (const marker of node.querySelectorAll<HTMLElement>('[data-word-page-field="NUMPAGES"]'))
      marker.textContent = wordPageFieldText(marker.dataset.wordFieldInstruction??'',String(completed+pages.length));
    paintWordParagraphBorders(node);
    paintWordTabBars(node);
  }
  paintWordReferencePageFields(pages.map(page => page.node), word);
  // PAGE and NUMPAGES may have a different width from their saved field results.
  for (const { node, stories } of pages) {
    const changed = [stories.header, stories.footer].filter((story): story is HTMLElement =>
      !!story?.querySelector('[data-word-positional-tab]') && !!story.querySelector('[data-word-page-field]'));
    if (!changed.length) continue;
    node.classList.add('word-measure');
    viewport.append(node);
    try { for (const story of changed) layoutWordTabs(story) }
    finally { node.remove(); node.classList.remove('word-measure') }
  }
  const nextFootnoteNumber = wordFootnoteCounter(word);
  const revised = new Map<string, string>();
  for (const [key, section] of footnoteSections) {
    const { value, format } = nextFootnoteNumber({ section, ...optionalField('page', footnotePages.get(key)) });
    revised.set(key, pageNumberText(value, format));
  }
  const changed = [...revised].some(([key, label]) => labels.get(key) !== label);
  return { papers: pages, ...optionalField('checkpoint', checkpointState), ...(changed ? { revisedFootnoteLabels: revised } : {}) };
}
