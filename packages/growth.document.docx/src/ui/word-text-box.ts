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
import { directionTitle, wordDirectionDialog } from './word-direction.js';
import { paintWordEastAsianLayout } from './word/render/word-typography-layout.js';
import { element } from '@mokrew/workbench/ui/elements';
import { wordSplitButton } from './word-split-button.js';
import { wordShapeOutline } from './word-shape-geometry.js';
import { wordTextBoxGallery } from './word-text-box-gallery.js';
import { paintWordParagraphWidth, paintWordRunDirection, wordParagraphInsets } from './word/render/word-paragraph-width.js';
import { wordCentimeters } from './word-settings.js';
import { optionalField, itemAt, isList, numeric, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeOption, OfficeTab } from '@mokrew/document/ui/office-ribbon';
import type { WordWorkbench } from './word-workbench.js';
import { renderWordArt } from '@mokrew/document/ui/word-art';
import { wordArtRibbon } from './word-art-tools.js';
import { docxParagraphGap, docxParagraphLeading } from '@mokrew/docx-shared/reflow';
import { officeFontFamily, type OfficeTypography } from '@mokrew/document/ui/office-typography';
import { paintWordRunFonts, wordRangeFamily } from './word-typography.js';
import { applyWordContextSpacing } from './word/render/word-pages.js';

type TextBoxFragment = {
  paragraph: Fields;
  source: Fields;
  drawingId: string;
  index: number;
  offset: number;
  editable: boolean;
};
class TextBoxFlow extends Map<string, TextBoxFragment[]> {
  readonly issues=new Map<string,string>();
}
const measure = (point: number) => (point * 4 / 3) + 'px';
const size = (run: Fields) => Math.max(1, Math.min(300, numeric(run.fontSize) || 11));
const boxId = (drawing: Fields) => stringValue(drawing.id);

function textBoxParagraphs(drawing: Fields): TextBoxFragment[] {
  const box = object(drawing.box);
  return records(box.paragraphs).map((paragraph, index) => ({
    paragraph, source: paragraph, drawingId: stringValue(drawing.drawingId), index, offset: 0, editable: box.editable === true,
  }));
}

export const emptyWordBoxFlows = new TextBoxFlow();
export function wordTextBoxFlows(blocks: Fields[]): TextBoxFlow {
  const flows = new TextBoxFlow();
  const chain = new Map<number, Fields[]>();
  function collect(contents: Fields[]) {
    for (const block of contents) {
      for (const run of records(block.runs)) {
        const drawing = object(run.image);
        const box = object(drawing.box);
        if (!boxId(drawing)) continue;
        if (box.invalidLink)flows.issues.set(boxId(drawing),'文本框链接无效 / Invalid text box link');
        if (typeof box.story !== 'number') continue;
        const boxes = chain.get(box.story) ?? [];
        boxes.push(drawing);
        chain.set(box.story, boxes);
      }
      for (const row of records(block.rows)) for (const cell of records(row.cells)) collect(records(cell.blocks));
      if (isList(block.blocks)) collect(records(block.blocks));
    }
  }
  collect(blocks);
  const painter = document.createElement('canvas').getContext('2d');
  if (!painter) return flows;
  for (const boxes of chain.values()) {
    const ordered = boxes.toSorted((a, b) => numeric(object(a.box).sequence) - numeric(object(b.box).sequence));
    if (ordered.some((item,index)=>flows.issues.has(boxId(item)) || object(item.box).sequence!==index ||
        Boolean(object(item.box).continuation)!==(index>0))) {
      for(const item of ordered)flows.issues.set(boxId(item),'文本框链有断点或重复序号 / Missing or duplicate text box in chain');
      continue;
    }
    if (ordered.length<2)continue;
    const remaining = textBoxParagraphs(itemAt(ordered, 0));
    for (const [index, drawing] of ordered.entries()) {
      if (index === ordered.length - 1) {
        flows.set(boxId(drawing), remaining.slice());
        break;
      }
      const insets = object(object(drawing.box).insets);
      const vertical=object(drawing.box).direction!=='horz';
      const x = (numeric(drawing.width) - numeric(insets.left) - numeric(insets.right) - 2) * 4 / 3;
      const y = (numeric(drawing.height) - numeric(insets.top) - numeric(insets.bottom) - 2) * 4 / 3;
      const available=vertical?y:x;
      const width=available>0 && object(drawing.box).wrap===false ? Infinity : available;
      let room=vertical?x:y;
      const part: TextBoxFragment[] = [];
      while (remaining.length && room > 0 && width > 0) {
        const current = itemAt(remaining, 0);
        const result = fitTextBoxParagraph(painter, current.paragraph, width, room, current.offset>0);
        if (!result.taken) break;
        part.push({ ...current, paragraph: result.taken });
        room -= result.height;
        if (result.left) {
          remaining[0] = { ...current, paragraph: result.left, offset: current.offset + result.length };
          break;
        }
        remaining.shift();
      }
      flows.set(boxId(drawing), part);
    }
  }
  return flows;
}

function fitTextBoxParagraph(ctx: CanvasRenderingContext2D, paragraph: Fields, width: number, height: number, continued:boolean) {
  const runs = records(paragraph.runs);
  const line = Math.max(11, ...runs.map(size)) * 4 / 3 * 1.23;
  const allowed = Math.floor(height / line);
  if (!allowed) return { height: 0 };
  const {start,end,first:indent}=wordParagraphInsets(object(paragraph.paragraphFormat),size(runs[0]??{}),continued);
  width=Math.max(1,width-(start+end)*4/3);
  let current = 1, advance = indent*4/3, seen = 0, limit = 0;
  const marker=continued ? '' : stringValue(object(paragraph.listMarker).text);
  if (marker) {
    ctx.font=measure(size(runs[0]??{}))+' serif';
    advance+=ctx.measureText(marker+'\u00a0').width;
  }
  const words = new Intl.Segmenter(undefined, { granularity: 'word' });
  let graphemes: Intl.Segmenter | undefined;
  measureRuns: for (const run of runs) {
    const family = stringValue(run.fontFamily);
    ctx.font = (run.italic ? 'italic ' : '') + (run.bold ? 'bold ' : '') + measure(size(run))
      + ' ' + (family ? JSON.stringify(family) + ', serif' : 'serif');
    for (const { segment } of words.segment(stringValue(run.text))) {
      if (segment === '\n') { current++; advance = 0 }
      else {
        const length = ctx.measureText(segment).width;
        if (seen && advance && advance + length > width && !/^\s+$/u.test(segment)) { current++; advance = 0 }
        if (current > allowed) break measureRuns;
        if (length > width) {
          // Mirrors overflow-wrap:anywhere for a token wider than a whole
          // line. A continuation offset is in UTF-16 units, but must not
          // bisect an emoji, combining mark or other grapheme cluster.
          graphemes ??= new Intl.Segmenter(undefined, { granularity: 'grapheme' });
          for (const unit of graphemes.segment(segment)) {
            const step = ctx.measureText(unit.segment).width;
            if (advance > 0 && advance + step > width) {
              if (++current > allowed) break measureRuns;
              advance = 0;
            }
            advance += step;
            seen += unit.segment.length;
            limit = seen;
          }
          continue;
        }
        advance += length;
      }
      seen += segment.length;
      if (current <= allowed) limit = seen;
    }
  }
  if (current <= allowed) return { taken: paragraph, height: current * line };
  if (!limit) return { height: 0 };
  let offset = 0;
  const first: Fields[] = [], second: Fields[] = [];
  for (const run of runs) {
    const text = stringValue(run.text);
    const split = Math.min(text.length, Math.max(0, limit - offset));
    if (split) first.push({ ...run, text: text.slice(0, split) });
    if (split < text.length) second.push({ ...run, text: text.slice(split) });
    offset += text.length;
  }
  return { taken: { ...paragraph, runs: first }, left: { ...paragraph, runs: second }, length: limit, height: allowed * line };
}

// An unlinked frame owns its own paragraph styles. Font measurements affect
// the displayed line boxes only, never the paragraph properties in the file.
function paintBoxParagraph(row: HTMLElement, paragraph: Fields, painter: CanvasRenderingContext2D | null,
  typography?: OfficeTypography) {
  const style = object(paragraph.paragraphFormat);
  const runs = records(paragraph.runs);
  const first = runs[0] ?? object(paragraph.paragraphMark);
  let natural = 0;
  if (painter && style.lineRule !== 'exact') {
    for (const run of runs.length ? runs : [first]) {
      const text = stringValue(run.text) || ' ';
      const family = officeFontFamily(stringValue(wordRangeFamily(run, text)) || 'serif', typography);
      painter.font = (run.italic ? 'italic ' : '') + (run.bold ? 'bold ' : '') + measure(size(run)) + ' ' + family;
      const metrics = painter.measureText(text);
      natural = Math.max(natural, (metrics.fontBoundingBoxAscent + metrics.fontBoundingBoxDescent) * .75);
    }
  }
  const leading = docxParagraphLeading(style, size(first), natural || undefined);
  row.style.fontSize = measure(size(first));
  row.style.lineHeight = measure(leading);
  row.style.marginTop = measure(docxParagraphGap(style, 'spaceBefore', leading));
  row.style.marginBottom = measure(docxParagraphGap(style, 'spaceAfter', leading));
}

export function renderWordTextBox(drawing: Fields, flows: TextBoxFlow,
  paperParagraph?: (element: HTMLElement, fragment: TextBoxFragment) => void, typography?: OfficeTypography): HTMLElement {
  const authored = object(drawing.box);
  const insets = object(authored.insets);
  const frame = element('span', 'word-text-box');
  const fragments = flows.get(boxId(drawing)) ?? textBoxParagraphs(drawing);
  const styled = !!fragments[0]?.paragraph.directParagraphFormat;
  const painter = styled ? document.createElement('canvas').getContext('2d') : null;
  const width = numeric(drawing.width) || 240, height = numeric(drawing.height) || 90;
  frame.style.width = measure(width);
  frame.style.height = measure(height);
  const fill = stringValue(authored.fill) || 'transparent';
  const stroke = stringValue(authored.border) || 'transparent';
  const outline = authored.geometryDetail && wordShapeOutline({ geometryDetail: authored.geometryDetail,
    fill, stroke, strokeWidth: numeric(authored.lineWidth) * 12700 });
  if (outline instanceof SVGSVGElement) {
    frame.append(outline);
    frame.dataset.wordBoxGeometry = stringValue(authored.geometry);
  } else {
    frame.style.backgroundColor = fill;
    const weight = measure(numeric(authored.lineWidth));
    // The text insets start at the shape bounds, not at the inner edge of the stroke.
    if (styled) {
      frame.style.borderColor = stroke;
      frame.style.boxShadow = 'inset 0 0 0 ' + weight + ' ' + stroke;
    } else frame.style.border = weight + ' solid ' + stroke;
  }
  frame.style.padding = ['top', 'right', 'bottom', 'left'].map(edge => measure(numeric(insets[edge]))).join(' ');
  if (!outline && authored.geometry === 'roundRect') frame.style.borderRadius='7%';
  frame.setAttribute('role', 'group');
  frame.setAttribute('aria-label', stringValue(drawing.alt || drawing.name) || 'Text box');
  if (typeof authored.story === 'number') frame.dataset.textBoxStory = String(authored.story);
  if (typeof authored.sequence === 'number') frame.dataset.textBoxSequence = String(authored.sequence);
  const issue=flows.issues.get(boxId(drawing));
  if(issue){
    frame.dataset.wordLinkIssue=issue;
    frame.title=issue;
    frame.setAttribute('aria-description',issue);
  }
  const wordArt = renderWordArt(authored, width, height);
  if (wordArt) {
    frame.dataset.wordArt = stringValue(authored.wordArtPreset);
    frame.append(wordArt);
    return frame;
  }
  const block = element('span', 'word-text-box-story');
  const direction = stringValue(authored.direction);
  if (direction !== 'horz') {
    block.dataset.wordTextDirection = direction;
    block.style.writingMode = direction === 'vert270' || direction === 'mongolianVert' ? 'vertical-lr' : 'vertical-rl';
    block.style.textOrientation = ['eaVert','wordArtVert','wordArtVertRtl'].includes(direction) ? 'upright' : 'mixed';
    if (direction === 'vert270') block.style.transform = 'rotate(180deg)';
  }
  if (authored.edge === 'ctr') frame.style.justifyContent = 'center';
  else if (authored.edge === 'b') frame.style.justifyContent = 'flex-end';
  frame.append(block);
  if (styled) block.dataset.wordBoxLayout = '';
  for (const fragment of fragments) {
    const { paragraph } = fragment;
    const row = element('span', 'word-text-box-paragraph');
    row.dataset.wordBoxParagraph=String(fragment.index);
    if (styled) paintBoxParagraph(row, paragraph, painter, typography);
    const marker=stringValue(object(paragraph.listMarker).text);
    if (!fragment.offset && marker) {
      row.dataset.wordBoxMarker=marker;
      row.style.setProperty('--word-box-marker-size',measure(size(records(paragraph.runs)[0]??{})));
    }
    row.dataset.wordBoxStart=String(fragment.offset);
    row.dataset.wordBoxEnd=String(fragment.offset+records(paragraph.runs).reduce((sum,r)=>sum+stringValue(r.text).length,0));
    if (authored.wrap === false) row.style.whiteSpace = 'pre';
    paintWordParagraphWidth(row,object(paragraph.paragraphFormat),size(records(paragraph.runs)[0]??{}),
      paragraph.alignment,fragment.offset>0);
    for (const run of records(paragraph.runs)) {
      const span = element('span', '', stringValue(run.text));
      paintWordRunDirection(span,run.rightToLeft,run.text);
      span.style.fontSize = measure(size(run));
      if (styled) paintWordRunFonts(span, run, typography);
      else if (run.fontFamily) span.style.fontFamily = stringValue(run.fontFamily);
      if (run.color) span.style.color = stringValue(run.color);
      if (run.bold) span.style.fontWeight = 'bold';
      if (run.italic) span.style.fontStyle = 'italic';
      const ruby=object(run.ruby);
      if (ruby.annotationRuns) {
        const guide=element('rt','',records(ruby.annotationRuns).map(r=>stringValue(r.text)).join(''));
        guide.lang=stringValue(ruby.language);
        if(ruby.fontSize)guide.style.fontSize=measure(numeric(ruby.fontSize));
        const base=element('ruby','',stringValue(run.text));
        if(ruby.baseFontSize)base.style.fontSize=measure(numeric(ruby.baseFontSize));
        base.append(guide);
        span.replaceChildren(base);
      } else if (run.eastAsianLayout) paintWordEastAsianLayout(span,object(run.eastAsianLayout),direction!=='horz',false);
      row.append(span);
    }
    if (!row.textContent) row.append(element('br'));
    if (fragment.editable && fragment.drawingId) paperParagraph?.(row, fragment);
    block.append(row);
  }
  if (styled) {
    const blocks = fragments.map(({ paragraph }) => ({ type: 'paragraph',
      paragraphFormat: paragraph.paragraphFormat, styleId: object(paragraph.paragraphFormat).styleId }));
    applyWordContextSpacing(blocks, Array.from(block.children).filter(child=>child instanceof HTMLElement));
    // The final after-spacing separates paragraphs. It must not create an
    // overflow warning when the last line fits and there is no next paragraph.
    if (block.lastElementChild instanceof HTMLElement) block.lastElementChild.style.marginBottom = '0px';
  }
  return frame;
}

export function wordInsertTextBox(view: WordWorkbench, disabled: boolean, afterParagraphId: string, place?: (vertical?:boolean) => void, vertical=false) {
  const tools = view.tools;
  const caption = vertical ? ['竖排文本框','Vertical text box'] as const : ['插入文本框','Insert text box'] as const;
  if (place) {
    const trigger = tools.action(caption, 'square-pen', ()=>place(vertical), { disabled });
    trigger.dataset.wordInsertTextBox = '';
    if (vertical) return trigger;
    const options = tools.action(['文本框','Text box'],'chevron-down',
      anchor => wordTextBoxGallery(tools,anchor,afterParagraphId,place), {disabled,compact:true});
    options.dataset.wordInsertTextBox = '';
    return wordSplitButton(trigger, options);
  }
  return tools.form(['自定义文本框','Custom text box'], 'square-pen', [
    { id: 'name', label: ['名称', 'Name'], value: tools.label(['文本框', 'Text box']) },
    { id: 'text', label: ['文本', 'Text'], type: 'textarea' },
    { id: 'width', label: ['宽（pt）', 'Width (pt)'], type: 'number', value: '252' },
    { id: 'height', label: ['高（pt）', 'Height (pt)'], type: 'number', value: '90' },
    { id: 'left', label: ['左内边距（pt）', 'Left inset (pt)'], type:'number', value:'7.2' },
    { id: 'right', label: ['右内边距（pt）', 'Right inset (pt)'], type:'number', value:'7.2' },
    { id: 'top', label: ['上内边距（pt）', 'Top inset (pt)'], type:'number', value:'3.6' },
    { id: 'bottom', label: ['下内边距（pt）', 'Bottom inset (pt)'], type:'number', value:'3.6' },
  ], disabled ? undefined : values => ({ kind: 'word.insertTextBox', direction:vertical?'eaVert':'horz', text: values.text ?? '', name: values.name,
    insets:{left:Number(values.left),right:Number(values.right),top:Number(values.top),bottom:Number(values.bottom)},
    width: Number(values.width), height: Number(values.height), ...(afterParagraphId ? { afterParagraphId } : {}) }));
}

export function wordTextBoxRibbon(view: WordWorkbench, drawing: Fields, candidates: Fields[], readOnly: boolean): OfficeTab {
  if (object(drawing.box).wordArtPreset) return wordArtRibbon(view, drawing, readOnly);
  const tools = view.tools;
  const drawingId = stringValue(drawing.drawingId);
  const linked = (item:Fields) => {
    const box=object(item.box);
    return box.continuation || typeof box.story==='number' && candidates.some(other=>
      other.drawingId!==item.drawingId && object(other.box).story===box.story);
  };
  const empty: OfficeOption[] = candidates.flatMap(item => {
    const id = stringValue(item.drawingId), box = object(item.box);
    if (!id || id === drawingId || box.simple !== true || linked(item) || box.wordArtPreset || records(box.paragraphs).some(p => stringValue(p.text))) return [];
    const name = stringValue(item.name) || id;
    return [[id, [name, name]]];
  });
  const head = object(drawing.box).continuation && typeof object(drawing.box).story==='number'
    ? candidates.filter(item=>object(item.box).story===object(drawing.box).story && object(item.box).sequence===0) : [];
  const dimensions = wordCentimeters(tools, [
    { name:['文本框宽度（厘米）','Text box width (cm)'],value:numeric(drawing.width),
      update:width=>({kind:'word.setImageProperties' as const,drawingId,width}) },
    { name:['文本框高度（厘米）','Text box height (cm)'],value:numeric(drawing.height),
      update:height=>({kind:'word.setImageProperties' as const,drawingId,height}) },
  ], !readOnly && !!drawingId && drawing.noResize !== true && numeric(drawing.width)>0 && numeric(drawing.height)>0);
  for (const field of dimensions.querySelectorAll('input')) field.min = '.01';
  return { ...tools.tab('word-text-box', ['文本框', 'Text box'],tools.group(['大小','Size'],dimensions),tools.group(['文本流', 'Text flow'],
    ...(['horz','eaVert'] as const).map(direction=>tools.command(direction==='horz'?['横排文字','Horizontal text']:['竖排文字','Vertical text'],
      direction==='horz'?'align-left':'columns-3',readOnly||!drawingId||linked(drawing)
        ?undefined:{kind:'word.setTextBoxDirection',drawingId,direction},{pressed:direction==='horz'?object(drawing.box).direction==='horz':object(drawing.box).direction!=='horz'})),
    tools.action(directionTitle,'text-cursor',owner=>wordDirectionDialog(tools,owner,'box',stringValue(object(drawing.box).direction)||'horz',
      [['horz',['横排文字','Horizontal text']],['eaVert',['竖排文字','Vertical text']]],
      direction=>({kind:'word.setTextBoxDirection' as const,drawingId,direction})),{disabled:readOnly||!drawingId||!!linked(drawing)}),
    tools.form(['链接到空文本框', 'Link to an empty text box'], 'link-2', [
      { id: 'target', label: ['目标文本框', 'Destination text box'], options: empty, ...optionalField('value', empty[0]?.[0]) },
    ], readOnly || !drawingId || object(drawing.box).continuation || !empty.length ? undefined : values => ({
      kind: 'word.linkTextBoxes', drawingId, targetDrawingId: values.target,
    })),
    tools.command(['断开文本框链接','Unlink text box'],'unlink',readOnly || !drawingId || head.length!==1 ? undefined : {
      kind:'word.linkTextBoxes',drawingId:stringValue(itemAt(head, 0).drawingId),targetDrawingId:drawingId,unlink:true,
    }))), contextual: true };
}
