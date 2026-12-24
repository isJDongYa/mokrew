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
import { omitUndefined, optionalField, itemAt, isList } from '@mokrew/contracts/field-values';
import type { WordAstContext, WordCommand, WordTextRunEdit } from '../../wordTypes.js';
import type { OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { isDeepStrictEqual } from 'node:util';
import { Converter, Locale } from 'opencc-js';
import { wordPhraseConverter } from './wordPhrases.js';
import { graphemeBoundary } from '../../ast/textPositions.js';
import { OOXML_NAMESPACE, childOoxmlElements, findOoxmlElements, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { assertStableWordParagraphMark, splitWordChildrenAtOffset } from './wordDocumentEditor.part02.js';
import { cloneOoxmlNode, cloneWordElement, containsNode, descendantFieldControlTypes, validatedTextOffset, wordVisibleTextLength } from './wordDocumentEditor.part03.js';
import { requireParagraph, requireTable } from './wordDocumentEditor.part04.js';
import { createEditableRunNode, createParagraph, deletedWordRun, revisionRuns, usedWordRevisionIds, validatedRevisionMetadata,
  wordRevisionElement, wordVisibleTextValue } from './wordDocumentEditor.part05.js';
import { insertWordPropertyChild } from './wordDocumentEditor.part06.js';
import { patchRunProperties, validateWordRunFormat } from './runFormatting.js';
import { directWordChild, ensureWordChild, findParent, insertAfter, isWord, removeNode, requireWordDrawing, wordAttribute, wordElement } from './wordDocumentEditor.part09.js';

const kinds = new Set(['word.editTextSelection', 'word.splitAtSelection', 'word.joinParagraphs', 'word.replaceFoundRanges',
  'word.setPhoneticGuide', 'word.addDropCap', 'word.replaceTextAsRevision', 'word.transformText']);
const editableRunChildren = ['rPr', 't', 'tab', 'br', 'cr', 'noBreakHyphen', 'softHyphen'];
const annotationBoundaries = ['bookmarkStart', 'bookmarkEnd', 'commentRangeStart', 'commentRangeEnd'];
const permissionMarker = (node: OoxmlXmlNode) => node.kind === 'element' && (isWord(node, 'permStart') || isWord(node, 'permEnd'));
const proofMarker = (node: OoxmlXmlElement) => node.kind === 'element' && isWord(node, 'proofErr');
const annotationMarker = (node: OoxmlXmlElement) => node.kind === 'element'
  && (annotationBoundaries.some(name => isWord(node, name)) || isWord(node, 'r') && directWordChild(node, 'commentReference'));
const plainRun = (node: OoxmlXmlNode) => node?.kind === 'element' && isWord(node, 'r') && childOoxmlElements(node).every(part =>
  editableRunChildren.some(name => isWord(part, name)) && !(isWord(part, 'rPr') && directWordChild(part, 'rPrChange')));
export const isWordTextSelectionEdit = <T extends {kind:string}>(command: T):command is T & {kind:'word.editTextSelection' | 'word.splitAtSelection' | 'word.joinParagraphs' | 'word.replaceFoundRanges' | 'word.setPhoneticGuide' | 'word.addDropCap' | 'word.replaceTextAsRevision' | 'word.transformText'} => kinds.has(command.kind);

const simpleLink = (node: OoxmlXmlNode | undefined) => node?.kind === 'element' && isWord(node, 'hyperlink') && childOoxmlElements(node).every(plainRun);
const plainInsertion = (node: OoxmlXmlNode) => node?.kind === 'element' && isWord(node, 'ins') && childOoxmlElements(node).every(plainRun);

// Story offsets count visible UTF-16 units. Formatting can split one grapheme
// into several runs. Field boundaries and embedded objects interrupt that text.
export function checkWordStoryRange(paragraph: OoxmlXmlElement, ...offsets: number[]) {
  let base = 0, text = '';
  function flush() {
    for (const offset of offsets) {
      if (offset > base && offset < base + text.length && !graphemeBoundary(text, offset - base))
        throw new RangeError('Word range splits a grapheme cluster');
    }
    base += text.length;
    text = '';
  }
  function visit(parent: OoxmlXmlElement) {
    for (const node of childOoxmlElements(parent)) {
      if (isWord(node, 't')) text += wordVisibleTextValue(node);
      else if (isWord(node, 'r') || simpleLink(node) || plainInsertion(node)) visit(node);
      else if (!isWord(node, 'pPr') && !isWord(node, 'rPr') && !proofMarker(node) && !permissionMarker(node)
        && !annotationBoundaries.some(name => isWord(node, name))) {
        flush();
        base += wordVisibleTextLength(node);
      }
    }
  }
  visit(paragraph);
  flush();
}

function textChildren(paragraph: OoxmlXmlElement, allowAnnotations = false, preserveObjects = false, allowLinks = false, keepAnchors = false, besideChanges = false, allowProof = false) {
  const props = directWordChild(paragraph, 'pPr');
  if (props && directWordChild(props, 'pPrChange') || !preserveObjects && childOoxmlElements(paragraph)
      .some(node => node !== props && !permissionMarker(node) && !(allowLinks && simpleLink(node))
        && !(allowProof && proofMarker(node))
        && !(besideChanges && (plainInsertion(node) || isWord(node, 'del')))
        && !(allowAnnotations && annotationBoundaries.some(name => isWord(node, name)))
        && (!isWord(node, 'r') || childOoxmlElements(node).some(
          part => !(allowAnnotations && isWord(part, 'commentReference'))
          && !(keepAnchors && ['drawing','footnoteReference','endnoteReference','ruby'].some(name => isWord(part,name)))
          && !editableRunChildren.some(name => isWord(part, name))
          || isWord(part, 'rPr') && directWordChild(part, 'rPrChange'))))) {
    throw new Error('This selection contains Word objects or revisions that require their own editor');
  }
  return paragraph.children.filter(node => node !== props);
}

function splitCommentReferenceRuns(node: OoxmlXmlNode) {
  if (node.kind !== 'element' || !isWord(node, 'r') || !directWordChild(node, 'commentReference')) return [node];
  const props = directWordChild(node, 'rPr');
  const result: OoxmlXmlElement[] = [];
  let text: OoxmlXmlElement['children'][number][] = [];
  const copyWith = (children: OoxmlXmlNode[]) => cloneWordElement(node, [...(props ? [cloneOoxmlNode(props)] : []), ...children]);
  for (const child of node.children) {
    if (child === props) continue;
    if (child.kind === 'element' && isWord(child, 'commentReference')) {
      if (text.length) result.push(copyWith(text));
      result.push(copyWith([child]));
      text = [];
    } else text.push(child);
  }
  if (text.length) result.push(copyWith(text));
  return result;
}

type TextMarker = { node: OoxmlXmlElement; offset: number };
type PayloadRange = {
  before: readonly OoxmlXmlNode[];
  selection: readonly OoxmlXmlNode[];
  after: readonly OoxmlXmlNode[];
  start?: number;
  link?: { node: OoxmlXmlElement };
};

function selectionElement(node: OoxmlXmlNode | undefined) {
  if (node?.kind !== 'element') throw new Error('Missing Word text selection element');
  return node;
}

type SplitOptions = {
  allowAnnotations?: boolean;
  expectedLength?: number;
  beforeInlinePictureId?: string;
  allowLinks?: boolean;
  keepAnchors?: boolean;
  besideChanges?: boolean;
};

function split(context: WordAstContext, paragraph: OoxmlXmlElement, start: number, end: number, options: SplitOptions = {}) {
  const { allowAnnotations = false, expectedLength, beforeInlinePictureId,
    allowLinks = false, keepAnchors = false, besideChanges = false } = options;
  const markers: TextMarker[] = [];
  const annotations: TextMarker[] = [];
  let originalOffset = 0;
  const preserveObjects = expectedLength !== undefined;
  const children = textChildren(paragraph, allowAnnotations, preserveObjects, allowLinks, keepAnchors, besideChanges, besideChanges);
  const source = (allowAnnotations ? children.flatMap(splitCommentReferenceRuns) : children).filter(node => {
    if (node.kind==='element' && (permissionMarker(node) || besideChanges && proofMarker(node))) {
      markers.push({ node, offset: originalOffset });
      return false;
    }
    if (node.kind==='element' && allowAnnotations && annotationMarker(node)) {
      annotations.push({ node, offset: originalOffset });
      return false;
    }
    originalOffset += wordVisibleTextLength(node);
    return true;
  });
  const length = source.reduce((total, node) => total + wordVisibleTextLength(node), 0);
  if (preserveObjects && length !== expectedLength) throw new Error('Editable text no longer matches the paper positions');
  start = validatedTextOffset(start, length, 'startOffset');
  end = validatedTextOffset(end, length, 'endOffset');
  if (end < start) throw new RangeError('Word text selection ends before it begins');
  let link: { node: OoxmlXmlElement; left: boolean; right: boolean } | undefined;
  if (preserveObjects || allowLinks || keepAnchors) {
    let cursor = 0;
    let fieldDepth = 0;
    for (const node of source) {
      if (node.kind !== 'element') continue;
      const next = cursor + wordVisibleTextLength(node);
      const fieldControls = descendantFieldControlTypes(context, node);
      // Plain hyperlink text occupies ordinary character positions. Complex fields and objects
      // inside hyperlinks still require their own editors.
      const simple = allowLinks && simpleLink(node);
      // Trimming a pending insertion from one side retains exactly one
      // original wrapper and its author. Never split its ID, silently accept
      // an entire change, or include deleted text in an ordinary replacement.
      const trimsInsertion = besideChanges && start < end && plainInsertion(node)
        && (cursor < start && start < next && next <= end || start <= cursor && cursor < end && end < next);
      const opaque = !plainRun(node) && !simple && !trimsInsertion;
      if (simple && cursor <= start && end <= next && (start < end || cursor < start && end < next)) {
        link = { node, left: cursor < start, right: end < next };
      }
      if ((fieldDepth || fieldControls.length || opaque) && start < next && cursor < end
        || start === end && cursor < start && start < next && opaque
        || fieldDepth && start === end && cursor <= start && start < next) {
        throw new Error('Select the text beside the object or use the object’s own controls');
      }
      for (const kind of fieldControls) {
        if (kind === 'begin') fieldDepth++;
        if (kind === 'end') fieldDepth = Math.max(0, fieldDepth - 1);
      }
      cursor = next;
    }
  }
  if (preserveObjects && start === end && beforeInlinePictureId) {
    const picture = requireWordDrawing(context, beforeInlinePictureId, 'pic');
    const at = source.findIndex(node => node.kind === 'element' && (node === picture || containsNode(node, picture)));
    const before = source.slice(0, at);
    if (picture.name.localName !== 'inline' || at < 0 || wordVisibleTextLength(itemAt(source, at)) !== 0
      || before.reduce((total, node) => total + wordVisibleTextLength(node), 0) !== start) {
      throw new Error('The inline picture no longer matches the text insertion point');
    }
    return { before, selection: [], after: source.slice(at), markers, annotations, start, end };
  }
  const left = splitWordChildrenAtOffset(context, source, start);
  const right = splitWordChildrenAtOffset(context, left.after, end - start);
  const opaque = (node: OoxmlXmlNode) => node.kind === 'element' && !plainRun(node) && wordVisibleTextLength(node) === 0;
  const retained = preserveObjects ? right.before.filter(opaque) : [];
  const selection = retained.length ? right.before.filter(node => !opaque(node)) : right.before;
  return { before: left.before, selection, after: [...retained, ...right.after], markers, annotations, start, end, ...optionalField('link', link) };
}

function keepSplitAnnotations(context: WordAstContext, range: ReturnType<typeof split>, replacing = false) {
  const before: { node: OoxmlXmlElement; offset: number }[] = [];
  const after: { node: OoxmlXmlElement; offset: number }[] = [];
  for (const { node, offset } of range.annotations) {
    // The end boundary of a replaced span belongs after its replacement. A split
    // or an insertion at the end of a bookmark keeps the previous boundary.
    const atEnd = replacing && range.start < range.end && offset === range.end;
    if (offset > range.end || atEnd) after.push({ node, offset: offset - range.end });
    else before.push({ node, offset: Math.min(offset, range.start) });
  }
  function restore(content: OoxmlXmlNode[], markers: TextMarker[]) {
    const output: OoxmlXmlElement['children'][number][] = [];
    let previous = 0;
    for (const { node, offset } of markers) {
      const parts = splitWordChildrenAtOffset(context, content, offset - previous);
      output.push(...parts.before, node);
      content = parts.after;
      previous = offset;
    }
    return [...output, ...content];
  }
  return { before: restore(range.before, before), after: restore(range.after, after) };
}
function replacePayload(context: WordAstContext, command: Pick<WordCommand<'word.editTextSelection'>, 'runs'|'text'|'styleMode'|'keepEmptyFormat'>, range: PayloadRange) {
  const pasted = command.runs;
  const inside = range.link && (range.selection.find(simpleLink) ?? [...range.before].reverse().find(simpleLink));
  // At a hyperlink boundary, inherit its adjacent run's formatting without
  // extending the hyperlink itself. A later plain run may use another style.
  const nearest = (nodes: readonly OoxmlXmlNode[], last = false) => {
    const eligible = (node: OoxmlXmlNode) => plainRun(node) || simpleLink(node) || plainInsertion(node);
    const node = last ? nodes.findLast(eligible) : nodes.find(eligible);
    if (node?.kind !== 'element') return;
    return simpleLink(node) || plainInsertion(node) ? childOoxmlElements(node).filter(plainRun).at(last ? -1 : 0) : node;
  };
  const inherited = (inside?.kind==='element' ? childOoxmlElements(inside).filter(plainRun).at(range.selection.length ? 0 : -1) : undefined)
    ?? nearest(range.selection) ?? nearest(range.before, true) ?? nearest(range.after);
  const base = inherited && directWordChild(inherited, 'rPr');
  if (pasted !== undefined && (!isList(pasted) || pasted.length < 1 || pasted.length > 5000
    || !command.styleMode || !['source','destination'].includes(command.styleMode))) throw new TypeError('Invalid Word rich text selection');
  // Clearing a whole paragraph keeps the first run's direct formatting for
  // the next insertion. Do not carry links, field data or selected text.
  if (command.keepEmptyFormat === true && command.text === '' && !pasted && inherited && base && !range.link &&
    range.start === 0 && !range.before.length && !range.after.length && range.selection.every(plainRun)) {
    return [cloneWordElement(inherited, [cloneOoxmlNode(base)])];
  }
  if (!pasted && typeof command.text !== 'string') throw new TypeError('Invalid Word replacement text');
  const runs: readonly WordTextRunEdit[] = pasted ?? [{ text: command.text ?? '' }];
  if (runs.some(run => typeof run?.text !== 'string') || runs.reduce((count, run) => count + run.text.length, 0) > 1_000_000) {
    throw new TypeError('Word text must be at most 1,000,000 characters');
  }
  return runs.filter(run => run.text).map(({ text, format, styleId, href, symbol }) => {
    if (format !== undefined) validateWordRunFormat(format);
    const wrapper = createEditableRunNode(context, { text: text.replace(/\r\n?/gu, '\n'), ...optionalField('styleId', styleId), ...optionalField('href', href), ...optionalField('symbol', symbol) });
    const output = href ? directWordChild(wrapper, 'r') : wrapper;
    if (!output) throw new Error('Missing DOCX hyperlink run');
    const direct = directWordChild(output, 'rPr');
    const properties = command.styleMode !== 'source' && base ? cloneOoxmlNode(base) : direct ?? wordElement(context, 'rPr');
    if (format) patchRunProperties(context, properties, format);
    if (direct) removeNode(output, direct);
    if (properties.children.length || properties.attributes.length) output.children.unshift(properties);
    return wrapper;
  });
}

// Edit one ordinary w:t in place when the validated payload inherits exactly
// that run's properties. Keep the original r/rPr, attributes and xml:space.
function spliceSingleText(paragraph: OoxmlXmlElement, range: ReturnType<typeof split>, payload: OoxmlXmlElement[], command: LocalSelection<'word.editTextSelection'>) {
  if (command.runs || command.beforeInlinePictureId
    || payload.length > 1 || /[\r\n\t\u00ad\u2011]/u.test(command.text ?? '')) return false;
  if (payload[0] && (!plainRun(payload[0]) || wordVisibleTextValue(payload[0]) !== command.text)) return false;
  const children = childOoxmlElements(paragraph).filter(node => !isWord(node,'pPr'));
  // Opaque neighbors and paired markers must retain their identity. A change
  // strictly inside one text node cannot move across their boundaries.
  const interiorOnly = range.markers.length || range.annotations.length ||
    children.some(node => !plainRun(node) && !simpleLink(node));
  let offset = 0;
  function splice(run: OoxmlXmlElement) {
    const length = wordVisibleTextLength(run);
    const start = range.start - offset, end = range.end - offset;
    offset += length;
    if (!length || start < 0 || end > length || !plainRun(run)) return false;
    if (interiorOnly && (start === 0 || end === length)) return false;
    if (payload[0] && !isDeepStrictEqual(directWordChild(run, 'rPr'), directWordChild(payload[0], 'rPr'))) return false;
    const content = run.children.filter(child => child.kind !== 'element' || !isWord(child, 'rPr'));
    const t = content[0];
    if (content.length !== 1 || t?.kind !== 'element' || !isWord(t, 't')) return false;
    const child = t.children[0];
    if (t.children.length !== 1 || child?.kind !== 'text') return false;
    const prior = child.value;
    if (prior.length !== length) return false;
    const next = prior.slice(0,start) + command.text + prior.slice(end);
    if (!next) return false;
    if (/^\s|\s$/u.test(next)) setOoxmlAttribute(t,ooxmlName('xml','space',OOXML_NAMESPACE.xml),'preserve');
    child.value = next;
    return true;
  }
  for (const node of children) {
    if (simpleLink(node)) {
      if (range.link?.node !== node) offset += wordVisibleTextLength(node);
      else if (childOoxmlElements(node).some(splice)) return true;
    } else if (range.link) offset += wordVisibleTextLength(node);
    else if (splice(node)) return true;
  }
  return false;
}

function replaceFoundRanges(context: WordAstContext, command: WordCommand<'word.replaceFoundRanges'>) {
  const { ranges, replacement } = command;
  if (!isList(ranges) || !ranges.length || ranges.length > 20_000
      || typeof replacement !== 'string' || replacement.length > 100_000) {
    throw new TypeError('Invalid Word replacement preview');
  }
  if (ranges.length * replacement.length > 10_000_000) throw new RangeError('Word replacement output exceeds 10,000,000 characters');
  const groups = new Map<string, {startOffset:number; endOffset:number}[]>();
  for (const match of ranges) {
    const paragraphId = match?.paragraphId;
    const paragraph = requireParagraph(context, paragraphId);
    textChildren(paragraph);
    const value = wordVisibleTextValue(paragraph);
    const startOffset = validatedTextOffset(match.startOffset, value.length, 'startOffset');
    const endOffset = validatedTextOffset(match.endOffset, value.length, 'endOffset');
    const expected = match.expected === undefined ? match.expectedText : match.expected;
    if (endOffset <= startOffset || typeof expected !== 'string' || value.slice(startOffset, endOffset) !== expected) {
      throw new Error('Word replacement preview is stale');
    }
    const group = groups.get(paragraphId) ?? [];
    group.push({ startOffset, endOffset });
    groups.set(paragraphId, group);
  }
  for (const [paragraphId, positions] of groups) {
    positions.sort((a,b) => b.startOffset - a.startOffset);
    let previous = Infinity;
    for (const { startOffset, endOffset } of positions) {
      if (endOffset > previous) throw new RangeError('Word replacement preview contains overlapping ranges');
      previous = startOffset;
      writeWordTextSelectionEdit(context, { kind: 'word.editTextSelection', paragraphId, startOffset, endOffset, text: replacement,
        ...optionalField('keepEmptyFormat', command.keepEmptyFormat) });
    }
  }
}
function phoneticGuide(context: WordAstContext, source: OoxmlXmlElement, props: OoxmlXmlElement | undefined, command: LocalSelection<'word.setPhoneticGuide'>) {
  const {startOffset:start,endOffset:end}=command;
  // A reading is not a second editable interval. Address it by the complete
  // base range and leave all of its authored base runs in place.
  let offset=0, existing: { run: OoxmlXmlElement; ruby: OoxmlXmlElement; base: OoxmlXmlElement } | undefined;
  for(const run of childOoxmlElements(source)){
    const next=offset+wordVisibleTextLength(run);
    const ruby=isWord(run,'r') && directWordChild(run,'ruby');
    if(ruby && start<next && offset<end){
      if(start!==offset || end!==next || childOoxmlElements(run).some(child=>child!==ruby&&!isWord(child,'rPr')))
        throw new Error('请完整选择一组带注音的文字');
      const base=directWordChild(ruby,'rubyBase');
      if(!base || !childOoxmlElements(base).every(plainRun))throw new Error('此注音含有复杂基字内容');
      existing={run,ruby,base};
      break;
    }
    offset=next;
  }
  if(command.remove===true){
    if(!existing || command.guide!==undefined)throw new TypeError('请完整选择要删除注音的文字');
    source.children.splice(source.children.indexOf(existing.run),1,...existing.base.children);
    return;
  }
  const range=existing?undefined:split(context,source,start,end,{keepAnchors:true});
  const base=existing?wordVisibleTextValue(existing.base):range?.selection.map(wordVisibleTextValue).join('');
  const guide=typeof command.guide==='string'?command.guide.trim():'';
  if(!base || !guide || base.length>512 || guide.length>512 || /[\r\n\t]/u.test(base+guide)) {
    throw new TypeError('Select one piece of Word text and provide its phonetic guide');
  }
  const current=existing && directWordChild(existing.ruby,'rubyPr');
  const val=(key: string)=>current && getOoxmlAttribute(directWordChild(current,key),context.wordNamespace,'val');
  const half=(key: string,fallback: number)=>val(key)===undefined?fallback:Number(val(key))/2;
  const language=Intl.getCanonicalLocales(command.language || val('lid') || 'zh-CN')[0] ?? 'zh-CN';
  const alignment=command.alignment ?? val('rubyAlign') ?? 'center';
  if (alignment!=='center' && alignment!=='left' && alignment!=='right' && alignment!=='distributeLetter' &&
      alignment!=='distributeSpace' && alignment!=='rightVertical') throw new TypeError('Invalid ruby alignment');
  const run=createEditableRunNode(context,{text:base,ruby:{
    alignment,fontSize:command.fontSize ?? half('hps',8),
    raise:command.raise ?? half('hpsRaise',0),baseFontSize:command.baseFontSize ?? half('hpsBaseText',11),
    language: language,annotationRuns:[{text:guide}],baseRuns:[{text:base}],
  }});
  const ruby=directWordChild(run,'ruby');
  if(existing){
    const rt=directWordChild(existing.ruby,'rt');
    const [annotation,extra]=rt?childOoxmlElements(rt):[];
    const target=annotation && directWordChild(annotation,'t');
    if(!current || !target || extra || !plainRun(annotation)
      || childOoxmlElements(annotation).some(node=>node!==target&&!isWord(node,'rPr')))
      throw new Error('复杂注音不能用单行读音覆盖');
    const next=directWordChild(ruby,'rubyPr');
    for(const [field,key] of [['alignment','rubyAlign'],['fontSize','hps'],['raise','hpsRaise'],['baseFontSize','hpsBaseText'],['language','lid']] as const){
      if(command[field]===undefined)continue;
      const prop=directWordChild(current,key);
      if(!prop)throw new Error('注音属性不完整');
      const value=getOoxmlAttribute(directWordChild(next,key),context.wordNamespace,'val');
      setOoxmlAttribute(prop,ooxmlName(context.wordPrefix,'val',context.wordNamespace),value);
    }
    target.children=[{kind:'text' as const,value:guide}];
    return;
  }
  if (!ruby || !range) throw new Error('Invalid DOCX ruby edit target');
  ensureWordChild(context, ruby, 'rubyBase').children=range.selection.filter(node=>node.kind==='element' && isWord(node,'r'));
  source.children=[...(props?[props]:[]),...range.before,run,...range.after];
}

function dropCap(context: WordAstContext, source: OoxmlXmlElement, props: OoxmlXmlElement | undefined, command: WordCommand<'word.addDropCap'>) {
  const parent = findParent(context.root, source);
  const { lines, variant, spacing, fontFamily } = command;
  if (!parent || parent !== context.body || props && directWordChild(props,'framePr')) {
    throw new TypeError('Select the body paragraph following a drop cap or an ordinary body paragraph');
  }
  assertStableWordParagraphMark(source);
  const siblings = childOoxmlElements(parent);
  const previous = siblings[siblings.indexOf(source)-1];
  const frameProps = previous && isWord(previous,'p') && directWordChild(previous,'pPr');
  const existing = frameProps && directWordChild(frameProps,'framePr');
  if (existing) {
    const type=getOoxmlAttribute(existing,context.wordNamespace,'dropCap');
    if (!['drop','margin'].includes(type ?? '') || directWordChild(frameProps,'sectPr')
      || childOoxmlElements(previous).some(node=>node!==frameProps && !plainRun(node))) {
      throw new Error('The preceding frame is not an editable drop cap');
    }
    assertStableWordParagraphMark(previous);
    if (variant==='none') {
      const leading=directWordChild(frameProps,'pageBreakBefore');
      if (leading && !directWordChild(ensureWordChild(context,source,'pPr',0),'pageBreakBefore')) {
        insertWordPropertyChild(context,ensureWordChild(context,source,'pPr',0),leading);
      }
      const initial=childOoxmlElements(previous).filter(plainRun);
      source.children.splice(directWordChild(source,'pPr')?1:0,0,...initial);
      removeNode(parent,previous);
      return;
    }
  }
  if (!['drop','margin'].includes(variant) || lines===undefined || !Number.isSafeInteger(lines) || lines<2 || lines>10
    || spacing===undefined || !Number.isFinite(spacing) || spacing<0 || spacing>72) {
    throw new TypeError('Word drop cap requires 2–10 lines and 0–72 points of spacing');
  }
  if (fontFamily!==undefined) validateWordRunFormat({fontFamily});
  let frame=previous, properties=existing;
  if (!properties) {
    const visible=wordVisibleTextValue(source);
    const first=new Intl.Segmenter(undefined,{granularity:'grapheme'}).segment(visible)[Symbol.iterator]().next().value?.segment;
    if (!first || !/^[\p{L}\p{N}\p{P}]/u.test(first) || first.length>=visible.length) {
      throw new Error('A drop cap needs an initial letter, number or punctuation followed by text');
    }
    const range=split(context,source,0,first.length);
    frame=createParagraph(context,[],undefined,command.frameParagraphId);
    const style=props?cloneOoxmlNode(props):wordElement(context,'pPr');
    style.children=style.children.filter(node=>node.kind!=='element' || !isWord(node,'sectPr'));
    properties=ensureWordChild(context,style,'framePr');
    for (const [name,value] of [['wrap','around'],['vAnchor','text']] as const) properties.attributes.push(wordAttribute(context,name,value));
    const pageBreak=props && directWordChild(props,'pageBreakBefore');
    if (pageBreak) removeNode(props,pageBreak);
    frame.children.push(style,...range.selection);
    source.children=[...(props?[props]:[]),...range.before,...range.after];
    parent.children.splice(parent.children.indexOf(source),0,frame);
  }
  for (const [name,value] of Object.entries({dropCap:variant,lines:String(lines),hSpace:String(Math.round(spacing*20)),
    hAnchor:variant==='margin'?'page':'text'})) {
    setOoxmlAttribute(properties,ooxmlName(context.wordPrefix,name,context.wordNamespace),value);
  }
  if (frame && fontFamily!==undefined) for (const run of childOoxmlElements(frame).filter(plainRun)) {
    patchRunProperties(context,ensureWordChild(context,run,'rPr',0),{fontFamily});
  }
}

// The markup story keeps the old runs. Deleted paragraph marks join only in
// the final projection or on acceptance, so rejection can restore each pPr.
function replaceTextAsRevision(context: WordAstContext, first: OoxmlXmlElement, command: WordCommand<'word.replaceTextAsRevision'>) {
  const last = command.endParagraphId ? requireParagraph(context, command.endParagraphId) : first;
  // An explicit span inside a pending insertion can be revised independently.
  // Never split its container into two changes with a duplicate revision ID.
  if (first === last && !first.children.some(permissionMarker)) {
    let offset = 0;
    for (const child of childOoxmlElements(first)) {
      const limit = offset + wordVisibleTextLength(child);
      if (isWord(child, 'ins') && childOoxmlElements(child).every(plainRun)
        && offset <= command.startOffset && command.startOffset < command.endOffset && command.endOffset <= limit) {
        const inside = cloneWordElement(first, child.children);
        replaceTextAsRevision(context, inside, omitUndefined({ ...command, endParagraphId: undefined,
          startOffset: command.startOffset - offset, endOffset: command.endOffset - offset }));
        child.children = inside.children;
        return;
      }
      offset = limit;
    }
  }
  const paragraphs = [first];
  if (last !== first) {
    const parent = findParent(context.root, first);
    if (!parent || findParent(context.root, last) !== parent || !['body', 'tc'].some(name => isWord(parent, name))) {
      throw new Error('修订选区必须位于同一正文区域或单元格');
    }
    const children = childOoxmlElements(parent), start = children.indexOf(first), end = children.indexOf(last);
    const rest = children.slice(start + 1, end + 1);
    if (end <= start || rest.some(node => !isWord(node, 'p'))) throw new Error('修订选区不能跨表格或控件');
    paragraphs.push(...rest);
  }
  const spans = paragraphs.map(paragraph => {
    const properties = directWordChild(paragraph, 'pPr');
    const mark = properties && directWordChild(properties, 'rPr');
    const nodes = textChildren(paragraph, true, false, true, false, true).flatMap(splitCommentReferenceRuns);
    if (nodes.some(permissionMarker) || properties && paragraph !== last && directWordChild(properties, 'sectPr')
      || mark && ['ins','del','moveFrom','moveTo','rPrChange'].some(kind => directWordChild(mark,kind))) {
      throw new Error('修订选区包含权限标记、分节或未处理的段落标记');
    }
    const length = nodes.reduce((total, node) => total + wordVisibleTextLength(node), 0);
    const start = paragraph === first ? validatedTextOffset(command.startOffset, length, 'startOffset') : 0;
    const end = paragraph === last ? validatedTextOffset(command.endOffset, length, 'endOffset') : length;
    if (start > end) throw new RangeError('Word text selection ends before it begins');
    let offset = 0, startsInsideLink = false, endsInsideLink = false, startsInsideInsertion = false, endsInsideInsertion = false;
    for (const node of nodes) {
      const next = offset + wordVisibleTextLength(node);
      if (node.kind === 'element' && isWord(node, 'del') && start < next && offset < end)
        throw new Error('Select text outside deleted Word revisions');
      if (plainInsertion(node)) {
        if (offset < start && start < next) startsInsideInsertion = true;
        if (offset < end && end < next) endsInsideInsertion = true;
      }
      if (simpleLink(node)) {
        if (offset < start && start < next) startsInsideLink = true;
        if (offset < end && end < next) endsInsideLink = true;
      }
      offset = next;
    }
    const left = splitWordChildrenAtOffset(context, nodes, start);
    const right = splitWordChildrenAtOffset(context, left.after, end - start);
    const selection = right.before;
    // A trailing bookmark/comment end follows the replacement and stays in
    // the original paragraph. Interior anchors retain their original order.
    const tail: OoxmlXmlNode[] = [];
    while (selection.length) {
      const last = selection.at(-1);
      if (!last || wordVisibleTextLength(last)) break;
      tail.push(last);
      selection.pop();
    }
    return { paragraph, properties, before: left.before, selection, after: [...tail.reverse(), ...right.after], startsInsideLink, endsInsideLink, startsInsideInsertion, endsInsideInsertion };
  });
  const original = spans.map(span => span.selection.map(wordVisibleTextValue).join('')).join('\n');
  if (!original || typeof command.expected !== 'string' || original !== command.expected.replace(/\r\n?/gu, '\n'))
    throw new Error('选区文字已经变化，请重新选择要修订的文字');
  if (typeof command.text !== 'string' || !command.text.trim() || command.text.length > 8_000
    || /[\u0000-\u0008\u000B\u000C\u000E-\u001F]/u.test(command.text)) throw new Error('此选区无法作为修订替换');
  if (original === command.text) return;
  const { author, date } = validatedRevisionMetadata({ ...optionalField('author', command.revisionAuthor), ...optionalField('date', command.revisionDate) });
  const used = usedWordRevisionIds(context);
  let candidate = 0;
  const revision = (kind: 'ins'|'del', children: OoxmlXmlElement[]) => {
    while (used.has(String(candidate))) candidate++;
    return wordRevisionElement(context, kind, String(candidate++), author, date, children);
  };
  for (const span of spans) {
    const { paragraph, before, selection, after } = span;
    const nodes: OoxmlXmlNode[] = [];
    let properties = span.properties;
    if (paragraph !== last) {
      properties ??= ensureWordChild(context, paragraph, 'pPr', 0);
      const mark = ensureWordChild(context, properties, 'rPr', properties.children.length);
      mark.children.push(revision('del', []));
    }
    const pending: OoxmlXmlElement[] = [];
    const flush = () => {
      if (pending.length) nodes.push(revision('del', pending.splice(0)));
    };
    for (const node of selection) {
      if (node.kind==='element' && plainRun(node) && wordVisibleTextLength(node)) {
        pending.push(deletedWordRun(context, node));
      } else {
        flush();
        // CT_RunTrackChange cannot wrap a hyperlink. A revision within
        // its own wrapper keeps r:id, anchors and run formatting intact.
        if (node.kind==='element' && (simpleLink(node) || plainInsertion(node)) && wordVisibleTextLength(node)) {
          const removed = revisionRuns([node]).map(run => deletedWordRun(context, run));
          nodes.push(cloneWordElement(node, [revision('del', removed)]));
        } else nodes.push(node);
      }
    }
    flush();
    // A deletion of part of a pending insertion is nested under that
    // change. Restore both retained ends before adding the new author's
    // replacement, which must be a sibling, never part of the old insertion.
    if (span.startsInsideInsertion) selectionElement(nodes[0]).children.unshift(...selectionElement(before.pop()).children);
    if (span.endsInsideInsertion) selectionElement(nodes.at(-1)).children.push(...selectionElement(after.shift()).children);
    if (paragraph === first) {
      const inserted = revision('ins', replacePayload(context, { text: command.text }, span));
      if (first === last && nodes.length === 1 && nodes[0]?.kind==='element' && isWord(nodes[0], 'hyperlink')) nodes[0].children.push(inserted);
      else if (span.endsInsideInsertion) nodes.splice(nodes.length - 1, 0, inserted);
      else nodes.push(inserted);
    }
    // Reunite fragments of the *same* original hyperlink only. Adjacent
    // distinct links may deliberately point to the same relationship.
    if (span.startsInsideLink && simpleLink(before.at(-1)) && nodes[0]?.kind === 'element' && isWord(nodes[0], 'hyperlink')) {
      nodes[0].children.unshift(...selectionElement(before.pop()).children);
    }
    const lastNode = nodes.at(-1);
    if (span.endsInsideLink && simpleLink(after[0]) && lastNode?.kind === 'element' && isWord(lastNode, 'hyperlink')) {
      lastNode.children.push(...selectionElement(after.shift()).children);
    }
    paragraph.children = [...(properties ? [properties] : []), ...before, ...nodes, ...after];
  }
}

// Work on the text nodes in place so hyperlink wrappers, run styles and relationships survive.
let simplified: ReturnType<typeof Converter> | undefined, traditional: ReturnType<typeof Converter> | undefined;
let simplifiedWords: ReturnType<typeof wordPhraseConverter> | undefined, traditionalWords: ReturnType<typeof wordPhraseConverter> | undefined;
function chineseConverter(direction: string,unit: string|undefined) {
  const toTraditional=direction==='traditional';
  if(unit!==undefined && unit!=='character')throw new TypeError('Invalid Chinese conversion unit');
  const basic=toTraditional ? (traditional ??= Converter({from:'cn',to:'t'}))
    : (simplified ??= Converter({from:'t',to:'cn'}));
  return unit==='character' ? (value: string)=>Array.from(value,c=>basic(c)).join('') : basic;
}

function transformText(context: WordAstContext, source: OoxmlXmlElement, props: OoxmlXmlElement | undefined, command: WordCommand<'word.transformText'>) {
  const { action, startOffset, endOffset, expected } = command;
  const text = wordVisibleTextValue(source);
  if (typeof expected !== 'string' || text !== expected || !Number.isSafeInteger(startOffset) ||
      !Number.isSafeInteger(endOffset) || startOffset < 0 || endOffset < startOffset || endOffset > text.length ||
      [startOffset,endOffset].some(n => /[\uD800-\uDBFF]/u.test(text[n-1] ?? '') && /[\uDC00-\uDFFF]/u.test(text[n] ?? ''))) {
    throw new Error('段落内容已变动，请重新选取文字。');
  }
  if (childOoxmlElements(source).some(permissionMarker)) throw new Error('此段含权限区间，请单独处理。');
  if (action === 'removeEmpty') {
    const parent = findParent(context.root,source);
    if (text.trim() || !parent || !isWord(parent,'body') || props && ['sectPr','numPr','pageBreakBefore','pPrChange'].some(key => directWordChild(props,key)) ||
        !childOoxmlElements(parent).some(node => node !== source && isWord(node,'p')) ||
        childOoxmlElements(source).some(node => node !== props && (!plainRun(node) || childOoxmlElements(node).some(child =>
          !isWord(child,'rPr') && !isWord(child,'t'))))) throw new Error('无法删除含分节、标记或对象的空段。');
    removeNode(context.root,source);
    return;
  }
  if (action === 'enclose') {
    const selected = text.slice(startOffset, endOffset);
    const symbol = command.symbol;
    if (!symbol || !['○','□','△','◇'].includes(symbol) || !/^[\p{L}\p{N}]{1,2}$/u.test(selected)) {
      throw new Error('带圈字符支持一至两个汉字、字母或数字。');
    }
    const range = split(context, source, startOffset, endOffset, { allowAnnotations: true, expectedLength: text.length });
    if (range.annotations.length) throw new Error('带书签或批注的段落不支持带圈字符。');
    if (command.fontSize !== undefined) {
      const format={fontSize:command.fontSize};
      validateWordRunFormat(format);
      for (const run of range.selection) {
        if (run.kind !== 'element' || !plainRun(run)) continue;
        const properties=directWordChild(run,'rPr') ?? wordElement(context,'rPr');
        if (!run.children.includes(properties)) run.children.unshift(properties);
        patchRunProperties(context,properties,format);
      }
    }
    const field = wordElement(context,'fldSimple',[
      wordAttribute(context,'instr', ' EQ \\o\\ac(' + symbol + ',' + selected + ') '),
    ],range.selection);
    source.children = [...(props ? [props] : []), ...range.before, field, ...range.after];
    return;
  }
  if (action === 'uncover') {
    let offset = 0;
    source.children = source.children.flatMap(node => {
      if (node.kind !== 'element') return [node];
      const from = offset;
      offset += wordVisibleTextLength(node);
      const code = node.attributes.find(attr => attr.name.localName === 'instr')?.value;
      if (isWord(node,'fldSimple') && /^\s*EQ\s+\\o\\ac\([○□△◇],/iu.test(code ?? '') &&
          (from < endOffset && offset > startOffset || startOffset === endOffset && from <= startOffset && startOffset <= offset)) {
        return node.children;
      }
      return [node];
    });
    return;
  }
  const chinese=action==='traditional' || action==='simplified';
  const phrases = chinese && command.unit==='word'
    ? action==='traditional'
      ? traditionalWords ??= wordPhraseConverter(Locale.from.cn,Locale.to.twp)
      : simplifiedWords ??= wordPhraseConverter(Locale.from.twp,Locale.to.cn)
    : undefined;
  const convert = phrases ? undefined : chinese ? chineseConverter(action,command.unit)
    : action === 'sentence' ? (value: string)=>value.toLowerCase().replace(/(^|[.!?。！？]\s*)(["'“‘(（\s]*)(\p{L})/gu,
        (_: string,separator: string,space: string,letter: string)=>separator+space+letter.toUpperCase())
    : action === 'upper' ? (value: string) => value.toUpperCase()
    : action === 'lower' ? (value: string) => value.toLowerCase()
    : action === 'fullWidth' ? (value: string) => value.replace(/[ -~]/gu, (c: string) => c === ' ' ? '\u3000' : String.fromCharCode(c.charCodeAt(0)+0xfee0))
    : action === 'halfWidth' ? (value: string) => value.replace(/[\u3000\uff01-\uff5e]/gu, (c: string) => c === '\u3000' ? ' ' : String.fromCharCode(c.charCodeAt(0)-0xfee0))
    : undefined;
  if (!convert && !phrases) throw new Error('不支持的文字转换方式。');
  let offset = 0, depth = 0;
  const slots: {node: OoxmlXmlElement; value: string; start: number; end: number; from: number}[] = [];
  function walk(node: OoxmlXmlElement) {
    if (isWord(node,'p') || isWord(node,'hyperlink') || isWord(node,'r')) {
      for (const child of childOoxmlElements(node)) walk(child);
      return;
    }
    for (const control of descendantFieldControlTypes(context,node)) {
      if (control === 'begin') depth++;
      if (control === 'end') depth = Math.max(0,depth-1);
    }
    const from = offset;
    offset += wordVisibleTextLength(node);
    if (!depth && isWord(node,'t') && from < endOffset && offset > startOffset) {
      const value = wordVisibleTextValue(node);
      const start = Math.max(0,startOffset-from), end = Math.min(value.length,endOffset-from);
      slots.push({node,value,start,end,from});
    }
  }
  walk(source);
  // Match Chinese phrases across adjacent styled runs, without crossing protected boundaries.
  for (let i=0; i<slots.length;) {
    let j=i+1;
    while (j<slots.length) {
      const current = slots[j], previous = slots[j-1];
      if (!previous || current?.from !== previous.from + previous.value.length) break;
      j++;
    }
    const group = slots.slice(i,j);
    const parts = group.map(s => s.value.slice(s.start,s.end));
    const converted = phrases?.(parts);
    const input = parts.join('');
    const output = convert?.(input);
    let index = 0;
    for (const [position,{node,value,start,end}] of group.entries()) {
      const replacement = converted ? converted[position] :
        output?.length === input.length ? output.slice(index,index+end-start) : convert?.(value.slice(start,end));
      if (replacement === undefined) throw new Error('Missing Word text conversion result');
      const next = value.slice(0,start) + replacement + value.slice(end);
      if (next !== value) node.children = [{kind:'text' as const,value:next}];
      index += end-start;
    }
    i = j;
  }
}

// A drag is a single edit. Copy the OOXML runs themselves so a round trip
// keeps local styles, tab characters and language-specific run properties.
export function moveWordParagraphRange(context: WordAstContext, command: WordCommand<'word.moveText'>) {
  const first = requireParagraph(context, command.startParagraphId);
  const last = requireParagraph(context, command.endParagraphId);
  let target = requireParagraph(context, command.targetParagraphId);
  const parent = findParent(context.root, first);
  if (!parent || !isWord(parent, 'body') || parent !== findParent(context.root, target)) {
    throw new Error('请选择同一正文中的连续段落。');
  }
  const siblings = childOoxmlElements(parent);
  const from = siblings.indexOf(first), to = siblings.indexOf(last);
  const ids = command.newParagraphIds;
  if (from < 0 || to <= from || !isList(ids) || ids.length !== to - from || ids.some(id => typeof id !== 'string')) {
    throw new Error('段落范围已改变，请重新选择。');
  }
  const paragraphs = siblings.slice(from, to + 1);
  for (const p of new Set([...paragraphs, target])) {
    const props = directWordChild(p, 'pPr');
    if (!isWord(p, 'p') || (props && ['sectPr', 'pPrChange'].some(key => directWordChild(props,key)))
      || childOoxmlElements(p).some(node => node !== props && !plainRun(node))) {
      throw new Error('不能拖放跨越分节、批注、域或其他受保护内容的段落。');
    }
  }
  const start = validatedTextOffset(command.startOffset, wordVisibleTextLength(first), 'startOffset');
  const end = validatedTextOffset(command.endOffset, wordVisibleTextLength(last), 'endOffset');
  let offset = validatedTextOffset(command.targetOffset, wordVisibleTextLength(target), 'targetOffset');
  if (paragraphs.includes(target) && !(target === first && offset < start || target === last && offset > end)) {
    throw new Error('不能将选区拖入原范围。');
  }
  const runs = (p: OoxmlXmlElement) => childOoxmlElements(p).filter(plainRun);
  const prefix = splitWordChildrenAtOffset(context, runs(first), start);
  const suffix = splitWordChildrenAtOffset(context, runs(last), end);
  const selected = [prefix.after, ...paragraphs.slice(1, -1).map(runs), suffix.before];
  const props = (p: OoxmlXmlElement | undefined) => {
    const property = directWordChild(p, 'pPr');
    return property ? [cloneOoxmlNode(property)] : [];
  };
  if (!command.copy) {
    first.children = [...props(first), ...prefix.before, ...suffix.after];
    for (const p of paragraphs.slice(1)) removeNode(parent, p);
    if (target === last) {
      target = first;
      offset = start + offset - end;
    }
  }
  const at = splitWordChildrenAtOffset(context, runs(target), offset);
  const tailProps = props(target);
  target.children = [...props(offset === 0 ? first : target), ...at.before, ...itemAt(selected, 0).map(cloneOoxmlNode)];
  let previous = target;
  for (let i = 1; i < selected.length; i++) {
    const p = createParagraph(context, [], undefined, ids[i - 1]);
    const tail = i === selected.length - 1;
    p.children.push(...(tail && (end === 0 || at.after.length) ? tailProps : props(paragraphs[i])),
      ...itemAt(selected, i).map(cloneOoxmlNode), ...(tail ? at.after : []));
    insertAfter(parent, previous, p);
    previous = p;
  }
}

// A range spanning *whole* tables can be removed together with its paragraph
// join. Limit this to standalone text tables. Never strand a reference in
// another part or discard a nested control, field, revision or range marker.
function removeInterveningTables(context: WordAstContext, parent: OoxmlXmlElement, first: OoxmlXmlElement, last: OoxmlXmlElement, ids: string[]) {
  const siblings = childOoxmlElements(parent);
  const from = siblings.indexOf(first), to = siblings.indexOf(last);
  if (from < 0 || to <= from || !isList(ids) || ids.length !== to - from - 1)
    throw new Error('Word paragraphs must be adjacent');
  if (!ids.length) return;
  if (!isWord(parent,'body')) throw new Error('Cannot remove tables across cell boundaries');
  const allowed: Record<string,string[]> = {tbl:['tblPr','tblGrid','tr'],tr:['trPr','tc'],tc:['tcPr','p'],p:['pPr','r']};
  function safe(node: OoxmlXmlElement): boolean {
    if (isWord(node,'r')) return plainRun(node);
    const keys = allowed[node.name.localName];
    if (!keys) {
      const safeProperty = (child: OoxmlXmlElement) => child.name.namespaceUri === context.wordNamespace
        && !/Change$|^(?:ins|del|moveFrom|moveTo|cellIns|cellDel|cellMerge|sectPr|sdt)$/u.test(child.name.localName)
        && childOoxmlElements(child).every(safeProperty);
      return safeProperty(node);
    }
    return childOoxmlElements(node).every(child=>keys.some((name: string)=>isWord(child,name)) && safe(child));
  }
  const tables = siblings.slice(from+1,to);
  if (!tables.every((table,i)=>isWord(table,'tbl') && ids[i] !== undefined && requireTable(context,ids[i]) === table && safe(table)))
    throw new Error('The selection crosses a protected or changed DOCX table');
  for (const table of tables) removeNode(parent,table);
}

// A nested field can display a cached value *inside the outer instruction*.
// It occupies no paper positions there. Keep the complete field, including its
// controls and instruction whitespace, out of the ordinary run splitter.
function editBesideField(context: WordAstContext, paragraph: OoxmlXmlElement, command: LocalSelection<'word.editTextSelection'>) {
  const props = directWordChild(paragraph,'pPr');
  if (props && directWordChild(props,'pPrChange')) return false;
  const nodes = paragraph.children.filter(node=>node!==props);
  const stack: boolean[] = [];
  let found = false, offset = 0, from = 0, base = 0, window: {from:number; to:number; base:number; length:number} | undefined;
  const { startOffset:start, endOffset:end } = command;
  const finish = (to: number) => {
    if (!window && base <= start && end <= offset) window = {from,to,base,length:offset-base};
  };
  for (const [index,node] of nodes.entries()) {
    if (node.kind !== 'element') continue;
    const simple = isWord(node,'fldSimple');
    if (!simple && !isWord(node,'r')) return false;
    const controls = descendantFieldControlTypes(context,node);
    const length = wordVisibleTextLength(node);
    if (controls.length) {
      if (simple || length) return false; // mixed control/text run
      for (const kind of controls) {
        if (kind === 'begin') {
          if (!stack.length) finish(index);
          stack.push(false);
        } else if (!stack.length) return false;
        else if (kind === 'separate') {
          if (stack.at(-1)) return false;
          stack[stack.length-1] = true;
        } else {
          stack.pop();
          if (!stack.length) { found = true; from = index+1; base = offset }
        }
      }
    } else if (stack.length) {
      if (stack.every(Boolean)) offset += length;
    } else if (simple) {
      finish(index);
      found = true;
      offset += length;
      from = index+1;
      base = offset;
    } else {
      if (!plainRun(node)) return false;
      offset += length;
    }
  }
  if (stack.length || !found) return false;
  finish(nodes.length);
  if (command.expectedLength !== undefined && command.expectedLength !== offset)
    throw new Error('Editable text no longer matches the paper positions');
  if (!window) throw new Error('Select the text beside the object or use the object’s own controls');
  const region = cloneWordElement(paragraph, nodes.slice(window.from,window.to));
  writeWordTextSelectionEdit(context,{...command,startOffset:start-window.base,endOffset:end-window.base,
    expectedLength:window.length},region);
  paragraph.children = [...(props ? [props] : []),...nodes.slice(0,window.from),...region.children,...nodes.slice(window.to)];
  return true;
}

export function checkParagraphRemoval(context: WordAstContext, paragraph: OoxmlXmlElement) {
  const parent = findParent(context.root, paragraph);
  if (parent && isWord(parent,'tc')) {
    const remaining = childOoxmlElements(parent).filter(node => node !== paragraph && !isWord(node,'tcPr'));
    if (!remaining.length || isWord(itemAt(remaining, remaining.length - 1),'tbl')) throw new Error('A DOCX table cell must retain its final paragraph');
  }
  const members = (name: string) => findOoxmlElements(paragraph, context.wordNamespace, name);
  if (members('sdt').length || parent && isWord(parent, 'sdtContent'))
    throw new Error('Use the Word content control editor before deleting this paragraph');
  if (['commentReference','commentRangeStart','commentRangeEnd','permStart','permEnd'].some(name => members(name).length))
    throw new Error('Resolve the DOCX comment or permission range before deleting the paragraph');
  const ids = (name: string) => members(name).map(node => getOoxmlAttribute(node,context.wordNamespace,'id')).sort();
  if (!isDeepStrictEqual(ids('bookmarkStart'),ids('bookmarkEnd')))
    throw new Error('Deleting the paragraph would orphan a DOCX bookmark boundary');
}

// The legacy split/merge commands may also replace the runs. When they
// supply only the original text, keep the XML runs, links and annotation
// anchors rather than rebuilding them from the text projection.
export function preserveParagraphBoundary(context: WordAstContext, command: WordCommand<'word.mergeParagraph' | 'word.splitParagraph'>, first: OoxmlXmlElement, second?: ReturnType<typeof requireParagraph>) {
  const runs = command.kind==='word.mergeParagraph' ? command.runs : [...command.beforeRuns,...command.afterRuns];
  const text = wordVisibleTextValue(first) + (second ? wordVisibleTextValue(second) : '');
  if (command.kind==='word.splitParagraph' && command.paragraphFormat || !runs.every(run => typeof run.text === 'string' && Object.keys(run).length === 1)
    || runs.map(run => run.text).join('') !== text) {
    // An arbitrary replacement has no position map for existing anchors.
    // Never append the original control or move markers past the new text.
    for (const p of second ? [first,second] : [first]) {
      if (['sdt','permStart','permEnd','commentReference',...annotationBoundaries].some(name =>
        findOoxmlElements(p,context.wordNamespace,name).length))
        throw new Error('Split or merge before replacing text with Word controls, permissions, comments or bookmarks');
    }
    return false;
  }
  if (command.kind==='word.mergeParagraph') {
    writeWordTextSelectionEdit(context,{kind:'word.joinParagraphs',paragraphId:command.firstParagraphId,nextParagraphId:command.secondParagraphId},first);
  } else {
    const offset = command.beforeRuns.map(run => run.text).join('').length;
    if (!graphemeBoundary(text, offset)) throw new RangeError('Word split divides a grapheme cluster');
    writeWordTextSelectionEdit(context,{kind:'word.splitAtSelection',startOffset:offset,endOffset:offset,
      ...optionalField('newParagraphId', command.newParagraphId)},first);
  }
  return true;
}

// Use one insertion point for co-located markers. Independent start/end
// affinity would expand a neighboring editor's range into the inserted text.
function markerInsertionIndex(context: WordAstContext, markers: TextMarker[], offset: number) {
  let firstEnd = -1;
  for (const [index, marker] of markers.entries()) {
    if (marker.offset !== offset) continue;
    const {node} = marker;
    const attr = (name: string) => getOoxmlAttribute(node, context.wordNamespace, name);
    if (isWord(node, 'permStart') && attr('edGrp') === 'everyone' && !attr('ed')
      && attr('colFirst') === undefined && attr('colLast') === undefined) return index + 1;
    if (firstEnd < 0 && (isWord(node, 'permEnd') || proofMarker(node) && attr('type')?.endsWith('Start'))) firstEnd = index;
  }
  return firstEnd < 0 ? markers.length : firstEnd;
}

type LocalSelection<K extends 'word.editTextSelection'|'word.splitAtSelection'|'word.setPhoneticGuide'> =
  Omit<WordCommand<K>,'paragraphId'> & {paragraphId?:string};
export function writeWordTextSelectionEdit(context: WordAstContext, command:
  LocalSelection<'word.editTextSelection'> | LocalSelection<'word.splitAtSelection'> | LocalSelection<'word.setPhoneticGuide'> | WordCommand<'word.joinParagraphs' | 'word.replaceFoundRanges' | 'word.addDropCap' | 'word.replaceTextAsRevision' | 'word.transformText'>, paragraph?: ReturnType<typeof requireParagraph>) {
  if (command.kind === 'word.replaceFoundRanges') return replaceFoundRanges(context, command);
  const source = paragraph ?? (command.paragraphId && requireParagraph(context, command.paragraphId));
  if (!source) throw new Error('Missing DOCX text selection paragraph');
  const props = directWordChild(source, 'pPr');
  const sectPr = props && directWordChild(props, 'sectPr');
  if ((command.kind === 'word.setPhoneticGuide' || command.kind === 'word.addDropCap') && childOoxmlElements(source).some(permissionMarker)) {
    throw new Error('请先移除编辑区间，再更改带权限标记的段落结构。');
  }
  if (command.kind === 'word.transformText') return transformText(context, source, props, command);
  if (command.kind === 'word.setPhoneticGuide') return phoneticGuide(context, source, props, command);
  if (command.kind === 'word.addDropCap') return dropCap(context, source, props, command);
  if (command.kind === 'word.joinParagraphs') {
    const next = requireParagraph(context, command.nextParagraphId);
    const parent = findParent(context.root, source);
    if (!parent || findParent(context.root, next) !== parent || sectPr) {
      throw new Error('Word paragraphs must be adjacent in the same section');
    }
    assertStableWordParagraphMark(source);
    assertStableWordParagraphMark(next);
    const retained = textChildren(source, true, false, true, true);
    const appended = textChildren(next, true, false, true, true);
    removeInterveningTables(context,parent,source,next,command.deleteTableIds ?? []);
    const lastProps = directWordChild(next, 'pPr');
    const lastSection = lastProps && directWordChild(lastProps, 'sectPr');
    // Removing a leading blank line should not restyle the paragraph
    // below it. Retain the surviving mark's full properties in that case.
    const leadingBlank = !retained.some(node => node.kind === 'element' && (!plainRun(node) || wordVisibleTextLength(node)));
    const firstProps = leadingBlank ? lastProps : props ?? (lastSection && wordElement(context, 'pPr'));
    if (firstProps && lastSection && !leadingBlank) firstProps.children.push(lastSection);
    source.children = [...(firstProps ? [firstProps] : []), ...retained, ...appended];
    removeNode(context.root, next);
    return;
  }
  if (command.kind === 'word.replaceTextAsRevision') return replaceTextAsRevision(context, source, command);
  const splitting = command.kind === 'word.splitAtSelection';
  if (splitting) assertStableWordParagraphMark(source);
  if (command.kind === 'word.editTextSelection' && !command.beforeInlinePictureId &&
    source.children.some(node=>node.kind==='element' && (isWord(node,'fldSimple') ||
      (isWord(node,'r') && directWordChild(node,'fldChar')))) && editBesideField(context,source,command)) return;
  const typing = command.kind === 'word.editTextSelection';
  const range = split(context, source, command.startOffset, command.endOffset, {
    allowAnnotations: true,
    ...optionalField('expectedLength', typing ? command.expectedLength : undefined),
    ...optionalField('beforeInlinePictureId', command.beforeInlinePictureId),
    allowLinks: splitting || typing,
    keepAnchors: splitting && command.startOffset === command.endOffset,
    besideChanges: typing,
  });
  if (splitting) {
    if (range.markers.length) throw new Error('请先移除编辑区间，再拆分带权限标记的段落。');
    const { before, after } = keepSplitAnnotations(context, range);
    const follow = command.followNextStyle === true && typeof command.nextParagraphStyle === 'string';
    const next = createParagraph(context, [], follow ? { ...optionalField('styleId', command.nextParagraphStyle) } : undefined, command.newParagraphId);
    if (props) {
      if (follow) {
        const nextProps = directWordChild(next, 'pPr');
        if (sectPr && nextProps) nextProps.children.push(cloneOoxmlNode(sectPr));
      } else next.children.push(cloneOoxmlNode(props));
      if (sectPr) removeNode(props, sectPr);
    }
    source.children = [...(props ? [props] : []), ...before];
    next.children.push(...after);
    insertAfter(context.root, source, next);
    return;
  }
  if (range.selection.map(wordVisibleTextValue).join('') === command.text) return;
  const payload = replacePayload(context, command, range);
  if (spliceSingleText(source, range, payload, command)) return;
  const length = payload.reduce((total, node) => total + wordVisibleTextLength(node), 0);
  const retained = range.annotations.length ? keepSplitAnnotations(context, range, true) : range;
  let inserted = payload;
  // Reunite the two pieces of the original link, leaving adjacent independent links alone.
  if (range.link && payload.every(plainRun) && (!command.runs || command.styleMode === 'destination')) {
    const children: OoxmlXmlNode[] = [...payload];
    if (range.link.left && simpleLink(retained.before.at(-1))) children.unshift(...selectionElement(retained.before.pop()).children);
    if (range.link.right && simpleLink(retained.after[0])) children.push(...selectionElement(retained.after.shift()).children);
    inserted = children.length ? [cloneWordElement(range.link.node, children)] : [];
  }
  let edited = [...retained.before, ...inserted, ...retained.after];
  const insertion = range.start === range.end ? markerInsertionIndex(context, range.markers, range.start) : -1;
  for (const [index, { node, offset }] of range.markers.entries()) {
    // Replacement endpoints stay on their original side, even when a
    // different editor's start immediately follows the selected range.
    let position = offset;
    if (offset > range.end) position += length - (range.end - range.start);
    else if (offset >= range.start) {
      const atEnd = insertion >= 0 ? index >= insertion
        : offset === range.end || offset > range.start && (isWord(node, 'permEnd')
          || proofMarker(node) && getOoxmlAttribute(node, context.wordNamespace, 'type')?.endsWith('End'));
      position = range.start + (atEnd ? length : 0);
    }
    const boundary = splitWordChildrenAtOffset(context, edited, position);
    edited = [...boundary.before, node, ...boundary.after];
  }
  source.children = [...(props ? [props] : []), ...edited];
}
