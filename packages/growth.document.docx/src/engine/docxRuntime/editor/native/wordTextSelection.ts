// @ts-nocheck
import { childOoxmlElements } from '@mokrew/document/opc/ooxml/index';
import { splitWordChildrenAtOffset } from './wordDocumentEditor.part02.js';
import { cloneOoxmlNode, cloneWordElement, validatedTextOffset, wordVisibleTextLength } from './wordDocumentEditor.part03.js';
import { requireParagraph } from './wordDocumentEditor.part04.js';
import { createEditableRunNode, createParagraph, deletedWordRun, nextNumericId, revisionRuns, usedWordRevisionIds, validatedRevisionMetadata,
  wordRevisionElement, wordVisibleTextValue } from './wordDocumentEditor.part05.js';
import { patchRunProperties, validateWordRunFormat } from './runFormatting.js';
import { directWordChild, findParent, insertAfter, isWord, removeNode, wordAttribute, wordElement } from './wordDocumentEditor.part09.js';

const kinds = new Set(['word.editTextSelection', 'word.splitAtSelection', 'word.joinParagraphs', 'word.replaceFoundRanges',
  'word.setPhoneticGuide', 'word.addDropCap', 'word.replaceTextAsRevision']);
const editableRunChildren = ['rPr', 't', 'tab', 'br', 'cr', 'noBreakHyphen', 'softHyphen'];
const annotationBoundaries = ['bookmarkStart', 'bookmarkEnd', 'commentRangeStart', 'commentRangeEnd'];
const permissionMarker = node => node.kind === 'element' && (isWord(node, 'permStart') || isWord(node, 'permEnd'));
const annotationMarker = node => node.kind === 'element'
  && (annotationBoundaries.some(name => isWord(node, name)) || isWord(node, 'r') && directWordChild(node, 'commentReference'));
export const isWordTextSelectionEdit = command => kinds.has(command.kind);

function textChildren(paragraph, allowAnnotations = false) {
  const props = directWordChild(paragraph, 'pPr');
  if (directWordChild(props ?? { children: [] }, 'pPrChange') || childOoxmlElements(paragraph)
      .some(node => node !== props && !permissionMarker(node)
        && !(allowAnnotations && annotationBoundaries.some(name => isWord(node, name)))
        && (!isWord(node, 'r') || childOoxmlElements(node).some(
          part => !(allowAnnotations && isWord(part, 'commentReference')) && !editableRunChildren.some(name => isWord(part, name))
          || isWord(part, 'rPr') && directWordChild(part, 'rPrChange'))))) {
    throw new Error('This selection contains Word objects or revisions that require their own editor');
  }
  return paragraph.children.filter(node => node !== props);
}

function splitCommentReferenceRuns(node) {
  if (node.kind !== 'element' || !isWord(node, 'r') || !directWordChild(node, 'commentReference')) return [node];
  const props = directWordChild(node, 'rPr');
  const result = [];
  let text = [];
  const copyWith = children => cloneWordElement(node, [...(props ? [cloneOoxmlNode(props)] : []), ...children]);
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

function split(context, paragraph, start, end, allowAnnotations = false) {
  const markers = [];
  const annotations = [];
  let originalOffset = 0;
  const children = textChildren(paragraph, allowAnnotations);
  const source = (allowAnnotations ? children.flatMap(splitCommentReferenceRuns) : children).filter(node => {
    if (permissionMarker(node)) {
      markers.push({ node, offset: originalOffset });
      return false;
    }
    if (allowAnnotations && annotationMarker(node)) {
      annotations.push({ node, offset: originalOffset });
      return false;
    }
    originalOffset += wordVisibleTextLength(node);
    return true;
  });
  const length = source.reduce((total, node) => total + wordVisibleTextLength(node), 0);
  start = validatedTextOffset(start, length, 'startOffset');
  end = validatedTextOffset(end, length, 'endOffset');
  if (end < start) throw new RangeError('Word text selection ends before it begins');
  const left = splitWordChildrenAtOffset(context, source, start);
  const right = splitWordChildrenAtOffset(context, left.after, end - start);
  return { before: left.before, selection: right.before, after: right.after, markers, annotations, start, end };
}

function keepSplitAnnotations(context, range) {
  const before = [];
  const after = [];
  for (const { node, offset } of range.annotations) {
    if (offset <= range.end) before.push({ node, offset: Math.min(offset, range.start) });
    else after.push({ node, offset: offset - range.end });
  }
  function restore(content, markers) {
    const output = [];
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
function replacePayload(context, command, range) {

  const pasted = command.runs;
  const inherited = [...range.before].reverse().find(node => isWord(node, 'r')) ?? range.selection.find(node => isWord(node, 'r'))
    ?? range.after.find(node => isWord(node, 'r'));
  const base = inherited && directWordChild(inherited, 'rPr');
  if (pasted !== undefined && (!Array.isArray(pasted) || pasted.length < 1 || pasted.length > 5000
    || !['source','destination'].includes(command.styleMode))) throw new TypeError('Invalid Word rich text selection');
  const runs = pasted ?? [{ text: command.text }];
  if (runs.some(run => typeof run?.text !== 'string') || runs.reduce((count, run) => count + run.text.length, 0) > 1_000_000) {
    throw new TypeError('Word text must be at most 1,000,000 characters');
  }
  return runs.filter(run => run.text).map(({ text, format, styleId }) => {
    if (format !== undefined) validateWordRunFormat(format);
    const output = createEditableRunNode(context, { text: text.replace(/\r\n?/gu, '\n'), styleId });
    const direct = directWordChild(output, 'rPr');
    const properties = command.styleMode !== 'source' && base ? cloneOoxmlNode(base) : direct ?? wordElement(context, 'rPr');
    if (format) patchRunProperties(context, properties, format);
    if (direct) removeNode(output, direct);
    if (properties.children.length || properties.attributes.length) output.children.unshift(properties);
    return output;
  });
}

function replaceFoundRanges(context, command) {
  const { ranges, replacement } = command;
  if (!Array.isArray(ranges) || !ranges.length || ranges.length > 20_000
      || typeof replacement !== 'string' || replacement.length > 100_000) {
    throw new TypeError('Invalid Word replacement preview');
  }
  if (ranges.length * replacement.length > 10_000_000) throw new RangeError('Word replacement output exceeds 10,000,000 characters');
  const groups = new Map();
  for (const match of ranges) {
    const paragraphId = match?.paragraphId;
    const paragraph = requireParagraph(context, paragraphId);
    textChildren(paragraph);
    const value = wordVisibleTextValue(paragraph);
    const startOffset = validatedTextOffset(match.startOffset, value.length, 'startOffset');
    const endOffset = validatedTextOffset(match.endOffset, value.length, 'endOffset');
    if (endOffset <= startOffset || typeof match.expected !== 'string' || value.slice(startOffset, endOffset) !== match.expected) {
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
      writeWordTextSelectionEdit(context, { kind: 'word.editTextSelection', paragraphId, startOffset, endOffset, text: replacement });
    }
  }
}
function phoneticGuide(context, source, props, command) {
  const range = split(context, source, command.startOffset, command.endOffset);
  const base = range.selection.map(wordVisibleTextValue).join('');
  const guide = typeof command.guide === 'string' ? command.guide.trim() : '';
  if (!base || !guide || base.length > 512 || guide.length > 512 || /[\r\n\t]/u.test(base + guide)) {
    throw new TypeError('Select one piece of Word text and provide its phonetic guide');
  }
  const language = Intl.getCanonicalLocales(command.language || 'zh-CN')[0];
  const run = createEditableRunNode(context, { text: base, ruby: {
    alignment: command.alignment ?? 'center', fontSize: command.fontSize ?? 8, raise: command.raise ?? 0,
    baseFontSize: command.baseFontSize ?? 11, language, annotationRuns: [{ text: guide }], baseRuns: [{ text: base }],
  } });
  const rubyBase = directWordChild(directWordChild(run, 'ruby'), 'rubyBase');
  rubyBase.children = range.selection.filter(node => isWord(node, 'r'));
  source.children = [...(props ? [props] : []), ...range.before, run, ...range.after];
}

function dropCap(context, source, props, command) {
  const parent = findParent(context.root, source);
  const lines = command.lines;
  const variant = command.variant;
  const spacing = command.spacing;
  if (!parent || parent !== context.body || directWordChild(props ?? {children:[]}, 'framePr')
    || !['drop','margin'].includes(variant) || !Number.isSafeInteger(lines) || lines < 2 || lines > 6
    || !Number.isFinite(spacing) || spacing < 0 || spacing > 72) {
    throw new TypeError('Word drop cap requires an ordinary body paragraph, 2–6 lines and 0–72 points of spacing');
  }
  const previous = childOoxmlElements(parent)[childOoxmlElements(parent).indexOf(source) - 1];
  if (previous && isWord(previous,'p') && directWordChild(directWordChild(previous,'pPr') ?? {children:[]},'framePr')) {
    throw new Error('This Word paragraph already has a framed initial');
  }
  const visible = wordVisibleTextValue(source);
  const first = new Intl.Segmenter(undefined, {granularity:'grapheme'}).segment(visible)[Symbol.iterator]().next().value?.segment;
  if (!first || !/^\p{L}/u.test(first) || first.length >= visible.length) {
    throw new Error('A drop cap requires a paragraph beginning with a letter followed by text');
  }
  const range = split(context, source, 0, first.length);
  const frame = createParagraph(context, [], undefined, command.frameParagraphId);
  const frameProps = props ? cloneOoxmlNode(props) : wordElement(context,'pPr');
  frameProps.children = frameProps.children.filter(node => !isWord(node,'sectPr'));
  const attributes = { dropCap: variant, lines: String(lines), wrap: 'around', vAnchor: 'text', hAnchor: 'text',
    hSpace: String(Math.round(spacing * 20)), x: '0', y: '0' };
  const properties = wordElement(context,'framePr',Object.entries(attributes).map(([name,value]) => wordAttribute(context,name,value)));
  frameProps.children.splice(directWordChild(frameProps,'pStyle') ? 1 : 0,0,properties);
  if (props) {
    const pageBreak = directWordChild(props,'pageBreakBefore');
    if (pageBreak) removeNode(props,pageBreak);
  }
  frame.children.push(frameProps, ...range.selection);
  source.children = [...(props ? [props] : []), ...range.before, ...range.after];
  parent.children.splice(parent.children.indexOf(source),0,frame);
}

function replaceTextAsRevision(context, paragraph, properties, range, command) {
  const original = range.selection.map(wordVisibleTextValue).join('');
  if (!original || original !== command.expected) throw new Error('选区文字已经变化，请重新取得审阅建议');
  if (range.markers.length || typeof command.text !== 'string' || !command.text.trim() || command.text.length > 8_000
    || /[\u0000-\u0008\u000B\u000C\u000E-\u001F]/u.test(command.text)) throw new Error('此选区无法作为修订替换');
  if (original === command.text) return;
  const deleted = revisionRuns(range.selection).map(run => deletedWordRun(context, run));
  const inserted = replacePayload(context, { text: command.text }, { ...range, before: [] });
  const { author, date } = validatedRevisionMetadata({ author: command.revisionAuthor, date: command.revisionDate });
  const used = usedWordRevisionIds(context);
  const removedId = nextNumericId(used, 0);
  used.add(removedId);
  const insertedId = nextNumericId(used, 0);
  paragraph.children = [...(properties ? [properties] : []), ...range.before,
    wordRevisionElement(context, 'del', removedId, author, date, deleted),
    wordRevisionElement(context, 'ins', insertedId, author, date, inserted), ...range.after];
}

export function writeWordTextSelectionEdit(context, command) {
  if (command.kind === 'word.replaceFoundRanges') return replaceFoundRanges(context, command);
  const source = requireParagraph(context, command.paragraphId);
  const props = directWordChild(source, 'pPr');
  const sectPr = props && directWordChild(props, 'sectPr');
  if (['word.setPhoneticGuide', 'word.addDropCap'].includes(command.kind) && childOoxmlElements(source).some(permissionMarker)) {
    throw new Error('请先移除编辑区间，再更改带权限标记的段落结构。');
  }
  if (command.kind === 'word.setPhoneticGuide') return phoneticGuide(context, source, props, command);
  if (command.kind === 'word.addDropCap') return dropCap(context, source, props, command);
  if (command.kind === 'word.joinParagraphs') {
    const next = requireParagraph(context, command.nextParagraphId);
    const parent = findParent(context.root, source);
    if (!parent || findParent(context.root, next) !== parent || sectPr) {
      throw new Error('Word paragraphs must be adjacent in the same section');
    }
    const siblings = childOoxmlElements(parent);
    if (siblings[siblings.indexOf(source) + 1] !== next) throw new Error('Word paragraphs must be adjacent');
    const retained = textChildren(source);
    const appended = textChildren(next);
    const lastProps = directWordChild(next, 'pPr');
    const lastSection = lastProps && directWordChild(lastProps, 'sectPr');
    const firstProps = lastSection && !props
      ? { kind: 'element', name: { ...lastProps.name }, attributes: [], children: [] } : props;
    if (lastSection) firstProps.children.push(lastSection);
    source.children = [...(firstProps ? [firstProps] : []), ...retained, ...appended];
    removeNode(context.root, next);
    return;
  }
  const splitting = command.kind === 'word.splitAtSelection';
  const range = split(context, source, command.startOffset, command.endOffset, splitting);
  if (command.kind === 'word.replaceTextAsRevision') return replaceTextAsRevision(context, source, props, range, command);
  if (splitting) {
    if (range.markers.length) throw new Error('请先移除编辑区间，再拆分带权限标记的段落。');
    const { before, after } = keepSplitAnnotations(context, range);
    const next = createParagraph(context, [], undefined, command.newParagraphId);
    if (props) {
      const copy = cloneOoxmlNode(props);
      if (sectPr) removeNode(props, sectPr);
      next.children.push(copy);
    }
    source.children = [...(props ? [props] : []), ...before];
    next.children.push(...after);
    insertAfter(context.root, source, next);
    return;
  }
  if (range.selection.map(wordVisibleTextValue).join('') === command.text) return;
  const inserted = replacePayload(context, command, range);
  const length = inserted.reduce((total, node) => total + wordVisibleTextLength(node), 0);
  let edited = [...range.before, ...inserted, ...range.after];
  for (const { node, offset } of range.markers) {
    const position = offset < range.start ? offset : offset > range.end ? offset + length - (range.end - range.start)
      : range.start + (isWord(node, 'permEnd') ? length : 0);
    const boundary = splitWordChildrenAtOffset(context, edited, position);
    edited = [...boundary.before, node, ...boundary.after];
  }
  source.children = [...(props ? [props] : []), ...edited];
}
