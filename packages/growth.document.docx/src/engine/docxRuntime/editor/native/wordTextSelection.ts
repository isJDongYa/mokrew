// @ts-nocheck
import { isDeepStrictEqual } from 'node:util';
import { Converter } from 'opencc-js';
import { OOXML_NAMESPACE, childOoxmlElements, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { splitWordChildrenAtOffset } from './wordDocumentEditor.part02.js';
import { cloneOoxmlNode, cloneWordElement, containsNode, descendantFieldControlTypes, validatedTextOffset, wordVisibleTextLength } from './wordDocumentEditor.part03.js';
import { requireParagraph, requireTable } from './wordDocumentEditor.part04.js';
import { createEditableRunNode, createParagraph, deletedWordRun, nextNumericId, revisionRuns, usedWordRevisionIds, validatedRevisionMetadata,
  wordRevisionElement, wordVisibleTextValue } from './wordDocumentEditor.part05.js';
import { patchRunProperties, validateWordRunFormat } from './runFormatting.js';
import { directWordChild, findParent, insertAfter, isWord, removeNode, requireWordDrawing, wordAttribute, wordElement } from './wordDocumentEditor.part09.js';

const kinds = new Set(['word.editTextSelection', 'word.splitAtSelection', 'word.joinParagraphs', 'word.replaceFoundRanges',
  'word.setPhoneticGuide', 'word.addDropCap', 'word.replaceTextAsRevision', 'word.transformText']);
const editableRunChildren = ['rPr', 't', 'tab', 'br', 'cr', 'noBreakHyphen', 'softHyphen'];
const annotationBoundaries = ['bookmarkStart', 'bookmarkEnd', 'commentRangeStart', 'commentRangeEnd'];
const permissionMarker = node => node.kind === 'element' && (isWord(node, 'permStart') || isWord(node, 'permEnd'));
const annotationMarker = node => node.kind === 'element'
  && (annotationBoundaries.some(name => isWord(node, name)) || isWord(node, 'r') && directWordChild(node, 'commentReference'));
const plainRun = node => node?.kind === 'element' && isWord(node, 'r') && childOoxmlElements(node).every(part =>
  editableRunChildren.some(name => isWord(part, name)) && !(isWord(part, 'rPr') && directWordChild(part, 'rPrChange')));
export const isWordTextSelectionEdit = command => kinds.has(command.kind);

const simpleLink = node => node?.kind === 'element' && isWord(node, 'hyperlink') && childOoxmlElements(node).every(plainRun);
function textChildren(paragraph, allowAnnotations = false, preserveObjects = false, allowLinks = false, keepAnchors = false) {
  const props = directWordChild(paragraph, 'pPr');
  if (directWordChild(props ?? { children: [] }, 'pPrChange') || !preserveObjects && childOoxmlElements(paragraph)
      .some(node => node !== props && !permissionMarker(node) && !(allowLinks && simpleLink(node))
        && !(allowAnnotations && annotationBoundaries.some(name => isWord(node, name)))
        && (!isWord(node, 'r') || childOoxmlElements(node).some(
          part => !(allowAnnotations && isWord(part, 'commentReference'))
          && !(keepAnchors && ['drawing','footnoteReference','endnoteReference'].some(name => isWord(part,name)))
          && !editableRunChildren.some(name => isWord(part, name))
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

function split(context, paragraph, start, end, allowAnnotations = false, expectedLength, beforeInlinePictureId, allowLinks = false, keepAnchors = false) {
  const markers = [];
  const annotations = [];
  let originalOffset = 0;
  const preserveObjects = expectedLength !== undefined;
  const children = textChildren(paragraph, allowAnnotations, preserveObjects, allowLinks, keepAnchors);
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
  if (preserveObjects && length !== expectedLength) throw new Error('Editable text no longer matches the paper positions');
  start = validatedTextOffset(start, length, 'startOffset');
  end = validatedTextOffset(end, length, 'endOffset');
  if (end < start) throw new RangeError('Word text selection ends before it begins');
  let link;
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
      const opaque = !plainRun(node) && !simple;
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
    if (picture.name.localName !== 'inline' || at < 0 || wordVisibleTextLength(source[at]) !== 0
      || before.reduce((total, node) => total + wordVisibleTextLength(node), 0) !== start) {
      throw new Error('The inline picture no longer matches the text insertion point');
    }
    return { before, selection: [], after: source.slice(at), markers, annotations, start, end };
  }
  const left = splitWordChildrenAtOffset(context, source, start);
  const right = splitWordChildrenAtOffset(context, left.after, end - start);
  const opaque = node => node.kind === 'element' && !plainRun(node) && wordVisibleTextLength(node) === 0;
  const retained = preserveObjects ? right.before.filter(opaque) : [];
  const selection = retained.length ? right.before.filter(node => !opaque(node)) : right.before;
  return { before: left.before, selection, after: [...retained, ...right.after], markers, annotations, start, end, link };
}

function keepSplitAnnotations(context, range, replacing = false) {
  const before = [];
  const after = [];
  for (const { node, offset } of range.annotations) {
    // The end boundary of a replaced span belongs after its replacement. A split
    // or an insertion at the end of a bookmark keeps the previous boundary.
    const atEnd = replacing && range.start < range.end && offset === range.end;
    if (offset > range.end || atEnd) after.push({ node, offset: offset - range.end });
    else before.push({ node, offset: Math.min(offset, range.start) });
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
  const inside = range.link && (range.selection.find(simpleLink) ?? [...range.before].reverse().find(simpleLink));
  // At a hyperlink boundary, inherit its adjacent run's formatting without
  // extending the hyperlink itself. A later plain run may use another style.
  const nearest = (nodes, last = false) => {
    const eligible = node => plainRun(node) || simpleLink(node);
    const node = last ? nodes.findLast(eligible) : nodes.find(eligible);
    return simpleLink(node) ? childOoxmlElements(node).filter(plainRun).at(last ? -1 : 0) : node;
  };
  const inherited = (inside && childOoxmlElements(inside).filter(plainRun).at(range.selection.length ? 0 : -1))
    ?? nearest(range.selection) ?? nearest(range.before, true) ?? nearest(range.after);
  const base = inherited && directWordChild(inherited, 'rPr');
  if (pasted !== undefined && (!Array.isArray(pasted) || pasted.length < 1 || pasted.length > 5000
    || !['source','destination'].includes(command.styleMode))) throw new TypeError('Invalid Word rich text selection');
  const runs = pasted ?? [{ text: command.text }];
  if (runs.some(run => typeof run?.text !== 'string') || runs.reduce((count, run) => count + run.text.length, 0) > 1_000_000) {
    throw new TypeError('Word text must be at most 1,000,000 characters');
  }
  return runs.filter(run => run.text).map(({ text, format, styleId, href }) => {
    if (format !== undefined) validateWordRunFormat(format);
    const wrapper = createEditableRunNode(context, { text: text.replace(/\r\n?/gu, '\n'), styleId, href });
    const output = href ? directWordChild(wrapper, 'r') : wrapper;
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
function spliceSingleText(paragraph, range, payload, command) {
  if (command.runs || command.beforeInlinePictureId
    || payload.length > 1 || /[\r\n\t\u00ad\u2011]/u.test(command.text)) return false;
  if (payload.length && (!plainRun(payload[0]) || wordVisibleTextValue(payload[0]) !== command.text)) return false;
  const children = childOoxmlElements(paragraph).filter(node => !isWord(node,'pPr'));
  // Opaque neighbors and paired markers must retain their identity. A change
  // strictly inside one text node cannot move across their boundaries.
  const interiorOnly = range.markers.length || range.annotations.length ||
    children.some(node => !plainRun(node) && !simpleLink(node));
  let offset = 0;
  function splice(run) {
    const length = wordVisibleTextLength(run);
    const start = range.start - offset, end = range.end - offset;
    offset += length;
    if (!length || start < 0 || end > length || !plainRun(run)) return false;
    if (interiorOnly && (start === 0 || end === length)) return false;
    if (payload.length && !isDeepStrictEqual(directWordChild(run, 'rPr'), directWordChild(payload[0], 'rPr'))) return false;
    const content = run.children.filter(child => child.kind !== 'element' || !isWord(child, 'rPr'));
    if (content.length !== 1 || content[0].kind !== 'element' || !isWord(content[0],'t')) return false;
    const t = content[0];
    if (t.children.length !== 1 || t.children[0].kind !== 'text') return false;
    const prior = t.children[0].value;
    if (prior.length !== length) return false;
    const next = prior.slice(0,start) + command.text + prior.slice(end);
    if (!next) return false;
    if (/^\s|\s$/u.test(next)) setOoxmlAttribute(t,ooxmlName('xml','space',OOXML_NAMESPACE.xml),'preserve');
    t.children[0].value = next;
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

// Work on the text nodes in place so hyperlink wrappers, run styles and relationships survive.
let simplified, traditional, simplifiedWords, traditionalWords;
function chineseConverter(direction,unit) {
  const toTraditional=direction==='traditional';
  if(unit==='word') {
    const words=toTraditional ? (traditionalWords ??= Converter({from:'cn',to:'twp'}))
      : (simplifiedWords ??= Converter({from:'twp',to:'cn'}));
    return value=>words(value);
  }
  if(unit!==undefined && unit!=='character')throw new TypeError('Invalid Chinese conversion unit');
  const basic=toTraditional ? (traditional ??= Converter({from:'cn',to:'t'}))
    : (simplified ??= Converter({from:'t',to:'cn'}));
  return unit==='character' ? value=>Array.from(value,c=>basic(c)).join('') : basic;
}

function transformText(context, source, props, command) {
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
    if (!['○','□','△','◇'].includes(symbol) || !/^[\p{L}\p{N}]{1,2}$/u.test(selected)) {
      throw new Error('带圈字符支持一至两个汉字、字母或数字。');
    }
    const range = split(context,source,startOffset,endOffset,true,text.length);
    if (range.annotations.length) throw new Error('带书签或批注的段落不支持带圈字符。');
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
  const convert = action === 'traditional' || action === 'simplified' ? chineseConverter(action,command.unit)
    : action === 'sentence' ? value=>value.toLowerCase().replace(/(^|[.!?。！？]\s*)(["'“‘(（\s]*)(\p{L})/gu,
        (_,separator,space,letter)=>separator+space+letter.toUpperCase())
    : action === 'upper' ? value => value.toUpperCase()
    : action === 'lower' ? value => value.toLowerCase()
    : action === 'fullWidth' ? value => value.replace(/[ -~]/gu, c => c === ' ' ? '\u3000' : String.fromCharCode(c.charCodeAt(0)+0xfee0))
    : action === 'halfWidth' ? value => value.replace(/[\u3000\uff01-\uff5e]/gu, c => c === '\u3000' ? ' ' : String.fromCharCode(c.charCodeAt(0)-0xfee0))
    : undefined;
  if (!convert) throw new Error('不支持的文字转换方式。');
  let offset = 0, depth = 0;
  const slots = [];
  function walk(node) {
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
    while (j<slots.length && slots[j].from === slots[j-1].from + slots[j-1].value.length) j++;
    const group = slots.slice(i,j);
    const input = group.map(s => s.value.slice(s.start,s.end)).join('');
    const output = convert(input);
    let index = 0;
    for (const {node,value,start,end} of group) {
      const replacement = output.length === input.length ? output.slice(index,index+end-start) : convert(value.slice(start,end));
      const next = value.slice(0,start) + replacement + value.slice(end);
      if (next !== value) node.children = [{kind:'text',value:next}];
      index += end-start;
    }
    i = j;
  }
}

// A drag is a single edit. Copy the OOXML runs themselves so a round trip
// keeps local styles, tab characters and language-specific run properties.
export function moveWordParagraphRange(context, command) {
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
  if (from < 0 || to <= from || !Array.isArray(ids) || ids.length !== to - from || ids.some(id => typeof id !== 'string')) {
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
  const runs = p => childOoxmlElements(p).filter(plainRun);
  const prefix = splitWordChildrenAtOffset(context, runs(first), start);
  const suffix = splitWordChildrenAtOffset(context, runs(last), end);
  const selected = [prefix.after, ...paragraphs.slice(1, -1).map(runs), suffix.before];
  const props = p => {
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
  target.children = [...props(offset === 0 ? first : target), ...at.before, ...selected[0].map(cloneOoxmlNode)];
  let previous = target;
  for (let i = 1; i < selected.length; i++) {
    const p = createParagraph(context, [], undefined, ids[i - 1]);
    const tail = i === selected.length - 1;
    p.children.push(...(tail && (end === 0 || at.after.length) ? tailProps : props(paragraphs[i])),
      ...selected[i].map(cloneOoxmlNode), ...(tail ? at.after : []));
    insertAfter(parent, previous, p);
    previous = p;
  }
}

// A range spanning *whole* tables can be removed together with its paragraph
// join. Limit this to standalone text tables. Never strand a reference in
// another part or discard a nested control, field, revision or range marker.
function removeInterveningTables(context, parent, first, last, ids) {
  const siblings = childOoxmlElements(parent);
  const from = siblings.indexOf(first), to = siblings.indexOf(last);
  if (from < 0 || to <= from || !Array.isArray(ids) || ids.length !== to - from - 1)
    throw new Error('Word paragraphs must be adjacent');
  if (!ids.length) return;
  if (!isWord(parent,'body')) throw new Error('Cannot remove tables across cell boundaries');
  const allowed = {tbl:['tblPr','tblGrid','tr'],tr:['trPr','tc'],tc:['tcPr','p'],p:['pPr','r']};
  function safe(node) {
    if (isWord(node,'r')) return plainRun(node);
    const keys = allowed[node.name.localName];
    if (!keys) {
      const safeProperty = child => child.name.namespaceUri === context.wordNamespace
        && !/Change$|^(?:ins|del|moveFrom|moveTo|cellIns|cellDel|cellMerge|sectPr|sdt)$/u.test(child.name.localName)
        && childOoxmlElements(child).every(safeProperty);
      return safeProperty(node);
    }
    return childOoxmlElements(node).every(child=>keys.some(name=>isWord(child,name)) && safe(child));
  }
  const tables = siblings.slice(from+1,to);
  if (!tables.every((table,i)=>isWord(table,'tbl') && requireTable(context,ids[i]) === table && safe(table)))
    throw new Error('The selection crosses a protected or changed DOCX table');
  for (const table of tables) removeNode(parent,table);
}

// A nested field can display a cached value *inside the outer instruction*.
// It occupies no paper positions there. Keep the complete field, including its
// controls and instruction whitespace, out of the ordinary run splitter.
function editBesideField(context, paragraph, command) {
  const props = directWordChild(paragraph,'pPr');
  if (props && directWordChild(props,'pPrChange')) return false;
  const nodes = paragraph.children.filter(node=>node!==props);
  const stack = [];
  let found = false, offset = 0, from = 0, base = 0, window;
  const { startOffset:start, endOffset:end } = command;
  const finish = to => {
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

export function writeWordTextSelectionEdit(context, command, paragraph) {
  if (command.kind === 'word.replaceFoundRanges') return replaceFoundRanges(context, command);
  const source = paragraph ?? requireParagraph(context, command.paragraphId);
  const props = directWordChild(source, 'pPr');
  const sectPr = props && directWordChild(props, 'sectPr');
  if (['word.setPhoneticGuide', 'word.addDropCap'].includes(command.kind) && childOoxmlElements(source).some(permissionMarker)) {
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
    const retained = textChildren(source, true, false, true, true);
    const appended = textChildren(next, true, false, true, true);
    removeInterveningTables(context,parent,source,next,command.deleteTableIds ?? []);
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
  if (command.kind === 'word.editTextSelection' && !command.beforeInlinePictureId &&
    source.children.some(node=>node.kind==='element' && (isWord(node,'fldSimple') ||
      (isWord(node,'r') && directWordChild(node,'fldChar')))) && editBesideField(context,source,command)) return;
  const expectedLength = command.kind === 'word.editTextSelection' ? command.expectedLength : undefined;
  const range = split(context, source, command.startOffset, command.endOffset, true, expectedLength,
    command.beforeInlinePictureId, splitting || command.kind === 'word.editTextSelection', splitting && command.startOffset === command.endOffset);
  if (command.kind === 'word.replaceTextAsRevision') return replaceTextAsRevision(context, source, props, range, command);
  if (splitting) {
    if (range.markers.length) throw new Error('请先移除编辑区间，再拆分带权限标记的段落。');
    const { before, after } = keepSplitAnnotations(context, range);
    const follow = command.followNextStyle === true && typeof command.nextParagraphStyle === 'string';
    const next = createParagraph(context, [], follow ? { styleId: command.nextParagraphStyle } : undefined, command.newParagraphId);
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
    const children = [...payload];
    if (range.link.left && simpleLink(retained.before.at(-1))) children.unshift(...retained.before.pop().children);
    if (range.link.right && simpleLink(retained.after[0])) children.push(...retained.after.shift().children);
    inserted = children.length ? [cloneWordElement(range.link.node, children)] : [];
  }
  let edited = [...retained.before, ...inserted, ...retained.after];
  for (const { node, offset } of range.markers) {
    const position = offset < range.start ? offset : offset > range.end ? offset + length - (range.end - range.start)
      : range.start + (isWord(node, 'permEnd') ? length : 0);
    const boundary = splitWordChildrenAtOffset(context, edited, position);
    edited = [...boundary.before, node, ...boundary.after];
  }
  source.children = [...(props ? [props] : []), ...edited];
}
