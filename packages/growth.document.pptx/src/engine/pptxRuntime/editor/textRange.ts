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
import type { OoxmlQualifiedName } from '@mokrew/document/opc/ooxml/index';
import { omitUndefined, optionalField, itemAt, isList } from '@mokrew/contracts/field-values';
import type {
  PresentationDrawing, PresentationEdit, PresentationNamespaces, PresentationSlide,
  PresentationSnapshot, PresentationTheme, TextStyle, TextSettings, TextBullet,
} from '../presentationTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlAttribute, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { createHash } from 'node:crypto';
import { isDeepStrictEqual } from 'node:util';
import { assertPptxTextOwners, hasPptxTextOwners, inactivePptxBranches } from '../ast/opaqueMarkup.js';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { assertPptxUnicode, pptxGraphemes, textBoundaries } from '../ast/textBoundaries.js';
import { createPptxInlineMath } from '../ast/mathDrawing.js';
import { freezePptxTextMarkup } from '../ast/textBody.js';
import { parsePptxBackground, parsePptxTextBody } from '../presentation/drawingModel.js';
import { cloneOoxmlNode, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import {
  attribute, bulletElement, createTextBody, elementChildren, elementText, firstChild, insertBeforeNamedChildren,
  paragraphAlignment, referencedPptxRelationshipIds, replaceTextBodyCharacters, replaceTextBodyParagraphs, setElementText, textCharacterPropertiesElement, textElement,
  textOutlineElement, textPaintElement, textSpacingElement, tabStopListElement, validateParagraphs,
} from '../presentation/editorXmlSupport.js';
import { setPptxTextWarp } from '../presentation/textWarp.js';
import { patchPptxTextEffect, patchPptxTextScene } from '../presentation/textAppearance.js';
import { pptxTextLinks } from './textHyperlinks.js';
import { preparePptxTextPictures } from './textPictureAssets.js';
import { editPptxMathSlot } from './math.js';

const pptxTextRangeCommands = new Set(['presentation.replaceTextRange', 'presentation.setTextHyperlink', 'presentation.formatTextRange', 'presentation.insertTextToken',
  'presentation.clearTextFormatting', 'presentation.setTextBoxProperties', 'presentation.setParagraphProperties',
  'presentation.setMathSlot', 'presentation.setShapeTextCharacters']);
export const pptxCellTextRangeCommands = new Set(['presentation.formatTextRange', 'presentation.clearTextFormatting',
  'presentation.setParagraphProperties']);

const tokenNames = new Set(['r', 'fld', 'br']);
const allowedStyles = new Set(['fontFamily', 'fontSize', 'bold', 'italic', 'underline', 'strike', 'baseline', 'spacing', 'highlight', 'color', 'textPaint', 'textOutline', 'textEffect']);
const fillNames = ['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'];
const childOrder = ['ln', ...fillNames, 'effectLst', 'effectDag', 'highlight', 'uLnTx', 'uLn', 'uFillTx', 'uFill',
  'latin', 'ea', 'cs', 'sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst'];
const characterStyleChildren = new Set(childOrder.slice(0, childOrder.indexOf('hlinkClick')));
const characterStyleAttributes = new Set(['kumimoji', 'sz', 'b', 'i', 'u', 'strike', 'kern', 'cap', 'spc', 'normalizeH', 'baseline']);
const boxAttributes = { topInset: 'tIns', rightInset: 'rIns', bottomInset: 'bIns', leftInset: 'lIns' };
const anchors = { top: 't', middle: 'ctr', bottom: 'b', justified: 'just', distributed: 'dist' };
const textDirections = {
  horizontal: 'horz', vertical: 'vert', 'vertical-270': 'vert270', 'east-asian-vertical': 'eaVert',
  'mongolian-vertical': 'mongolianVert', 'word-art-vertical': 'wordArtVert', 'word-art-vertical-rtl': 'wordArtVertRtl',
};
const autofitModes = { none: 'noAutofit', 'text-autofit': 'normAutofit', 'shape-autofit': 'spAutoFit' };
const autofitNames = new Set(Object.values(autofitModes));
const boxSettings = new Set([...Object.keys(boxAttributes),
  'anchor', 'columns', 'columnSpacing', 'rightToLeftColumns', 'vertical', 'overflow', 'wrap',
  'fontScale', 'lineSpaceReduction', 'verticalOverflow', 'horizontalOverflow', 'textWarp', 'textFormat3d', 'textRotation3d']);
const bullets = ['buNone', 'buAutoNum', 'buChar', 'buBlip'];
const afterBullet = ['tabLst', 'defRPr', 'extLst'];
const numbering = /^(?:(?:alpha|roman)[LU]c(?:ParenBoth|ParenR|Period)|arabic(?:ParenBoth|ParenR|Period|Plain|DbPeriod|DbPlain|1Minus|2Minus)|circleNum(?:DbPlain|WdBlackPlain|WdWhitePlain)|ea1(?:Chs|Cht|JpnKor)(?:Period|Plain)|ea1JpnChsDbPeriod|hebrew2Minus|thai(?:Alpha|Num)(?:Period|ParenBoth|ParenR)|hindiAlpha(?:Period|1Period)|hindiNum(?:Period|ParenR))$/u;
type TextMap = ReturnType<typeof textMap>;
type Range = NonNullable<PresentationEdit['range']>;
type TextRun = TextMap['paragraphs'][number]['runs'][number];
type Profile = Pick<PresentationNamespaces,'drawingml' | 'presentationml' | 'relationshipAttributes'>;
type TextContext = {
  inspection:{profile:Profile}; body:OoxmlXmlElement; partPath?:string; slideNumber?:string; inlineFormula?:OoxmlXmlElement;
};
type NativeSlide = Pick<import('../presentation/presentationModel.js').SlideTextSource,'rootName' | 'scope' | 'sourcePart'>;
const plain = (name: string) => ooxmlName('', name, '');
const ns = (node: OoxmlXmlElement, profile: Pick<PresentationNamespaces, 'drawingml'>) => setOoxmlAttribute(node, ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), profile.drawingml);

function textMap(body: OoxmlXmlElement, profile: Pick<PresentationNamespaces, 'drawingml'>) {
  let end = 0;
  const paragraphs = elementChildren(body).filter(({ name }) => name.localName === 'p' && name.namespaceUri === profile.drawingml)
    .map((paragraph, index) => {
      if (index) end++;
      const start = end;
      const runs = elementChildren(paragraph).filter(({ name }) => tokenNames.has(name.localName) && name.namespaceUri === profile.drawingml)
        .map(node => {
          const content = node.name.localName === 'br' ? '\n' : elementText(firstChild(node, 't'));
          const run = { node, content, start: end, end: end + content.length };
          end = run.end;
          return run;
        });
      return { paragraph, runs, start, end };
    });
  return { paragraphs, end, text: paragraphs.map(({ runs }) => runs.map(run => run.content).join('')).join('\n') };
}

function checkedRange(range: PresentationEdit['range'], map: TextMap, append: boolean) {
  const { start, end } = range ?? { start: append ? map.end : 0, end: map.end };
  if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 0 || end < start || end > map.end) {
    throw new RangeError('PPTX text selection is out of range');
  }
  if (!textBoundaries(map.text).valid(start, end)) throw new RangeError('PPTX text selection splits a displayed character');
  return { start, end };
}

// Namespace declarations may be hoisted to an ancestor in the input. Do
// not split a run or dirty the slide just to restate a namespace locally.
// Compare the actual authored elements, including theme references and transforms.
function styleValue(node: OoxmlXmlNode | undefined): unknown {
  if (node?.kind !== 'element') return node;
  return [node.name.namespaceUri, node.name.localName,
    node.attributes.filter(a => a.name.namespaceUri !== OOXML_NAMESPACE.xmlns)
      .map(a => [a.name.namespaceUri, a.name.localName, a.value]), node.children.map(styleValue)];
}

function replaceChildStyle(properties: OoxmlXmlElement, replacement: OoxmlXmlElement | undefined, localNames: string[], profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  const names = new Set(localNames);
  const existing = properties.children.filter((n): n is OoxmlXmlElement => n.kind === 'element' && names.has(n.name.localName)
    && n.name.namespaceUri === profile.drawingml);
  if (replacement && existing.length === 1 && isDeepStrictEqual(styleValue(existing[0]), styleValue(replacement))) return;
  properties.children = properties.children.filter(node => node.kind !== 'element' || !names.has(node.name.localName)
    || node.name.namespaceUri !== profile.drawingml);
  if (!replacement) return;
  ns(replacement, profile);
  const order = childOrder.indexOf(replacement.name.localName);
  insertBeforeNamedChildren(properties, replacement, childOrder.slice(order + 1));
}

function formatProperties(run: OoxmlXmlElement, provided: OoxmlXmlElement | undefined, change: TextStyle, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  let properties = firstChild(run, 'rPr');
  if (!properties) {
    properties = ooxmlElement(ooxmlName('a', 'rPr', profile.drawingml));
    ns(properties, profile);
    insertBeforeNamedChildren(run, properties, ['pPr', 't']);
  }
  for (const { name, value } of provided?.attributes ?? []) setOoxmlAttribute(properties, name, value);
  const children = elementChildren(provided);
  if ('textPaint' in change) replaceChildStyle(properties, textPaintElement(change.textPaint, profile), fillNames, profile);
  else if ('color' in change) {
    const solid = children.find(node => node.name.localName === 'solidFill');
    replaceChildStyle(properties, solid && cloneOoxmlNode(solid), fillNames, profile);
  }
  if ('textOutline' in change) replaceChildStyle(properties, textOutlineElement(change.textOutline, profile), ['ln'], profile);
  if ('textEffect' in change) patchPptxTextEffect(properties, change.textEffect, profile, childOrder.slice(childOrder.indexOf('effectDag') + 1));
  if ('highlight' in change) {
    const highlight = children.find(node => node.name.localName === 'highlight');
    replaceChildStyle(properties, (highlight && cloneOoxmlNode(highlight)), ['highlight'], profile);
  }
  if (change.fontFamily !== undefined) {
    for (const family of ['latin', 'ea', 'cs']) {
      const existing = firstChild(properties, family);
      if (existing) setOoxmlAttribute(existing, plain('typeface'), change.fontFamily);
      else {
        const node = ooxmlElement(ooxmlName('a', family, profile.drawingml), [{ name: plain('typeface'), value: change.fontFamily }]);
        replaceChildStyle(properties, node, [family], profile);
      }
    }
  }
}

function runSlice(run: OoxmlXmlElement, text: string) {
  const slice = cloneOoxmlNode(run);
  const content = firstChild(slice, 't');
  if (!content) throw new Error('PPTX text run has no text element');
  setElementText(content, text);
  return slice;
}

// An explicit replacement is distinct from typing into a protected run. Only
// touch ordinary text in a single paragraph, retaining the native markup of
// both ends. A mixed selection must not turn new plain text into a link.
function replaceTextRange(map: TextMap, range: Range, command: PresentationEdit, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  if (!command.range || range.start===range.end || typeof command.text!=='string'
      || /[\r\n\v]/u.test(command.text) || command.expected!==map.text.slice(range.start,range.end))
    throw new RangeError('Select the current text within one PPTX paragraph');
  assertPptxUnicode(command.text);
  const row=map.paragraphs.find((p) =>range.start>=p.start && range.end<=p.end);
  if (!row) throw new RangeError('PPTX replacement cannot cross paragraph boundaries');
  const selected=row.runs.filter((run) =>run.end>range.start && run.start<range.end);
  const first=selected[0], last=selected.at(-1);
  if (!first || !last) throw new RangeError('Select text inside a PPTX paragraph');
  const links=selected.map(({node}) =>{
    const props=firstChild(node,'rPr');
    const click=firstChild(props,'hlinkClick');
    if (node.name.localName!=='r' || !firstChild(node,'t') || firstChild(props,'hlinkMouseOver')
        || firstChild(props,'extLst') || elementChildren(node).some(child=>child.name.namespaceUri!==profile.drawingml
          || !['rPr','t'].includes(child.name.localName)) || (click && (elementChildren(click).length
          || attribute(click,'action') && attribute(click,'action')!=='ppaction://hlinksldjump')))
      throw new Error('The selected PPTX range contains a field, break or protected action');
    if (!click) return null;
    const id=click.attributes.find(a=>a.name.localName==='id' && a.name.namespaceUri===profile.relationshipAttributes)?.value;
    if (!id) throw new Error('Cannot resolve the selected PPTX hyperlink');
    return id;
  });
  if (!isDeepStrictEqual(command.expectedLinks,links)) throw new Error('The selected PPTX text links have changed');
  const native=row.paragraph.children;
  const from=native.indexOf(first.node), to=native.indexOf(last.node);
  if (native.slice(from,to+1).some(child=>child.kind==='element' && !selected.some(run=>run.node===child)))
    throw new Error('PPTX selection contains protected markup');
  if (command.expected===command.text) return;
  const replacement: OoxmlXmlElement[]=[];
  if (range.start>first.start) replacement.push(runSlice(first.node,first.content.slice(0,range.start-first.start)));
  if (command.text) {
    const inserted=runSlice(first.node,command.text);
    const props=firstChild(inserted,'rPr');
    if (props && !links.every(id=>id===links[0]))
      props.children=props.children.filter(child=>child.kind !== 'element' || child.name.localName!=='hlinkClick');
    replacement.push(inserted);
  }
  if (range.end<last.end) replacement.push(runSlice(last.node,last.content.slice(range.end-last.start)));
  native.splice(from,to-from+1,...replacement);
}

function applyToRuns(map: TextMap, range: Range, patch: (run: OoxmlXmlElement) => boolean, { breaks = false } = {}) {
  let edited = false;
  for (const { paragraph, runs } of map.paragraphs) for (const run of runs) {
    if (range.start === range.end || run.end <= range.start || run.start >= range.end || !run.content
      || (!breaks && run.node.name.localName === 'br')) continue;
    const start = Math.max(0, range.start - run.start);
    const end = Math.min(run.content.length, range.end - run.start);
    if (run.node.name.localName === 'fld' && (start !== 0 || end !== run.content.length)) continue;
    if (start === 0 && end === run.content.length) {
      if (!patch(run.node)) continue;
    } else {
      const selected = runSlice(run.node, run.content.slice(start, end));
      if (!patch(selected)) continue;
      paragraph.children.splice(paragraph.children.indexOf(run.node), 1,
        ...(start ? [runSlice(run.node, run.content.slice(0, start))] : []), selected,
        ...(end < run.content.length ? [runSlice(run.node, run.content.slice(end))] : []));
    }
    edited = true;
  }
  return edited;
}

function applyHyperlink(body: OoxmlXmlElement, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, command: PresentationEdit, linkFor: ReturnType<typeof pptxTextLinks>['linkFor']) {
  if (!command.range || command.range.start === command.range.end) throw new Error('Select text to change a hyperlink');
  const map = textMap(body, profile);
  const range = checkedRange(command.range, map, false);
  const link = command.hyperlink === null ? undefined : linkFor(command.hyperlink);
  const properties = link && textCharacterPropertiesElement('rPr', { hyperlink: link,
    ...(link.kind === 'internal' ? { action: 'ppaction://hlinksldjump' } : {}),
    ...(command.hyperlink?.tooltip !== undefined ? { tooltip: command.hyperlink.tooltip } : {}),
  }, profile, { hyperlink: true });
  const click = properties && firstChild(properties, 'hlinkClick');
  applyToRuns(map, range, run => {
    if (run.name.localName !== 'r') throw new Error('PPTX links require ordinary text');
    if (click) formatProperties(run, undefined, {}, profile);
    const target = firstChild(run, 'rPr');
    if (!target || (!click && !firstChild(target, 'hlinkClick'))) return false;
    replaceChildStyle(target, click && cloneOoxmlNode(click), ['hlinkClick'], profile);
    return true;
  });
}

function applyFormatting(map: TextMap, range: Range, change: TextStyle, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  assertChanges(change, allowedStyles, 'text character settings');
  if (change.fontSize !== undefined && change.fontSize !== null && !(change.fontSize >= 1 && change.fontSize <= 4000)) throw new RangeError('PPTX font size is out of range');
  if (change.spacing !== undefined && Math.abs(change.spacing) > 4000) throw new RangeError('PPTX character spacing is out of range');
  if (change.baseline !== undefined && Math.abs(change.baseline) > 100) throw new RangeError('PPTX text baseline is out of range');
  const { textPaint, textOutline, textEffect, ...character } = change;
  const clearSize = character.fontSize === null;
  if (clearSize) delete character.fontSize;
  const properties = textCharacterPropertiesElement('rPr', character, profile);
  const patch = !clearSize || Object.keys(change).length > 1;
  return applyToRuns(map, range, run => {
    const direct = firstOoxmlElement(run, profile.drawingml, 'rPr');
    const before = styleValue(direct);
    if (clearSize && direct) {
      direct.attributes = direct.attributes.filter(({ name }) => name.namespaceUri || name.localName !== 'sz');
    }
    if (patch) formatProperties(run, properties, change, profile);
    return !isDeepStrictEqual(before, styleValue(firstChild(run, 'rPr')));
  });
}

function assertChanges(change: unknown, allowed: Set<string>, label: string) {
  if (!change || isList(change) || typeof change !== 'object' || !Object.keys(change).length
    || Object.keys(change).some(key => !allowed.has(key))) throw new TypeError(`PPTX ${label} are invalid`);
}

function clearFormatting(map: TextMap, range: Range, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  return applyToRuns(map, range, run => {
    const properties = firstOoxmlElement(run, profile.drawingml, 'rPr');
    if (!properties) return false;
    const attributes = properties.attributes.filter(({ name }) => name.namespaceUri || !characterStyleAttributes.has(name.localName));
    const children = properties.children.filter(node => node.kind !== 'element' || node.name.namespaceUri !== profile.drawingml
      || !characterStyleChildren.has(node.name.localName));
    if (attributes.length === properties.attributes.length && children.length === properties.children.length) return false;
    properties.attributes = attributes;
    properties.children = children;
    return true;
  }, { breaks: true });
}

function lengthInEmus(value: number | undefined, min: number, max: number, label: string) {
  if (value === undefined) throw new RangeError('Missing PPTX ' + label);
  const emu = Math.round(value * 12_700);
  if (!Number.isFinite(value) || emu < min || emu > max) throw new RangeError(`PPTX ${label} is out of range`);
  return String(emu);
}

function setTextBoxProperties(body: OoxmlXmlElement, change: TextSettings, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  assertChanges(change, boxSettings, 'text box settings');
  const attributes: [string,string][] = [];
  const enumAttribute = (key: keyof TextSettings, name: string, choices: Record<string, string>) => {
    if (!(key in change)) return;
    const value = change[key];
    if (typeof value !== 'string' || !Object.hasOwn(choices, value)) throw new TypeError('Unsupported PPTX ' + key);
    const selected = choices[value];
    if (selected !== undefined) attributes.push([name, selected]);
  };
  for (const key of ['topInset','rightInset','bottomInset','leftInset'] as const) {
    if (key in change) attributes.push([boxAttributes[key], lengthInEmus(change[key], 0, 2_147_483_647, key)]);
  }
  enumAttribute('anchor','anchor', anchors);
  enumAttribute('vertical','vert', textDirections);
  enumAttribute('wrap','wrap', { square: 'square', none: 'none' });
  enumAttribute('verticalOverflow','vertOverflow', { overflow: 'overflow', clip: 'clip', ellipsis: 'ellipsis' });
  enumAttribute('horizontalOverflow','horzOverflow', { overflow: 'overflow', clip: 'clip' });
  if ('columns' in change) {
    if (change.columns === undefined || !Number.isInteger(change.columns) || change.columns < 1 || change.columns > 16) throw new RangeError('PPTX text columns must be 1 to 16');
    attributes.push(['numCol', String(change.columns)]);
  }
  if ('columnSpacing' in change) {
    attributes.push(['spcCol', lengthInEmus(change.columnSpacing, 0, 2_147_483_647, 'column spacing')]);
  }
  if ('rightToLeftColumns' in change) {
    if (typeof change.rightToLeftColumns !== 'boolean') throw new TypeError('PPTX column direction must be a boolean');
    attributes.push(['rtlCol', change.rightToLeftColumns ? '1' : '0']);
  }
  if ('overflow' in change && change.overflow!==null && (!change.overflow || !Object.hasOwn(autofitModes, change.overflow))) throw new TypeError('Unsupported PPTX text autofit');
  let layout = firstOoxmlElement(body, profile.drawingml, 'bodyPr');
  if (!layout) {
    layout = ooxmlElement(ooxmlName('a', 'bodyPr', profile.drawingml));
    ns(layout, profile);
    body.children.unshift(layout);
  }
  let changed = 'textWarp' in change && setPptxTextWarp(layout, change.textWarp, profile);
  for (const field of ['textFormat3d', 'textRotation3d'] as const) {
    if (field in change && patchPptxTextScene(layout, field, change[field], profile)) changed = true;
  }
  for (const [key, value] of attributes) {
    if (getOoxmlAttribute(layout, '', key) === value) continue;
    setOoxmlAttribute(layout, plain(key), value);
    changed = true;
  }
  const fit = elementChildren(layout).find(({ name }) => name.namespaceUri === profile.drawingml && autofitNames.has(name.localName));
  const fitName = 'overflow' in change ? Object.entries(autofitModes).find(([key]) => key === change.overflow)?.[1] : fit?.name.localName;
  const fitAttrs: [string,string | undefined][] = [];
  for (const [name, attribute, min, max] of [['fontScale', 'fontScale', 1, 100], ['lineSpaceReduction', 'lnSpcReduction', 0, 100]] as const) {
    if (!(name in change)) continue;
    if (fitName !== 'normAutofit') throw new TypeError('PPTX ' + name + ' applies to text autofit only');
    const percent = change[name];
    if (percent === null) { fitAttrs.push([attribute,undefined]); continue }
    if (percent === undefined || !Number.isFinite(percent) || percent < min || percent > max) throw new RangeError('PPTX ' + name + ' is out of range');
    fitAttrs.push([attribute, String(Math.round(percent * 1000))]);
  }
  if (change.overflow===null && fit) {
    layout.children.splice(layout.children.indexOf(fit),1);
    changed=true;
  }
  let next = fit;
  if (fitName && fitName !== fit?.name.localName) {
    next = ooxmlElement(ooxmlName('a', fitName, profile.drawingml));
    ns(next, profile);
    if (fit) layout.children.splice(layout.children.indexOf(fit), 1, next);
    else insertBeforeNamedChildren(layout, next, ['scene3d', 'sp3d', 'flatTx', 'extLst']);
    changed = true;
  }
  if (!next) return changed;
  for (const [key,value] of fitAttrs) {
    if (getOoxmlAttribute(next, '', key) === value) continue;
    setOoxmlAttribute(next, plain(key), value);
    changed = true;
  }
  return changed;
}

function replaceParagraphChoice(properties: OoxmlXmlElement, next: OoxmlXmlElement | undefined, names: string[], following: string[], profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  properties.children = properties.children.filter(node => node.kind !== 'element' || node.name.namespaceUri !== profile.drawingml
    || !names.includes(node.name.localName));
  if (!next) return;
  ns(next, profile);
  insertBeforeNamedChildren(properties, next, following);
}

function setParagraphProperties(map: Pick<TextMap, 'paragraphs'>, range: Range | undefined, change: TextSettings, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, preparedBullet: TextBullet | undefined = undefined) {
  assertChanges(change, new Set(['alignment', 'fontAlignment', 'marginLeft', 'marginRight', 'indent', 'lineSpacing', 'spaceBefore',
    'spaceAfter', 'bullet', 'level', 'tabStops', 'defaultTabSize', 'rightToLeft', 'eastAsianLineBreak', 'latinLineBreak', 'hangingPunctuation']), 'paragraph settings');
  const attrs: [string,string][] = [];
  if ('level' in change) {
    if (change.level === undefined || !Number.isInteger(change.level) || change.level < 0 || change.level > 8) throw new RangeError('PPTX paragraph level must be between 0 and 8');
    attrs.push(['lvl', String(change.level)]);
  }
  if ('alignment' in change) attrs.push(['algn', paragraphAlignment(change.alignment)]);
  if ('fontAlignment' in change) {
    if (!change.fontAlignment || !['auto','base','t','ctr','b'].includes(change.fontAlignment)) throw new TypeError('Unsupported PPTX paragraph font alignment');
    attrs.push(['fontAlgn', change.fontAlignment]);
  }
  if ('marginLeft' in change) attrs.push(['marL', lengthInEmus(change.marginLeft, 0, 51_206_400, 'paragraph margin')]);
  if ('marginRight' in change) attrs.push(['marR', lengthInEmus(change.marginRight, 0, 51_206_400, 'paragraph right margin')]);
  if ('defaultTabSize' in change) attrs.push(['defTabSz', lengthInEmus(change.defaultTabSize, 1, 2_147_483_647, 'default tab size')]);
  for (const [key, name] of [['rightToLeft', 'rtl'], ['eastAsianLineBreak', 'eaLnBrk'], ['latinLineBreak', 'latinLnBrk'], ['hangingPunctuation', 'hangingPunct']] as const) {
    if (!(key in change)) continue;
    if (typeof change[key] !== 'boolean') throw new TypeError('PPTX paragraph ' + key + ' must be a boolean');
    attrs.push([name, change[key] ? '1' : '0']);
  }
  let tabs: readonly { position?: number; alignment?: string }[] | undefined;
  if ('tabStops' in change) {
    tabs = validateParagraphs([{ runs: [], tabStops: change.tabStops }])[0]?.tabStops;
    if (!tabs || tabs.some((tab) => tab.position === undefined) ||
      new Set(tabs.map((tab) => Math.round((tab.position ?? 0) * 12700))).size !== tabs.length) {
      throw new TypeError('PPTX requires distinct tab stop positions');
    }
  }
  for (const field of ['spaceBefore', 'spaceAfter'] as const) if (field in change) {
    const spec = change[field];
    if (!spec || !Number.isFinite(spec.value) || spec.value < 0 || (spec.kind === 'points' ? spec.value > 1584
      : spec.kind !== 'percent' || spec.value > 1000)) throw new RangeError('PPTX paragraph spacing is out of range');
  }
  if ('indent' in change) attrs.push(['indent', lengthInEmus(change.indent, -51_206_400, 51_206_400, 'first-line indent')]);
  const spacing = change.lineSpacing;
  if ('lineSpacing' in change && (!spacing || !Number.isFinite(spacing.value)
    || (spacing.kind === 'points' ? spacing.value < 0 || spacing.value > 1584
      : spacing.kind !== 'percent' || spacing.value < 0.001 || spacing.value > 1000))) throw new RangeError('PPTX line spacing is out of range');
  const bullet = preparedBullet ?? change.bullet;
  if ('bullet' in change && !preparedBullet && !['none', 'number', 'character'].includes(bullet?.kind ?? '')) throw new TypeError('Unsupported PPTX paragraph bullet');
  if (bullet?.kind === 'character' && (typeof bullet.character !== 'string' || [...bullet.character].length !== 1
    || /[\p{Cc}\p{Cs}\s]/u.test(bullet.character))) throw new TypeError('PPTX bullet must be one visible character');
  if (bullet?.kind === 'number' && (typeof bullet.type !== 'string' || !numbering.test(bullet.type))) {
    throw new TypeError('Unsupported PPTX bullet numbering format');
  }
  const selected = !range ? map.paragraphs : map.paragraphs.filter(({ start, end }) => range.start === range.end
    ? range.start >= start && range.start <= end : start < range.end && end >= range.start);
  let changed = false;
  for (const [index, { paragraph }] of selected.entries()) {
    const before = cloneOoxmlNode(paragraph);
    let properties = firstOoxmlElement(paragraph, profile.drawingml, 'pPr');
    if (!properties) {
      properties = ooxmlElement(ooxmlName('a', 'pPr', profile.drawingml));
      ns(properties, profile);
      paragraph.children.unshift(properties);
    }
    for (const [name, value] of attrs) setOoxmlAttribute(properties, plain(name), value);
    const afterSpacing = ['buClrTx', 'buClr', 'buSzTx', 'buSzPct', 'buSzPts', 'buFontTx', 'buFont', ...bullets, ...afterBullet];
    if (spacing) replaceParagraphChoice(properties, textSpacingElement('lnSpc', spacing, profile), ['lnSpc'],
      ['spcBef', 'spcAft', ...afterSpacing], profile);
    if (change.spaceBefore) replaceParagraphChoice(properties, textSpacingElement('spcBef', change.spaceBefore, profile), ['spcBef'],
      ['spcAft', ...afterSpacing], profile);
    if (change.spaceAfter) replaceParagraphChoice(properties, textSpacingElement('spcAft', change.spaceAfter, profile), ['spcAft'], afterSpacing, profile);
    if (tabs) replaceParagraphChoice(properties, tabStopListElement(tabs, profile), ['tabLst'], ['defRPr', 'extLst'], profile);
    if (bullet) {
      // Omitting startAt on subsequent list items allows the consumer to continue the numbering.
      const next = bulletElement(index ? omitUndefined({ ...bullet, startAt: undefined }) : bullet, profile);
      replaceParagraphChoice(properties, next, bullets, afterBullet, profile);
    }
    if (!isDeepStrictEqual(paragraph, before)) changed = true;
  }
  return changed;
}

function textToken(command: PresentationEdit, context: TextContext, template?: TextRun) {
  const profile = context.inspection.profile;
  const values = command.token?.kind === 'slideNumber'
    ? {kind:'slideNumber',text:context.slideNumber} : command.token;
  if (!values || typeof values !== 'object' || isList(values) || !['symbol', 'date', 'slideNumber'].includes(values.kind)
    || typeof values.text !== 'string' || !values.text.length || values.text.length > 64 || /[\p{Cc}\p{Cs}]/u.test(values.text)) {
    throw new TypeError('PPTX inserted text token is invalid');
  }
  if (values.kind === 'symbol' && [...pptxGraphemes.segment(values.text)].length !== 1) {
    throw new RangeError('A PPTX symbol must be a single displayed character');
  }
  const attributes: { name: OoxmlQualifiedName; value: string }[] = [];
  if (values.kind !== 'symbol') {
    const digest = createHash('sha256').update(JSON.stringify([
      context.partPath, context.body, command.shapeId, command.range, values.text,
    ])).digest('hex').slice(0, 32);
    const id = [digest.slice(0, 8), digest.slice(8, 12), digest.slice(12, 16), digest.slice(16, 20), digest.slice(20)].join('-').toUpperCase();
    attributes.push({ name: plain('id'), value: '{' + id + '}' }, { name: plain('type'), value: values.kind === 'date' ? 'datetime1' : 'slidenum' });
  }
  return textSibling(template?.node, attributes, values.text, profile);
}

function textSibling(template: OoxmlXmlElement | undefined, attributes: OoxmlXmlAttribute[], value: string, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  const properties = template && firstChild(template, 'rPr');
  const cloned = properties ? cloneOoxmlNode(properties) : undefined;
  if (cloned) {
    cloned.children = cloned.children.filter(item => item.kind !== 'element' || !['hlinkClick', 'hlinkMouseOver'].includes(item.name.localName));
    // A copied style can have had its namespace declarations on the old run.
    for (const { name, value } of template?.attributes ?? []) {
      if (name.namespaceUri === OOXML_NAMESPACE.xmlns && attribute(cloned, name.localName) === undefined) setOoxmlAttribute(cloned, name, value);
    }
  }
  const node = ooxmlElement(ooxmlName('a', attributes.length ? 'fld' : 'r', profile.drawingml), attributes,
    [...(cloned ? [cloned] : []), textElement(value, profile)]);
  ns(node, profile);
  return node;
}

// Splitting a paragraph duplicates its layout properties, never a field or
// a restart number. Joining keeps the leading paragraph's list style.
function paragraphBoundary(map: TextMap, range: Range, command: PresentationEdit, context: TextContext) {
  const {body,inspection:{profile}} = context;
  const split = command.token?.kind === 'paragraphBreak';
  const index = map.paragraphs.findIndex((row) =>range.start >= row.start && range.start <= row.end);
  const row = map.paragraphs[index], following = map.paragraphs[index+1];
  if (!row || (split ? range.start !== range.end : range.start !== row.end || following?.start !== range.end)) {
    throw new RangeError('Choose a caret to split or exactly one paragraph boundary to join');
  }
  const parent = row.paragraph;
  const known = new Set(['r','br','fld','pPr','endParaRPr']);
  for (const item of split ? [parent] : [parent,following?.paragraph]) {
    if (!item || item.attributes.some((attr: OoxmlXmlAttribute) => attr.name.namespaceUri !== OOXML_NAMESPACE.xmlns)
      || elementChildren(item).some(n=>n.name.namespaceUri !== profile.drawingml || !known.has(n.name.localName))
      || firstChild(firstChild(item,'pPr'),'extLst') || firstChild(firstChild(item,'endParaRPr'),'extLst')) {
      throw new Error('PPTX paragraph contains protected markup');
    }
  }
  const pPr = firstChild(parent,'pPr'), end = firstChild(parent,'endParaRPr');
  const first: OoxmlXmlElement[] = [], last: OoxmlXmlElement[] = [];
  for (const run of row.runs) {
    if (run.end <= range.start) first.push(run.node);
    else if (run.start >= range.start) last.push(run.node);
    else {
      if (run.node.name.localName !== 'r') throw new Error('PPTX cannot split a native field');
      const n = range.start-run.start;
      first.push(runSlice(run.node,run.content.slice(0,n)));
      last.push(runSlice(run.node,run.content.slice(n)));
    }
  }
  if (split) {
    const next = cloneOoxmlNode(parent);
    const properties = firstChild(next,'pPr');
    const numbering = firstChild(properties,'buAutoNum');
    if (numbering) setOoxmlAttribute(numbering,plain('startAt'),undefined);
    next.children = [properties,...last,firstChild(next,'endParaRPr')].filter(item=>item !== undefined);
    parent.children = [pPr,...first,end].filter(item=>item !== undefined);
    body.children.splice(body.children.indexOf(parent)+1,0,next);
  } else {
    if (!following) throw new Error('Missing paragraph after selection');
    const tail = following.paragraph;
    for (const item of tail.attributes) {
      if (item.name.namespaceUri !== OOXML_NAMESPACE.xmlns) throw new Error('PPTX paragraph has private attributes');
      if (parent.attributes.some((n: OoxmlXmlAttribute)=>n.name.qualifiedName === item.name.qualifiedName && n.value !== item.value)) {
        throw new Error('Incompatible paragraph namespaces');
      }
      setOoxmlAttribute(parent,item.name,item.value);
    }
    parent.children = [pPr,...first,...following.runs.map(r=>r.node),firstChild(tail,'endParaRPr') ?? end].filter(item=>item !== undefined);
    body.children.splice(body.children.indexOf(tail),1);
  }
}

// A pair of native formula runs is an address independent of the layout's
// linear display text. Never split an Office Math node or an MC branch.
function insertBetweenEquations(body: OoxmlXmlElement, element: PresentationDrawing, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, token: NonNullable<PresentationEdit['token']>) {
  const { paragraph, equation, text, left, right } = token;
  if (paragraph === undefined || equation === undefined || ![paragraph,equation].every(v=>Number.isSafeInteger(v) && v>=0) ||
      typeof text !== 'string' || !text.length || text.length > 4096 || /[\p{Cc}\p{Cs}]/u.test(text))
    throw new TypeError('PPTX text between equations is invalid');
  assertPptxUnicode(text);
  const runs = (element.textBody?.paragraphs[paragraph])?.runs ?? [];
  const index = runs.findIndex((r) => r.math?.ordinal === equation);
  if (index < 0 || !runs[index+1]?.math || runs[index]?.text !== left || runs[index+1]?.text !== right)
    throw new Error('PPTX adjacent equations have changed');
  const parent = itemAt(elementChildren(body,'p'), paragraph);
  const children = elementChildren(parent);
  const boxes = children.filter(n=>n.name.namespaceUri===OOXML_NAMESPACE.drawing2010 && n.name.localName==='m');
  const a = boxes[equation], b = boxes[equation+1];
  if (!a || !b || children.indexOf(b) !== children.indexOf(a)+1)
    throw new Error('PPTX equations must be adjacent native siblings');
  const node = ooxmlElement(ooxmlName('a','r',profile.drawingml), [], [textElement(text,profile)]);
  ns(node,profile);
  parent.children.splice(parent.children.indexOf(b),0,node);
}

function insertToken(map: TextMap, range: Range, command: PresentationEdit, context: TextContext) {
  if (['paragraphBreak','joinParagraph'].includes(command.token?.kind ?? '')) return paragraphBoundary(map,range,command,context);
  const info = map.paragraphs.find((item) => range.start >= item.start && range.end <= item.end);
  if (!info) throw new RangeError('PPTX insert a symbol or date in one paragraph');
  const { paragraph, runs } = info;
  const overlap = runs.filter((run) => range.start < run.end && range.end > run.start);
  if (overlap.some((run) => run.node.name.localName === 'fld' && (range.start > run.start || range.end < run.end))) {
    throw new RangeError('PPTX cannot split a native field');
  }
  const template = runs.find((run) => run.node.name.localName === 'r' && run.start < range.start && run.end >= range.start)
    ?? runs.find((run) => run.node.name.localName === 'r');
  const insert = context.inlineFormula ?? textToken(command, context, template);
  const first = overlap[0];
  const last = overlap.at(-1);
  if (first && last) {
    const start = paragraph.children.indexOf(first.node);
    const end = paragraph.children.indexOf(last.node);
    const prefix = range.start > first.start ? [runSlice(first.node, first.content.slice(0, range.start - first.start))] : [];
    const suffix = range.end < last.end ? [runSlice(last.node, last.content.slice(range.end - last.start))] : [];
    const unrecognized = paragraph.children.slice(start, end + 1).filter((node): node is OoxmlXmlElement => node.kind === 'element' && !tokenNames.has(node.name.localName));
    paragraph.children.splice(start, end - start + 1, ...prefix, insert, ...suffix, ...unrecognized);
  } else {
    const next = runs.find((run) => run.start >= range.start);
    if (next) paragraph.children.splice(paragraph.children.indexOf(next.node), 0, insert);
    else insertBeforeNamedChildren(paragraph, insert, ['endParaRPr']);
  }
  return true;
}

export function textMarkupProfile(ast: PresentationSnapshot) {
  const strict = ast.source.conformance === 'strict';
  return strict ? {
    drawingml: OOXML_NAMESPACE.strictDrawingml, presentationml: OOXML_NAMESPACE.strictPresentationml,
    relationshipAttributes: OOXML_NAMESPACE.strictRelationshipAttributes,
  } : {
    drawingml: OOXML_NAMESPACE.drawingml, presentationml: OOXML_NAMESPACE.presentationml,
    relationshipAttributes: OOXML_NAMESPACE.relationshipAttributes,
  };
}

export function writePptxCellTextRange(body: OoxmlXmlElement, command: PresentationEdit, profile: Pick<PresentationNamespaces, 'presentationml' | 'drawingml' | 'relationshipAttributes'>) {
  if (!pptxCellTextRangeCommands.has(command.kind) || (typeof command.style === 'object' && command.style.textPaint?.kind === 'image')) {
    throw new TypeError('Unsupported PPTX table-cell text format');
  }
  mutatePptxTextMarkup(body, { body, inspection: { profile } }, command, typeof command.style === 'object' ? command.style : undefined);
}

export function projectPptxCellTextRange(ast: PresentationSnapshot, paragraphs: readonly import('../presentation/drawingModel.js').PresentationParagraph[], theme: PresentationTheme | undefined, command: PresentationEdit) {
  const profile = textMarkupProfile(ast);
  const body = createTextBody(paragraphs, profile);
  const before = elementChildren(body, 'p').map(cloneOoxmlNode);
  writePptxCellTextRange(body, command, profile);
  const changed = elementChildren(body, 'p').map((paragraph, index) => !isDeepStrictEqual(paragraph, before[index]));
  if (!changed.some(Boolean)) return undefined;
  const formatted = parsePptxTextBody(body, theme).paragraphs;
  return Object.freeze(paragraphs.map((paragraph, index) => !changed[index] ? paragraph
    : Object.freeze(command.kind === 'presentation.setParagraphProperties'
      ? { ...paragraph, ...formatted[index], runs: paragraph.runs }
      : { ...paragraph, runs: itemAt(formatted, index).runs })));
}

function editableTextMarkup(native: {syntax?: OoxmlXmlElement} | undefined, element: PresentationDrawing, pending: Set<unknown>, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  if (!native?.syntax && !pending.has('textBody')) throw new Error('PPTX object has no text body');
  const body = native?.syntax ? cloneOoxmlNode(native.syntax) : createTextBody([], profile);
  if (!element.textBody) return body;
  if (pending.has('textBody')) replaceTextBodyParagraphs(body, element.textBody.paragraphs, profile);
  else if (pending.has('textCharacters')) replaceTextBodyCharacters(body, element.textBody.paragraphs);
  return body;
}

export function copyPptxTextBodies(ast: PresentationSnapshot, slide: PresentationSlide, elements = slide.elements) {
  const original = ast.textBodiesBySlide?.[slide.id];
  let boxes: Record<string, import('../presentation/presentationModel.js').SlideTextSource['boxes'][string]> | undefined;
  const profile = textMarkupProfile(ast);
  const visit = (shapes: readonly PresentationDrawing[]) => {
    for (const shape of shapes) {
      const fields = ast.dirtyFields[`pptx:shape:${slide.id}:${shape.id}`];
      if (fields?.includes('textBody') || fields?.includes('textCharacters')) {
        boxes ??= { ...original?.boxes };
        const native = boxes[shape.id];
        const syntax = freezePptxTextMarkup(editableTextMarkup(native, shape, new Set(fields), profile));
        boxes[shape.id] = Object.freeze({ ...native, syntax });
      }
      if (shape.children) visit(shape.children);
    }
  };
  visit(elements);
  return boxes ? Object.freeze({ sourcePart: slide.partPath, ...original, boxes: Object.freeze(boxes) }) : original;
}

export function editPptxAstTextRange(ast: PresentationSnapshot, command: PresentationEdit, resourceEntries: OoxmlArchiveEntries | undefined, updateSyntax?: (body:OoxmlXmlElement,profile:Profile) => void) {
  const inlineMath = command.kind === 'presentation.insertMath' && command.range !== undefined;
  if (!updateSyntax && !inlineMath && !pptxTextRangeCommands.has(command.kind)) return undefined;
  const slideIndex = ast.presentation.slides.findIndex(({ id }: { id: string }) => id === command.slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const slide = itemAt(ast.presentation.slides, slideIndex);
  const element = findTextShape(slide.elements, command.shapeId);
  if (!element) throw new Error(`PPTX shape was not found: ${command.shapeId}`);
  if (!updateSyntax && element.locks?.noTextEdit) throw new Error(`PPTX text editing is locked for shape ${element.id} (noTextEdit)`);
  const nodeId = `pptx:shape:${slide.id}:${element.id}`;
  const nativeSlide = ast.textBodiesBySlide?.[slide.id];
  const native = nativeSlide?.boxes[element.id];
  const pending = new Set(ast.dirtyFields[nodeId] ?? []);
  const profile = textMarkupProfile(ast);
  const body = command.kind === 'presentation.setShapeText' && !native?.syntax
    ? createTextBody([], profile) : editableTextMarkup(native, element, pending, profile);
  const beforeMarkup = cloneOoxmlNode(body);
  const context = { inspection: { profile }, partPath: slide.partPath, body,
    slideNumber:String((ast.presentation.properties.firstSlideNumber ?? 1)+slideIndex) };
  let links: typeof ast.textLinks | undefined;
  if (command.kind === 'presentation.setTextHyperlink') {
    if (element.textBody?.paragraphs.some((p) => p.runs.some((run) => run.math || run.fieldType || run.fieldId))) {
      throw new Error('Select ordinary text without equations or fields to change a hyperlink');
    }
    const plan = pptxTextLinks(ast, slide, nativeSlide?.sourcePart ?? slide.partPath, profile);
    applyHyperlink(body, profile, command, plan.linkFor);
    if (Object.keys(plan.links).length !== Object.keys(ast.textLinks?.[slide.id] ?? {}).length) {
      links = { ...ast.textLinks, [slide.id]: plan.links };
    }
  }
  const style = typeof command.style === 'object' ? command.style : undefined;
  const pictureBullet = command.kind === 'presentation.setParagraphProperties' && command.properties?.bullet?.kind === 'picture';
  const paint = pictureBullet ? {...command.properties?.bullet,kind:'image' as const}
    : command.kind === 'presentation.formatTextRange' ? style?.textPaint : undefined;
  const picture = preparePptxTextPictures(links ? { ...ast, textLinks: links } : ast, slide, nativeSlide?.sourcePart ?? slide.partPath,
    resourceEntries, paint, profile);
  const formatting = picture.prepared === style?.textPaint ? style : { ...style, textPaint: picture.prepared };
  const mathEdit = command.kind === 'presentation.setMathSlot';
  let mathFallback: OoxmlXmlElement | undefined;
  let changedParagraphs = false;
  if (mathEdit) {
    const {paragraph,equation,address,expected,text} = command;
    if (paragraph === undefined || equation === undefined || address === undefined || expected === undefined || text === undefined)
      throw new TypeError('Missing native equation address or replacement');
    const sourceNodes = new WeakMap<OoxmlXmlElement, OoxmlXmlElement>();
    const effective = projectTextBodyMarkup(body, nativeSlide, sourceNodes);
    mathFallback = editPptxMathSlot(effective, sourceNodes, native?.mathFallback, profile, {paragraph,equation,address,expected,text});
  } else if (inlineMath) {
    if (!command.range || command.bounds || typeof command.text !== 'string' || !command.text.trim())
      throw new TypeError('Inline Office Math requires a text range and a formula, without drawing bounds');
    if (element.textBody?.paragraphs.some((p)=>p.runs.some((run) =>run.math))
        || elementChildren(body,'p').some(p=>firstChild(p,'AlternateContent')))
      throw new Error('Use the native equation editor for a text range containing formulas or alternate runs');
    const mapping = textMap(body,profile);
    const range = checkedRange(command.range,mapping,false);
    const {formula,fallbackRun} = createPptxInlineMath(profile,command.text);
    mathFallback = cloneOoxmlNode(body);
    insertToken(mapping,range,command,{...context,inlineFormula:formula});
    insertToken(textMap(mathFallback,profile),range,command,{...context,inlineFormula:fallbackRun});
  } else if (command.kind === 'presentation.insertTextToken' && command.token?.kind === 'betweenEquations') {
    insertBetweenEquations(body,element,profile,command.token);
  } else if (command.kind === 'presentation.setShapeTextCharacters') {
    changedParagraphs = replaceEditableCharacters(body, nativeSlide, profile, command.replacements, true);
  } else if (updateSyntax) updateSyntax(body, profile);
  else if (command.kind !== 'presentation.setTextHyperlink') mutatePptxTextMarkup(body, context, command, formatting,
    pictureBullet ? {kind:'picture',...optionalField('relationshipId', picture.prepared?.kind === 'image' ? picture.prepared.relationshipId : undefined)} : undefined);
  if (isDeepStrictEqual(body, beforeMarkup)) {
    return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]) });
  }

  const inactive = hasPptxTextOwners(beforeMarkup) ? new WeakSet<object>() : undefined;
  const effective = projectTextBodyMarkup(body, nativeSlide, undefined, inactive);
  if (inactive) {
    projectTextBodyMarkup(beforeMarkup, nativeSlide, undefined, inactive);
    assertPptxTextOwners(beforeMarkup, body, inactive);
  }
  const { assets, entries, relationshipMap, contentTypes } = picture;
  const addResource = (path: string) => path;
  const direct = parsePptxTextBody(effective, slide.theme, relationshipMap, addResource, {
    entries, relationshipMap, packageModel: { contentTypes, relationshipSets: ast.source.relationshipSets }, addResource,
  }, native?.inheritedListStyles);
  const boxChange = command.kind === 'presentation.setTextBoxProperties';
  const textBody = Object.freeze({
    ...direct,
    ...(boxChange && element.textBody ? { paragraphs: element.textBody.paragraphs } : {}),
    properties: Object.freeze({ ...native?.inheritedBoxProperties, ...('properties' in direct ? direct.properties : undefined) }),
  });
  const fields = new Set(pending);
  fields.delete('textBody');
  fields.delete('textCharacters');
  fields.add('nativeTextBody');
  if (mathFallback) fields.add('mathFallback');
  if (inlineMath) fields.add('wrapMathShape');
  const slides = [...ast.presentation.slides];
  slides[slideIndex] = Object.freeze({
    ...slide,
    elements: updateTextShape(slide.elements, element.id, current => Object.freeze(omitUndefined({
      ...current, text: textBody.text, textBody, meta: current.meta && dirtyMeta(current.meta),
    }))),
    directElements: updateTextShape(slide.directElements, element.id, current => Object.freeze({
      ...current, text: direct.text, textBody: direct,
    })),
  });
  const meta = dirtyMeta(ast.meta);
  const changedNodeIds = Object.freeze([nodeId]);
  const paragraphEdit = changedParagraphs || command.kind === 'presentation.setParagraphProperties' || ['paragraphBreak','joinParagraph'].includes(command.token?.kind ?? '');
  const property = boxChange ? 'textBody.properties'
    : mathEdit || inlineMath ? 'textBody.math' : paragraphEdit ? 'textBody.paragraphs' : 'textBody.runs';
  const after = boxChange ? textBody.properties : textBody.paragraphs;
  const before = boxChange ? element.textBody?.properties : element.textBody?.paragraphs;
  const nextRelationships = referencedPptxRelationshipIds(body);
  const textRelationshipsRemoved = [...referencedPptxRelationshipIds(beforeMarkup)].some(id => !nextRelationships.has(id));
  const nextSource = Object.freeze({ ...native, syntax: freezePptxTextMarkup(body),
    ...(mathFallback ? { mathFallback: freezePptxTextMarkup(mathFallback) } : {}),
  });
  const addedPicture = assets !== ast.textPictureAssets;
  return Object.freeze({
    ast: Object.freeze({
      ...ast, meta, ...(links ? { textLinks: links } : {}),
      presentation: Object.freeze({ ...ast.presentation, meta, slides: Object.freeze(slides) }),
      textBodiesBySlide: Object.freeze({ ...ast.textBodiesBySlide, [slide.id]: Object.freeze({
        sourcePart: slide.partPath, ...nativeSlide, boxes: Object.freeze({ ...nativeSlide?.boxes, [element.id]: nextSource }),
      }) }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
      dirtyFields: Object.freeze({ ...ast.dirtyFields, [nodeId]: Object.freeze([...fields]) }),
      ...(addedPicture && assets ? {
        textPictureAssets: assets,
        resourcePaths: Object.freeze([...new Set([...ast.resourcePaths, ...Object.keys(assets)])].sort()),
        resourceMimeTypes: Object.freeze({ ...ast.resourceMimeTypes,
          ...Object.fromEntries(Object.entries(assets).map(([id, asset]) => [id, asset.mimeType])) }),
      } : {}),
    }),
    changed: true,
    changedParts: Object.freeze([slide.partPath]),
    ...(textRelationshipsRemoved ? { textRelationshipsRemoved } : {}),
    ...(links ? { textRelationshipsAdded: true } : {}),
    ...(addedPicture ? { reportChangedParts: true } : {}),
    changedNodeIds,
    structuralChanges: Object.freeze([Object.freeze({ kind: 'property', nodeId, property, before, after })]),
    inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }),
  });
}

export function projectPptxLayoutMarkup(ast: PresentationSnapshot, slide: { readonly id?: string; readonly partPath: string },
  nativeSlide: NativeSlide | undefined, theme: PresentationTheme | undefined, resourceEntries: OoxmlArchiveEntries,
  addResource: (part: string, mime?: string) => string) {
  const { entries, relationshipMap, contentTypes } = preparePptxTextPictures(ast, slide,
    nativeSlide?.sourcePart ?? slide.partPath, resourceEntries, undefined, textMarkupProfile(ast));
  const context = { entries, relationshipMap, packageModel: { contentTypes, relationshipSets: ast.source.relationshipSets }, addResource };
  return {
    text(syntax: OoxmlXmlElement, styles?: readonly (OoxmlXmlElement | undefined)[]) {
      return parsePptxTextBody(projectTextBodyMarkup(syntax, nativeSlide), theme, relationshipMap, addResource, context, styles);
    },
    background(markup: OoxmlXmlNode) {
      return parsePptxBackground({ children: [markup] }, theme, context);
    },
  };
}

function projectTextBodyMarkup(body: OoxmlXmlElement, nativeSlide: Partial<NativeSlide> | undefined, sourceNodes?: WeakMap<OoxmlXmlElement, OoxmlXmlElement>, inactive?: WeakSet<object>) {
  if (!nativeSlide?.scope?.length || !nativeSlide.rootName) return body;
  const root = ooxmlElement(nativeSlide.rootName, [...nativeSlide.scope], [body]);
  const projected = processMarkupCompatibility({ kind: 'document', children: [root] }, SUPPORTED_PPTX_NAMESPACES,
    { ...optionalField('onElement', sourceNodes && ((source: OoxmlXmlElement, effective: OoxmlXmlElement) => { sourceNodes.set(effective, source); })),
      ...optionalField('onAlternate', inactive && inactivePptxBranches(inactive)) });
  const effective = firstOoxmlElement(itemAt(projected.children, 0), body.name.namespaceUri, 'txBody');
  if (!effective) throw new Error('PPTX text body is unavailable after markup selection');
  return effective;
}

export function replaceEditableCharacters(body: OoxmlXmlElement, nativeSlide: Partial<NativeSlide> | undefined, profile: Profile, replacements: PresentationEdit['replacements'], shapeText = false) {
  if (!isList(replacements) || !replacements.length) throw new TypeError('PPTX text replacements must be an array');
  const sourceNodes = new WeakMap<OoxmlXmlElement, OoxmlXmlElement>();
  const effective = projectTextBodyMarkup(body, nativeSlide, sourceNodes);
  const map = textMap(effective, profile);
  const updated = new Set<OoxmlXmlElement>();
  const paragraphEdits = new Map<OoxmlXmlElement,{row:TextMap['paragraphs'][number]; properties:TextSettings}>();
  for (const replacement of Array.from<NonNullable<PresentationEdit['replacements']>[number]>(replacements)) {
    const { paragraphIndex, runIndex, expected, text } = replacement;
    if (!Number.isSafeInteger(paragraphIndex) || paragraphIndex < 0 || !Number.isSafeInteger(runIndex) || runIndex < 0
      || typeof expected !== 'string' || typeof text !== 'string' || /[\r\n]/u.test(text)) {
      throw new TypeError('Invalid PPTX character replacement');
    }
    assertPptxUnicode(text);
    const row = map.paragraphs[paragraphIndex];
    const segment = row?.runs[runIndex];
    if (segment && text !== expected && !textBoundaries(map.text).valid(segment.start, segment.end)) {
      throw new RangeError('PPTX text replacement splits a displayed character');
    }
    const projected = segment?.node;
    const run = effective === body || !projected ? projected : sourceNodes.get(projected);
    const properties = firstChild(run, 'rPr');
    const value = firstChild(run, 't');
    if (replacement.afterField !== undefined) {
      const paragraph = effective === body || !row ? row?.paragraph : sourceNodes.get(row.paragraph);
      if (!shapeText || !run || run.name.localName !== 'fld' || !value || updated.has(run) || !text || !replacement.afterField
          || !['slidenum','datetime1'].includes(attribute(run,'type') ?? '') || attribute(run,'id') !== replacement.afterField
          || elementText(value) !== expected || replacement.paragraphProperties !== undefined || /[\p{Cc}]/u.test(text)
          || row?.runs.at(-1) !== segment || !paragraph || !paragraph.children.includes(run)
          || elementChildren(paragraph).filter(node => node.name.namespaceUri !== profile.drawingml || node.name.localName !== 'endParaRPr').at(-1) !== run
          || elementChildren(run).some(node => node.name.namespaceUri !== profile.drawingml || !['rPr','pPr','t'].includes(node.name.localName))
          || properties && elementChildren(properties).some(node => node.name.namespaceUri !== profile.drawingml || !characterStyleChildren.has(node.name.localName))
          || hasPptxTextOwners(run) || referencedPptxRelationshipIds(run).size
          || !textBoundaries(expected + text).valid(expected.length, expected.length)) {
        throw new Error('PPTX insertion requires the unchanged final page number or date field');
      }
      updated.add(run);
      paragraph.children.splice(paragraph.children.indexOf(run) + 1, 0, textSibling(run, [], text, profile));
      continue;
    }
    if (run?.name.localName !== 'r' || !value || firstChild(properties, 'hlinkClick') || firstChild(properties, 'hlinkMouseOver')) {
      throw new Error('PPTX character replacement requires an editable text run');
    }
    if (updated.has(run) || elementText(value) !== expected) throw new Error('PPTX text run has changed');
    updated.add(run);
    if (expected !== text) setElementText(value, text);
    // Use the same pre-edit paragraph identity as the protected run. A range
    // computed after a preceding text change could select the wrong paragraph.
    if (shapeText && replacement.paragraphProperties !== undefined) {
      if (!row) throw new Error('Ambiguous PPTX paragraph replacement');
      const visible = row.paragraph;
      const paragraph = effective === body ? visible : sourceNodes.get(visible);
      if (!paragraph || paragraphEdits.has(paragraph)) throw new Error('Ambiguous PPTX paragraph replacement');
      const properties = firstOoxmlElement(visible, profile.drawingml, 'pPr');
      if (effective !== body && properties
        && sourceNodes.get(properties) !== firstOoxmlElement(paragraph, profile.drawingml, 'pPr')) {
        throw new Error('PPTX paragraph properties belong to a compatibility branch');
      }
      paragraphEdits.set(paragraph, {row:{...row,paragraph},properties:replacement.paragraphProperties});
    }
  }
  for (const {row,properties} of paragraphEdits.values()) {
    setParagraphProperties({ paragraphs: [row] }, undefined, properties, profile);
  }
  return paragraphEdits.size > 0;
}

function findTextShape(elements: readonly PresentationDrawing[], id: string | undefined): PresentationDrawing | undefined {
  for (const element of elements ?? []) {
    if (element.id === id) return element;
    const nested = element.children && findTextShape(element.children, id);
    if (nested) return nested;
  }
  return undefined;
}

function updateTextShape(elements: readonly PresentationDrawing[], id: string, update: (element:PresentationDrawing) => PresentationDrawing): readonly PresentationDrawing[] {
  if (!elements) return elements;
  const next = elements.map(element => {
    if (element.id === id) return update(element);
    const children = element.children && updateTextShape(element.children, id, update);
    return children === element.children ? element : Object.freeze({ ...element, ...optionalField('children', children) });
  });
  return next.every((element: unknown, index: number) => element === elements[index]) ? elements : Object.freeze(next);
}

function dirtyMeta(meta: ReturnType<typeof createNodeMeta>) {
  return meta.dirtyState === 'modified' ? meta : createNodeMeta({ ...meta, dirtyState: 'modified' });
}

function mutatePptxTextMarkup(body: OoxmlXmlElement, context: TextContext, command: PresentationEdit, formatting:TextStyle | undefined, preparedBullet: TextBullet | undefined = undefined) {
  const { profile } = context.inspection;
  const boxChange = command.kind === 'presentation.setTextBoxProperties';
  const paragraphChange = command.kind === 'presentation.setParagraphProperties';
  const insertion = command.kind === 'presentation.insertTextToken';
  if (!boxChange && (!paragraphChange || command.range !== undefined)
    && elementChildren(body, 'p').some(paragraph => elementChildren(paragraph, 'm')
      .some(node => node.name.namespaceUri === OOXML_NAMESPACE.drawing2010))) {
    throw new Error('Use the native equation editor for a text range containing formulas');
  }
  if (boxChange) {
    if (!command.properties) throw new TypeError('PPTX text properties are required');
    return setTextBoxProperties(body, command.properties, profile);
  }
  const map = textMap(body, profile);
  if (paragraphChange) {
    const range = command.range === undefined ? undefined : checkedRange(command.range, map, false);
    if (!command.properties) throw new TypeError('PPTX text properties are required');
    return setParagraphProperties(map, range, command.properties, profile, preparedBullet);
  }
  const range = checkedRange(command.range, map, insertion);
  if (command.kind==='presentation.replaceTextRange') {
    if (elementChildren(body).some(node=>node.name.localName==='AlternateContent') ||
        map.paragraphs.some(p=>elementChildren(p.paragraph).some(child=>child.name.localName==='AlternateContent')))
      throw new Error('The PPTX selection contains alternate markup');
    return replaceTextRange(map,range,command,profile);
  }
  if (insertion) return insertToken(map, range, command, context);
  if (command.kind === 'presentation.clearTextFormatting') return clearFormatting(map, range, profile);
  return applyFormatting(map, range, formatting ?? {}, profile);
}

// Recalculate cached slide numbers at the transaction boundary. Native field
// ids, date tokens, literal numbers and unrecognised field types stay intact.
export function refreshPptxSlideNumbers(previous: PresentationSnapshot, current: PresentationSnapshot, entries: OoxmlArchiveEntries, signal?: AbortSignal) {
  const changes: NonNullable<ReturnType<typeof editPptxAstTextRange>>[] = [];
  const ordinals = new Map(previous.presentation.slides.map((slide: PresentationSlide,i: number)=>[slide.id,i]));
  let ast = current;
  for (const [i,slide] of current.presentation.slides.entries()) {
    if (ordinals.get(slide.id) === i) continue;
    const value = String((current.presentation.properties.firstSlideNumber ?? 1)+i);
    function visit(shapes: readonly import('../presentationTypes.js').PresentationDrawing[]) {
      for (const shape of shapes) {
        if (shape.children) visit(shape.children);
        if (!shape.textBody?.paragraphs.some(p=>p.runs.some(run=>run.fieldType === 'slidenum' && run.text !== value))) continue;
        signal?.throwIfAborted();
        const edit = editPptxAstTextRange(ast,{kind:'presentation.setSlideFooter',slideId:slide.id,shapeId:shape.id},
          entries,(body,profile)=>{
            for (const p of elementChildren(body,'p')) for (const field of elementChildren(p,'fld')) {
              if (field.name.namespaceUri !== profile.drawingml || attribute(field,'type') !== 'slidenum') continue;
              const node = firstChild(field,'t');
              if (node) setElementText(node,value);
              else field.children.push(textElement(value,profile));
            }
          });
        if (edit?.changed) { ast = edit.ast; changes.push(edit); }
      }
    }
    visit(slide.elements);
  }
  return {ast,changes};
}
