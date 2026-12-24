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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import type { WordAstContext, WordCommand } from '../../wordTypes.js';
import type { OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { forgetPlacementEdit } from './wordNativeVersions.js';
import {
  OOXML_NAMESPACE, childOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/index';
import { isWordDrawingAnchor, readWordDrawingAnchor, wordAnchorWraps } from '../../wordAnchor.js';
import { wordPicturePart } from '../../wordPictures.js';
import { splitWordChildrenAtOffset } from './wordDocumentEditor.part02.js';
import { cloneOoxmlNode, cloneWordElement, validatedTextOffset, wordVisibleTextLength } from './wordDocumentEditor.part03.js';
import { requireParagraph } from './wordDocumentEditor.part04.js';
import {
  descendantElementsByLocalName, directWordChild, drawingWrapElement, ensureNamespace, findAncestor, findParent, isWord,
  pointsToSignedEmu, removeNode, requireWordDrawing, visit,
} from './wordDocumentEditor.part09.js';

const wrapTypes = new Set(wordAnchorWraps.values());
const relativePositions = {
  positionH: new Set(['page', 'margin', 'column', 'character', 'leftMargin', 'rightMargin', 'insideMargin', 'outsideMargin']),
  positionV: new Set(['page', 'margin', 'paragraph', 'line', 'topMargin', 'bottomMargin', 'insideMargin', 'outsideMargin']),
};

const wrapKeys = ['left','top','right','bottom'] as const;
const coord = (value: number) => Number.isSafeInteger(value) && value >= -27273042329600 && value <= 27273042316900;
function drawingAnchor(node: OoxmlXmlElement) {
  const anchor = readWordDrawingAnchor(node);
  if (!anchor) throw new Error('Expected a floating DOCX drawing anchor');
  return anchor;
}

function patchWordDrawingWrap(placement: OoxmlXmlElement, command: import('../../wordCommandInputs.js').PictureWrap) {
  const wp = placement.name.namespaceUri;
  const wrap = childOoxmlElements(placement, wp).find(node => wordAnchorWraps.has(node.name.localName));
  const flag = (node: OoxmlXmlElement, name: string, value: number|string) => setOoxmlAttribute(node, ooxmlName('', name, ''), String(value));
  const tag = (name: string) => ooxmlName(placement.name.prefix, name, wp);
  if (command.wrapSide !== undefined) {
    if (!wrap || !['wrapSquare','wrapTight','wrapThrough'].includes(wrap.name.localName)
        || !['left','right','largest','bothSides'].includes(command.wrapSide))
      throw new TypeError('Invalid DOCX text wrapping side');
    flag(wrap, 'wrapText', command.wrapSide);
  }
  if (command.wrapPolygon !== undefined) {
    const points = command.wrapPolygon;
    if (!wrap || !['wrapTight','wrapThrough'].includes(wrap.name.localName) || !isList(points) || points.length < 3
        || points.some(p => !coord(p?.x) || !coord(p?.y))) throw new TypeError('Invalid DOCX text wrapping polygon');
    let polygon = childOoxmlElements(wrap, wp, 'wrapPolygon')[0];
    if (!polygon) { polygon = ooxmlElement(tag('wrapPolygon')); wrap.children.push(polygon); }
    flag(polygon, 'edited', 1);
    polygon.children = points.map(({x,y}, i) => {
      const point = ooxmlElement(tag(i ? 'lineTo' : 'start'));
      flag(point, 'x', x); flag(point, 'y', y);
      return point;
    });
  }
  for (const [field, patch] of [['distance', command.wrapDistances], ['effect', command.effectExtent]] as const) {
    if (patch === undefined) continue;
    if (!patch || typeof patch !== 'object' || !Object.keys(patch).length || Object.keys(patch).some(k=>!wrapKeys.some(key=>key===k)))
      throw new TypeError('Invalid DOCX drawing ' + field);
    let effect: OoxmlXmlElement | undefined;
    if (field === 'effect') {
      effect = (wrap && childOoxmlElements(wrap, wp, 'effectExtent')[0]) ?? childOoxmlElements(placement, wp, 'effectExtent')[0];
      if (!effect) {
        const extent = childOoxmlElements(placement, wp, 'extent')[0];
        if (!extent) throw new Error('Missing DOCX drawing extent');
        effect = ooxmlElement(tag('effectExtent'));
        for (const key of 'ltrb') flag(effect, key, 0);
        placement.children.splice(placement.children.indexOf(extent)+1, 0, effect);
      }
    }
    for (const [i, name] of wrapKeys.entries()) {
      if (patch[name] === undefined) continue;
      const unit = patch[name];
      const emu = Math.round(unit * 12700);
      if (!Number.isFinite(unit) || (effect ? !coord(emu) : unit < 0 || emu > 4294967295))
        throw new TypeError('Invalid DOCX drawing ' + field + ' in points');
      const key = 'ltrb'.charAt(i);
      if (effect) flag(effect, key, emu);
      else {
        const attr = 'dist' + key.toUpperCase();
        // A wrap-specific distance overrides the corresponding anchor value.
        flag(wrap && getOoxmlAttribute(wrap, '', attr) !== undefined ? wrap : placement, attr, emu);
      }
    }
  }
}

export function patchWordAnchorOptions(anchor: OoxmlXmlElement, command: Omit<WordCommand<'word.setImageProperties'>,'kind'>) {
  if (!isWordDrawingAnchor(anchor)) {
    if (anchor.name.localName === 'inline') patchWordDrawingWrap(anchor, command);
    return;
  }
  const wp = anchor.name.namespaceUri;
  const prefix = anchor.name.prefix;
  const name = (localName: string) => ooxmlName(prefix, localName, wp);
  if (command.behindText !== undefined) {
    if (typeof command.behindText !== 'boolean') throw new TypeError('Invalid DOCX drawing stacking plane');
    setOoxmlAttribute(anchor, ooxmlName('', 'behindDoc', ''), command.behindText ? '1' : '0');
  }
  for (const key of ['allowOverlap','layoutInCell'] as const) {
    const value = command[key];
    if (value === undefined) continue;
    if (typeof value !== 'boolean') throw new TypeError('Invalid DOCX anchor option ' + key);
    if (drawingAnchor(anchor)?.[key] !== value) setOoxmlAttribute(anchor, ooxmlName('', key, ''), value ? '1' : '0');
  }
  if (command.wrap !== undefined) {
    if (!wrapTypes.has(command.wrap)) throw new TypeError('Invalid DOCX drawing wrap type');
    type WrapElement = OoxmlXmlElement & { formerOutline?: OoxmlXmlElement; formerWrapSide?: string };
    const previous: WrapElement | undefined = childOoxmlElements(anchor, wp).find(node => wordAnchorWraps.has(node.name.localName));
    if (wordAnchorWraps.get(previous?.name.localName ?? '') !== command.wrap) {
      const wrap: WrapElement = drawingWrapElement(command.wrap, prefix, wp);
      if (previous) {
        // Modes such as top-and-bottom cannot serialize a polygon or a text side.
        // Keep them on this AST node only until the user switches back, so another
        // picture with the same drawing ID cannot inherit them.
        const previousOutline = childOoxmlElements(previous, wp, 'wrapPolygon')[0] ?? previous.formerOutline;
        const newOutline = childOoxmlElements(wrap, wp, 'wrapPolygon')[0];
        if (previousOutline && newOutline) wrap.children[wrap.children.indexOf(newOutline)] = previousOutline;
        else if (previousOutline) wrap.formerOutline = previousOutline;
        const side = getOoxmlAttribute(previous, '', 'wrapText') ?? previous.formerWrapSide;
        if (side && getOoxmlAttribute(wrap, '', 'wrapText') !== undefined) {
          setOoxmlAttribute(wrap, ooxmlName('', 'wrapText', ''), side);
        } else if (side) wrap.formerWrapSide = side;
        const distances = command.wrap === 'square' ? 'LTRB' : command.wrap === 'top-bottom' ? 'TB'
          : command.wrap === 'none' ? '' : 'LR';
        for (const axis of 'LTRB') {
          const field = 'dist' + axis;
          const value = getOoxmlAttribute(previous, '', field);
          if (value !== undefined) setOoxmlAttribute(distances.includes(axis) ? wrap : anchor, ooxmlName('', field, ''), value);
        }
        const effect = childOoxmlElements(previous, wp, 'effectExtent')[0];
        if (effect && ['square', 'top-bottom'].includes(command.wrap)) wrap.children.push(effect);
        else if (effect && !childOoxmlElements(anchor,wp,'effectExtent').length) {
          const extent = childOoxmlElements(anchor,wp,'extent')[0];
          if (extent) anchor.children.splice(anchor.children.indexOf(extent)+1, 0, effect);
        }
        anchor.children[anchor.children.indexOf(previous)] = wrap as OoxmlXmlNode;
      } else {
        const docPr = childOoxmlElements(anchor, wp, 'docPr')[0];
        if (!docPr) throw new Error('DOCX drawing anchor lacks document properties');
        anchor.children.splice(anchor.children.indexOf(docPr), 0, wrap as OoxmlXmlNode);
      }
    }
  }
  patchWordDrawingWrap(anchor, command);
  for (const [kind, field, referenceField, percentName] of [
    ['positionH', 'horizontalOffset', 'horizontalRelativeFrom', 'pctPosHOffset'],
    ['positionV', 'verticalOffset', 'verticalRelativeFrom', 'pctPosVOffset'],
  ] as const) {
    const reference = command[referenceField];
    const value = command[field];
    const horizontal = kind === 'positionH';
    const align = command[horizontal ? 'horizontalAlignment' : 'verticalAlignment'];
    if (value === undefined && reference === undefined && align === undefined) continue;
    if (align !== undefined && (value !== undefined ||
        ![horizontal ? 'left' : 'top', horizontal ? 'right' : 'bottom', 'center', 'inside', 'outside'].includes(align)))
      throw new TypeError('DOCX drawing axis requires an alignment or an offset, never both');
    const position = childOoxmlElements(anchor, wp, kind)[0];
    if (!position) throw new Error('DOCX drawing position is missing');
    if (reference !== undefined) {
      if (!relativePositions[kind].has(reference)) throw new TypeError('Invalid DOCX drawing position reference');
      setOoxmlAttribute(position, ooxmlName('', 'relativeFrom', ''), reference);
      setOoxmlAttribute(anchor, ooxmlName('', 'simplePos', ''), '0');
    }
    if (value === undefined && align === undefined) continue;
    const matches = childOoxmlElements(position).filter(node => node.name.namespaceUri === wp
      ? ['posOffset', 'align'].includes(node.name.localName)
      : node.name.namespaceUri === OOXML_NAMESPACE.word2010Drawing && node.name.localName === percentName);
    if (matches.length > 1) throw new Error('Ambiguous DOCX drawing position');
    const child = ooxmlElement(name(align === undefined ? 'posOffset' : 'align'), [],
      [{ kind: 'text', value: value === undefined ? String(align) : String(pointsToSignedEmu(value)) }]);
    if (matches.length) position.children[position.children.indexOf(itemAt(matches, 0))] = child;
    else position.children.push(child);
    setOoxmlAttribute(anchor, ooxmlName('', 'simplePos', ''), '0');
  }
}

export function moveWordPictureAnchor(context: WordAstContext, command: WordCommand<'word.moveImageAnchor'>) {
  const anchor = requireWordDrawing(context, command.drawingId, 'blip');
  if (!isWordDrawingAnchor(anchor) || !wordPicturePart(anchor)) throw new Error('DOCX picture is not a floating DrawingML picture');
  if (drawingAnchor(anchor).locked) throw new Error('DOCX picture anchor is locked');
  if (typeof command.paragraphId !== 'string') throw new TypeError('A DOCX picture anchor requires a destination paragraph');
  const source = findAncestor(context.body, anchor, element => isWord(element, 'p'));
  const destination = requireParagraph(context, command.paragraphId);
  if (!source || !findParent(context.body, destination)) throw new Error('DOCX picture anchor must stay in the body story');
  if (source === destination) return;
  let drawing = findParent(source, anchor);
  let run = drawing && findParent(source, drawing);
  if (!drawing || !run || !isWord(drawing, 'drawing')) throw new Error('DOCX picture anchor is outside a drawing run');
  // The fallback picture belongs to the same object and moves with its
  // selected branch. Do not pick up arbitrary siblings from another choice.
  if(run.name.namespaceUri===OOXML_NAMESPACE.markupCompatibility && run.name.localName==='Choice'){
    const alternate=findParent(source,run);
    const branches=alternate && childOoxmlElements(alternate);
    if(!alternate || alternate.name.namespaceUri!==OOXML_NAMESPACE.markupCompatibility ||
       alternate.name.localName!=='AlternateContent' || !branches || !branches.every(branch=>{
         const children=childOoxmlElements(branch);
         return branch.name.namespaceUri===OOXML_NAMESPACE.markupCompatibility &&
           ['Choice','Fallback'].includes(branch.name.localName) && children.length===1 &&
           (isWord(itemAt(children, 0),'drawing')||isWord(itemAt(children, 0),'pict'));
       }))throw new Error('Cannot move a compound DOCX picture alternative');
    drawing=alternate;
    run=findParent(source,drawing);
  }
  if (!run || !isWord(run, 'r')) throw new Error('DOCX picture anchor is outside a drawing run');
  forgetPlacementEdit(anchor);
  const offset = validatedTextOffset(command.offset ?? 0, wordVisibleTextLength(destination), 'offset');
  const { before, after } = splitWordChildrenAtOffset(context, destination.children, offset);
  const properties = directWordChild(run, 'rPr');
  const moved = cloneWordElement(run, [...(properties ? [cloneOoxmlNode(properties)] : []), drawing]);
  // An authored run may inherit prefixes from its old paragraph or enclosing run.
  // Read the qualified names before moving it into a different namespace scope.
  const ensurePrefixes = (node: OoxmlXmlElement) => {
    for (const name of [node.name, ...node.attributes.map(item => item.name)]) {
      if (name.prefix && name.namespaceUri && !['xml', 'xmlns'].includes(name.prefix)) {
        if (getOoxmlAttribute(moved, OOXML_NAMESPACE.xmlns, name.prefix) === undefined
          && getOoxmlAttribute(context.root, OOXML_NAMESPACE.xmlns, name.prefix) !== name.namespaceUri) {
          ensureNamespace(moved, name.prefix, name.namespaceUri);
        }
      }
    }
  };
  ensurePrefixes(moved);
  visit(moved, ensurePrefixes);
  const container = findParent(source, run);
  if (container && isWord(container, 'hyperlink')) {
    destination.children = [...before, cloneWordElement(container, [moved]), ...after];
  } else {
    destination.children = [...before, moved, ...after];
  }
  removeNode(run, drawing);
  if (!childOoxmlElements(run).some(child => !isWord(child, 'rPr'))) removeNode(source, run);
  if (container && isWord(container, 'hyperlink') && !childOoxmlElements(container).length) removeNode(source, container);
}

export function shiftWordPictureLayer(context: WordAstContext, command: WordCommand<'word.shiftImageLayer'>) {
  if (!['forward', 'backward'].includes(command.direction)) throw new TypeError('Invalid DOCX drawing layer direction');
  if (command.peerIds !== undefined && (!isList(command.peerIds) || command.peerIds.length > 10_000
      || command.peerIds.some(id => typeof id !== 'string'))) throw new TypeError('Invalid DOCX drawing layer peers');
  const target = requireWordDrawing(context, command.drawingId, 'blip');
  if (!isWordDrawingAnchor(target) || !wordPicturePart(target)) throw new Error('DOCX picture is not floating');
  const behindText = drawingAnchor(target).behindText;
  const candidates = descendantElementsByLocalName(context.body, 'anchor').filter(isWordDrawingAnchor)
    .map((node, index) => ({ node, index, anchor: drawingAnchor(node),
      id: getOoxmlAttribute(childOoxmlElements(node, node.name.namespaceUri, 'docPr')[0], '', 'id') }))
    .filter(item => item.anchor.behindText === behindText)
    .sort((a, b) => a.anchor.relativeHeight - b.anchor.relativeHeight || a.index - b.index);
  const peerIds = command.peerIds && new Set(command.peerIds);
  const peers = candidates.filter(item => item.node === target || !peerIds || item.id!==undefined && peerIds.has(item.id));
  const position = peers.findIndex(item => item.node === target);
  const adjacent = peers[position + (command.direction === 'forward' ? 1 : -1)];
  if (!adjacent) return;
  const setLayer = (item: { node: OoxmlXmlElement }, value: number|string) => setOoxmlAttribute(item.node, ooxmlName('', 'relativeHeight', ''), String(value));
  const selected = itemAt(peers, position);
  if (adjacent.anchor.relativeHeight !== selected.anchor.relativeHeight) {
    setLayer(adjacent, selected.anchor.relativeHeight);
    setLayer(selected, adjacent.anchor.relativeHeight);
    return;
  }
  const first = candidates.indexOf(selected);
  const second = candidates.indexOf(adjacent);
  [candidates[first], candidates[second]] = [itemAt(candidates, second), itemAt(candidates, first)];
  for (const [index, item] of candidates.entries()) setLayer(item, index);
}

export function reorderWordDrawingLayer(context: WordAstContext, anchor: OoxmlXmlElement, command: Omit<WordCommand<'word.setImageProperties'>,'kind'>) {
  if (typeof command.layerTarget !== 'string' || command.layerTarget === command.drawingId
    || !command.layerPosition || !['above', 'below'].includes(command.layerPosition)) throw new TypeError('Invalid DOCX drawing layer drop');
  if (!isWordDrawingAnchor(anchor)) throw new Error('Only floating DOCX drawings have a stacking order');
  const origin = drawingAnchor(anchor);
  if (origin.locked) throw new Error('DOCX drawing anchor is locked');
  const nodes = descendantElementsByLocalName(context.body, 'anchor').filter(isWordDrawingAnchor)
    .map((node, order) => ({ node, order, anchor: drawingAnchor(node),
      id: getOoxmlAttribute(childOoxmlElements(node, node.name.namespaceUri, 'docPr')[0], '', 'id') }))
    .filter(item => item.anchor.behindText === origin.behindText)
    .sort((a, b) => a.anchor.relativeHeight - b.anchor.relativeHeight || a.order - b.order);
  const moved = nodes.find(item => item.node === anchor);
  const reordered = nodes.filter(item => item !== moved);
  const target = reordered.findIndex(item => item.id === command.layerTarget);
  if (!moved || target < 0) throw new Error('DOCX layer target must share the drawing stacking plane');
  reordered.splice(target + (command.layerPosition === 'above' ? 1 : 0), 0, moved);
  if (reordered.every((item, index) => item === nodes[index])) return;
  const original = nodes.map(item => item.anchor.relativeHeight);
  const unique = new Set(original).size === original.length;
  for (const [index, item] of reordered.entries()) {
    const height = unique ? original[index] : index;
    if (height !== item.anchor.relativeHeight) setOoxmlAttribute(item.node, ooxmlName('', 'relativeHeight', ''), String(height));
  }
}
