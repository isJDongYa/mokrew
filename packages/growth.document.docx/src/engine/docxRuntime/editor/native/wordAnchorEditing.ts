// @ts-nocheck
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

export function patchWordAnchorOptions(anchor, command) {
  if (!isWordDrawingAnchor(anchor)) return;
  const wp = anchor.name.namespaceUri;
  const prefix = anchor.name.prefix;
  const name = localName => ooxmlName(prefix, localName, wp);
  if (command.behindText !== undefined) {
    if (typeof command.behindText !== 'boolean') throw new TypeError('Invalid DOCX drawing stacking plane');
    setOoxmlAttribute(anchor, ooxmlName('', 'behindDoc', ''), command.behindText ? '1' : '0');
  }
  if (command.wrap !== undefined) {
    if (!wrapTypes.has(command.wrap)) throw new TypeError('Invalid DOCX drawing wrap type');
    const previous = childOoxmlElements(anchor, wp).find(node => wordAnchorWraps.has(node.name.localName));
    if (wordAnchorWraps.get(previous?.name.localName) !== command.wrap) {
      const wrap = drawingWrapElement(command.wrap, prefix, wp);
      if (previous) {
        const previousOutline = childOoxmlElements(previous, wp, 'wrapPolygon')[0];
        const newOutline = childOoxmlElements(wrap, wp, 'wrapPolygon')[0];
        if (previousOutline && newOutline) wrap.children[wrap.children.indexOf(newOutline)] = previousOutline;
        const side = getOoxmlAttribute(previous, '', 'wrapText');
        if (side && getOoxmlAttribute(wrap, '', 'wrapText') !== undefined) {
          setOoxmlAttribute(wrap, ooxmlName('', 'wrapText', ''), side);
        }
        const distances = command.wrap === 'square' ? 'LTRB' : command.wrap === 'top-bottom' ? 'TB'
          : command.wrap === 'none' ? '' : 'LR';
        for (const axis of 'LTRB') {
          const field = 'dist' + axis;
          const value = getOoxmlAttribute(previous, '', field);
          if (value !== undefined) setOoxmlAttribute(distances.includes(axis) ? wrap : anchor, ooxmlName('', field, ''), value);
        }
        const effect = childOoxmlElements(previous, wp, 'effectExtent')[0];
        if (effect && ['square', 'top-bottom'].includes(command.wrap)) wrap.children.push(effect);
        anchor.children[anchor.children.indexOf(previous)] = wrap;
      } else {
        const docPr = childOoxmlElements(anchor, wp, 'docPr')[0];
        if (!docPr) throw new Error('DOCX drawing anchor lacks document properties');
        anchor.children.splice(anchor.children.indexOf(docPr), 0, wrap);
      }
    }
  }
  for (const [kind, field, percentName] of [
    ['positionH', 'horizontalOffset', 'pctPosHOffset'], ['positionV', 'verticalOffset', 'pctPosVOffset'],
  ]) {
    if (command[field] === undefined) continue;
    const position = childOoxmlElements(anchor, wp, kind)[0];
    if (!position) throw new Error('DOCX drawing position is missing');
    const previous = childOoxmlElements(position).find(node => ['posOffset', 'align', percentName].includes(node.name.localName));
    const offset = ooxmlElement(name('posOffset'), [], [{ kind: 'text', value: String(pointsToSignedEmu(command[field])) }]);
    if (previous) position.children[position.children.indexOf(previous)] = offset;
    else position.children.push(offset);
  }
}

export function moveWordPictureAnchor(context, command) {
  const anchor = requireWordDrawing(context, command.drawingId, 'blip');
  if (!isWordDrawingAnchor(anchor) || !wordPicturePart(anchor)) throw new Error('DOCX picture is not a floating DrawingML picture');
  if (readWordDrawingAnchor(anchor).locked) throw new Error('DOCX picture anchor is locked');
  if (typeof command.paragraphId !== 'string') throw new TypeError('A DOCX picture anchor requires a destination paragraph');
  const source = findAncestor(context.body, anchor, element => isWord(element, 'p'));
  const destination = requireParagraph(context, command.paragraphId);
  if (!source || !findParent(context.body, destination)) throw new Error('DOCX picture anchor must stay in the body story');
  if (source === destination) return;
  const drawing = findParent(source, anchor);
  const run = drawing && findParent(source, drawing);
  if (!run || !isWord(run, 'r') || !isWord(drawing, 'drawing')) throw new Error('DOCX picture anchor is outside a drawing run');
  const offset = validatedTextOffset(command.offset ?? 0, wordVisibleTextLength(destination), 'offset');
  const { before, after } = splitWordChildrenAtOffset(context, destination.children, offset);
  const properties = directWordChild(run, 'rPr');
  const moved = cloneWordElement(run, [...(properties ? [cloneOoxmlNode(properties)] : []), drawing]);
  // An authored run may inherit prefixes from its old paragraph or enclosing run.
  // Read the qualified names before moving it into a different namespace scope.
  const ensurePrefixes = node => {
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

export function shiftWordPictureLayer(context, command) {
  if (!['forward', 'backward'].includes(command.direction)) throw new TypeError('Invalid DOCX drawing layer direction');
  if (command.peerIds !== undefined && (!Array.isArray(command.peerIds) || command.peerIds.length > 10_000
      || command.peerIds.some(id => typeof id !== 'string'))) throw new TypeError('Invalid DOCX drawing layer peers');
  const target = requireWordDrawing(context, command.drawingId, 'blip');
  if (!isWordDrawingAnchor(target) || !wordPicturePart(target)) throw new Error('DOCX picture is not floating');
  const behindText = readWordDrawingAnchor(target).behindText;
  const candidates = descendantElementsByLocalName(context.body, 'anchor').filter(isWordDrawingAnchor)
    .map((node, index) => ({ node, index, anchor: readWordDrawingAnchor(node),
      id: getOoxmlAttribute(childOoxmlElements(node, node.name.namespaceUri, 'docPr')[0], '', 'id') }))
    .filter(item => item.anchor.behindText === behindText)
    .sort((a, b) => a.anchor.relativeHeight - b.anchor.relativeHeight || a.index - b.index);
  const peerIds = command.peerIds && new Set(command.peerIds);
  const peers = candidates.filter(item => item.node === target || !peerIds || peerIds.has(item.id));
  const position = peers.findIndex(item => item.node === target);
  const adjacent = peers[position + (command.direction === 'forward' ? 1 : -1)];
  if (!adjacent) return;
  const setLayer = (item, value) => setOoxmlAttribute(item.node, ooxmlName('', 'relativeHeight', ''), String(value));
  const selected = peers[position];
  if (adjacent.anchor.relativeHeight !== selected.anchor.relativeHeight) {
    setLayer(adjacent, selected.anchor.relativeHeight);
    setLayer(selected, adjacent.anchor.relativeHeight);
    return;
  }
  const first = candidates.indexOf(selected);
  const second = candidates.indexOf(adjacent);
  [candidates[first], candidates[second]] = [candidates[second], candidates[first]];
  for (const [index, item] of candidates.entries()) setLayer(item, index);
}
