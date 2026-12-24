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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import {
  getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/xmlAst';
import type { PptxAuxiliaryPaperEdit, PptxPaperBounds } from '../ast/auxiliaryPaper.js';
import { scalePaperCoordinate } from '../ast/auxiliaryPaper.js';
import { parsePptxCoordinate } from '../presentation/coordinates.js';
import { directShapeIdentity, elementChildren, firstChildInNamespace, insertBeforeNamedChildren, requiredShape, root } from '../presentation/editorXmlSupport.js';
import { inspectPptxPackage } from '../presentation/package.js';

type Profile = ReturnType<typeof inspectPptxPackage>['profile'];
type PaperResize = Extract<PptxAuxiliaryPaperEdit, { kind: 'resize' }>;
type PaperPlaceholder = Extract<PptxAuxiliaryPaperEdit, { kind: 'placeholder' }>;
type XmlNode = { name: { localName: string; namespaceUri: string } };
type RelatedPart = { partPath: string };
type NotesRelationship = { type: string; targetMode: string; resolvedTarget: string };
const topLevelDrawings = new Set(['sp', 'pic', 'graphicFrame', 'grpSp', 'cxnSp']);
const shapePropertySiblings = ['prstGeom', 'custGeom', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill',
  'grpFill', 'ln', 'effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst'];

export function writePptxAuxiliaryPaper(entries: Map<string, Uint8Array>, edits: readonly PptxAuxiliaryPaperEdit[]): void {
  if (!edits.length) return;
  const { profile, parts } = inspectPptxPackage(entries);
  const notesParts = new Set<string>(parts.slides.flatMap((slide: { relationships: readonly NotesRelationship[] }) => slide.relationships
    .filter(relation => relation.type === `${profile.documentRelationships}/notesSlide` && relation.targetMode === 'Internal')
    .map(relation => relation.resolvedTarget)));
  const canvases = [...parts.notesMasters.map((master: RelatedPart) => master.partPath),
    ...parts.handoutMasters.map((master: RelatedPart) => master.partPath), ...notesParts];
  const documents = new Map<string, ReturnType<typeof parseOoxmlXml>>();
  const changed = new Set<string>();
  const load = (partPath: string) => {
    let document = documents.get(partPath);
    if (!document) {
      document = parseOoxmlXml(readArchiveText(entries, partPath), partPath);
      documents.set(partPath, document);
    }
    return document;
  };
  for (const edit of edits) {
    if (edit.kind === 'visibility') {
      const master = root(load(edit.partPath));
      if (edit.headerFooter) {
        let flags = firstChildInNamespace(master, 'hf', profile.presentationml);
        if (!flags) {
          flags = localElement(master, 'hf');
          insertBeforeNamedChildren(master, flags, ['notesStyle', 'extLst']);
        }
        setValue(flags, edit.headerFooter, edit.visible ? 1 : 0);
      } else {
        const identity = directShapeIdentity(requiredShape(master, edit.shapeId));
        if (!identity) throw new Error('Missing master placeholder identity: ' + edit.shapeId);
        setValue(identity, 'hidden', edit.visible ? 0 : 1);
      }
      changed.add(edit.partPath);
      continue;
    }
    if (edit.kind === 'placeholder') {
      movePlaceholder(root(load(edit.partPath)), edit, profile);
      changed.add(edit.partPath);
      continue;
    }
    const main = root(load(parts.presentation));
    setNotesSize(main, edit, profile);
    changed.add(parts.presentation);
    for (const partPath of canvases) {
      if (scaleCanvas(root(load(partPath)), edit, profile)) changed.add(partPath);
    }
  }
  for (const partPath of changed) writeArchiveText(entries, partPath, serializeOoxmlXml(load(partPath)));
}

function movePlaceholder(master: ReturnType<typeof root>, edit: PaperPlaceholder, profile: Profile): void {
  const pml = profile.presentationml;
  const shape = requiredShape(master, edit.shapeId);
  const nonVisual = elementChildren(shape, undefined).find((node: XmlNode) => node.name.namespaceUri === pml
    && ['nvSpPr', 'nvPicPr', 'nvGraphicFramePr'].includes(node.name.localName));
  const placeholder = firstChildInNamespace(firstChildInNamespace(nonVisual, 'nvPr', pml), 'ph', pml);
  if (!placeholder) throw new Error('PPTX design placeholder was not found: ' + edit.shapeId);
  if (edit.type) setValue(placeholder, 'type', edit.type);
  if (!edit.bounds) return;
  const graphicalFrame = shape.name.localName === 'graphicFrame';
  const props = graphicalFrame ? shape : firstChildInNamespace(shape, 'spPr', pml);
  if (!props) throw new Error('PPTX placeholder has no shape properties: ' + edit.shapeId);
  const namespace = graphicalFrame ? pml : profile.drawingml;
  let transform = firstChildInNamespace(props, 'xfrm', namespace);
  if (!transform) {
    transform = graphicalFrame ? localElement(props, 'xfrm') : drawingElement('xfrm', profile);
    insertBeforeNamedChildren(props, transform, graphicalFrame ? ['graphic'] : shapePropertySiblings);
  }
  writeBounds(transform, edit.bounds, profile);
}

function writeBounds(transform: ReturnType<typeof root>, bounds: PptxPaperBounds, profile: Profile): void {
  const dml = profile.drawingml;
  for (const [name, properties] of [
    ['off', { x: bounds.x, y: bounds.y }], ['ext', { cx: bounds.width, cy: bounds.height }],
  ] as const) {
    let node = firstChildInNamespace(transform, name, dml);
    if (!node) {
      node = drawingElement(name, profile);
      insertBeforeNamedChildren(transform, node, name === 'off' ? ['ext', 'chOff', 'chExt'] : ['chOff', 'chExt']);
    }
    for (const [field, value] of Object.entries(properties)) setValue(node, field, value);
  }
}

function setNotesSize(main: ReturnType<typeof root>, edit: PaperResize, profile: Profile): void {
  let size = firstChildInNamespace(main, 'notesSz', profile.presentationml);
  if (!size) {
    size = localElement(main, 'notesSz');
    insertBeforeNamedChildren(main, size, ['smartTags', 'embeddedFontLst', 'custShowLst', 'photoAlbum',
      'custDataLst', 'kinsoku', 'defaultTextStyle', 'modifyVerifier', 'extLst']);
  }
  setValue(size, 'cx', edit.size.width);
  setValue(size, 'cy', edit.size.height);
}

function scaleCanvas(paper: ReturnType<typeof root>, edit: PaperResize, profile: Profile): boolean {
  const { presentationml: pml, drawingml: dml } = profile;
  const tree = firstChildInNamespace(firstChildInNamespace(paper, 'cSld', pml), 'spTree', pml);
  let changed = false;
  for (const shape of paperDrawings(tree, pml)) {
    const local = shape.name.localName;
    const transform = local === 'graphicFrame' ? firstChildInNamespace(shape, 'xfrm', pml)
      : firstChildInNamespace(firstChildInNamespace(shape, local === 'grpSp' ? 'grpSpPr' : 'spPr', pml), 'xfrm', dml);
    for (const [name, x, y] of [['off', 'x', 'y'], ['ext', 'cx', 'cy']] as const) {
      const node = firstChildInNamespace(transform, name, dml);
      if (!node) continue;
      for (const [field, axis] of [[x, 'width'], [y, 'height']] as const) {
        const source = getOoxmlAttribute(node, '', field);
        const coordinate = parsePptxCoordinate(source);
        if (coordinate === undefined) continue;
        const target = scalePaperCoordinate(coordinate, axis, edit);
        if (target === coordinate) continue;
        setValue(node, field, target);
        changed = true;
      }
    }
  }
  return changed;
}

function paperDrawings(tree: OoxmlXmlElement | undefined, presentationml: string): ReturnType<typeof elementChildren> {
  return elementChildren(tree, undefined).flatMap(node => {
    if (node.name.namespaceUri === OOXML_NAMESPACE.markupCompatibility) return paperDrawings(node, presentationml);
    return node.name.namespaceUri === presentationml && topLevelDrawings.has(node.name.localName) ? [node] : [];
  });
}

function localElement(parent: ReturnType<typeof root>, name: string) {
  return ooxmlElement(ooxmlName(parent.name.prefix, name, parent.name.namespaceUri));
}

function drawingElement(name: string, profile: Profile) {
  const element = ooxmlElement(ooxmlName('a', name, profile.drawingml));
  setOoxmlAttribute(element, ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), profile.drawingml);
  return element;
}

function setValue(node: ReturnType<typeof root>, field: string, value: string | number): void {
  setOoxmlAttribute(node, ooxmlName('', field, ''), String(value));
}

type FramePlane = { partPath: string; elements: readonly { id: string; bounds?: PptxPaperBounds; transformExplicit?: boolean }[] };

// Use final AST frames, never replay a resize against edited XML. A later edit,
// a second resize or an inherited placeholder must not apply the ratio twice.
export function writePptxSlideFrames(entries: Map<string,Uint8Array>,
  deck: { masters: readonly FramePlane[]; layouts: readonly FramePlane[]; slides: readonly FramePlane[] }) {
  const { profile } = inspectPptxPackage(entries);
  const { presentationml:pml, drawingml:dml } = profile;
  for (const plane of [...deck.masters,...deck.layouts,...deck.slides]) {
    const frames = new Map(plane.elements.filter(e => e.transformExplicit && e.bounds).map(e => [e.id,e.bounds]));
    if (!frames.size) continue;
    const document = parseOoxmlXml(readArchiveText(entries,plane.partPath),plane.partPath);
    const tree = firstChildInNamespace(firstChildInNamespace(root(document),'cSld',pml),'spTree',pml);
    let changed = false;
    for (const shape of paperDrawings(tree,pml)) {
      const ident = directShapeIdentity(shape);
      const id = ident && getOoxmlAttribute(ident,'','id');
      const frame = id && frames.get(id);
      if (!frame) continue;
      const local = shape.name.localName;
      const transform = local === 'graphicFrame' ? firstChildInNamespace(shape,'xfrm',pml)
        : firstChildInNamespace(firstChildInNamespace(shape,local === 'grpSp' ? 'grpSpPr' : 'spPr',pml),'xfrm',dml);
      if (!transform) continue;
      for (const [name,fields] of [['off',{x:frame.x,y:frame.y}],['ext',{cx:frame.width,cy:frame.height}]] as const) {
        const node = firstChildInNamespace(transform,name,dml);
        if (!node) continue;
        for (const [key,value] of Object.entries(fields)) {
          if (parsePptxCoordinate(getOoxmlAttribute(node,'',key)) === value) continue;
          setValue(node,key,value);
          changed = true;
        }
      }
    }
    if (changed) writeArchiveText(entries,plane.partPath,serializeOoxmlXml(document));
  }
}
