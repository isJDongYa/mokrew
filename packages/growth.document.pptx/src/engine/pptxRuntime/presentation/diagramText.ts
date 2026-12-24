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
import { cloneOoxmlNode, ooxmlElement, ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import { drawingNamespace } from './diagramParts.js';
import { allDescendants, attribute, elementChildren as readChildren, elementText, firstChild } from './editorXmlSupport.js';

type Named = { name: ReturnType<typeof ooxmlName> };
type Xml = OoxmlXmlElement;
type Model = { id?: string; association?: string; point: Xml; type: string; text: string };
const elementChildren = (node: Xml | undefined, key?: string): Xml[] => readChildren(node, key);

export function diagramText(body: Xml | undefined) {
  return elementChildren(body, 'p').map(paragraph => elementChildren(paragraph).map(node =>
    node.name.localName === 'br' ? '\n' : ['r', 'fld'].includes(node.name.localName) ? elementText(firstChild(node, 't')) : '').join('')).join('\n');
}

export function cachedShapes(part: Xml | undefined): Xml[] {
  return allDescendants(firstChild(part, 'spTree')).filter((node: Xml) => node.name.namespaceUri === drawingNamespace && node.name.localName === 'sp');
}

// The data model owns content. Keep the layout engine's paragraph defaults, font size
// and spacing when substituting semantic paragraphs in a stale presentation cache.
function inheritProperties(target: Xml, source: Xml | undefined, key: string) {
  const base = firstChild(source, key);
  if (!base) return;
  const direct = firstChild(target, key);
  const merged: Xml = cloneOoxmlNode(base);
  if (!direct) {
    target.children.unshift(merged);
    return;
  }
  const matches = (a: Named, b: Named) => a.name.namespaceUri === b.name.namespaceUri && a.name.localName === b.name.localName;
  for (const property of direct.attributes) {
    const index = merged.attributes.findIndex(item => matches(item, property));
    if (index < 0) merged.attributes.push(property);
    else merged.attributes[index] = property;
  }
  // Only inherit cached child properties wholesale if no explicit semantic children
  // exist. DrawingML run fills, bullets and spacing are ordered, exclusive choices.
  if (elementChildren(direct).length) merged.children = direct.children;
  target.children[target.children.indexOf(direct)] = merged;
}

function reconcileParagraphs(body: Xml, source: Xml) {
  const previous = elementChildren(body, 'p');
  const paragraphs = elementChildren(source, 'p').map((item, index) => {
    const paragraph = cloneOoxmlNode(item);
    const prior = previous[Math.min(index, previous.length - 1)];
    inheritProperties(paragraph, prior, 'pPr');
    const runs = elementChildren(prior, 'r');
    elementChildren(paragraph, 'r').forEach((run, i) => inheritProperties(run, runs[Math.min(i, runs.length - 1)], 'rPr'));
    return paragraph;
  });
  if (paragraphs.length) body.children = [...body.children.filter(node => node.kind !== 'element' || !previous.includes(node)), ...paragraphs];
}

function applyFontReference(body: Xml, style: Xml | undefined) {
  const ref = firstChild(style, 'fontRef');
  const paint = elementChildren(ref).find(node =>
    ['schemeClr','srgbClr','scrgbClr','prstClr','sysClr','hslClr'].includes(node.name.localName));
  if (!ref || !paint || attribute(paint, 'val') === 'phClr') return;
  const a = (name: string): Xml => ooxmlElement(ooxmlName(ref.name.prefix, name, ref.name.namespaceUri), [], []);
  let list = firstChild(body, 'lstStyle');
  if (!list) {
    list = a('lstStyle');
    const properties = firstChild(body, 'bodyPr');
    body.children.splice(properties ? body.children.indexOf(properties) + 1 : 0, 0, list);
  }
  let defaults = firstChild(list, 'defPPr');
  if (!defaults) {
    defaults = a('defPPr');
    list.children.unshift(defaults);
  }
  let run = firstChild(defaults, 'defRPr');
  if (!run) {
    run = a('defRPr');
    const tail = firstChild(defaults, 'extLst');
    defaults.children.splice(tail ? defaults.children.indexOf(tail) : defaults.children.length, 0, run);
  }
  if (elementChildren(run).some(node => /Fill$/u.test(node.name.localName))) return;
  const fill = a('solidFill');
  fill.children.push(cloneOoxmlNode(paint));
  const line = firstChild(run, 'ln');
  run.children.splice(line ? run.children.indexOf(line) + 1 : 0, 0, fill);
}

// Never mutate diagramMarkup. Reading, rendering and splitting into ordinary shapes
// consume the same projection while untouched packages retain their exact cache.
export function resolveDiagramDrawing(records: Model[], cache: Xml, quickStyle?: Xml) {
  const drawing = cloneOoxmlNode(cache);
  const byId = new Map<string, Model | undefined>();
  for (const item of records) if (item.id) byId.set(item.id, byId.has(item.id) ? undefined : item);
  const styles = new Map(elementChildren(quickStyle,'styleLbl').map(item => [attribute(item, 'name'), firstChild(item, 'style')]));
  const conflicts: Readonly<{ nodeId: string | undefined; drawingId: string | undefined; cachedText: string }>[] = [];
  for (const shape of cachedShapes(drawing)) {
    const body = firstChild(shape, 'txBody');
    if (!body) continue;
    const view = byId.get(attribute(shape, 'modelId') ?? '');
    const semantic = view?.association ? byId.get(view.association) : view;
    if (view && semantic && ['node','asst'].includes(semantic.type)) {
      const source = firstChild(semantic.point, 't');
      if (source && firstChild(source,'p') && diagramText(body) !== semantic.text) {
        conflicts.push(Object.freeze({ nodeId: semantic.id, drawingId: view.id, cachedText: diagramText(body) }));
        reconcileParagraphs(body, source);
      }
    }
    const label = attribute(firstChild(view?.point, 'prSet'), 'presStyleLbl');
    const style = firstChild(shape, 'style');
    applyFontReference(body, firstChild(style, 'fontRef') ? style : styles.get(label));
  }
  return { drawing, conflicts: Object.freeze(conflicts) };
}
