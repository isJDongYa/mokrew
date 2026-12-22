import type { OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { cloneOoxmlNode, ooxmlElement, ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import { drawingNamespace } from './diagramParts.js';
import { allDescendants, attribute, elementChildren as readChildren, elementText, firstChild } from './editorXmlSupport.js';

type Named = { name: ReturnType<typeof ooxmlName> };
type Xml = Named & { attributes: (Named & { value: string })[]; children: unknown[] };
type Model = { id: string; association?: string; point: Xml; type: string; text: string };
const elementChildren = (node: Xml | undefined, key?: string): Xml[] => readChildren(node as OoxmlXmlElement, key);

export function diagramText(body: Xml | undefined) {
  return elementChildren(body, 'p').map(paragraph => elementChildren(paragraph).map(node =>
    node.name.localName === 'br' ? '\n' : ['r', 'fld'].includes(node.name.localName) ? elementText(firstChild(node as OoxmlXmlElement, 't')) : '').join('')).join('\n');
}

export function cachedShapes(part: Xml | undefined): Xml[] {
  return allDescendants(firstChild(part as OoxmlXmlElement, 'spTree')).filter((node: Xml) => node.name.namespaceUri === drawingNamespace && node.name.localName === 'sp');
}

// The data model owns content. Keep the layout engine's paragraph defaults, font size
// and spacing when substituting semantic paragraphs in a stale presentation cache.
function inheritProperties(target: Xml, source: Xml | undefined, key: string) {
  const base = firstChild(source as OoxmlXmlElement, key);
  if (!base) return;
  const direct = firstChild(target as OoxmlXmlElement, key);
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
  if (paragraphs.length) body.children = [...body.children.filter(node => !previous.includes(node as Xml)), ...paragraphs];
}

function applyFontReference(body: Xml, style: Xml | undefined) {
  const ref = firstChild(style as OoxmlXmlElement, 'fontRef');
  const paint = elementChildren(ref).find(node =>
    ['schemeClr','srgbClr','scrgbClr','prstClr','sysClr','hslClr'].includes(node.name.localName));
  if (!paint || attribute(paint as OoxmlXmlElement, 'val') === 'phClr') return;
  const a = (name: string): Xml => ooxmlElement(ooxmlName(ref!.name.prefix, name, ref!.name.namespaceUri), [], []);
  let list = firstChild(body as OoxmlXmlElement, 'lstStyle');
  if (!list) {
    list = a('lstStyle') as OoxmlXmlElement;
    body.children.splice(body.children.indexOf(firstChild(body as OoxmlXmlElement, 'bodyPr')) + 1, 0, list);
  }
  let defaults = firstChild(list, 'defPPr');
  if (!defaults) {
    defaults = a('defPPr') as OoxmlXmlElement;
    list.children.unshift(defaults);
  }
  let run = firstChild(defaults, 'defRPr');
  if (!run) {
    run = a('defRPr') as OoxmlXmlElement;
    const tail = firstChild(defaults, 'extLst');
    defaults.children.splice(tail ? defaults.children.indexOf(tail) : defaults.children.length, 0, run);
  }
  if (elementChildren(run).some(node => /Fill$/u.test(node.name.localName))) return;
  const fill = a('solidFill');
  fill.children.push(cloneOoxmlNode(paint));
  const line = firstChild(run, 'ln');
  run.children.splice(line ? run.children.indexOf(line) + 1 : 0, 0, fill as OoxmlXmlNode);
}

// Never mutate diagramMarkup. Reading, rendering and splitting into ordinary shapes
// consume the same projection while untouched packages retain their exact cache.
export function resolveDiagramDrawing(records: Model[], cache: Xml, quickStyle?: Xml) {
  const drawing = cloneOoxmlNode(cache);
  const byId = new Map<string, Model | undefined>();
  for (const item of records) if (item.id) byId.set(item.id, byId.has(item.id) ? undefined : item);
  const styles = new Map(elementChildren(quickStyle,'styleLbl').map(item => [attribute(item as OoxmlXmlElement, 'name'), firstChild(item as OoxmlXmlElement, 'style')]));
  const conflicts = [];
  for (const shape of cachedShapes(drawing)) {
    const body = firstChild(shape as OoxmlXmlElement, 'txBody');
    if (!body) continue;
    const view = byId.get(attribute(shape as OoxmlXmlElement, 'modelId')!);
    const semantic = view?.association ? byId.get(view.association) : view;
    if (view && semantic && ['node','asst'].includes(semantic.type)) {
      const source = firstChild(semantic.point as OoxmlXmlElement, 't');
      if (firstChild(source,'p') && diagramText(body) !== semantic.text) {
        conflicts.push(Object.freeze({ nodeId: semantic.id, drawingId: view.id, cachedText: diagramText(body) }));
        reconcileParagraphs(body, source!);
      }
    }
    const label = attribute(firstChild(view?.point as OoxmlXmlElement, 'prSet'), 'presStyleLbl');
    const style = firstChild(shape as OoxmlXmlElement, 'style');
    applyFontReference(body, firstChild(style, 'fontRef') ? style : styles.get(label));
  }
  return { drawing, conflicts: Object.freeze(conflicts) };
}
