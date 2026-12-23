import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { cloneOoxmlNode, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { attribute, findParent, firstChild, firstDescendant, insertBeforeNamedChildren, requiredShape } from '../presentation/editorXmlSupport.js';

export function writePptxContentDrawing(tree: OoxmlXmlElement, drawing: OoxmlXmlElement, placeholder?: import('../ast/chartInsertion.js').PptxChartInsertion['placeholder']) {
  if (!placeholder) {
    insertBeforeNamedChildren(tree, drawing, ['extLst']);
    return;
  }
  const previous = requiredShape(tree, placeholder.id);
  const parent = findParent(tree, previous);
  const nv = firstDescendant(previous, 'nvPr');
  const ph = firstChild(nv, 'ph');
  const placed = firstDescendant(drawing, 'nvPr');
  if (!parent || previous.name.localName !== 'sp' || !ph || !placed) {
    throw new Error('The native PPTX content placeholder cannot be replaced: ' + placeholder.id);
  }
  placed.children.unshift(cloneOoxmlNode(ph));
  const oldProperties = firstDescendant(previous, 'cNvPr');
  const properties = firstDescendant(drawing, 'cNvPr')!;
  for (const value of oldProperties?.attributes ?? []) {
    const name = value.name;
    if (['title', 'descr', 'hidden'].includes(name.localName) && attribute(properties, name.localName) === undefined) {
      setOoxmlAttribute(properties, name, value.value);
    }
  }
  for (const child of oldProperties?.children ?? []) {
    if (child.kind === 'element' && !firstChild(properties, child.name.localName)) properties.children.push(cloneOoxmlNode(child));
  }
  const transform = firstChild(drawing, 'xfrm') ?? firstChild(firstChild(drawing, 'spPr'), 'xfrm');
  if (placeholder.rotation) setOoxmlAttribute(transform!, ooxmlName('', 'rot', ''), String(Math.round(placeholder.rotation * 60_000)));
  if (placeholder.flipHorizontal) setOoxmlAttribute(transform!, ooxmlName('', 'flipH', ''), '1');
  if (placeholder.flipVertical) setOoxmlAttribute(transform!, ooxmlName('', 'flipV', ''), '1');
  parent.children[parent.children.indexOf(previous)] = drawing;
}
