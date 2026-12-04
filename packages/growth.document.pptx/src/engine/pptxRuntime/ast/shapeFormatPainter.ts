// @ts-nocheck
import { elementChildren, firstChild, insertBeforeNamedChildren, removeNode } from '../presentation/editorXmlSupport.js';

const drawingStyles = new Set(['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'ln',
  'effectLst', 'effectDag', 'scene3d', 'sp3d']);

export function prepareShapeFormat(source, target, profile, inheritNamespaces) {
  const properties = shape => firstChild(shape, 'spPr') ?? firstChild(shape, 'grpSpPr');
  const sourceProperties = properties(source);
  const targetProperties = properties(target);
  if (!sourceProperties || !targetProperties) throw new Error('PPTX format painting requires drawing objects with native shape properties');
  const group = targetProperties.name.localName === 'grpSpPr';
  const isStyle = ({ name }) => name.namespaceUri === profile.drawingml && drawingStyles.has(name.localName);
  const painted = elementChildren(sourceProperties).filter(node => isStyle(node)
    && (!group || !['ln', 'sp3d'].includes(node.name.localName)));
  const style = group ? undefined : firstChild(source, 'style');
  for (const item of painted) inheritNamespaces(item, [sourceProperties, source]);
  if (style) inheritNamespaces(style, [source]);
  return {
    nodes: style ? [...painted, style] : painted,
    apply() {
      targetProperties.children = targetProperties.children.filter(node => node.kind !== 'element' || !isStyle(node));
      for (const node of painted) insertBeforeNamedChildren(targetProperties, node, ['extLst']);
      const former = firstChild(target, 'style');
      if (former) removeNode(target, former);
      if (style) insertBeforeNamedChildren(target, style, ['txBody', 'extLst']);
    },
  };
}
