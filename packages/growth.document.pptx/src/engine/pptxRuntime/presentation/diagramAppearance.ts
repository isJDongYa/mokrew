// @ts-nocheck
import { processDiagramLayout } from '@mokrew/document/drawing/process-diagram';
import { ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { allDescendants, attribute, elementChildren, firstChild, insertBeforeNamedChildren, removeNode } from './editorXmlSupport.js';

const verticalProcess = 'urn:echoink:drawingml:layout/vertical-process/1';
const officeColors = 'urn:microsoft.com/office/officeart/2005/8/colors/';
const simpleStyle = 'urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1';
const drawingNamespace = 'http://schemas.microsoft.com/office/drawing/2008/diagram';
const accent = /^accent[1-6]$/u;
const coordinates = Object.freeze({
  w: 'h', h: 'w', ctrX: 'ctrY', ctrY: 'ctrX', l: 't', t: 'l', r: 'b', b: 'r',
  lMarg: 'tMarg', tMarg: 'lMarg', rMarg: 'bMarg', bMarg: 'rMarg',
});
const arrows = Object.freeze({ rightArrow: 'downArrow', downArrow: 'rightArrow', leftArrow: 'upArrow', upArrow: 'leftArrow' });
const logicalProperties = model => firstChild(elementChildren(firstChild(model, 'ptLst'), 'pt')
  .find(point => attribute(point, 'type') === 'doc'), 'prSet');
const put = (node, key, value) => {
  if (!node || attribute(node, key) === String(value)) return false;
  setOoxmlAttribute(node, ooxmlName('', key, ''), String(value));
  return true;
};
const plain = (key, value) => ({ name: ooxmlName('', key, ''), value: String(value) });
const cachedCards = drawing => elementChildren(firstChild(drawing, 'spTree'), 'sp')
  .filter(node => node.name.namespaceUri === drawingNamespace);

export function diagramAppearance(model, drawing, layout, colors, quickStyle) {
  const layoutId = attribute(layout, 'uniqueId');
  const source = logicalProperties(model);
  const palette = attribute(source, 'csCatId');
  const mode = layoutId === processDiagramLayout ? 'horizontal' : layoutId === verticalProcess ? 'vertical' : undefined;
  return Object.freeze({
    ...(mode && drawing ? { layout: mode } : {}),
    ...(source && drawing && colors && accent.test(palette ?? '') ? { palette, reset: !!quickStyle } : {}),
  });
}

function transposeFrame(frame, viewport) {
  const offset = firstChild(frame, 'off'), extent = firstChild(frame, 'ext');
  if (!offset || !extent) return;
  const x = Number(attribute(offset, 'x')), y = Number(attribute(offset, 'y'));
  const width = Number(attribute(extent, 'cx')), height = Number(attribute(extent, 'cy'));
  if (![x, y, width, height].every(Number.isFinite)) return;
  put(offset, 'x', Math.round(viewport.x + (y - viewport.y) * viewport.width / viewport.height));
  put(offset, 'y', Math.round(viewport.y + (x - viewport.x) * viewport.height / viewport.width));
  put(extent, 'cx', Math.max(1, Math.round(height * viewport.width / viewport.height)));
  put(extent, 'cy', Math.max(1, Math.round(width * viewport.height / viewport.width)));
}

function ensureViewport(drawing, size, profile) {
  const tree = firstChild(drawing, 'spTree');
  let properties = firstChild(tree, 'grpSpPr');
  if (!properties) {
    properties = ooxmlElement(ooxmlName('dsp', 'grpSpPr', drawingNamespace));
    insertBeforeNamedChildren(tree, properties, ['sp', 'grpSp', 'cxnSp', 'extLst']);
  }
  if (firstChild(properties, 'xfrm')) return;
  const a = (name, attributes = [], children = []) => ooxmlElement(ooxmlName('a', name, profile.drawingml), attributes, children);
  const offset = [plain('x', size.x), plain('y', size.y)], extent = [plain('cx', size.width), plain('cy', size.height)];
  properties.children.unshift(a('xfrm', [], [a('off', offset), a('ext', extent), a('chOff', offset), a('chExt', extent)]));
}

function changeLayout(model, drawing, layout, viewport, profile, value) {
  const current = diagramAppearance(model, drawing, layout).layout;
  if (!current || !viewport?.width || !viewport.height || !['horizontal', 'vertical'].includes(value)) {
    throw new Error('This SmartArt layout cannot change its process orientation');
  }
  if (current === value) return [];
  const logical = logicalProperties(model);
  const vertical = value === 'vertical';
  const id = vertical ? verticalProcess : processDiagramLayout;
  put(layout, 'uniqueId', id);
  put(firstChild(layout, 'title'), 'val', vertical ? 'Vertical process' : 'Horizontal process');
  put(logical, 'loTypeId', id);
  for (const item of allDescendants(layout)) {
    const kind = item.name.localName;
    if (kind === 'constr' || kind === 'rule') {
      for (const field of ['type', 'refType']) {
        const entry = attribute(item, field);
        if (coordinates[entry]) put(item, field, coordinates[entry]);
      }
    }
    if (kind === 'shape' && arrows[attribute(item, 'type')]) put(item, 'type', arrows[attribute(item, 'type')]);
    if (kind !== 'alg' || attribute(item, 'type') !== 'lin') continue;
    let direction = elementChildren(item, 'param').find(parameter => attribute(parameter, 'type') === 'linDir');
    const reversed = ['fromR', 'fromB'].includes(attribute(direction, 'val'));
    if (!direction) {
      direction = ooxmlElement(ooxmlName('dgm', 'param', item.name.namespaceUri), [plain('type', 'linDir')]);
      item.children.push(direction);
    }
    put(direction, 'val', vertical ? reversed ? 'fromB' : 'fromT' : reversed ? 'fromR' : 'fromL');
  }
  for (const card of cachedCards(drawing)) {
    const paint = firstChild(card, 'spPr');
    transposeFrame(firstChild(paint, 'xfrm'), viewport);
    transposeFrame(firstChild(card, 'txXfrm'), viewport);
    const geometry = firstChild(paint, 'prstGeom');
    const type = attribute(geometry, 'prst');
    if (arrows[type]) put(geometry, 'prst', arrows[type]);
  }
  ensureViewport(drawing, viewport, profile);
  return ['data', 'drawing', 'layout'];
}

function changePalette(model, drawing, colors, value) {
  const properties = logicalProperties(model);
  const current = attribute(properties, 'csCatId');
  if (!accent.test(String(current)) || !accent.test(String(value)) || !colors) throw new Error('This SmartArt source has no editable accent palette');
  if (current === value) return false;
  let changedPaint = 0;
  for (const item of [...allDescendants(drawing), ...allDescendants(colors)]) {
    if (item.name.localName === 'schemeClr' && attribute(item, 'val') === current) changedPaint += Number(put(item, 'val', value));
  }
  if (!changedPaint) throw new Error('SmartArt palette has no native scheme colors');
  const colorId = officeColors + value + '_2';
  put(properties, 'csCatId', value);
  put(properties, 'csTypeId', colorId);
  put(colors, 'uniqueId', colorId);
  put(firstChild(colors, 'title'), 'val', 'Accent ' + value.slice(-1));
  return true;
}

function resetStyle(model, drawing, colors, quickStyle, profile) {
  if (!quickStyle) throw new Error('This SmartArt source has no native style');
  const affected = new Set();
  const properties = logicalProperties(model);
  if (changePalette(model, drawing, colors, 'accent1')) for (const part of ['data', 'drawing', 'colors']) affected.add(part);
  const styleChanged = put(properties, 'qsTypeId', simpleStyle);
  const styleCategoryChanged = put(properties, 'qsCatId', 'simple');
  if (styleChanged || styleCategoryChanged) affected.add('data');
  const definitionChanged = put(quickStyle, 'uniqueId', simpleStyle);
  const titleChanged = put(firstChild(quickStyle, 'title'), 'val', 'Simple');
  if (definitionChanged || titleChanged) affected.add('quickStyle');
  for (const node of allDescendants(quickStyle)) {
    if (node.name.localName === 'effectRef' && put(node, 'idx', 0)) affected.add('quickStyle');
  }
  const a = (name, attrs = [], children = []) => ooxmlElement(ooxmlName('a', name, profile.drawingml), attrs, children);
  for (const card of cachedCards(drawing)) {
    const properties = firstChild(card, 'spPr');
    if (!properties) continue;
    for (const name of ['effectDag', 'scene3d', 'sp3d']) {
      const child = firstChild(properties, name);
      if (child) { removeNode(properties, child); affected.add('drawing') }
    }
    const effects = firstChild(properties, 'effectLst');
    if (effects && elementChildren(effects).length) { effects.children.length = 0; affected.add('drawing') }
    const outline = firstChild(properties, 'ln');
    const slot = firstChild(firstChild(outline, 'solidFill'), 'schemeClr');
    if (!firstChild(card, 'txBody') || !outline || (attribute(outline, 'w') === '25400' && attribute(slot, 'val') === 'lt1')) continue;
    const line = a('ln', [plain('w', 25_400), plain('cap', 'flat'), plain('cmpd', 'sng'), plain('algn', 'ctr')],
      [a('solidFill', [], [a('schemeClr', [plain('val', 'lt1')])])]);
    properties.children.splice(properties.children.indexOf(outline), 1, line);
    affected.add('drawing');
  }
  return [...affected];
}

export function editDiagramAppearance(parts, viewport, profile, command) {
  const { data, drawing, layout, quickStyle, colors } = parts;
  if (command.kind === 'presentation.setDiagramLayout') {
    return changeLayout(data, drawing, layout, viewport, profile, command.layout);
  }
  if (command.kind === 'presentation.setDiagramPalette') {
    return changePalette(data, drawing, colors, command.palette) ? ['data', 'drawing', 'colors'] : [];
  }
  return resetStyle(data, drawing, colors, quickStyle, profile);
}
