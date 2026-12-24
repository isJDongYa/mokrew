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
import { itemAt } from '@mokrew/contracts/field-values';
import type { PptxDiagramPartSlot } from '../ast/diagramCreation.js';
import type { PresentationEdit, PresentationNamespaces } from '../presentationTypes.js';
import type { OoxmlXmlAttribute, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { processDiagramLayout } from '@mokrew/document/drawing/process-diagram';
import { cloneOoxmlNode, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { allDescendants, attribute, elementChildren, firstChild, insertBeforeNamedChildren, removeNode } from './editorXmlSupport.js';

type Viewport = import('@mokrew/pptx-shared/drawing-frame').DrawingBounds;
const verticalProcess = 'urn:mokrew:drawingml:layout/vertical-process/1';
const officeColors = 'urn:microsoft.com/office/officeart/2005/8/colors/';
const simpleStyle = 'urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1';
const drawingNamespace = 'http://schemas.microsoft.com/office/drawing/2008/diagram';
const accent = /^accent[1-6]$/u;
const cycle = /^cycle[1-6]{2,6}$/u;
const paletteId = 'urn:mokrew:drawingml:palette/';
const styles = Object.freeze({
  flat: { id: simpleStyle, title: 'Simple', effect: 0 },
  soft: { id: 'urn:mokrew:drawingml:quickstyle/soft', title: 'Soft shadow', effect: 1, blur: 6, distance: 2, opacity: 28 },
  raised: { id: 'urn:mokrew:drawingml:quickstyle/raised', title: 'Raised', effect: 2, blur: 2, distance: 5, opacity: 45 },
});

function colorKey(properties: OoxmlXmlElement | undefined) {
  const id = attribute(properties,'csTypeId') ?? '';
  return id.startsWith(paletteId) ? id.slice(paletteId.length) : attribute(properties,'csCatId');
}
const schemes = (value: string) => cycle.test(value) ? value.slice(5).split('').map(number => 'accent' + number) : [value];
const coordinates = Object.freeze({
  w: 'h', h: 'w', ctrX: 'ctrY', ctrY: 'ctrX', l: 't', t: 'l', r: 'b', b: 'r',
  lMarg: 'tMarg', tMarg: 'lMarg', rMarg: 'bMarg', bMarg: 'rMarg',
});
const arrows = Object.freeze({ rightArrow: 'downArrow', downArrow: 'rightArrow', leftArrow: 'upArrow', upArrow: 'leftArrow' });
const logicalProperties = (model: OoxmlXmlElement) => firstChild(elementChildren(firstChild(model, 'ptLst'), 'pt')
  .find(point => attribute(point, 'type') === 'doc'), 'prSet');
const put = (node: OoxmlXmlElement | undefined, key: string, value: number | string) => {
  if (!node || attribute(node, key) === String(value)) return false;
  setOoxmlAttribute(node, ooxmlName('', key, ''), String(value));
  return true;
};
const plain = (key: string, value: string | number) => ({ name: ooxmlName('', key, ''), value: String(value) });
const cachedCards = (drawing: OoxmlXmlElement) => elementChildren(firstChild(drawing, 'spTree'), 'sp')
  .filter(node => node.name.namespaceUri === drawingNamespace);

function presentationRoot(model: OoxmlXmlElement) {
  const points = elementChildren(firstChild(model, 'ptLst'), 'pt');
  const doc = attribute(points.find(point => attribute(point, 'type') === 'doc'), 'modelId');
  const root = elementChildren(firstChild(model, 'cxnLst'), 'cxn').find(edge =>
    attribute(edge, 'type') === 'presOf' && attribute(edge, 'srcId') === doc);
  return root && firstChild(points.find(point => attribute(point, 'modelId') === attribute(root, 'destId')), 'prSet');
}

function processDirection(model: OoxmlXmlElement) {
  const vars = firstChild(presentationRoot(model), 'presLayoutVars');
  return attribute(firstChild(vars, 'dir'), 'val') === 'rev' ? 'rtl' : 'ltr';
}

// Mirror the card rectangle and the optional text rectangle independently.
// The glyphs and semantic order themselves must never be reflected.
export function reflectProcess(drawing: OoxmlXmlElement, viewport: Viewport) {
  for (const shape of cachedCards(drawing)) {
    const properties = firstChild(shape, 'spPr');
    for (const frame of [firstChild(properties, 'xfrm'), firstChild(shape, 'txXfrm')]) {
      if (!frame) continue;
      const offset = firstChild(frame, 'off');
      const x = Number(attribute(offset, 'x')), width = Number(attribute(firstChild(frame, 'ext'), 'cx'));
      if (!Number.isFinite(x) || !Number.isFinite(width)) throw new Error('Missing SmartArt process geometry');
      put(offset, 'x', Math.round(2 * viewport.x + viewport.width - x - width));
    }
    const geometry = firstChild(properties, 'prstGeom');
    const preset = attribute(geometry, 'prst');
    if (preset === 'rightArrow' || preset === 'leftArrow') put(geometry, 'prst', preset === 'rightArrow' ? 'leftArrow' : 'rightArrow');
  }
  return drawing;
}

export function logicalProcessDrawing(appearance: { direction?: string }, drawing: OoxmlXmlElement, viewport: Viewport) {
  return appearance.direction === 'rtl' ? reflectProcess(cloneOoxmlNode(drawing), viewport) : drawing;
}

function changeDirection(model: OoxmlXmlElement, drawing: OoxmlXmlElement, layout: OoxmlXmlElement, viewport: Viewport, direction: string, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>): PptxDiagramPartSlot[] {
  const root = presentationRoot(model);
  if (!root || attribute(layout, 'uniqueId') !== processDiagramLayout || !['rtl', 'ltr'].includes(direction))
    throw new Error('Select a horizontal SmartArt process before changing its direction');
  if (processDirection(model) === direction) return [];
  const d = (name: string) => ooxmlElement(ooxmlName(root.name.prefix, name, root.name.namespaceUri));
  let variables = firstChild(root, 'presLayoutVars');
  if (!variables) {
    variables = d('presLayoutVars');
    root.children.unshift(variables);
  }
  let variable = firstChild(variables, 'dir');
  if (!variable) {
    variable = d('dir');
    insertBeforeNamedChildren(variables, variable, ['hierBranch', 'animOne', 'animLvl', 'resizeHandles']);
  }
  const rtl = direction === 'rtl';
  put(variable, 'val', rtl ? 'rev' : 'norm');
  ensureViewport(drawing, viewport, profile);
  reflectProcess(drawing, viewport);
  // Office's built-in definition already has both branches. A generated linear
  // layout has no conditional and must keep its algorithm in step with the cache.
  const definition = allDescendants(firstChild(layout, 'layoutNode'));
  if (definition.some(node => node.name.localName === 'if' && attribute(node, 'arg') === 'dir')) return ['data', 'drawing'];
  for (const node of definition) {
    if (node.name.localName === 'param' && attribute(node, 'type') === 'linDir') put(node, 'val', rtl ? 'fromR' : 'fromL');
    if (node.name.localName === 'shape' && ['leftArrow', 'rightArrow'].includes(attribute(node, 'type') ?? ''))
      put(node, 'type', rtl ? 'leftArrow' : 'rightArrow');
  }
  return ['data', 'drawing', 'layout'];
}

export function diagramAppearance(model: OoxmlXmlElement, drawing?: OoxmlXmlElement, layout?: OoxmlXmlElement, colors?: OoxmlXmlElement, quickStyle?: OoxmlXmlElement) {
  const layoutId = attribute(layout, 'uniqueId');
  const source = logicalProperties(model);
  const palette = colorKey(source);
  const style = Object.keys(styles).find(key => styles[key as keyof typeof styles].id === attribute(source,'qsTypeId'));
  const mode = layoutId === processDiagramLayout ? 'horizontal' : layoutId === verticalProcess ? 'vertical' : undefined;
  return Object.freeze({
    ...(mode && drawing ? { layout: mode } : {}),
    ...(mode === 'horizontal' && drawing && presentationRoot(model) ? { direction: processDirection(model) } : {}),
    ...(mode === 'vertical' && drawing ? { reversed: processDirection(model) === 'rtl' } : {}),
    ...(source && drawing && quickStyle && style ? { quickStyle: style } : {}),
    ...(source && drawing && colors && palette && (accent.test(palette) || cycle.test(palette)) ? { palette, reset: !!quickStyle } : {}),
  });
}

function transposeFrame(frame: OoxmlXmlElement | undefined, viewport: Viewport) {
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

export function ensureViewport(drawing: OoxmlXmlElement | undefined, size: Viewport, profile: Pick<PresentationNamespaces, 'drawingml'>) {
  const tree = firstChild(drawing, 'spTree');
  if (!tree) throw new Error('Missing PPTX diagram drawing tree');
  let properties = firstChild(tree, 'grpSpPr');
  if (!properties) {
    properties = ooxmlElement(ooxmlName('dsp', 'grpSpPr', drawingNamespace));
    insertBeforeNamedChildren(tree, properties, ['sp', 'grpSp', 'cxnSp', 'extLst']);
  }
  if (firstChild(properties, 'xfrm')) return;
  const a = (name: string, attributes: OoxmlXmlAttribute[] = [], children: OoxmlXmlElement[] = []) => ooxmlElement(ooxmlName('a', name, profile.drawingml), attributes, children);
  const offset = [plain('x', size.x), plain('y', size.y)], extent = [plain('cx', size.width), plain('cy', size.height)];
  properties.children.unshift(a('xfrm', [], [a('off', offset), a('ext', extent), a('chOff', offset), a('chExt', extent)]));
}

function changeLayout(model: OoxmlXmlElement, drawing: OoxmlXmlElement, layout: OoxmlXmlElement, viewport: Viewport, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, value: string): PptxDiagramPartSlot[] {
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
        if (coordinates[entry as keyof typeof coordinates]) put(item, field, coordinates[entry as keyof typeof coordinates]);
      }
    }
    if (kind === 'shape' && arrows[attribute(item, 'type') as keyof typeof arrows]) put(item, 'type', arrows[attribute(item, 'type') as keyof typeof arrows]);
    if (kind !== 'alg' || attribute(item, 'type') !== 'lin') continue;
    let direction = elementChildren(item, 'param').find(parameter => attribute(parameter, 'type') === 'linDir');
    const reversed = ['fromR', 'fromB'].includes(attribute(direction, 'val') ?? '');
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
    if (arrows[type as keyof typeof arrows]) put(geometry, 'prst', arrows[type as keyof typeof arrows]);
  }
  ensureViewport(drawing, viewport, profile);
  return ['data', 'drawing', 'layout'];
}

// Presentation point indices specify the native color sequence. Never override
// a fill, outline or text color authored directly on the semantic point.
function paintPalette(model: OoxmlXmlElement, drawing: OoxmlXmlElement | undefined, current: string | undefined, value: string | undefined) {
  if (!drawing || !current || !value) return false;
  let changed = false;
  const from = new Set(schemes(current)), to = schemes(value);
  const points = new Map(elementChildren(firstChild(model, 'ptLst'), 'pt').map(point => [attribute(point,'modelId'),point]));
  for (const shape of cachedCards(drawing)) {
    const view = points.get(attribute(shape,'modelId'));
    const props = firstChild(view,'prSet');
    const index = Number(attribute(props,'presStyleIdx')) || 0;
    const color = itemAt(to, index % to.length);
    const source = points.get(attribute(props,'presAssocID')) ?? view;
    const authored = firstChild(source,'spPr');
    const cached = firstChild(shape,'spPr');
    const direct = new Set<OoxmlXmlElement>();
    for (const key of ['solidFill','ln']) {
      if (firstChild(authored,key)) for (const item of allDescendants(firstChild(cached,key))) direct.add(item);
    }
    if (allDescendants(firstChild(source,'t')).some(node => node.name.localName === 'solidFill')) {
      for (const item of allDescendants(firstChild(shape,'txBody'))) direct.add(item);
    }
    for (const item of allDescendants(shape)) {
      if (item.name.localName === 'schemeClr' && !direct.has(item) && from.has(attribute(item,'val') ?? '') && put(item,'val',color)) changed = true;
    }
  }
  return changed;
}

export function refreshDiagramColors(model: OoxmlXmlElement | undefined, drawing: OoxmlXmlElement | undefined) {
  if (!model) return;
  const key = colorKey(logicalProperties(model));
  if (key && cycle.test(key)) paintPalette(model, drawing, key, key);
}

function changePalette(model: OoxmlXmlElement, drawing: OoxmlXmlElement, colors: OoxmlXmlElement, value: string) {
  const properties = logicalProperties(model);
  const current = colorKey(properties);
  if (!colors || !current || ![current,value].every(key => typeof key === 'string' && (accent.test(key) || cycle.test(key))))
    throw new Error('This SmartArt source has no editable accent palette');
  if (current === value) return false;
  let changed = paintPalette(model,drawing,current,value);
  const from = new Set(schemes(current)), to = schemes(value);
  for (const label of elementChildren(colors,'styleLbl')) {
    for (const list of elementChildren(label)) {
      const entries = elementChildren(list);
      if (!entries.length || !entries.every(item => item.name.localName === 'schemeClr' && from.has(attribute(item,'val') ?? ''))) continue;
      const first = itemAt(entries, 0);
      list.children = to.map(role => {
        const color = cloneOoxmlNode(first);
        put(color,'val',role);
        return color;
      });
      put(list,'meth','repeat');
      changed = true;
    }
  }
  if (!changed) throw new Error('SmartArt palette has no native scheme colors');
  const colorId = cycle.test(value) ? paletteId + value : officeColors + value + '_2';
  const category = cycle.test(value) ? 'colorful' : value;
  put(properties, 'csCatId', category);
  put(properties, 'csTypeId', colorId);
  put(colors, 'uniqueId', colorId);
  put(firstChild(firstChild(colors,'catLst'),'cat'),'type',category);
  put(firstChild(colors, 'title'), 'val', cycle.test(value) ? 'Colorful ' + value.slice(5) : 'Accent ' + value.slice(-1));
  return true;
}

function changeStyle(model: OoxmlXmlElement, drawing: OoxmlXmlElement, quickStyle: OoxmlXmlElement, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, key: string): PptxDiagramPartSlot[] {
  const style = Object.entries(styles).find(([name]) => name === key)?.[1];
  if (!quickStyle || !style) throw new Error('Select a native SmartArt quick style');
  const properties = logicalProperties(model);
  if (attribute(properties,'qsTypeId') === style.id) return [];
  put(properties,'qsTypeId',style.id);
  put(properties,'qsCatId','simple');
  put(quickStyle,'uniqueId',style.id);
  put(firstChild(quickStyle,'title'),'val',style.title);
  for (const node of allDescendants(quickStyle)) if (node.name.localName === 'effectRef') put(node,'idx',style.effect);
  const a = (name: string, attrs: OoxmlXmlAttribute[] = [], children: OoxmlXmlElement[] = []) => ooxmlElement(ooxmlName('a', name, profile.drawingml), attrs, children);
  for (const card of cachedCards(drawing)) {
    const paint = firstChild(card,'spPr');
    if (!paint) continue;
    if (firstChild(paint,'effectDag')) throw new Error('A custom SmartArt effect graph cannot be replaced with a quick style');
    let list = firstChild(paint,'effectLst');
    if (!list) {
      list = a('effectLst');
      insertBeforeNamedChildren(paint,list,['scene3d','sp3d','extLst']);
    }
    const previous = firstChild(list,'outerShdw');
    if (previous) removeNode(list,previous);
    if (!('opacity' in style)) continue;
    const alpha = profile.drawingml === OOXML_NAMESPACE.strictDrawingml ? style.opacity + '%' : style.opacity * 1000;
    const color = a('srgbClr',[plain('val','000000')],[a('alpha',[plain('val',alpha)])]);
    insertBeforeNamedChildren(list,a('outerShdw',[plain('blurRad',style.blur * 12700),
      plain('dist',style.distance * 12700),plain('dir',2700000),plain('rotWithShape',0)],[color]),['prstShdw','reflection','softEdge']);
  }
  return ['data','drawing','quickStyle'];
}

function resetStyle(model: OoxmlXmlElement, drawing: OoxmlXmlElement, colors: OoxmlXmlElement, quickStyle: OoxmlXmlElement, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  if (!quickStyle) throw new Error('This SmartArt source has no native style');
  const affected = new Set<PptxDiagramPartSlot>();
  const properties = logicalProperties(model);
  if (changePalette(model, drawing, colors, 'accent1')) for (const part of ['data', 'drawing', 'colors'] as const) affected.add(part);
  const styleChanged = put(properties, 'qsTypeId', simpleStyle);
  const styleCategoryChanged = put(properties, 'qsCatId', 'simple');
  if (styleChanged || styleCategoryChanged) affected.add('data');
  const definitionChanged = put(quickStyle, 'uniqueId', simpleStyle);
  const titleChanged = put(firstChild(quickStyle, 'title'), 'val', 'Simple');
  if (definitionChanged || titleChanged) affected.add('quickStyle');
  for (const node of allDescendants(quickStyle)) {
    if (node.name.localName === 'effectRef' && put(node, 'idx', 0)) affected.add('quickStyle');
  }
  const a = (name: string, attrs: OoxmlXmlAttribute[] = [], children: OoxmlXmlElement[] = []) => ooxmlElement(ooxmlName('a', name, profile.drawingml), attrs, children);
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

export function editDiagramAppearance(parts: Record<string, OoxmlXmlElement>, viewport: Viewport, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, command: PresentationEdit): PptxDiagramPartSlot[] {
  const { data, drawing, layout, quickStyle, colors } = parts;
  if (!data || !drawing) throw new Error('Native diagram source or drawing is unavailable');
  if (command.kind === 'presentation.setDiagramLayout') {
    if (!layout) throw new Error('Select a native SmartArt layout');
    if (command.direction !== undefined) {
      if (command.layout === undefined) return changeDirection(data, drawing, layout, viewport, command.direction, profile);
      const changed = new Set<PptxDiagramPartSlot>();
      if (command.direction !== processDirection(data)) {
        for (const part of changeLayout(data,drawing,layout,viewport,profile,'horizontal')) changed.add(part);
        for (const part of changeDirection(data,drawing,layout,viewport,command.direction,profile)) changed.add(part);
      }
      for (const part of changeLayout(data,drawing,layout,viewport,profile,command.layout)) changed.add(part);
      return [...changed];
    }
    if (!command.layout) throw new Error('Select a native SmartArt layout');
    return changeLayout(data, drawing, layout, viewport, profile, command.layout);
  }
  if (command.kind === 'presentation.setDiagramPalette') {
    if (command.quickStyle !== undefined && !quickStyle) throw new Error('Select a native SmartArt quick style');
    const slots = command.quickStyle !== undefined && quickStyle ? changeStyle(data,drawing,quickStyle,profile,command.quickStyle) : [];
    if (command.palette === undefined && command.quickStyle !== undefined) return slots;
    if (!colors || !command.palette) throw new Error('Select a native SmartArt palette');
    return changePalette(data,drawing,colors,command.palette) ? [...new Set<PptxDiagramPartSlot>([...slots,'data','drawing','colors'])] : slots;
  }
  if (!colors || !quickStyle) throw new Error('Missing SmartArt palette or style');
  return resetStyle(data, drawing, colors, quickStyle, profile);
}
