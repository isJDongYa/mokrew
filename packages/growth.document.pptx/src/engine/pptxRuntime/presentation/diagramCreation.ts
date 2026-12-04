// @ts-nocheck
import { randomUUID } from 'node:crypto';
import { posix as path } from 'node:path';
import { processDiagramLayout } from '@mokrew/document/drawing/process-diagram';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { removeAnimationsForShape } from './editorAnimationComments.js';
import { cloneOoxmlNode, ooxmlElement, ooxmlName, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import {
  allocatePart, allocateRelationshipId, allDescendants, elementChildren, firstChild, firstDescendant,
  relativeTarget, removeNode, shapeIdentity, slideEditContext, textElement, transformElement,
} from './editorXmlSupport.js';

const cacheNamespace = 'http://schemas.microsoft.com/office/drawing/2008/diagram';
const cacheRelation = 'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing';
const simpleStyle = 'urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1';
const basePalette = 'urn:microsoft.com/office/officeart/2005/8/colors/accent1_2';
const pictureLayout = 'urn:echoink:drawingml:layout/picture-caption-list/1';
const newId = () => '{' + randomUUID().toUpperCase() + '}';
const formats = {
  data: ['dm', 'diagramData', 'diagramData'],
  layout: ['lo', 'diagramLayout', 'diagramLayout'],
  quickStyle: ['qs', 'diagramQuickStyle', 'diagramStyle'],
  colors: ['cs', 'diagramColors', 'diagramColors'],
  drawing: [undefined, 'diagramDrawing', 'diagramDrawing'],
};

const clean = value => Array.from(String(value ?? '').replace(/[\u0000-\u001f\ufffe\uffff]/gu, ' ').trim()).slice(0, 280).join('');

function selectedSources(ast, command, context) {
  const picture = command.kind === 'presentation.convertPicturesToDiagram';
  const ids = picture ? command.shapeIds : [command.shapeId];
  if (!Array.isArray(ids) || ids.length < (picture ? 2 : 1) || ids.length > 12 || new Set(ids).size !== ids.length) {
    throw new Error('Select a text list or between two and twelve embedded pictures');
  }
  const list = ast.presentation.slides.find(item => item.id === command.slideId)?.elements ?? [];
  const tree = firstChild(firstChild(context.slideRoot, 'cSld'), 'spTree');
  const selected = ids.map(id => ({ original: elementChildren(tree).find(item => shapeIdentity(item) === id), source: list.find(item => item.id === id) }));
  if (selected.some(({ original, source }) => !original || !source || source.placeholder
    || !['sp', 'pic'].includes(original.name.localName) || source.type !== (picture ? 'image' : 'shape')
    || source.bounds.width <= 0 || source.bounds.height <= 0)) throw new Error('SmartArt conversion requires editable top-level objects with native bounds');
  const sorted = selected.sort((before, after) => elementChildren(tree).indexOf(before.original) - elementChildren(tree).indexOf(after.original));
  let cards;
  if (picture) {
    cards = sorted.map(({ source, original }) => {
      const picture = firstChild(original, 'blipFill');
      const blip = firstChild(picture, 'blip');
      const id = blip?.attributes.find(item => item.name.localName === 'embed'
        && item.name.namespaceUri === context.inspection.profile.relationshipAttributes)?.value;
      const asset = context.slide.relationships.find(r => r.id === id && r.type.endsWith('/image')
        && r.targetMode === 'Internal' && context.entries.has(r.resolvedTarget));
      if (!asset) throw new Error('Each selected SmartArt picture requires an embedded image');
      return { label: clean(source.description || source.title || source.name), picture, size: source.bounds };
    });
  } else {
    const source = sorted[0].source;
    cards = (source.textBody?.paragraphs ?? []).map(paragraph => clean(paragraph.text)).filter(Boolean).map(label => ({ label }));
    if (cards.length < 2 || cards.length > 12) throw new Error('Select a text shape with two to twelve items');
  }
  const bounds = sorted.map(({ source }) => source.bounds);
  const x = Math.min(...bounds.map(item => item.x)), y = Math.min(...bounds.map(item => item.y));
  const width = Math.max(...bounds.map(item => item.x + item.width)) - x;
  const height = Math.max(...bounds.map(item => item.y + item.height)) - y;
  return { picture, cards, tree, selected: sorted, bounds: { x, y, width, height } };
}

export function createPptxDiagramFromSelection(entries, ast, command) {
  const context = slideEditContext(entries, command.slideId);
  const { profile } = context.inspection;
  const selection = selectedSources(ast, command, context);
  const owner = context.slide.partPath;
  const folders = path.join(path.dirname(context.inspection.parts.presentation), 'diagrams');
  const p = makeElements('p', profile.presentationml);
  const a = makeElements('a', profile.drawingml);
  const diagramNamespace = profile.drawingml.replace(/\/main$/u, '/diagram');
  const d = makeElements('dgm', diagramNamespace);
  const s = makeElements('dsp', cacheNamespace);
  const declarations = Object.entries({ p: profile.presentationml, a: profile.drawingml, dgm: diagramNamespace,
    dsp: cacheNamespace, r: profile.relationshipAttributes }).map(([prefix, value]) => ({
    name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value,
  }));
  const r = (name, value) => ({ name: ooxmlName('r', name, profile.relationshipAttributes), value });
  const parts = {};
  const relations = [...context.slide.relationships];
  const upsert = [];
  const overrides = {};
  for (const [key, [reference, kind, format]] of Object.entries(formats)) {
    const target = allocatePart(entries, folders, key, '.xml');
    entries.set(target, new Uint8Array());
    const id = allocateRelationshipId(relations);
    const type = key === 'drawing' ? cacheRelation : profile.documentRelationships + '/' + kind;
    const link = { id, type, target: relativeTarget(owner, target), targetMode: 'Internal' };
    relations.push(link);
    upsert.push(link);
    parts[key] = { target, id, reference };
    overrides[target] = key === 'drawing' ? 'application/vnd.ms-office.drawingml.diagramDrawing+xml'
      : 'application/vnd.openxmlformats-officedocument.drawingml.' + format + '+xml';
  }
  const filled = makeDiagramParts({ profile, a, d, s }, selection, parts.drawing.id, context.slide.relationships);
  for (const [slot, element] of Object.entries(filled.documents)) {
    const part = parts[slot].target;
    element.attributes.unshift(...declarations);
    writeArchiveText(entries, part, serializeOoxmlXml({ kind: 'document', children: [element] }));
    if ((slot === 'data' || slot === 'drawing') && filled.images.length) updateOoxmlRelationships(entries, part, { upsert: filled.images.map(asset => ({
      id: asset.id, type: asset.relation.type, targetMode: asset.relation.targetMode,
      target: asset.relation.targetMode === 'External' ? asset.relation.target : relativeTarget(part, asset.relation.resolvedTarget),
    })) });
  }
  updateOoxmlContentTypes(entries, { overrides });
  updateOoxmlRelationships(entries, owner, { upsert });
  const source = selection.selected[0].original;
  const identity = cloneOoxmlNode(firstDescendant(source, 'cNvPr'));
  const graphic = p('graphicFrame', {}, [
    p('nvGraphicFramePr', {}, [identity, p('cNvGraphicFramePr'), p('nvPr')]),
    transformElement(selection.bounds, profile, 'p', profile.presentationml),
    a('graphic', {}, [a('graphicData', { uri: profile.drawingml.replace(/\/main$/u, '/diagram') }, [
      d('relIds', {}, [], Object.values(parts).filter(part => part.reference).map(part => r(part.reference, part.id))),
    ])]),
  ]);
  graphic.attributes.unshift(...declarations);
  selection.tree.children.splice(selection.tree.children.indexOf(source), 1, graphic);
  for (const item of selection.selected.slice(1)) {
    removeAnimationsForShape(context.slideRoot, item.source.id);
    removeNode(selection.tree, item.original);
  }
  writeArchiveText(entries, owner, serializeOoxmlXml(context.slideDocument));
  return shapeIdentity(graphic);
}

function makeElements(prefix, namespace) {
  return (name, attrs = {}, children = [], references = []) => ooxmlElement(ooxmlName(prefix, name, namespace),
    [...Object.entries(attrs).map(([key, value]) => ({ name: ooxmlName('', key, ''), value: String(value) })), ...references], children);
}

function makeDiagramParts({ profile, a, d, s }, selection, drawingId, relationships) {
  const picture = selection.picture;
  const title = picture ? 'Captioned pictures' : 'Horizontal process';
  const layoutId = picture ? pictureLayout : processDiagramLayout;
  const scheme = (role, transforms = []) => a('schemeClr', { val: role }, transforms);
  const fill = role => a('solidFill', {}, [scheme(role)]);
  const textBody = (make, tag, label) => make(tag, {}, [
    a('bodyPr', { anchor: 'ctr', wrap: 'square' }), a('lstStyle'),
    a('p', {}, [a('pPr', { algn: 'ctr' }), a('r', {}, [a('rPr', { sz: 1500 }, [fill('lt1')]), textElement(label, profile)])]),
  ]);
  const style = (make, line = 1) => make('style', {}, [
    a('lnRef', { idx: line }), a('fillRef', { idx: 1 }), a('effectRef', { idx: 0 }), a('fontRef', { idx: 'minor' }, [scheme('lt1')]),
  ]);
  const cardShape = (id, geometry, bounds, paint, text) => s('sp', { modelId: id }, [
    s('nvSpPr', {}, [s('cNvPr', { id: 0, name: text ?? '' }), s('cNvSpPr')]),
    s('spPr', {}, [transformElement(bounds, profile), a('prstGeom', { prst: geometry }, [a('avLst')]), paint,
      text === undefined ? a('ln', {}, [a('noFill')]) : a('ln', { w: 25_400 }, [fill('lt1')])]),
    style(s),
    ...(text === undefined ? [] : [textBody(s, 'txBody', text)]),
  ]);
  const point = (modelId, type, properties, content = [], extra = {}) => d('pt', { modelId, ...(type ? { type } : {}), ...extra }, [
    ...(properties ? [d('prSet', properties)] : []), ...content,
  ]);
  const assoc = (id, semantic, name, role, index = 0) => point(id, 'pres', { presAssocID: semantic, presName: name,
    presStyleLbl: role, presStyleIdx: index, presStyleCnt: selection.cards.length });
  const edge = (modelId, type, srcId, destId, srcOrd, extra = {}) => d('cxn', { modelId, type, srcId, destId, srcOrd, destOrd: 0, ...extra });
  const root = newId(), present = newId(), flow = newId(), backdrop = newId();
  const points = [point(root, 'doc', { loTypeId: layoutId, loCatId: 'process', qsTypeId: simpleStyle, qsCatId: 'simple',
    csTypeId: basePalette, csCatId: 'accent1' }, [d('spPr')]), assoc(present, root, 'CompostProcess', 'node0'),
  assoc(flow, root, 'linearProcess', 'node0')];
  const links = [edge(newId(), 'presOf', root, present, 0), edge(newId(), 'presParOf', present, flow, picture ? 0 : 1)];
  const { width, height } = selection.bounds;
  const shapes = [];
  if (!picture) {
    points.push(assoc(backdrop, root, 'arrow', 'bgShp'));
    links.push(edge(newId(), 'presParOf', present, backdrop, 0));
    shapes.push(cardShape(backdrop, 'rightArrow', { x: Math.round(width * .07), y: 0, width: Math.round(width * .86), height },
      a('solidFill', {}, [scheme('accent1', [a('alpha', { val: 42_000 })])])));
  }
  const images = new Map();
  const number = selection.cards.length;
  const spacing = width / number;
  const cardWidth = Math.max(1, Math.round(spacing * .93));
  for (const [index, card] of selection.cards.entries()) {
    const semantic = newId(), label = newId(), parent = newId(), sibling = newId(), relationship = newId();
    const x = Math.round(spacing * (index + .035));
    const pictureId = picture ? newId() : undefined;
    const properties = [];
    if (picture) {
      const original = cloneOoxmlNode(card.picture);
      for (const item of allDescendants(original)) {
        for (const property of item.attributes.filter(item => item.name.namespaceUri === profile.relationshipAttributes)) {
          const relation = relationships.find(candidate => candidate.id === property.value && candidate.type.endsWith('/image'));
          if (!relation) throw new Error('The selected picture contains a missing native image dependency');
          const key = relation.targetMode === 'External' ? relation.target : relation.resolvedTarget;
          const asset = images.get(key) ?? { id: 'rId' + (images.size + 1), relation };
          images.set(key, asset);
          property.value = asset.id;
        }
      }
      const paint = a('blipFill', {}, original.children);
      const ratio = Math.min(cardWidth / card.size.width, height * .61 / card.size.height);
      const w = Math.max(1, Math.round(card.size.width * ratio)), h = Math.max(1, Math.round(card.size.height * ratio));
      const imageBounds = { x: x + Math.round((cardWidth - w) / 2), y: Math.round(height * .06), width: w, height: h };
      properties.push(d('spPr', {}, [cloneOoxmlNode(paint)]));
      points.push(assoc(pictureId, semantic, 'pictureCard', 'node1', index));
      links.push(edge(newId(), 'presParOf', flow, pictureId, index * 2));
      shapes.push(cardShape(pictureId, 'rect', imageBounds, paint));
    }
    points.push(point(semantic, undefined, undefined, [...properties, textBody(d, 't', card.label)]),
      point(parent, 'parTrans', undefined, [], { cxnId: relationship }), point(sibling, 'sibTrans', undefined, [], { cxnId: relationship }),
      assoc(label, semantic, 'textNode', 'node1', index));
    links.push(edge(relationship, 'parOf', root, semantic, index, { parTransId: parent, sibTransId: sibling }),
      edge(newId(), 'presOf', semantic, label, 0), edge(newId(), 'presParOf', flow, label, index * 2 + (picture ? 1 : 0)));
    shapes.push(cardShape(label, 'roundRect', { x, y: Math.round(height * (picture ? .71 : .3)),
      width: cardWidth, height: Math.max(1, Math.round(height * (picture ? .23 : .4))) }, fill('accent1'), card.label));
    if (!picture && index < number - 1) {
      const separator = newId();
      points.push(assoc(separator, sibling, 'sibTrans', 'node0'));
      links.push(edge(newId(), 'presParOf', flow, separator, index * 2 + 1));
    }
  }
  const direction = d('alg', { type: 'lin' }, [d('param', { type: 'linDir', val: 'fromL' })]);
  const layoutShape = (type, reference, alg = 'sp') => d('layoutNode', { name: reference, styleLbl: reference === 'arrow' ? 'bgShp' : 'node1' }, [
    d('alg', { type: alg }), d('shape', { type }, [d('adjLst')]), d('presOf'), d('constrLst'), d('ruleLst'),
  ]);
  const loop = d('forEach', { name: 'cards', axis: 'ch', ptType: 'node' }, [
    ...(picture ? [layoutShape('rect', 'pictureCard')] : []),
    layoutShape('roundRect', 'textNode', 'tx'),
    ...(!picture ? [d('forEach', { name: 'nextCard', axis: 'followSib', ptType: 'sibTrans', cnt: 1 }, [layoutShape('rect', 'sibTrans')])] : []),
  ]);
  const flowLayout = d('layoutNode', { name: 'linearProcess' }, [direction, d('presOf'), d('constrLst'), d('ruleLst'), loop]);
  const layout = d('layoutDef', { uniqueId: layoutId }, [
    d('title', { val: title }), d('desc', { val: title }), d('catLst', {}, [d('cat', { type: 'process', pri: 1000 })]),
    d('layoutNode', { name: 'CompostProcess' }, [d('alg', { type: 'composite' }), d('presOf'), d('constrLst'), d('ruleLst'),
      ...(!picture ? [layoutShape('rightArrow', 'arrow')] : []), flowLayout]),
  ]);
  const palette = d('colorsDef', { uniqueId: basePalette }, [
    d('title', { val: 'Accent 1' }),
    ...['node0', 'node1', 'bgShp'].map(name => d('styleLbl', { name }, [
      d('fillClrLst', { meth: 'repeat' }, [scheme('accent1')]), d('linClrLst', { meth: 'repeat' }, [scheme('lt1')]),
      d('effectClrLst'), d('txLinClrLst'), d('txFillClrLst', {}, [scheme('lt1')]), d('txEffectClrLst'),
    ])),
  ]);
  const quickStyle = d('styleDef', { uniqueId: simpleStyle }, [d('title', { val: 'Simple' }),
    ...['node0', 'node1', 'bgShp'].map(name => d('styleLbl', { name }, [style(d)]))]);
  const data = d('dataModel', {}, [d('ptLst', {}, points), d('cxnLst', {}, links), d('bg'), d('whole'),
    d('extLst', {}, [a('ext', { uri: cacheNamespace }, [s('dataModelExt', { relId: drawingId, minVer: profile.drawingml.replace(/\/main$/u, '/diagram') })])])]);
  const extent = { cx: width, cy: height };
  const drawing = s('drawing', {}, [s('spTree', {}, [s('nvGrpSpPr', {}, [s('cNvPr', { id: 0, name: '' }), s('cNvGrpSpPr')]),
    s('grpSpPr', {}, [a('xfrm', {}, [a('off', { x: 0, y: 0 }), a('ext', extent), a('chOff', { x: 0, y: 0 }), a('chExt', extent)])]),
    ...shapes])]);
  return { documents: { data, layout, quickStyle, colors: palette, drawing }, images: [...images.values()] };
}
