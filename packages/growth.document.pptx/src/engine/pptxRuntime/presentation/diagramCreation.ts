// @ts-nocheck
import { processDiagramLayout } from '@mokrew/document/drawing/process-diagram';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { cloneOoxmlNode, ooxmlElement, ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import { allDescendants, textElement, transformElement } from './editorXmlSupport.js';

const cacheNamespace = 'http://schemas.microsoft.com/office/drawing/2008/diagram';
const simpleStyle = 'urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1';
const basePalette = 'urn:microsoft.com/office/officeart/2005/8/colors/accent1_2';
const pictureLayout = 'urn:echoink:drawingml:layout/picture-caption-list/1';

export function createPptxDiagramNodes({ profile, selection, identity, ids, newId }) {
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
  const graphic = p('graphicFrame', {}, [
    p('nvGraphicFramePr', {}, [p('cNvPr', identity), p('cNvGraphicFramePr'), p('nvPr')]),
    transformElement(selection.bounds, profile, 'p', profile.presentationml),
    a('graphic', {}, [a('graphicData', { uri: diagramNamespace }, [
      d('relIds', {}, [], [['dm','data'], ['lo','layout'], ['qs','quickStyle'], ['cs','colors']]
        .map(([key,slot]) => r(key, ids[slot]))),
    ])]),
  ]);
  graphic.attributes.push(...declarations);
  const { documents, images } = makeDiagramParts({ profile, a, d, s }, selection, ids.drawing, newId);
  for (const part of Object.values(documents)) part.attributes.unshift(...declarations);
  return { graphic, documents, images };
}

function makeElements(prefix, namespace) {
  return (name, attrs = {}, children = [], references = []) => ooxmlElement(ooxmlName(prefix, name, namespace),
    [...Object.entries(attrs).map(([key, value]) => ({ name: ooxmlName('', key, ''), value: String(value) })), ...references], children);
}

function makeDiagramParts({ profile, a, d, s }, selection, drawingId, newId) {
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
          const relation = card.relationships.get(property.value);
          if (!relation) throw new Error('The selected picture contains a missing native image dependency');
          const key = JSON.stringify([relation.type, relation.targetMode, relation.resolvedTarget ?? relation.target]);
          const asset = images.get(key) ?? { id: 'rId' + (images.size + 1), relation };
          images.set(key, asset);
          property.value = asset.id;
        }
      }
      const paint = ooxmlElement(ooxmlName('a', 'blipFill', profile.drawingml), original.attributes, original.children);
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
