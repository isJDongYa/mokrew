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
import type { OoxmlXmlElement, OoxmlXmlAttribute, OoxmlPackageRelationship } from '@mokrew/document/opc/ooxml/index';
import { isPptxDiagramComposite, pptxDiagramComposite } from '@mokrew/pptx-shared/pptx-diagram-layouts';
import { processDiagramLayout } from '@mokrew/document/drawing/process-diagram';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { cloneOoxmlNode, ooxmlElement, ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import { allDescendants, textElement, transformElement } from './editorXmlSupport.js';

const cacheNamespace = 'http://schemas.microsoft.com/office/drawing/2008/diagram';
const simpleStyle = 'urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1';
const basePalette = 'urn:microsoft.com/office/officeart/2005/8/colors/accent1_2';
const pictureLayout = 'urn:mokrew:drawingml:layout/picture-caption-list/1';

type Profile = Pick<import('../presentationTypes.js').PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>;
type Bounds = import('../presentationTypes.js').PresentationDrawing['bounds'];
type Attributes = Record<string, string | number | boolean>;
type TextCard = {label:string; level:number};
type PictureCard = {label:string; size:Bounds; picture:OoxmlXmlElement; relationships:ReadonlyMap<string,OoxmlPackageRelationship>};
type Selection = { picture:boolean; cards:readonly (TextCard | PictureCard)[]; bounds:Bounds; layout?:string };
type Make = ReturnType<typeof makeElements>;
type DiagramInput = {
  profile: Profile; selection:Selection; identity:{ id:string; name:string; title?:string; descr?:string };
  ids:import('../ast/diagramCreation.js').PptxDiagramPartPaths; newId: () => string;
};
export function createPptxDiagramNodes({ profile, selection, identity, ids, newId }: DiagramInput) {
  const p = makeElements('p', profile.presentationml);
  const a = makeElements('a', profile.drawingml);
  const diagramNamespace = profile.drawingml.replace(/\/main$/u, '/diagram');
  const d = makeElements('dgm', diagramNamespace);
  const s = makeElements('dsp', cacheNamespace);
  const declarations = Object.entries({ p: profile.presentationml, a: profile.drawingml, dgm: diagramNamespace,
    dsp: cacheNamespace, r: profile.relationshipAttributes }).map(([prefix, value]) => ({
    name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value,
  }));
  const r = (name: string, value: string) => ({ name: ooxmlName('r', name, profile.relationshipAttributes), value });
  const graphic = p('graphicFrame', {}, [
    p('nvGraphicFramePr', {}, [p('cNvPr', identity), p('cNvGraphicFramePr'), p('nvPr')]),
    transformElement(selection.bounds, profile, 'p', profile.presentationml),
    a('graphic', {}, [a('graphicData', { uri: diagramNamespace }, [
      d('relIds', {}, [], ([['dm','data'], ['lo','layout'], ['qs','quickStyle'], ['cs','colors']] as const)
        .map(([key,slot]) => r(key, ids[slot]))),
    ])]),
  ]);
  graphic.attributes.push(...declarations);
  const { documents, images } = makeDiagramParts({ profile, a, d, s }, selection, ids.drawing, newId);
  for (const part of Object.values(documents)) part.attributes.unshift(...declarations);
  return { graphic, documents, images };
}

function makeElements(prefix: string, namespace: string) {
  return (name: string, attrs: Attributes = {}, children: OoxmlXmlElement[] = [], references: OoxmlXmlAttribute[] = []) => ooxmlElement(ooxmlName(prefix, name, namespace),
    [...Object.entries(attrs).map(([key, value]) => ({ name: ooxmlName('', key, ''), value: String(value) })), ...references], children);
}

function makeDiagramParts({ profile, a, d, s }: {profile:Profile; a:Make; d:Make; s:Make}, selection: Selection, drawingId: string, newId: () => string) {
  const picture = selection.picture;
  const outline = !picture && selection.cards.some(card => 'level' in card && card.level > 0);
  const composite = isPptxDiagramComposite(selection.layout) ? pptxDiagramComposite(selection.layout, selection.cards.length) : undefined;
  const category = isPptxDiagramComposite(selection.layout) ? selection.layout : outline ? 'hierarchy' : picture ? 'picture' : 'process';
  const title = composite ? composite.title : outline ? 'Hierarchy' : picture ? 'Captioned pictures' : 'Horizontal process';
  const layoutId = composite ? composite.id : outline ? 'urn:microsoft.com/office/officeart/2005/8/layout/hierarchy1' : picture ? pictureLayout : processDiagramLayout;
  const scheme = (role: string, transforms: OoxmlXmlElement[] = []) => a('schemeClr', { val: role }, transforms);
  const fill = (role: string) => a('solidFill', {}, [scheme(role)]);
  const textBody = (make: Make, tag: string, label: string, level?: number) => make(tag, {}, [
    a('bodyPr', { anchor: 'ctr', wrap: 'square' }), a('lstStyle'),
    a('p', {}, [a('pPr', { algn: 'ctr', ...(level === undefined ? {} : { lvl: level }) }), a('r', {}, [a('rPr', { sz: 1500 }, [fill('lt1')]), textElement(label, profile)])]),
  ]);
  const style = (make: Make, line = 1) => make('style', {}, [
    a('lnRef', { idx: line }), a('fillRef', { idx: 1 }), a('effectRef', { idx: 0 }), a('fontRef', { idx: 'minor' }, [scheme('lt1')]),
  ]);
  const cardShape = (id: string, geometry: string, bounds: { x: number; y: number; width: number; height: number }, paint: OoxmlXmlElement, text?: string) => s('sp', { modelId: id }, [
    s('nvSpPr', {}, [s('cNvPr', { id: 0, name: text ?? '' }), s('cNvSpPr')]),
    s('spPr', {}, [transformElement(bounds, profile), a('prstGeom', { prst: geometry }, [a('avLst')]), paint,
      text === undefined ? a('ln', {}, [a('noFill')]) : a('ln', { w: 25_400 }, [fill('lt1')])]),
    style(s),
    ...(text === undefined ? [] : [textBody(s, 'txBody', text)]),
  ]);
  const point = (modelId: string, type: string | undefined, properties: Attributes | undefined, content: OoxmlXmlElement[] = [], extra: Attributes = {}) => d('pt', { modelId, ...(type ? { type } : {}), ...extra }, [
    ...(properties ? [d('prSet', properties)] : []), ...content,
  ]);
  const assoc = (id: string, semantic: string, name: string, role: string, index = 0) => point(id, 'pres', { presAssocID: semantic, presName: name,
    presStyleLbl: role, presStyleIdx: index, presStyleCnt: selection.cards.length });
  const edge = (modelId: string, type: string, srcId: string, destId: string, srcOrd: number, extra: Attributes = {}) => d('cxn', { modelId, type, srcId, destId, srcOrd, destOrd: 0, ...extra });
  const root = newId(), present = newId(), flow = newId(), backdrop = newId();
  const points = [point(root, 'doc', { loTypeId: layoutId, loCatId: category, qsTypeId: simpleStyle, qsCatId: 'simple',
    csTypeId: basePalette, csCatId: 'accent1' }, [d('spPr')]), assoc(present, root, composite ? 'composite' : outline ? 'hierChild1' : 'CompostProcess', 'node0')];
  const links = [edge(newId(), 'presOf', root, present, 0)];
  if (!outline && !composite) {
    points.push(assoc(flow, root, 'linearProcess', 'node0'));
    links.push(edge(newId(), 'presParOf', present, flow, picture ? 0 : 1));
  }
  const { width, height } = selection.bounds;
  const shapes: OoxmlXmlElement[] = [];
  if (!picture && !outline && !composite) {
    points.push(assoc(backdrop, root, 'arrow', 'bgShp'));
    links.push(edge(newId(), 'presParOf', present, backdrop, 0));
    shapes.push(cardShape(backdrop, 'rightArrow', { x: Math.round(width * .07), y: 0, width: Math.round(width * .86), height },
      a('solidFill', {}, [scheme('accent1', [a('alpha', { val: 42_000 })])])));
  }
  const images = new Map<string, {id:string; relation:OoxmlPackageRelationship}>();
  const number = selection.cards.length;
  const spacing = width / number;
  const cardWidth = Math.max(1, Math.round(spacing * .93));
  for (const [index, card] of (outline || composite ? [] : selection.cards).entries()) {
    const semantic = newId(), label = newId(), parent = newId(), sibling = newId(), relationship = newId();
    const x = Math.round(spacing * (index + .035));
    const properties: OoxmlXmlElement[] = [];
    if (picture) {
      if (!('picture' in card)) throw new Error('Missing PPTX diagram picture');
      const pictureId = newId();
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
  const layoutShape = (type: string, reference: string, alg = 'sp') => d('layoutNode', { name: reference, styleLbl: reference === 'arrow' ? 'bgShp' : 'node1' }, [
    d('alg', { type: alg }), d('shape', { type }, [d('adjLst')]), d('presOf'), d('constrLst'), d('ruleLst'),
  ]);
  const loop = d('forEach', { name: 'cards', axis: 'ch', ptType: 'node' }, [
    ...(picture ? [layoutShape('rect', 'pictureCard')] : []),
    layoutShape('roundRect', 'textNode', 'tx'),
    ...(!picture ? [d('forEach', { name: 'nextCard', axis: 'followSib', ptType: 'sibTrans', cnt: 1 }, [layoutShape('rect', 'sibTrans')])] : []),
  ]);
  const flowLayout = d('layoutNode', { name: 'linearProcess' }, [direction, d('presOf'), d('constrLst'), d('ruleLst'), loop]);
  const layout = composite ? makeComposite(composite) : outline ? makeOutline() : d('layoutDef', { uniqueId: layoutId }, [
    d('title', { val: title }), d('desc', { val: title }), d('catLst', {}, [d('cat', { type: category, pri: 1000 })]),
    d('layoutNode', { name: 'CompostProcess' }, [d('alg', { type: 'composite' }), d('presOf'), d('constrLst'), d('ruleLst'),
      ...(!picture ? [layoutShape('rightArrow', 'arrow')] : []), flowLayout]),
  ]);
  const roles = outline ? ['node0','node2','node3','node4','fgAcc0','fgAcc2','fgAcc3','fgAcc4',
    'parChTrans1D2','parChTrans1D3','parChTrans1D4'] : ['node0','node1','bgShp'];
  const palette = d('colorsDef', { uniqueId: basePalette }, [
    d('title', { val: 'Accent 1' }),
    ...roles.map(name => d('styleLbl', { name }, [
      d('fillClrLst', { meth: 'repeat' }, [scheme('accent1')]), d('linClrLst', { meth: 'repeat' }, [scheme('lt1')]),
      d('effectClrLst'), d('txLinClrLst'), d('txFillClrLst', {}, [scheme('lt1')]), d('txEffectClrLst'),
    ])),
  ]);
  const quickStyle = d('styleDef', { uniqueId: simpleStyle }, [d('title', { val: 'Simple' }),
    ...roles.map(name => d('styleLbl', { name }, [style(d)]))]);
  const data = d('dataModel', {}, [d('ptLst', {}, points), d('cxnLst', {}, links), d('bg'), d('whole'),
    d('extLst', {}, [a('ext', { uri: cacheNamespace }, [s('dataModelExt', { relId: drawingId, minVer: profile.drawingml.replace(/\/main$/u, '/diagram') })])])]);
  const extent = { cx: width, cy: height };
  const drawing = s('drawing', {}, [s('spTree', {}, [s('nvGrpSpPr', {}, [s('cNvPr', { id: 0, name: '' }), s('cNvGrpSpPr')]),
    s('grpSpPr', {}, [a('xfrm', {}, [a('off', { x: 0, y: 0 }), a('ext', extent), a('chOff', { x: 0, y: 0 }), a('chExt', extent)])]),
    ...shapes])]);
  return { documents: { data, layout, quickStyle, colors: palette, drawing }, images: [...images.values()] };

  // Preserve the source outline as native parOf edges. Presentation nodes describe
  // the separate label, background, subtree and connector layers of each entry.
  function makeOutline() {
    const { width, height } = selection.bounds;
    type Branch = {id:string; branch:string; level:number; depth:number; box?: Bounds; children:Entry[]};
    type Entry = TextCard & Branch & {parent:Branch; ordinal:number};
    const document: Branch = { id: root, branch: present, level: -1, depth: 0, children: [] };
    const ancestors = [document];
    const entries = selection.cards.map(card => {
      if (!('level' in card)) throw new Error('Missing PPTX diagram outline level');
      while (ancestors.length > 1 && itemAt(ancestors, ancestors.length - 1).level >= card.level) ancestors.pop();
      const parent = itemAt(ancestors, ancestors.length - 1);
      const entry: Entry = { ...card, parent, id:newId(), branch:newId(), depth:parent.depth+1,
        ordinal:parent.children.length, children:[] };
      parent.children.push(entry);
      ancestors.push(entry);
      return entry;
    });
    const depth = Math.max(...entries.map(entry => entry.depth));
    const column = width * .94 / entries.filter(entry => !entry.children.length).length;
    const row = height * .9 / depth;
    const w = Math.max(1, Math.round(Math.min(column * .85, width * .29)));
    const h = Math.max(1, Math.round(Math.min(row * .69, height * .23)));
    let cursor = width * .03 + column / 2;
    function arrange(entry: Entry): number {
      const children = entry.children.map(arrange);
      const x = children.length ? ((children[0] ?? cursor) + (children.at(-1) ?? cursor)) / 2 : cursor;
      if (!children.length) cursor += column;
      entry.box = { x:Math.round(x - w/2), y:Math.round(height*.05 + (entry.depth-1)*row), width:w, height:h };
      return x;
    }
    document.children.forEach(arrange);
    const presentEdge = (from: string, to: string, n: number) => links.push(edge(newId(),'presParOf',from,to,n));
    function connector(id: string, parent: Bounds, child: Bounds) {
      const from = parent.x + w/2, to = child.x + w/2, y = parent.y + h, x = Math.min(from,to)-12700;
      const cx = Math.abs(from-to) + 25400, cy = child.y-y;
      const bounds = { x:Math.round(x), y, width:cx, height:cy };
      const vertices = [[from-x,0],[from-x,cy/2],[to-x,cy/2],[to-x,cy]] as const;
      const path = a('path',{w:cx,h:cy,fill:'none'}, vertices.map(([u,v],index) =>
        a(index ? 'lnTo' : 'moveTo',{},[a('pt',{x:Math.round(u),y:Math.round(v)})])));
      shapes.push(s('sp',{modelId:id},[
        s('nvSpPr',{},[s('cNvPr',{id:0,name:''}),s('cNvSpPr')]),
        s('spPr',{},[transformElement(bounds,profile),
          a('custGeom',{},[a('avLst'),a('gdLst'),a('ahLst'),a('cxnLst'),a('rect',{l:'l',t:'t',r:'r',b:'b'}),a('pathLst',{},[path])]),
          a('noFill'),a('ln',{w:19050},[fill('accent1')])]),style(s),
      ]));
    }
    for (const item of entries) {
      const { parent, branch, id, ordinal, label, level, box } = item;
      if (!box) throw new Error('Missing PPTX diagram entry bounds');
      const connection = newId(), par = newId(), sib = newId();
      const group = newId(), composite = newId(), background = newId(), caption = newId();
      const role = Math.min(4,item.depth), variant = role === 1 ? '' : String(role), index = role === 1 ? 0 : role;
      points.push(point(id,undefined,undefined,[textBody(d,'t',label,level)]),
        point(par,'parTrans',undefined,[],{cxnId:connection}),point(sib,'sibTrans',undefined,[],{cxnId:connection}),
        assoc(group,id,'hierRoot'+role,'node0'),assoc(composite,id,'composite'+variant,'node0'),
        assoc(background,id,'background'+variant,'node'+index),assoc(caption,id,'text'+variant,'fgAcc'+index),
        assoc(branch,id,'hierChild'+Math.min(5,item.depth+1),'node0'));
      links.push(edge(connection,'parOf',parent.id,id,ordinal,{parTransId:par,sibTransId:sib}),
        edge(newId(),'presOf',id,caption,0));
      if (parent !== document) {
        const line = newId();
        points.push(assoc(line,par,role===2?'Name10':role===3?'Name17':'Name23','parChTrans1D'+role));
        presentEdge(parent.branch,line,ordinal*2);
        if (!parent.box) throw new Error('Missing PPTX diagram parent bounds');
        connector(line,parent.box,box);
      }
      presentEdge(parent.branch,group,parent===document ? ordinal : ordinal*2+1);
      presentEdge(group,composite,0);
      presentEdge(group,branch,1);
      presentEdge(composite,background,0);
      presentEdge(composite,caption,1);
      shapes.push(cardShape(background,'rect',box,fill('accent1')),cardShape(caption,'rect',box,a('noFill'),label));
    }

    function subtree(n: number): OoxmlXmlElement {
      const role = Math.min(4,n), variant = role === 1 ? '' : String(role), index = role === 1 ? 0 : role;
      const part = (name: string,type: string,styleLbl: string) => d('layoutNode',{name:name+variant,styleLbl},[
        d('alg',{type}),d('shape',{type:'rect'}),d('presOf'),d('constrLst'),d('ruleLst')]);
      const card = d('layoutNode',{name:'composite'+variant},[d('alg',{type:'composite'}),d('presOf'),d('constrLst'),d('ruleLst'),
        part('background','sp','node'+index),part('text','tx','fgAcc'+index)]);
      const node = d('layoutNode',{name:'hierRoot'+role},[d('alg',{type:'hierRoot'}),d('presOf'),d('constrLst'),d('ruleLst'),card,
        ...(n < depth ? [subtree(n+1)] : [])]);
      return d('layoutNode',{name:'hierChild'+Math.min(5,n)},[d('alg',{type:'hierChild'}),d('presOf'),d('constrLst'),d('ruleLst'),
        d('forEach',{axis:'ch',ptType:'node'},[node])]);
    }
    return d('layoutDef',{uniqueId:layoutId},[d('title',{val:title}),d('desc',{val:title}),
      d('catLst',{},[d('cat',{type:'hierarchy',pri:1000})]), subtree(1)]);
  }

  // Bind each fixed slot to an individual semantic node. Layout constraints are
  // relative to the composite frame so a consumer can also regenerate the cache.
  function makeComposite(composite: ReturnType<typeof pptxDiagramComposite>) {
    const { width, height } = selection.bounds;
    const constraints: OoxmlXmlElement[] = [], slots: OoxmlXmlElement[] = [];
    const place = (box: Bounds & {preset:string}, name: string, semantic: string, index: number, label?: string) => {
      const background = label === undefined;
      const role = background ? 'bgShp' : 'node1';
      const id = newId();
      points.push(assoc(id, semantic, name, role, index));
      links.push(edge(newId(), 'presParOf', present, id, slots.length));
      if (!background) links.push(edge(newId(), 'presOf', semantic, id, 0));
      for (const [type, refType, fact] of [['l','w',box.x],['t','h',box.y],['w','w',box.width],['h','h',box.height]] as const) {
        constraints.push(d('constr', { type, for:'ch', forName:name, refType, fact:Number(fact.toFixed(9)) }));
      }
      const node = d('layoutNode', { name, styleLbl:role }, [
        d('alg', { type:background?'sp':'tx' }), d('shape', { type:box.preset }), d('presOf'), d('constrLst'), d('ruleLst'),
      ]);
      slots.push(background ? node : d('forEach', { name:'select' + name, axis:'ch', ptType:'node', st:index+1, cnt:1 }, [node]));
      const bounds = {
        x:Math.round(box.x * width), y:Math.round(box.y * height),
        width:Math.max(1,Math.round(box.width * width)), height:Math.max(1,Math.round(box.height * height)),
      };
      const paint = background ? a('solidFill', {}, [scheme('accent1', [a('alpha', { val:50000 })])]) : fill('accent1');
      shapes.push(cardShape(id, box.preset, bounds, paint, label));
    };
    if (composite.backdrop) place(composite.backdrop,'background',root,0);
    for (const [index,card] of selection.cards.entries()) {
      const semantic = newId(), parent = newId(), sibling = newId(), relationship = newId();
      points.push(point(semantic, undefined, undefined, [textBody(d, 't', card.label)]),
        point(parent,'parTrans',undefined,[],{cxnId:relationship}), point(sibling,'sibTrans',undefined,[],{cxnId:relationship}));
      links.push(edge(relationship,'parOf',root,semantic,index,{parTransId:parent,sibTransId:sibling}));
      const box = composite.cards[index];
      if (!box) throw new Error('PPTX diagram has no layout slot for this item');
      place(box,'card'+(index+1),semantic,index,card.label);
    }
    return d('layoutDef', { uniqueId:composite.id }, [
      d('title',{val:composite.title}), d('desc',{val:composite.title}), d('catLst',{},[d('cat',{type:category,pri:1000})]),
      d('layoutNode',{name:'composite'},[d('alg',{type:'composite'}),d('presOf'),d('constrLst',{},constraints),d('ruleLst'),...slots]),
    ]);
  }
}
