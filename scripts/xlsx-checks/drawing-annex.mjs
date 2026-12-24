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
import { test } from 'node:test';
import { installed } from '../document-check.mjs';
import { xlsxSchemaCheck } from '../xlsx-session.mjs';
// Compare the public DrawingML examples and schemas with the compiled worksheet preset resolver.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const { parseOoxmlXml, childOoxmlElements: children, getOoxmlAttribute, findOoxmlElements } = await installed('document/dist/opc/ooxml/xmlAst.js');
const { readDrawingShapeGeometry, resolveDrawingShapeGeometry } = await installed('document/dist/drawing/shapeGeometry.js');

test('Compare every worksheet geometry with both DrawingML annexes and schemas', () => {
  const { schema:old, iso:current } = xlsxSchemaCheck('drawing-annex',{ iso:true });
  const packageName = 'OfficeOpenXML-DrawingMLGeometries.zip';
  const previousZip = unzipSync(readFileSync(join(old, 'p1.zip')), {filter:file => file.name === packageName})[packageName];
  const currentZip = readFileSync(join(current, packageName));
  const hash = bytes => createHash('sha256').update(bytes).digest('hex');
  const label = n => n.name.localName;
  const parse = (bytes,name) => children(parseOoxmlXml(strFromU8(bytes),name))[0];
  const attr = (n,key) => getOoxmlAttribute(n,'',key);
  function normalized(node) {
    const attributes = node.attributes.filter(a=>a.name.namespaceUri!=='http://www.w3.org/2000/xmlns/').map(a => [label(a),a.value]).sort(([a],[b]) => a.localeCompare(b));
    return [label(node),attributes,children(node).map(normalized)];
  }
  function loadExamples(bytes) {
    const archive = unzipSync(bytes);
    const parts = {};
    function load(key) {
      const name = key+'.xml';
      const list = children(parse(archive[name],name));
      const nodes = new Map(), duplicates = [];
      for (const node of list) {
        const id = label(node), digest = hash(JSON.stringify(normalized(node)));
        if (nodes.has(id)) {
          assert.equal(digest,nodes.get(id).digest,id);
          duplicates.push(id);
        }
        nodes.set(id,{node,digest});
      }
      parts[key] = {sha256:hash(archive[name]),raw:list.length,unique:nodes.size,duplicates};
      return nodes;
    }
    const shapes = load('presetShapeDefinitions'), warps = load('presetTextWarpDefinitions');
    assert.deepEqual(parts.presetShapeDefinitions.duplicates,['upDownArrow']);
    assert.equal(warps.size,40);
    return {shapes,warps,summary:{sha256:hash(bytes),...parts}};
  }

  const prior = loadExamples(previousZip), latest = loadExamples(currentZip);
  assert.equal(prior.shapes.size,186);
  assert.equal(latest.shapes.size,187);
  for (const [key,warp] of prior.warps) assert.equal(latest.warps.get(key)?.digest,warp.digest,key);
  const added = [...latest.shapes.keys()].filter(k => !prior.shapes.has(k));
  const changed = [...prior.shapes.keys()].filter(k => prior.shapes.get(k).digest !== latest.shapes.get(k)?.digest);
  assert.deepEqual(added,['upArrow']);
  assert.deepEqual(changed,['circularArrow','wedgeEllipseCallout','wedgeRectCallout','wedgeRoundRectCallout']);

  const expectedDefaults = {
    CT_LineEndProperties:{w:'med',len:'med'}, CT_LineProperties:{algn:'ctr'},
    CT_LinearShadeProperties:{ang:'0',scaled:'1'}, CT_PathShadeProperties:{path:'shape'},
    CT_TextCharacterProperties:{noProof:'0'},
    CT_TextBodyProperties:{vertOverflow:'overflow',horzOverflow:'overflow',vert:'horz',wrap:'square',
      lIns:'91440',tIns:'45720',rIns:'91440',bIns:'45720',numCol:'1',spcCol:'0',rtlCol:'false',
      fromWordArt:'false',anchor:'t',anchorCtr:'false',forceAA:'false',compatLnSpc:'false'},
  };
  function schema(root,folder) {
    const bytes = readFileSync(join(root,folder,'dml-main.xsd'));
    const doc = parse(bytes,'dml-main.xsd');
    const declaration = name => children(doc).find(e => attr(e,'name')===name);
    const all = (type,kind) => findOoxmlElements(declaration(type),'http://www.w3.org/2001/XMLSchema',kind);
    const names = all('ST_ShapeType','enumeration').map(e => attr(e,'value'));
    assert.deepEqual(names.sort(),[...latest.shapes.keys()].sort());
    const wild = attr(all('CT_GraphicalObjectData','any')[0],'processContents') ?? 'strict';
    const defaults = Object.fromEntries(Object.keys(expectedDefaults).map(type => [type,Object.fromEntries(
      all(type,'attribute').filter(a=>attr(a,'default')!==undefined).map(a=>[attr(a,'name'),attr(a,'default')]))]));
    return {sha256:hash(bytes),enumCount:names.length,themeManager:!!declaration('themeManager'),wild,defaults};
  }
  const schemas = {};
  for (const [family,folder] of [['strict','schema1'],['transitional','schema4']]) {
    const a = schema(old,folder), b = schema(current,folder);
    assert.deepEqual([a.themeManager,b.themeManager,a.wild,b.wild],[true,false,'strict','lax']);
    const additions = Object.fromEntries(Object.keys(expectedDefaults).map(key => [key,Object.fromEntries(
      Object.entries(b.defaults[key]).filter(([name]) => !Object.hasOwn(a.defaults[key],name)))]));
    const expected = structuredClone(expectedDefaults);
    if (family==='strict') Object.assign(expected.CT_TextBodyProperties,{rot:'0',spcFirstLastPara:'false'});
    assert.deepEqual(additions,expected);
    schemas[family] = {old:a,edition5:b,bodyDefaultsAdded:Object.keys(additions.CT_TextBodyProperties).length};
  }

  // The custom geometry reader provides a second input path, independent of the worksheet preset tables.
  const values = x => ({
    paths:x.paths.map(p => [p.d,p.width,p.height,p.fill,p.stroke]),
    handles:x.handles.map(h => [h.kind,h.x,h.y,h.limits]),
    sites:x.connections.map(c => [c.degrees,c.x,c.y]),
    bounds:x.textBounds
  });
  const probes = [];
  let checked = 0;
  for (const [preset,{node}] of latest.shapes) {
    const custom = {children:[{...node,name:{localName:'custGeom',namespaceUri:'http://purl.oclc.org/ooxml/drawingml/main'}}]};
    const source = readDrawingShapeGeometry(custom,100,100).source;
    const special = [...added,...changed].includes(preset);
    const edits = preset==='upArrow' ? {adj1:75000} : preset==='circularArrow' ? {adj5:0} : {adj1:0,adj2:0};
    for (const [width,height] of [[220,110],[97,211]]) {
      for (const edit of special ? [{},edits] : [{}]) {
        const adjustments = Object.entries(edit).map(([name,v])=>({name,formula:'val '+v}));
        const expected = values(resolveDrawingShapeGeometry({kind:'preset',preset,source,adjustments},width,height));
        const actual = values(resolveDrawingShapeGeometry({kind:'preset',preset,adjustments},width,height));
        assert.deepEqual(actual,expected,preset+' '+width+'×'+height+' '+JSON.stringify(edit));
        assert.ok(actual.paths.length>0 && actual.paths.every(([d])=>d&&!/NaN|Infinity/u.test(d)),preset);
        if (special) probes.push({preset,width,height,edit,pathsHash:hash(JSON.stringify(actual.paths)),handles:actual.handles,sites:actual.sites});
        checked++;
      }
    }
  }
  console.log(JSON.stringify({previous:prior.summary,edition5:latest.summary,added,changed,schemas,checked,probes},null,2));

});
