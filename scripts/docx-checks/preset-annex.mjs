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
import { installed } from '../document-check.mjs';
// Compare desktop observations against the supplied ISO geometry attachment,
// independent of the application's compiled-in preset table.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,readdirSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
const { parseOoxmlXml } = await installed('document/dist/opc/ooxml/xmlAst.js');
const { readDrawingShapeGeometry } = await installed('document/dist/drawing/shapeGeometry.js');
const { resolveDrawingShapeGeometry } = await installed('document/dist/drawing/shape-geometry-core.js');

const { readWordShapeGeometry } = await installed('growth.document.docx/dist/engine/docxRuntime/parser/wordShapeGeometry.js');
const { readSlideGeometry } = await installed('growth.document.pptx/dist/engine/pptxRuntime/presentation/slideGeometry.js');

const [annex,output,...desktop]=process.argv.slice(2);
assert.ok(annex && output && desktop.length,'Supply the ISO geometry ZIP, output JSON and desktop evidence directories');
const sha=data=>createHash('sha256').update(data).digest('hex');
const xml=unzipSync(readFileSync(annex))['presetShapeDefinitions.xml'];
assert.equal(sha(xml),'a546e36a44aa44cfdde6cd9d28380081bb232505490c98d21fa39bb193051843');
const elements=node=>node.children.filter(n=>n.kind==='element');
const nodes=elements(elements(parseOoxmlXml(Buffer.from(xml).toString(),'presetShapeDefinitions.xml'))[0]);
const definitions=new Map();
const normalized=node=>[node.name.namespaceUri,node.name.localName,node.attributes.map(a=>[a.name.qualifiedName,a.value]).sort(),elements(node).map(normalized)];
for(const node of nodes){
  const preset=node.name.localName,hash=sha(JSON.stringify(normalized(node)));
  if(definitions.has(preset)){
    assert.equal(definitions.get(preset).hash,hash,'conflicting geometry '+preset);
    continue;
  }
  const source=readDrawingShapeGeometry({children:[{...node,name:{...elements(node)[0].name,localName:'custGeom'}}]},1,1).source;
  definitions.set(preset,{source,hash});
}
const readers={word:readWordShapeGeometry,slides:readSlideGeometry};
const project=result=>({paths:result.paths.map(({d,fill,stroke})=>({d,fill,stroke})),
  handles:result.handles,connections:result.connections,textBounds:result.textBounds});
const cross=[];
for(const [preset,{source}] of definitions){
  const values=preset==='upArrow'?[{adj1:35000,adj2:23000}]:preset==='circularArrow'?[{adj5:0}]:
    preset.startsWith('wedge')?[{adj1:0,adj2:0},{adj1:15000,adj2:20000},{adj1:-70000,adj2:-45000}]:[];
  for(const [w,h] of [[220,110],[97,211]])for(const edits of [{},...values]){
    const adjustments=Object.entries(edits).map(([name,value])=>({name,formula:'val '+value}));
    const expected=project(resolveDrawingShapeGeometry({kind:'custom',source,adjustments},w,h));
    const xml='<a:spPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:prstGeom prst="'+preset+'"><a:avLst>'+
      adjustments.map(({name,formula})=>'<a:gd name="'+name+'" fmla="'+formula+'"/>').join('')+'</a:avLst></a:prstGeom></a:spPr>';
    const properties=elements(parseOoxmlXml(xml,'geometry.xml'))[0];
    for(const [format,read] of Object.entries(readers)){
      const result=read(properties,w,h);
      assert.equal(result.preset,preset);
      assert.deepEqual(project(result),expected,format+' '+preset);
    }
    assert.deepEqual(project(resolveDrawingShapeGeometry({kind:'preset',preset,adjustments},w,h)),expected,'sheet '+preset);
    cross.push({preset,w,h,edits,digest:sha(JSON.stringify(expected))});
  }
}
const tested=new Map();
for(const directory of desktop){
  for(const file of readdirSync(directory).filter(name=>/^limits-\d+-proof\.json$/u.test(name))){
    for(const {preset,name,handle,side,value,paths,text,handles,connections} of JSON.parse(readFileSync(join(directory,file)))){
      const key=[preset,handle,name,side].join('/');
      assert.ok(!tested.has(key),key);
      const {source,hash}=definitions.get(preset);
      const result=resolveDrawingShapeGeometry({kind:'custom',source,adjustments:[{name,formula:'val '+value}]},2032000,914400);
      assert.deepEqual(paths,result.paths.map(p=>p.d),key);
      assert.deepEqual(text,result.textBounds,key);
      assert.deepEqual(handles,result.handles,key);
      assert.deepEqual(connections,result.connections,key);
      tested.set(key,{hash,value});
    }
  }
}
assert.equal(tested.size,574);
writeFileSync(output,JSON.stringify({annex:sha(xml),records:nodes.length,unique:definitions.size,formats:['docx','xlsx','pptx'],cross,tested:Object.fromEntries(tested)},null,2)+'\n');
console.log('Compared '+tested.size+' DOCX handle endpoints with the 2026 geometry attachment.');
