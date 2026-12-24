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
import assert from 'node:assert/strict';
import {strFromU8,strToU8,zipSync,unzipSync} from 'fflate';
import {chartLayer} from './docx-checks/drawing/chart-user-shapes.mjs';
import {sampleHash,digest,anchor,layer,verifyPart} from './docx-chart-table.mjs';

const content='http://schemas.microsoft.com/office/drawing/2010/chartDrawing';
const drawing='http://schemas.microsoft.com/office/drawing/2010/main';
const math='http://schemas.openxmlformats.org/officeDocument/2006/math';
const mc='http://schemas.openxmlformats.org/markup-compatibility/2006';
const target='customXml/inspection-ink.xml',rels='word/drawings/_rels/inspection-overlay.xml.rels';
const ink='<ink xmlns="http://www.w3.org/2003/InkML"><definitions><context xml:id="drawing"><inkSource xml:id="pen">'+
  '<traceFormat><channel name="X" type="integer"/><channel name="Y" type="integer"/></traceFormat></inkSource></context>'+
  '<brush xml:id="pen1"><brushProperty name="color" value="#184F80"/><brushProperty name="width" value="0.06" units="cm"/></brush>'+
  '</definitions><trace xml:id="outline" contextRef="#drawing" brushRef="#pen1">0 33, 15 60, 87 7, 105 16</trace></ink>';
const alternate=(prefix,active,fallback)=>'<mc:AlternateContent xmlns:mc="'+mc+'" xmlns:a14="'+drawing+'" xmlns:cdr14="'+content+'" xmlns:m="'+math+'">'+
  '<mc:Choice Requires="'+prefix+'">'+active+'</mc:Choice><mc:Fallback>'+fallback+'</mc:Fallback></mc:AlternateContent>';
const shape=(id,name,body)=>'<cdr:sp><cdr:nvSpPr><cdr:cNvPr id="'+id+'" name="'+name+'"/><cdr:cNvSpPr/></cdr:nvSpPr>'+
  '<cdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></cdr:spPr>'+
  '<cdr:txBody><a:bodyPr/><a:lstStyle/><a:p>'+body+'</a:p></cdr:txBody></cdr:sp>';
const run=t=>'<a:r><a:t>'+t+'</a:t></a:r>';
const fraction='<a14:m><m:oMath><m:f><m:num><m:r><m:t>27</m:t></m:r></m:num>'+
  '<m:den><m:r><m:t>9</m:t></m:r></m:den></m:f></m:oMath></a14:m>';
const formula=shape(48,'Rate',run('流量＝')+fraction+run('立方米／秒'));
const group=extra=>'<cdr:grpSp><cdr:nvGrpSpPr><cdr:cNvPr id="49" name="Review"/><cdr:cNvGrpSpPr/></cdr:nvGrpSpPr>'+
  '<cdr:grpSpPr/>'+shape(50,'Intake',run('North basin'))+extra+'</cdr:grpSp>';
const link='<cdr14:contentPart r:id="annotations" bwMode="gray"><cdr14:nvContentPartPr><cdr14:cNvPr id="52" name="Outline"/>'+
  '<cdr14:cNvContentPartPr><a14:cpLocks noSelect="0"/></cdr14:cNvContentPartPr></cdr14:nvContentPartPr>'+
  '<cdr14:nvPr fPublished="1"/><cdr14:xfrm><a:off x="-420" y="700"/><a:ext cx="2286000" cy="914400"/></cdr14:xfrm></cdr14:contentPart>';
export function chartExtensionCopy(bytes,alter=()=>{}){
  assert.equal(digest(bytes),sampleHash);
  const {attr,setup}=chartLayer(bytes);
  const annotation=anchor(alternate('cdr14',group(link),group('')));
  const text=anchor(alternate('a14',formula,shape(48,'Unselected',run('27/9'))));
  const xml=strFromU8(setup[layer]).replace('</c:userShapes>',text+annotation+'</c:userShapes>');
  const parts={xml,manifest:strFromU8(setup['[Content_Types].xml']).replace('</Types>',
    '<Override PartName="/'+target+'" ContentType="application/inkml+xml"/></Types>'),
    ink,relationships:'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
      '<Relationship Id="annotations" Type="'+attr+'/customXml" Target="../../customXml/inspection-ink.xml"/></Relationships>'};
  alter(parts);
  for(const [path,text] of [[layer,parts.xml],['[Content_Types].xml',parts.manifest],[rels,parts.relationships],[target,parts.ink]])
    setup[path]=strToU8(text);
  return zipSync(setup);
}
export const remove={kind:'word.updateChart',drawingId:'11',userShape:{id:'49',expectedName:'Review',
  removeContent:{id:'52',name:'Outline',relationshipId:'annotations'}}};
export function verifyChartInk(bytes,input){
  const proof=verifyPart(input,bytes);
  const source=unzipSync(input),after=unzipSync(bytes);
  const expected=strFromU8(source[layer]);
  assert.ok(expected.includes(link));
  assert.equal(strFromU8(after[layer]),expected.replace(link,''));
  return {...proof,ink:digest(after[target]),relationships:digest(after[rels])};
}
export function checkMembers(members,removed=false){
  assert.deepEqual(members.map(m=>m.id),['45','46','48','49']);
  const [equation,group]=members.slice(2);
  assert.equal(equation.name,'Rate');
  const [[before,{ast},after]]=equation.equations;
  assert.deepEqual([before.text,ast.name,after.text],['流量＝','oMath','立方米／秒']);
  const [fraction]=ast.children;
  assert.equal(fraction.name,'f');
  assert.deepEqual(fraction.children.map(n=>[n.name,n.children[0].children[0].children[0].text]),[['num','27'],['den','9']]);
  assert.equal(group.name,'Review');assert.equal(group.childCount,removed?1:2);
  if (removed) assert.equal(group.contentParts,undefined);
  else {
    const [{ink,...properties}]=group.contentParts;
    assert.deepEqual(properties,{...remove.userShape.removeContent,locked:false,published:true,mode:'gray',
      offset:{x:-420,y:700},extent:{cx:2286000,cy:914400}});
    assert.equal(ink.partPath,target);
    assert.deepEqual(ink.traces.map(t=>[t.id,t.points.map(p=>[p.x,p.y])]),[['outline',[[0,33],[15,60],[87,7],[105,16]]]]);
  }
}
