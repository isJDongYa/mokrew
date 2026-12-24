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
import {createHash} from 'node:crypto';
import {zipSync,unzipSync,strFromU8,strToU8} from 'fflate';

export const parts=['word/diagrams/data1.xml','word/diagrams/drawing1.xml'];
const model='http://schemas.microsoft.com/office/drawing/2010/diagram';
const numbers='http://schemas.microsoft.com/office/drawing/2016/11/diagram';
const styles='http://schemas.microsoft.com/office/drawing/2016/12/diagram';
const point='{EF3BFE3A-5852-4155-9CEF-04A7F37CD8D8}';
const background='{B3A3FC39-A9F3-427C-A940-E03BD913C0BD}';
const hash=b=>createHash('sha256').update(b).digest('hex');
const unique=(s,old,value)=>{
  assert.equal(s.split(old).length,2);
  return s.replace(old,value);
};
const fill=color=>'<a:solidFill><a:srgbClr val="'+color+'"/></a:solidFill>';
const level=(n,storage,marker)=>'<num:autoBuNodeInfo lvl="'+n+'" ptType="'+storage+'"><num:buPr prefix="Gate " leadZeros="1">'+
  marker+'</num:buPr></num:autoBuNodeInfo>';
const ext=(uri,value)=>'<a:ext uri="'+uri+'">'+value+'</a:ext>';
const extensions=[
  ext('{E40237B7-FDA0-4F09-8148-C483321AD2D9}','<desc:cNvPr xmlns:desc="'+model+'" id="26" name="Canal" descr="Inspection schedule" title="Canal crew"/>'),
  ext('{C62137D5-CB1D-491b-B009-E17868A290BF}','<desc:recolorImg xmlns:desc="'+model+'" val="1"/>'),
  ext(numbers,'<num:autoBuNodeInfoLst xmlns:num="'+numbers+'">'+
    level(2,'parTrans','<a:buAutoNum type="arabicPeriod" startAt="3"/>')+level(3,'sibTrans','<a:buChar char="◆"/>')+'</num:autoBuNodeInfoLst>'),
  ext(styles+'/list','<style:lstStyle xmlns:style="'+styles+'"><a:defPPr algn="ctr"/><a:lvl3pPr algn="l"><a:defRPr sz="1150"/></a:lvl3pPr>'+
    '<a:lvl4pPr algn="r"><a:defRPr sz="1300"/></a:lvl4pPr></style:lstStyle>'),
  ext(styles+'/shape','<style:spPr xmlns:style="'+styles+'">'+fill('3C6742')+'<a:ln w="19050">'+fill('644238')+'</a:ln></style:spPr>'),
].join('');
export function annotatedDiagram(bytes,alter=xml=>xml){
  assert.equal(hash(bytes),'a49c12be6ebe9b44ad28d89c89be5f61012679f4b348773a457f51c6e7fff414');
  const copy=unzipSync(bytes);
  const pt='<dgm:pt modelId="'+point+'"><dgm:prSet/>';
  const source=unique(strFromU8(copy[parts[0]]),pt+'<dgm:spPr/>',pt+'<dgm:spPr>'+fill('8F2D42')+'</dgm:spPr>');
  copy[parts[0]]=strToU8(unique(source,'<dgm:extLst>','<dgm:extLst>'+alter(extensions)));
  const cache=strFromU8(copy[parts[1]]);
  const tag='<dsp:sp modelId="'+background+'">';
  const start=cache.indexOf(tag);
  assert.ok(start>0);const target=cache.slice(start,cache.indexOf('</dsp:sp>',start));
  const colored=target.replace(/<a:solidFill>.*?<\/a:solidFill>/u,fill('8F2D42'));
  assert.notEqual(target,colored);
  copy[parts[1]]=strToU8(unique(cache,target,colored));
  return zipSync(copy);
}

export const diagramBlock=w=>w.blocks.find(b=>b.drawingKind==='diagram');
export const options=d=>d.definitions.find(item=>item.part==='data').options;
export const properties=d=>options(d).filter(item=>/^data\.(?:ext|point)\[/u.test(item.key));
export function inspectArchive(bytes,input){
  const a=unzipSync(input),b=unzipSync(bytes);
  assert.deepEqual(Object.keys(b).sort(),Object.keys(a).sort());
  assert.deepEqual(Object.keys(a).filter(p=>hash(a[p])!==hash(b[p])).sort(),parts);
  const tail=data=>strFromU8(data[parts[0]]).split('<dgm:extLst>').at(-1);
  assert.ok(tail(a).startsWith(extensions));assert.equal(tail(b),tail(a));
  return {input:hash(input),saved:hash(bytes),extensions:hash(tail(a)),parts};
}

export function branch(d){
  const props=properties(d);
  assert.ok(props.every(p=>p.readOnly && !p.issue));
  const read=key=>{
    const rows=props.filter(p=>p.key==='data.'+key);
    assert.equal(rows.length,1,key);
    return rows[0].value;
  };
  const group=(prefix,...keys)=>keys.map(key=>read(prefix+key));
  assert.deepEqual(group('ext[0].cNvPr','@id','@name','@descr','@title'),['26','Canal','Inspection schedule','Canal crew']);
  assert.equal(read('ext[1].recolorImg@val'),'1');
  const numbering='ext[2].autoBuNodeInfoLst.autoBuNodeInfo';
  assert.deepEqual(group(numbering+'[0]','@lvl','@ptType','.buPr@prefix','.buPr@leadZeros','.buPr.buAutoNum@type','.buPr.buAutoNum@startAt'),
    ['2','parTrans','Gate ','1','arabicPeriod','3']);
  assert.deepEqual(group(numbering+'[1]','@lvl','@ptType','.buPr.buChar@char'),['3','sibTrans','◆']);
  assert.equal(read('ext[3].lstStyle.defPPr[0]@algn'),'ctr');
  const color='.solidFill[0].srgbClr[0]@val';
  assert.deepEqual(group('ext[4].spPr',color,'.ln[0]@w','.ln[0]'+color),['3C6742','19050','644238']);
  assert.equal(read('point['+point+'].spPr'+color),'8F2D42');
  const item=id=>d.nodes.find(n=>n.id===id);
  const get=name=>d.hierarchy.find(node=>node.title===name);
  const moving=get('Gauge log'),child=get('Gauge audit');
  assert.equal(moving.id,point);
  const raised=moving.depth===3;
  assert.equal(moving.depth,raised?3:4);
  const parent=raised?'Shift lead':'Intake';
  assert.equal(moving.parentId,get(parent).id);
  assert.deepEqual([child.parentId,child.depth],[point,moving.depth+1]);
  const level='ext[3].lstStyle.lvl'+moving.depth+'pPr[0]';
  const style=group(level,'@algn','.defRPr[0]@sz');
  assert.deepEqual(style,raised?['l','1150']:['r','1300']);
  const bullet=numbering+(raised?'[0]':'[1]');
  assert.equal(Number(read(bullet+'@lvl')),moving.depth-1);
  const edge=d.connections.find(e=>e.type==='parent-of'&&e.destinationId===point);
  assert.deepEqual([edge.sourceId,edge.sourceOrder],[moving.parentId,1]);
  const trans=read(bullet+'@ptType')==='parTrans'?edge.parentTransitionId:edge.siblingTransitionId;
  assert.equal(item(trans).connectionId,edge.id);
  const byId=id=>d.cachedDrawing.find(s=>s.modelId===id);
  const bg=byId(background);
  assert.equal(item(background).presentationAssociationId,point);
  assert.equal(bg.fill,'#8F2D42');
  const labels=d.hierarchy.map(node=>{
    const visible=d.connections.filter(c=>c.type==='presentation-of'&&c.sourceId===node.id);
    assert.equal(visible.length,1);
    const id=visible[0].destinationId,cache=byId(id);
    assert.equal(item(id).presentationAssociationId,node.id);
    assert.ok(cache);
    if(node.title)assert.equal(cache.label.text,node.title);
    else assert.equal(cache.label,undefined);
    return [node.id,id,node.title];
  });
  assert.deepEqual(labels.map(([, ,title])=>title).sort(),
    ['','Canal dispatch','Flow check','Gauge audit','Gauge log','Intake','Shift lead','Spillway']);
  return {parent,depth:moving.depth,style,trans,y:bg.y,ids:[point,background,edge.id,edge.parentTransitionId,edge.siblingTransitionId],
    labels:labels.sort(([a],[b])=>a.localeCompare(b)),extensionDigest:hash(JSON.stringify(props))};
}
export function promotion(a,b){
  assert.deepEqual([a.depth,b.depth],[4,3]);assert.ok(b.y<a.y);
  assert.equal(b.y,3200400/2);
  for(const key of ['labels','extensionDigest','ids'])assert.deepEqual(a[key],b[key]);
  assert.notEqual(a.trans,b.trans);assert.notDeepEqual(a.style,b.style);
}

export function restoration(a,b){
  // The native layout spaces five levels across 90% of the 3,200,400 EMU drawing.
  // Reapplying that layout differs from the original producer's coordinates.
  assert.deepEqual(b,{...a,y:Math.round(3200400*(0.05+0.9*3/5))});
}
