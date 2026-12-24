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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas} from '@napi-rs/canvas';
import {unzipSync,zipSync,strToU8,strFromU8} from 'fflate';
import {tableDriver} from './check-pptx-table-menu-desktop.mjs';

const name='pptx-51-ole-embedded-linked-and-fallback.pptx';
export const drawingDiagramFixtures=[name];
const binary='ppt/embeddings/incident-archive.bin',image='ppt/media/ole-archive.png';
const sha=data=>createHash('sha256').update(data).digest('hex');

// A local copy holds an editable draw.io file in an OLE Package. The picture
// part is independent and must remain the source of the embedded preview.
async function withDiagram({tree,project}) {
  const {createOfficeFileAttachment,readOfficeFileAttachment}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/document/dist/opc/ooxml/embeddedFile.js')));
  const file=join(project,name),source=unzipSync(readFileSync(file)),slide='ppt/slides/slide1.xml';
  const record=strFromU8(source[slide]);
  const frame=record.match(/<p:graphicFrame>[\s\S]*?<\/p:graphicFrame>/gu)[1]
    .replaceAll('Archived incident report','Routing.drawio').replace('showAsIcon="1"','showAsIcon="0"')
    .replace('x="6200000" y="1800000"','x="7850000" y="5120000"')
    .replace('cx="5100000" cy="2700000"','cx="2860000" cy="1420000"');
  source[slide]=strToU8(record.replace(/(<p:grpSpPr\/>)[\s\S]*(<\/p:spTree>)/u,'$1'+frame+'$2'));
  const svg='<mxfile><diagram name="Routing"><mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>'+
    [[2,25,'A','#246882'],[3,305,'B','#21856d']].map(([id,x,v,color])=>'<mxCell id="'+id+'" value="'+v+
      '" style="fillColor='+color+';fontColor=#ffffff;" vertex="1" parent="1"><mxGeometry x="'+x+
      '" y="65" width="140" height="110" as="geometry"/></mxCell>').join('')+
    '<mxCell id="4" edge="1" parent="1" source="2" target="3"><mxGeometry relative="1" as="geometry"/></mxCell>'+
    '</root></mxGraphModel></diagram></mxfile>';
  source[binary]=createOfficeFileAttachment('Routing.drawio',strToU8(svg));
  const canvas=createCanvas(480,240),g=canvas.getContext('2d');
  g.fillStyle='#f2faf6';g.fillRect(0,0,480,240);
  g.fillStyle='#246882';g.fillRect(25,65,140,110);g.fillRect(165,118,140,4);
  g.fillStyle='#21856d';g.fillRect(305,65,140,110);
  g.fillStyle='#fff';g.font='bold 36px Arial';g.fillText('A',78,132);g.fillText('B',360,132);
  source[image]=canvas.toBuffer('image/png');
  writeFileSync(file,zipSync(source));
  return parts=>{
    assert.equal(sha(parts[binary]),sha(source[binary]));
    assert.equal(sha(parts[image]),sha(source[image]));
    const file=readOfficeFileAttachment(parts[binary]);
    assert.equal(file.name,'Routing.drawio');
    assert.equal(strFromU8(file.bytes),svg);
    return {embedded:sha(parts[binary]),preview:sha(parts[image]),data:sha(strToU8(svg))};
  };
}

export async function checkPptxDrawingDiagramsDesktop(context) {
  const {ui,evaluate,mouseClick,call,shot}=context;
  const verify=await withDiagram(context);
  const readState=shapes=>shapes.map(e=>({
    id:e.id,type:e.type,name:e.name,text:e.text,bounds:e.bounds,preset:e.geometry?.preset,
    start:e.startConnection,end:e.endConnection,flipH:!!e.flipHorizontal,flipV:!!e.flipVertical,
    arrow:e.line?.tailEnd?.type,anchor:e.textBody?.properties.anchor,
    file:e.embeddedObject?.sourcePartPath,fallback:e.embeddedObject?.fallback?.resourceId,
  }));
  const {wait,tab,tool,commit,finish,elements,current}=await tableDriver(context,'drawingDiagrams',name,1,readState);
  const selector=id=>'.document-body .slide-surface:not([hidden])[data-document-page="1"] [data-slide-shape="'+id+'"]';
  const key=async(key,code)=>{
    for(const type of ['rawKeyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode:code});
  };
  const preview=async()=>{
    const img=selector('5')+' .office-slide-object-preview[data-object-preview-status=ready] img';
    await wait(img,'show imported diagram preview');
    const pixels=await evaluate('(()=>{const img='+ui(img)+';const c=new OffscreenCanvas(480,240),g=c.getContext("2d");'+
      'g.drawImage(img,0,0);return [img.alt,img.naturalWidth,...[35,325].map(x=>Array.from(g.getImageData(x,80,1,1).data))]})()');
    assert.deepEqual(pixels,['Routing.drawio',480,[36,104,130,255],[33,133,109,255]]);
    return pixels;
  };
  const proof={preview:await preview()};
  const initial=await current();
  assert.equal(initial.length,1);
  const measure=async()=>{
    const shapes=await elements(),sides=[];
    for(const connector of shapes.filter(e=>e.type==='connector')){
      for(const [end,first] of [[connector.startConnection,true],[connector.endConnection,false]]){
        if(!end)continue;
        const target=shapes.find(s=>s.id===end.shapeId);
        const site=target.geometry.connections[end.index],{x,y,width,height}=connector.bounds;
        const dx=x+(first===!!connector.flipHorizontal?width:0)-target.bounds.x-site.x;
        const dy=y+(first===!!connector.flipVertical?height:0)-target.bounds.y-site.y;
        assert.ok(Math.abs(dx)<=1&&Math.abs(dy)<=1,JSON.stringify({end,dx,dy}));
        sides.push({id:connector.id,end,dx,dy});
      }
    }
    return sides;
  };
  const select=async item=>{await mouseClick(selector(item.id));await wait(selector(item.id)+'.office-active-object',item.name);await evaluate(ui(selector(item.id))+'.focus({preventScroll:true})')};
  for(const [i,label] of ['流程图','思维导图'].entries()){
    await tab('插入');
    await commit('D34-'+i,()=>tool(label),async(before,after)=>{
      assert.deepEqual(after.slice(0,before.length),before);
      const added=after.slice(before.length),nodes=added.filter(s=>s.type==='shape'),edges=added.filter(s=>s.type==='connector');
      assert.deepEqual(nodes.map(s=>s.text),i?['中心主题','分支一','分支二','分支三','分支四']:['开始','处理','结束']);
      assert.ok(nodes.every(s=>s.anchor==='middle'));
      assert.equal(edges.length,nodes.length-1);
      if(!i)assert.ok(edges.every(e=>e.arrow==='triangle'));
      assert.ok(edges.every(e=>nodes.some(n=>n.id===e.start.shapeId)&&nodes.some(n=>n.id===e.end.shapeId)));
      return {added,sites:await measure()};
    });
    const target=(await current()).find(s=>s.text===(i?'中心主题':'处理'));
    await select(target);
    await commit('D34-move-'+i,()=>key('ArrowDown',40),async(before,after)=>{
      const moved=after.find(e=>e.id===target.id);
      assert.ok(moved.bounds.y>target.bounds.y);
      return {name:target.name,y:[target.bounds.y,moved.bounds.y],sites:await measure()};
    });
  }
  const branch=(await current()).find(s=>s.text==='分支四');
  await select(branch);
  await commit('D34-delete',()=>key('Backspace',8),async(before,after)=>{
    assert.equal(after.length,before.length-1);
    assert.ok(!after.some(e=>e.id===branch.id||e.start?.shapeId===branch.id||e.end?.shapeId===branch.id));
    return {branch:branch.id,sites:await measure()};
  });
  await finish([],proof,(changed,before,after)=>{
    assert.deepEqual(changed,['ppt/slides/slide1.xml']);
    assert.deepEqual(Object.keys(after).sort(),Object.keys(before).sort());
    Object.assign(proof,verify(after));
  });
  await preview();
  await measure();
  await shot('pptx-drawingDiagrams-imported-cold');
  context.passed('U-D34');
}
