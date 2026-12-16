import assert from 'node:assert/strict';
import { floatFixtures,probe } from './check-docx-page-geometry-desktop.mjs';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';

export const reachFiles=floatFixtures;
const para=(n,contents,br='')=>'<w:p w14:paraId="6450000'+n+'"><w:pPr>'+br+'<w:spacing w:before="0" w:after="0"/></w:pPr>'+contents+'</w:p>';
const text=value=>'<w:r><w:t>'+value+'</w:t></w:r>';
const id=n=>'word:para:6450000'+n;
const frame=n=>'.document-body .word-floating-layer [data-word-picture="'+n+'"]';
const near=(a,b)=>assert.ok(Math.abs(a-b)<1,a+' vs '+b);
function prepare(xml){
  const original=xml.match(/<w:drawing>.*?<\/w:drawing>/gu);
  const axis=(letter,target,value)=>'<wp:position'+letter+' relativeFrom="'+target+'">'+(typeof value==='string'?
    '<wp:align>'+value+'</wp:align>':'<wp:posOffset>'+Math.round(value*12700)+'</wp:posOffset>')+'</wp:position'+letter+'>';
  const picture=(i,h,x,y,cell=true,width=40)=>'<w:r>'+original[i-1].replace(/<wp:wrapTight.*?<\/wp:wrapTight>/u,'<wp:wrapNone/>')
    .replace(/<wp:positionH.*?<\/wp:positionV>/u,axis('H',h,x)+axis('V','paragraph',y))
    .replaceAll(/cx="\d+" cy="\d+"/gu,'cx="'+width*12700+'" cy="254000"')
    .replace('layoutInCell="1"','layoutInCell="'+Number(cell)+'"')+'</w:r>';
  const row=(n,inner)=>'<w:tr><w:trPr><w:trHeight w:val="940"/></w:trPr><w:tc>'+para(n,text('Log'))+'</w:tc>'+
    '<w:tc>'+para(n+1,text('Ref')+inner)+'</w:tc></w:tr>';
  const table='<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="3380"/><w:tblLayout w:type="fixed"/></w:tblPr>'+
    '<w:tblGrid><w:gridCol w:w="1300"/><w:gridCol w:w="2080"/></w:tblGrid>'+
    row(2,picture(2,'column','right',11))+row(4,picture(3,'column',0,13,false))+'</w:tbl>';
  const block=para(0,text('Column one')+'<w:r><w:br w:type="column"/></w:r>')+
    para(1,text('Column two')+picture(1,'column',12,0))+table+
    para(6,text('Wide')+picture(4,'page',10,60,true,540),'<w:pageBreakBefore/>')+
    para(7,text('Below')+picture(5,'page',22,100))+
    '<w:sectPr><w:pgSz w:w="9100" w:h="9350"/><w:pgMar w:left="720" w:right="720" w:top="600" w:bottom="600" w:header="240" w:footer="240" w:gutter="0"/><w:cols w:num="2" w:space="760"/></w:sectPr>';
  return xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+block+'</w:body>');
}
function measure(){
  return [1,2,3,4,5].map(id=>{
    const image=document.querySelector('.document-body .word-floating-layer [data-word-picture="'+id+'"]');
    const origin=document.querySelector('[data-word-floating-origin="'+id+'"]');
    const page=image.closest('[data-document-page]'),b=page.getBoundingClientRect();
    const rect=image.getBoundingClientRect(),p=origin.closest('p').getBoundingClientRect();
    const td=origin.closest('td')?.getBoundingClientRect(),column=origin.closest('.word-column')?.getBoundingClientRect();
    return {id,x:rect.x-b.x,y:rect.y-b.y,width:rect.width,height:rect.height,page:Number(page.dataset.documentPage),paper:b.width,
      para:image.dataset.wordFloatingAnchor,refY:p.top-b.y,column:column&&column.left-b.x,
      cell:td&&[td.left-b.x,td.right-b.x],plane:image.closest('[data-word-float-plane]')?.dataset.wordFloatPlane};
  });
}
export async function checkFloatAnchors(c){
  const t=probe(c,reachFiles[0]),d=localDocxDriver(c);
  t.prepare(prepare);await t.open();
  const check=async(tag,wide)=>{
    const read=()=>c.evaluate('('+measure+')()');
    await c.until(()=>c.evaluate('Boolean(document.querySelector('+JSON.stringify(frame(5))+'))'),'fifth float');
    const rows=await read(),pages=await t.pages(tag+'-layout');
    const item=(await t.read({scope:'drawings',id:'4'})).item;
    t.report(tag,{rows,anchor:item.anchor,width:item.width});
    const [col,inside,outside,large,behind]=rows;
    assert.ok(col.column>300);near(col.x,col.column+16);
    assert.equal(col.para,id(1));
    assert.equal(inside.para,id(3));near(inside.x+inside.width,inside.cell[1]);near(inside.y,inside.refY+44/3);
    assert.equal(outside.para,id(5));near(outside.x,outside.column);near(outside.y,outside.refY+52/3);
    assert.ok(outside.x<outside.cell[0]-50);
    assert.equal(large.plane,'front');assert.equal(large.para,id(6));assert.equal(behind.plane,'behind');
    near(large.x,40/3);near(large.width,wide?720:240);
    assert.equal(large.x+large.width>large.paper,wide);
    const warning=pages.flatMap(p=>p.metrics.decisions).find(a=>a.nodeId==='4'&&a.reason==='float-overflow'&&a.required>a.available);
    assert.equal(!!warning,wide,'overwide float diagnosis');
    if(warning){near(warning.required,large.width);near(warning.available,large.paper-large.x)}
    assert.equal(item.width,wide?540:180);
    return rows;
  };
  await c.shot('float-cells');
  const start=await check('start',true);
  await c.evaluate('document.querySelector('+JSON.stringify(frame(4))+').scrollIntoView({block:"center"})');
  await c.mouseClick(frame(4));await d.observe(frame(4)+'[data-selected]');
  await c.shot('float-overflow');
  await t.edit({kind:'word.setImageProperties',drawingId:'4',width:180,height:20});
  const wait=async width=>c.until(()=>c.evaluate('Math.abs(document.querySelector('+JSON.stringify(frame(4))+')?.getBoundingClientRect().width-'+width+')<1'),'resize floating image');
  await wait(240);const fit=await check('fitted',false);
  await d.history('撤销');await wait(720);assert.deepEqual(await check('undo',true),start);
  await d.history('重做');await wait(240);assert.deepEqual(await check('redo',false),fit);
  await t.reopen();await wait(240);assert.deepEqual(await check('reopened',false),fit);
  await c.shot('float-after');
  c.passed('LY-14');
}
