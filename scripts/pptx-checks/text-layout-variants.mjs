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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
import { sha256 as sha } from '../pptx-external-agent-roundtrip.mjs';
import { textFitDeck } from './support/deck.mjs';

const { name, output: dir, target, read, create, build } = await textFitDeck('text-layout-variants');
const bytes = read();
const report = { build, name, original: sha(bytes), cases: [] };
const engine=create();
const save=(file,b)=>{writeFileSync(join(dir,file),b);return sha(readFileSync(join(dir,file)))};
const start=async(id,bytes)=>{
  await engine.open({id,name,path:join(dir,id+'.pptx'),bytes,cursor:0,cleanCursor:0,history:[]});
  return engine.get(id).native;
};
const address={slideId:'256',shapeId:'3'};
const command=(name,props)=>({kind:'presentation.'+name,...address,...props});
const numberText=n=>Array.from({length:n},(_,i)=>i%10).join('');
const run=(text,fontSize=24,fontFamily='Courier New')=>({text,fontSize,fontFamily});
const first=d=>d.ast().presentation.slides[0].elements.find(s=>s.id===address.shapeId);
const detail=async(id,tag,rule)=>{
  const selector={scope:'layout',page:1,shapeId:address.shapeId,detail:true,characterLimit:240};
  const r=await engine.project(id,{view:'pptx-agent-ast',selector,target:rule});
  const box=r.pptx.boxes.items[0];
  const page=await engine.project(id,{view:'pptx-agent-page',target:rule,selector:{page:1,width:1024}});
  assert.ok(page.bytes.length>1024);
  const hash=save(tag+'.png',page.bytes);
  return {hash,box};
};
const inspect=(d)=>{
 const raw=d.serialize();
 const slide=strFromU8(unzipSync(raw)['ppt/slides/slide1.xml']);
 const scope=slide.slice(slide.indexOf('name="Shrink"')).split('</p:sp>')[0];
 return {hash:sha(raw),fit:scope.match(/<a:normAutofit[^>]*>/u)?.[0],
  spacing:scope.match(/<a:lnSpc>.*?<\/a:lnSpc>/gu)};
};
async function trial(tag,w,h,paras,properties={},options={}){
 const d=await start(tag,bytes);
 const original=first(d);
 const bounds={...original.bounds,width:Math.round(w*12700),height:Math.round(h*12700)};
 const commands=[command('setShapeText',{paragraphs:paras})];
 if(Object.keys(properties).length)commands.push(command('setTextBoxProperties',{properties}));
 if(options.p)commands.push(command('setParagraphProperties',{properties:options.p}));
 if(w!==230.4||h!==47.52||options.angle)commands.push(command('setShapeTransform',{bounds,...(options.angle?{rotation:options.angle}:{})}));
 d.apply({kind:'document.batch',commands});
 const authored=first(d);
 assert.ok(d.undo());assert.deepEqual(first(d),original);
 assert.ok(d.redo());assert.deepEqual(first(d),authored);
 const before=inspect(d),ast=d.ast(),state=d.state();
 const rule=options.steps?target:undefined;
 const {box,hash}=await detail(tag,tag,rule);
 assert.deepEqual(first(d).bounds,bounds);
 const session=d.preview({view:'presentation-playback',action:'start',snapshot:d.preview().snapshot});
 d.preview({view:'presentation-playback',action:'stop',token:session.token,snapshot:session.snapshot});
 assert.equal(d.ast(),ast);
 assert.deepEqual(d.state(),state);
 assert.deepEqual(inspect(d),before);
 const output=d.serialize();
 assert.equal(save(tag+'.pptx',output),before.hash);
 engine.close(tag);
 const cold=await start('cold',readFileSync(join(dir,tag+'.pptx')));
 const restored=await detail('cold',tag+'-reopen',rule);
 assert.deepEqual(first(cold).textBody,authored.textBody);
 assert.deepEqual(restored.box,box);
 assert.equal(restored.hash,hash);
 engine.close('cold');
 const record={tag,bounds,properties:authored.textBody.properties,paragraphs:authored.textBody.paragraphs,box,hash,...{saved:before}};
 report.cases.push(record);
 assert.equal(sha(read()), report.original);
save('layout.json',JSON.stringify(report,null,2));
 console.log(tag,box.scale,box.fitProbes?.length,box.lines.map(l=>l.end).join(','),box.limitations,before.fit);
 return record;
}
const base=[{runs:[run(numberText(41))]}];
for(const [i,[w,h]] of [[230.4,47.52],[115.2,95.04],[460.8,23.76],[230.4,23.76],[230.4,95.04]].entries()){
 const {box,bounds}=await trial('ratio-'+i,w,h,base,{}, {steps:true});
 if(i<3)assert.equal(bounds.width*bounds.height,2926080*603504);
 assert.deepEqual(box.fitAttempts.map(a=>a.scale),box.fitProbes.map(a=>a.scale));
 assert.equal(box.scale,box.fitProbes.at(-1).scale);
 assert.deepEqual(box.fitAttempts.at(-1).lineEnds,box.lines.map(l=>l.end));
}
const mixed=[{runs:[run('alpha beta gamma ',23.5),run('delta epsilon ',13.25),run('gamma theta',25.5)]},
 {runs:[run('abcdefg ',22.5),run('DEFGHI ',12.5),run('IJKLMN ',20.5)]}];
for (const [i,w] of [193.97,194,194.03].entries()){
 const {box}=await trial('columns-'+i,w,51.75,mixed,{columns:2,columnSpacing:4.25,fontScale:62.5});
 const steps=box.fitProbes;
 assert.equal(box.columns,2);
 assert.deepEqual([...new Set(box.lines.map(l=>l.column))],[0,1]);
 assert.ok(steps.length>5 && steps.length<=28);
 assert.equal(new Set(steps.map(p=>p.scale)).size,steps.length);
 assert.equal(box.scale,Math.max(...steps.filter(p=>p.fits).map(p=>p.scale)));
 assert.equal(box.expansion.amount,0);
}
const spaced=[{runs:[run('Alpha',18)]},{runs:[run('Bravo',18)]}];
const p={lineSpacing:{kind:'percent',value:130}};
const one=await trial('spacing-percent',230.4,125,spaced,{fontScale:61,lineSpaceReduction:13},{p});
const two=await trial('spacing-base',230.4,125,spaced,{fontScale:61},{p});
assert.ok(one.box.lines[1].baseline[0].y<two.box.lines[1].baseline[0].y);
assert.equal(one.box.initialScale,.61);
assert.equal(one.box.lineSpaceReduction,13);
assert.match(one.saved.fit,/lnSpcReduction="13000"/);
assert.doesNotMatch(two.saved.fit,/lnSpcReduction/);
assert.deepEqual(one.saved.spacing,two.saved.spacing);
const missing=await trial('fallback',460,130,[{runs:[run('Ab中文 العربية α→✓👩‍💻',19,'Missing Face 714c23')]}]);
const numbered=[{level:0,runs:[run('North gate\t10.5 ',16),run('Walk north then return to the gate',16)]},
 {level:1,runs:[run('East gate\t11.2 Move east then stop at end',16)]},{level:0,runs:[run('Last gate\t18.4 Continue past the exit',16)]}];
const styles={marginLeft:30,indent:-24,bullet:{kind:'number',type:'arabicPeriod',startAt:9},
 tabStops:[{position:174,alignment:'decimal'}]};
for (const w of [420,240]) await trial('list-'+w,w,310,numbered,{overflow:'none'},{p:styles});
const upright=await trial('upright',180,232,Array.from({length:13},(_,i)=>({runs:[run('第'+(i+1)+'行東京大阪東京',17,'PingFang SC')]})),
 {columns:2,columnSpacing:6,vertical:'east-asian-vertical',rightToLeftColumns:true,verticalOverflow:'clip',overflow:'none'},{angle:30});
for (const g of missing.box.characters.items) {
 const span=missing.box.fontRanges.find(s=>s.start<=g.start&&s.end>=g.end);
 const face=missing.box.fonts[span.font];
 assert.equal(face.requested,'Missing Face 714c23');
 assert.ok(face.fallback && face.reason);
 assert.equal(g.family,face.family);
 assert.ok(g.glyphIds.length>0);
}
assert.ok(missing.box.fontRanges.some(f=>f.direction==='rtl'));
assert.ok(missing.box.fonts.some(f=>f.role==='eastAsian'||/Heiti|PingFang/u.test(f.family)));
assert.equal(missing.box.characters.items.at(-1).end-missing.box.characters.items.at(-1).start,5);
const lists=report.cases.filter(c=>c.tag.startsWith('list-'));
for(const {box,paragraphs} of lists){
 assert.deepEqual(paragraphs.map(p=>p.level),[0,1,0]);
 assert.deepEqual(box.lines.map(l=>l.marker).filter(Boolean),['9.','1.','10.']);
 for(const i of [0,1,2]){
  const lines=box.lines.filter(l=>l.paragraph===i);
  assert.ok(lines.every(l=>l.baseline[0].x===lines[0].baseline[0].x));
  assert.ok(lines[0].tabs[0].end.x>lines[0].tabs[0].start.x);
 }
 assert.ok(box.lines.at(-1).baseline[0].x>box.lines[0].baseline[0].x);
}
assert.ok(lists[1].box.lines.length>lists[0].box.lines.length);
assert.deepEqual([...new Set(upright.box.lines.map(l=>l.column))],[0,1]);
assert.ok(upright.box.overflow.y>0 && upright.box.clippedRanges.length);
const vertical=await start('selection',readFileSync(join(dir,'upright.pptx')));
assert.equal(first(vertical).rotation,30);
const query=selector=>vertical.preview({view:'pptx-agent-ast',selector});
const {snapshot}=query({page:1,scope:'layout',shapeId:'3',detail:true});
const hits=[];
for(const c of [0,1]){
 const start=upright.box.lines.find(l=>l.column===c).start;
 const glyphs=upright.box.characters.items.filter(g=>g.start>=start);
 assert.ok(glyphs[0].polygon[0].x>glyphs[1].polygon[0].x && glyphs[0].polygon[0].y<glyphs[1].polygon[0].y);
 for(const g of glyphs.slice(0,3)){
  const center=key=>g.visible.reduce((s,p)=>s+p[key],0)/g.visible.length;
  const region={x:center('x')-250,y:center('y')-250,width:500,height:500};
  const hit=query({scope:'region',detail:true,snapshot,slideId:address.slideId,region}).pptx.hits.items.find(i=>i.shapeId==='3');
  assert.ok(hit?.textRanges?.some(r=>r.start===g.start && r.end===g.end));
  hits.push({c,region,ranges:hit.textRanges});
 }
}
assert.ok(upright.box.characters.items.some(g=>g.clipped&&!g.visible.length));
report.selection=hits;
engine.close('selection');
assert.equal(sha(read()), report.original);
save('layout.json',JSON.stringify(report,null,2));
