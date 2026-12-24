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
import { buildId, installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
const { createPptxDocumentSession: open } = await installed('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const [root,dir]=process.argv.slice(2);
mkdirSync(dir,{recursive:true});
const sha=b=>createHash('sha256').update(b).digest('hex');
const name='pptx-44-native-table-conflicting-borders.pptx',bytes=readFileSync(join(root,name));
const report={build:buildId(),name,original:sha(bytes),states:[]};
const save=(file,b)=>{writeFileSync(join(dir,file),b);return sha(readFileSync(join(dir,file)))};
// A non-default body property on a real table cell exercises the reader's
// handling of author settings before the edit commands are applied.
const items=unzipSync(bytes),part='ppt/slides/slide1.xml';
const xml=strFromU8(items[part]),index=xml.indexOf('<a:tc>');
const head=xml.slice(0,index),tail=xml.slice(index);
assert.ok(tail.startsWith('<a:tc><a:txBody><a:bodyPr />'));
items[part]=strToU8(head+tail.replace('<a:bodyPr />','<a:bodyPr><a:normAutofit fontScale="73000"/></a:bodyPr>'));
const original=open(name,zipSync(items));
const target={slideId:'256',shapeId:'6'};
const resize={kind:'presentation.setTableCellText',...target,cellId:'6:cell:0:0',
 paragraphs:[{runs:[{text:'Cobalt dock inside the station',fontFamily:'Arial',fontSize:21}]}]};
original.apply({kind:'presentation.setShapeLocks',...target,locks:{noGrp:false}});
original.apply({kind:'presentation.groupShapes',slideId:'256',shapeIds:['5','6'],name:'Native table group'});
const prepared=original.serialize();original.close();
report.prepared=save('group.pptx',prepared);
const live=open(name,prepared);
const read=(d,selector)=>d.preview({view:'pptx-agent-ast',selector}).pptx;
function snapshot(d,stage){
 const group=d.ast().presentation.slides[0].elements.find(s=>s.name==='Native table group');
 assert.ok(group);
 const table=group.children.find(o=>o.id==='6');
 const row=table.rows.map(r=>r.height),widths=table.columns.map(c=>c.width??c);
 const inspect=(r,c)=>read(d,{scope:'table',...target,cellId:'6:cell:'+r+':'+c,detail:true});
 const left=inspect(1,0),right=inspect(1,1);
 assert.equal(right.cell.rowSpan,2);
 const edge=o=>o.effective.edges.filter(e=>e.segment==='v:1:1');
 const fit=read(d,{scope:'layout',page:1,...target,cellId:resize.cellId,detail:true}).boxes.items[0];
 const page=d.preview({view:'pptx-agent-page',selector:{page:1,width:1600}});
 const image=save(stage+'.png',page.bytes);
 const r={image,group:group.id,bounds:table.bounds,row,widths,fit,left:left.cell,right:right.cell,leftEdge:edge(left),rightEdge:edge(right)};
 report.states.push({stage,...r});
 save('table.json',JSON.stringify(report,null,2));
 return r;
}
const old=snapshot(live,'before');
live.apply({kind:'document.batch',commands:[resize,{kind:'presentation.setTableCellPaint',...target,cellId:'6:cell:1:1',
 borderSegment:true,border:{target:'left',line:{width:5,color:'#D9294B'}}}]});
const edited=snapshot(live,'after');
assert.ok(live.undo());assert.deepEqual(snapshot(live,'undo'),old);
assert.ok(live.redo());assert.deepEqual(snapshot(live,'redo'),edited);
report.saved=save('saved.pptx',live.serialize());live.close();
const cold=open(name,readFileSync(join(dir,'saved.pptx')));
assert.deepEqual(snapshot(cold,'reopen'),edited);
cold.close();

assert.equal(old.fit.initialScale,.73);
assert.equal(old.fit.scale,1);
assert.equal(edited.fit.initialScale,.73);
assert.ok(edited.fit.scale>0&&edited.fit.scale<.73);
assert.equal(edited.fit.expansion.amount,0);
assert.equal(edited.fit.lineCount,2);
assert.deepEqual(edited.row,old.row);
assert.deepEqual(edited.widths,old.widths);
assert.deepEqual(edited.bounds,old.bounds);
assert.deepEqual(edited.left,old.left);
assert.deepEqual(edited.right.textProperties,old.right.textProperties);
assert.equal(old.right.borders?.left,undefined);
assert.equal(edited.right.borders.left.width,5);
assert.equal(old.leftEdge[0].line.width,1);
assert.equal(edited.leftEdge[0].line.width,5);
assert.equal(edited.leftEdge[0].line.color,'#D9294B');
assert.deepEqual(edited.leftEdge,edited.rightEdge);
assert.equal(edited.leftEdge.length,1);
assert.notEqual(old.image,edited.image);
console.log('Group',edited.group,'scale',edited.fit.scale,'edge',edited.leftEdge[0].segment);
