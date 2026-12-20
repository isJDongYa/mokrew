import assert from 'node:assert/strict';
import {test} from 'node:test';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {createBlankDocx} from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/blank.js';
import {createDocxDocumentSession as open} from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
import {validateOoxmlSchema} from '../dist/tree/node_modules/@mokrew/document/dist/opc/ooxml/schemaValidation.js';

const file='caption.docx';
const path='word/document.xml';
const main={path,contentType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'};
const read=s=>s.read({scope:'drawings',id:'1'}).word.item;
const change=(s,shapeText)=>s.apply({kind:'word.setImageProperties',drawingId:'1',shapeText});
const shape=()=>{
  const s=open(file,Buffer.from(createBlankDocx()));
  s.apply({kind:'word.insertShape',geometry:'flowChartDecision',width:150,height:90});
  return s;
};
const alter=(s,run)=>{
  const files=unzipSync(s.save());
  const xml=strFromU8(files[path]);
  const next=run(xml);
  assert.notEqual(next,xml);
  files[path]=strToU8(next);
  return open(file,Buffer.from(zipSync(files)));
};
test('a shape owns one editable native label and remains a shape across reload',()=>{
  const s=shape(),before=read(s);
  assert.ok(before.canEditShapeText);
  change(s,'检查 <A & B>');
  const first=read(s);
  assert.equal(first.drawingKind,'shape');assert.equal(first.shapeLabel.text,'检查 <A & B>');
  assert.deepEqual(before.geometryDetail,first.geometryDetail);
  change(s,' 合格 ');
  const after=read(s);
  assert.equal(after.text,' 合格 ');
  assert.ok(s.undo());assert.deepEqual(read(s),first);
  assert.ok(s.redo());assert.deepEqual(read(s),after);
  const bytes=s.save(),files=unzipSync(bytes);
  const xml=strFromU8(files[path]);
  assert.match(xml,/<wsh:cNvSpPr txBox="0"/u);
  assert.equal(xml.match(/<wsh:txbx\b/gu)?.length,1);
  assert.match(xml,/<w:t[^>]*xml:space="preserve"[^>]*> 合格 <\/w:t>/u);
  const check=validateOoxmlSchema(new Map(Object.entries(files)),[main],'transitional');
  assert.equal(check.checkedParts,1);assert.deepEqual(check.issues,[]);
  const cold=open(file,bytes);
  assert.deepEqual(read(cold),after);
  cold.close();s.close();
});
test('text boxes, linked stories, additional runs and text locks cannot be overwritten by a label',()=>{
  const s=shape();
  assert.throws(()=>change(s,'a\nb'));
  change(s,'保留');
  for(const mutate of [
    xml=>xml.replace('txBox="0"','txBox="1"'),
    xml=>xml.replace('<wsh:txbx ','<wsh:txbx id="2" '),
    xml=>xml.replace('</w:t></w:r>','</w:t></w:r><w:r><w:t>第二段文字</w:t></w:r>'),
    xml=>xml.replace('<wsh:cNvSpPr txBox="0"/>','<wsh:cNvSpPr txBox="0"><a:spLocks noTextEdit="1"/></wsh:cNvSpPr>'),
  ]){
    const p=alter(s,mutate),before=p.serialize();
    assert.ok(!read(p).canEditShapeText);
    assert.throws(()=>change(p,'覆盖'));
    assert.deepEqual(p.serialize(),before);
    p.close();
  }
  s.close();
});
test('callout tip adjustment keeps the native paragraph and rejects locked or rich shapes',()=>{
  const s=open(file,Buffer.from(createBlankDocx()));
  s.apply({kind:'word.insertShape',geometry:'wedgeRectCallout'});
  change(s,'测点');
  const before=read(s);
  const command={kind:'word.setImageProperties',drawingId:'1',shapeAdjustment:{handle:0,values:{adj1:24000,adj2:72000}}};
  s.apply(command);
  const after=read(s);
  assert.deepEqual(after.shapeLabel,before.shapeLabel);
  assert.notDeepEqual(after.geometryDetail.paths,before.geometryDetail.paths);
  for(const mutate of [
    xml=>xml.replace('txBox="0"','txBox="1"'),
    xml=>xml.replace('</w:t></w:r>','</w:t></w:r><w:r><w:t>固定</w:t></w:r>'),
    xml=>xml.replace('<wsh:cNvSpPr txBox="0"/>','<wsh:cNvSpPr txBox="0"><a:spLocks noAdjustHandles="1"/></wsh:cNvSpPr>'),
  ]){
    const p=alter(s,mutate),prior=p.serialize();
    assert.throws(()=>p.apply(command));
    assert.deepEqual(p.serialize(),prior);p.close();
  }
  s.close();
});

test('only simple centered labels can move into a group, rich and linked stories remain separate',()=>{
  const s=shape();
  change(s,'Gasket');
  s.apply({kind:'word.insertShape',geometry:'rect',width:72,height:40});
  for(const [i,drawingId] of ['1','2'].entries())s.apply({kind:'word.setImageProperties',drawingId,placement:'floating',
    horizontalRelativeFrom:'page',verticalRelativeFrom:'page',horizontalOffset:80+190*i,verticalOffset:150,wrap:'none'});
  const group={kind:'word.groupShapes',drawingIds:['1','2']};
  for(const mutate of [
    xml=>xml.replace('txBox="0"','txBox="1"'),
    xml=>xml.replace('<wsh:txbx ','<wsh:txbx id="3" '),
    xml=>xml.replace('</w:t></w:r>','</w:t></w:r><w:r><w:t>Separate</w:t></w:r>'),
  ]) {
    const protectedBox=alter(s,mutate),prior=protectedBox.serialize();
    assert.throws(()=>protectedBox.apply(group));
    assert.deepEqual(protectedBox.serialize(),prior);
    protectedBox.close();
  }
  const label=read(s).shapeLabel;
  s.apply(group);
  const cold=open(file,s.save());
  const [{id}]=cold.read({scope:'drawings'}).word.items;
  const items=cold.read({scope:'drawings',id}).word.item.group.items[0].items;
  assert.deepEqual(items.find(item=>item.modelId==='1').shapeLabel,label);
  cold.apply({kind:'word.ungroupShapes',drawingId:id});
  assert.deepEqual(read(cold).shapeLabel,label);
  cold.close();s.close();
});
