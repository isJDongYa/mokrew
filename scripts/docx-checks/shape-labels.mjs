import { installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
const { createBlankDocx } = await installed('growth.document.docx/dist/blank.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');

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

test('omitted txBox keeps a centered label on a native preset and does not invent the attribute on save',()=>{
  const s=shape();
  change(s,'Gate');
  for(const preset of ['flowChartDecision','ellipse','rect'])for(const flag of ['', ' txBox="false"']){
    const p=alter(s,xml=>xml.replace(' txBox="0"',flag).replace('prst="flowChartDecision"','prst="'+preset+'"'));
    const before=read(p);
    assert.equal(before.drawingKind,'shape');
    assert.equal(before.shapeLabel.text,'Gate');
    assert.equal(before.geometryDetail.preset,preset);
    assert.equal(before.canEditShapeText,true);
    const xml=p.readPart(path).toString();
    assert.throws(()=>p.apply({kind:'word.setTextBoxDirection',drawingId:'1',direction:'eaVert'}));
    assert.throws(()=>p.apply({kind:'word.editTextBoxParagraph',drawingId:'1',paragraphIndex:0,startOffset:0,endOffset:1,text:'Z'}));
    assert.deepEqual(read(p),before);
    change(p,'Hold');
    assert.ok(p.undo());assert.deepEqual(read(p),before);assert.ok(p.redo());
    assert.equal(p.readPart(path).toString(),xml.replace('>Gate<','>Hold<'));
    const cold=open(file,p.save());
    assert.deepEqual(read(cold).geometryDetail,before.geometryDetail);
    assert.equal(read(cold).shapeLabel.text,'Hold');
    cold.close();p.close();
  }
  for(const mutate of [
    xml=>xml.replace('txBox="0"','txBox="true"'),
    xml=>xml.replace('txBox="0"','txBox="other"'),
    xml=>xml.replace('<wsh:cNvSpPr txBox="0"/>',''),
    xml=>xml.replace('<wsh:cNvSpPr txBox="0"/>','<wsh:cNvSpPr/><wsh:cNvSpPr txBox="1"/>'),
    xml=>xml.replace(' txBox="0"','').replace('prst="flowChartDecision"','prst="line"'),
    xml=>xml.replace(' txBox="0"','').replace('prst="flowChartDecision"','prst="unknown"'),
    xml=>xml.replace(' txBox="0"','').replace('anchor="ctr"','anchor="t"'),
    xml=>xml.replace(' txBox="0"','').replace('w:val="center"','w:val="left"'),
    xml=>xml.replace(' txBox="0"','').replace('<wsh:txbx ','<wsh:txbx id="7" '),
    xml=>xml.replace(' txBox="0"','').replace('</w:r>','</w:r><w:r><w:t>Track</w:t></w:r>'),
    xml=>xml.replace('<wsh:cNvSpPr txBox="0"/>','<wsh:cNvSpPr><a:spLocks noTextEdit="1"/></wsh:cNvSpPr>'),
  ]){
    const p=alter(s,mutate),prior=p.serialize();
    assert.ok(!read(p).canEditShapeText);
    assert.throws(()=>change(p,'Hold'));
    assert.deepEqual(p.serialize(),prior);p.close();
  }
  for(const geometry of ['rect','ellipse']){
    const p=open(file,Buffer.from(createBlankDocx()));
    p.apply({kind:'word.insertTextBox',geometry,text:'Gate'});
    const cold=open(file,p.save());
    assert.equal(read(cold).drawingKind,'text-box');
    assert.throws(()=>change(cold,'Hold'));
    cold.apply({kind:'word.setTextBoxText',drawingId:'1',text:'Box'});
    assert.equal(read(cold).text,'Box');
    cold.close();p.close();
  }
  s.close();
});

test('the first label uses whole lines in the adjusted text rectangle without device or content heuristics',()=>{
  const source=shape();
  for (const [height,twips,attrs='',value='已核对！'] of [
    [68,268],[68,268,'','需要复核？'],[68,268,'','Agj Qyp'],[68,268,'','复核'.repeat(20)],
    [67.95,267],[68.05,268],[68.2,269],[72,288],[96,272],[62,288],[62.4,240],[24,240],
    [68,288,'tIns="0" bIns="0"'],[68,260,'tIns="50800" bIns="50800"'],[68,288,'wrap="none"'],
  ]) {
    const s=attrs?alter(source,x=>x.replace('wrap="square"',attrs.startsWith('wrap')?attrs:'wrap="square" '+attrs)):shape();
    const before=read(s);
    s.apply({kind:'word.setImageProperties',drawingId:'1',width:116,height,shapeText:value});
    const after=read(s),format=after.shapeLabel.paragraphFormat;
    assert.equal(after.shapeLabel.text,value);
    assert.equal(format.lineRule,'exact');assert.equal(format.lineSpacing,twips/20);
    assert.equal(format.spaceBefore,0);assert.equal(format.spaceAfter,0);
    assert.equal(after.shapeLabel.fontSize,12);
    assert.ok(s.undo());assert.deepEqual(read(s),before);
    assert.ok(s.redo());assert.deepEqual(read(s),after);
    const bytes=s.save(),files=unzipSync(bytes);
    assert.ok(strFromU8(files[path]).includes('w:line="'+twips+'" w:lineRule="exact"'));
    assert.ok(strFromU8(files[path]).includes('cy="'+Math.round(height*12700)+'"'));
    const schema=validateOoxmlSchema(new Map(Object.entries(files)),[main],'transitional');
    assert.equal(schema.checkedParts,1);assert.deepEqual(schema.issues,[]);
    const cold=open(file,bytes);
    assert.deepEqual(read(cold),after);
    cold.close();s.close();
  }
  source.close();
});

test('editing an existing label preserves authored or omitted spacing, wrap and padding',()=>{
  const source=shape();change(source,'Gate');
  for(const [rule,line,expected] of [['exact',400,20],['atLeast',360,18],['auto',300,1.25],['']]){
    const s=alter(source,xml=>xml.replace(/<w:spacing [^>]*\/>/u,
      rule?'<w:spacing w:before="75" w:after="20" w:line="'+line+'" w:lineRule="'+rule+'"/>':'')
      .replace('<w:rPr><w:sz ','<w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="SimSun"/><w:sz ')
      .replace('wrap="square"','wrap="none" tIns="50800"').replace(' txBox="0"',''));
    const before=read(s),xml=s.readPart(path).toString();
    assert.equal(before.shapeLabel.fontFamily,'Arial');assert.equal(before.shapeLabel.eastAsiaFont,'SimSun');
    assert.equal(before.shapeLabel.wrap,false);assert.equal(before.shapeLabel.insets.top,4);
    const format=before.shapeLabel.paragraphFormat;
    if(rule){
      assert.equal(format.lineSpacing,expected);assert.equal(format.spaceBefore,3.75);assert.equal(format.spaceAfter,1);
    }
    change(s,'Hold');
    const after=read(s);
    assert.deepEqual(after.shapeLabel,{...before.shapeLabel,text:'Hold'});
    assert.ok(s.undo());assert.deepEqual(read(s),before);
    assert.ok(s.redo());assert.deepEqual(read(s),after);
    const cold=open(file,s.save());
    assert.equal(cold.readPart(path).toString(),xml.replace('>Gate<','>Hold<'));
    assert.deepEqual(read(cold),after);
    cold.close();s.close();
  }
  source.close();
});
