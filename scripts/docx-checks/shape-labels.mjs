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

const {OOXML_NAMESPACE:ns,parseOoxmlXml,processMarkupCompatibility,findOoxmlElements,
  getOoxmlAttribute,SUPPORTED_DOCX_NAMESPACES}=await installed('document/dist/opc/ooxml/index.js');

// Assemble inputs only. The editor must keep both branches as real independent
// nodes, using the same MC resolver as the reader.
function alternateLabel(source, transform=xml=>xml) {
  return alter(source,xml=>{
    const drawing=xml.match(/<w:drawing>.*?<\/w:drawing>/su)[0];
    const text=drawing.match(/<w:txbxContent>.*?<\/w:txbxContent>/su)[0];
    const alternate='<mc:AlternateContent xmlns:v="'+ns.vml+'" xmlns:o="'+ns.officeVml+'"'+
      ' xmlns:sh="'+ns.wordprocessingShape+'" xmlns:other="urn:independent">'+
      '<mc:Choice Requires="sh">'+drawing+'</mc:Choice>'+
      '<mc:Fallback><w:pict><v:shape id="Shape 1"><v:textbox>'+text+
      '</v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent>';
    return transform(xml.replace(drawing,alternate));
  });
}
const noShapes=new Set(SUPPORTED_DOCX_NAMESPACES);
assert.ok(noShapes.delete(ns.wordprocessingShape));
function projectedLabel(xml,namespaces) {
  const branch=[];
  const selected=processMarkupCompatibility(parseOoxmlXml(xml,path),namespaces,{
    validateOrder:true,onAlternate:decision=>branch.push(decision.selected),
  });
  const [story,another]=findOoxmlElements(selected,ns.wordprocessingml,'txbxContent');
  assert.ok(story&&!another);
  const [paragraph]=findOoxmlElements(story,ns.wordprocessingml,'p');
  return {branch,text:findOoxmlElements(story,ns.wordprocessingml,'t')[0].children[0].value,
    id:getOoxmlAttribute(paragraph,ns.word2010,'paraId'),version:getOoxmlAttribute(paragraph,ns.word2010,'textId')};
}

test('one equivalent DrawingML/VML label survives a profile switch and a second save',()=>{
  const source=shape();change(source,'Gate');
  for(const stamp of [false,true]){
    let s=alternateLabel(source,xml=>stamp?xml.replaceAll('<w:txbxContent><w:p ',
      '<w:txbxContent><w:p w14:textId="12A23B45" '):xml.replace(' txBox="0"',''));
    for(const value of [' Hold <1> & 2 ','已确认']){
      const initial=s.ast(),before=read(s),previous=projectedLabel(s.readPart(path).toString(),noShapes);
      assert.equal(previous.text,before.shapeLabel.text);
      const result=change(s,value),updated=s.ast(),after=read(s);
      assert.deepEqual(result.changedParts,[path]);
      assert.deepEqual(after.shapeLabel,{...before.shapeLabel,text:value});
      assert.ok(s.undo());assert.equal(s.ast(),initial);assert.deepEqual(read(s),before);
      assert.ok(s.redo());assert.equal(s.ast(),updated);assert.deepEqual(read(s),after);
      const bytes=s.save(),xml=strFromU8(unzipSync(bytes)[path]);
      const primary=projectedLabel(xml,SUPPORTED_DOCX_NAMESPACES),fallback=projectedLabel(xml,noShapes);
      assert.deepEqual(primary.branch,[0]);assert.deepEqual(fallback.branch,previous.branch);
      assert.notDeepEqual(primary.branch,fallback.branch);
      assert.equal(primary.text,value);assert.equal(fallback.text,value);
      assert.equal(primary.id,previous.id);assert.equal(fallback.id,primary.id);
      assert.equal(primary.version,fallback.version);
      if(stamp){
        assert.notEqual(primary.version,previous.version);
        assert.match(primary.version,/^[0-7][\dA-F]{7}$/u);
      }else assert.equal(primary.version,undefined);
      s.close();s=open(file,bytes);assert.deepEqual(read(s),after);
    }
    s.close();
  }
  source.close();
});

test('a non-equivalent, locked or ambiguous fallback stays byte-for-byte intact',()=>{
  const source=shape();change(source,'Gate');
  const fallback=(xml,edit)=>xml.replace(/<mc:Fallback>.*?<\/mc:Fallback>/su,edit);
  const cases={
    'manual text':xml=>fallback(xml,x=>x.replace('>Gate<','>Keep<')),
    'manual style':xml=>fallback(xml,x=>x.replace('w:val="FFFFFF"','w:val="00AABB"')),
    'different stamp':xml=>fallback(xml,x=>x.replace('<w:p ','<w:p w14:textId="11111111" ')),
    'unrelated owner':xml=>xml.replace('<v:shape id="Shape 1"','<v:shape id="Other"'),
    'different paragraph':xml=>fallback(xml,x=>x.replace(/w14:paraId="\w+"/u,'w14:paraId="21ADCDEA"')),
    'missing identity':xml=>xml.replaceAll(/<w:txbxContent><w:p w14:paraId="\w+"/gu,'<w:txbxContent><w:p'),
    'duplicated identity':xml=>xml.replace('<w:p mkid:id="E0000000"/>','<w:p '+
      xml.match(/<w:txbxContent><w:p (w14:paraId="\w+")/u)[1]+'/>'),
    'extra shape':xml=>xml.replace('<v:shape ','<v:shape id="Other"/><v:shape '),
    'more choices':xml=>xml.replace('<mc:Choice ','<mc:Choice Requires="other"><w:t>Other</w:t></mc:Choice><mc:Choice '),
    'unrelated requirement':xml=>xml.replace('Requires="sh"','Requires="w14"'),
    'format revision':xml=>xml.replaceAll('</w:rPr>','<w:rPrChange w:id="1" w:author="Writer"><w:rPr/></w:rPrChange></w:rPr>'),
    'locked text':xml=>xml.replace('</v:shape>','<o:lock v:ext="edit" text="t"/></v:shape>'),
    'linked box':xml=>xml.replace('<v:textbox>','<v:textbox id="Link">'),
    'linked style':xml=>xml.replace('<v:shape ','<v:shape style="mso-next-textbox:#box" '),
    'raster preview':xml=>xml.replace('</v:shape>','<v:imagedata src="preview.png"/></v:shape>'),
    'unknown payload':xml=>xml.replace('</v:shape>','<other:state/></v:shape>'),
    'unknown attribute':xml=>xml.replace('<v:shape ','<v:shape other:state="keep" '),
    'locked type':xml=>xml.replace('<v:shape ','<v:shapetype id="shape"><o:lock text="t"/></v:shapetype><v:shape type="#shape" '),
    'unknown local attribute':xml=>xml.replace('<v:shape ','<v:shape custom="1" '),
    'unknown label owner':xml=>xml.replace('<wsh:txbx ','<wsh:txbx other:link="2" '),
    'extra fallback story':xml=>xml.replace('</v:shape>','<v:textbox/></v:shape>'),
    'alternate type':xml=>xml.replace('<v:shape ','<v:shapetype id="triangle"/><v:shape type="#square" '),
  };
  for(const [label,mutate] of Object.entries(cases)){
    const s=alternateLabel(source,xml=>{const edited=mutate(xml);assert.notEqual(edited,xml,label);return edited});
    const initial=s.ast(),original=s.readPart(path).toString();
    assert.equal(read(s).shapeLabel.text,'Gate',label);
    change(s,'Closed');
    assert.ok(s.undo());assert.equal(s.ast(),initial);assert.ok(s.redo());
    const bytes=s.save(),xml=strFromU8(unzipSync(bytes)[path]);
    assert.equal(xml,original.replace('>Gate<','>Closed<'),label);
    const cold=open(file,bytes);
    assert.equal(read(cold).shapeLabel.text,'Closed',label);
    cold.close();s.close();
  }
  source.close();
});

const {compileDocxArchive}=await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const {parseDocxDocumentAst}=await installed('growth.document.docx/dist/engine/docxRuntime/parser/document.js');
const {assertTextMarkup}=await installed('growth.document.docx/dist/engine/docxRuntime/ast/textPreservation.js');
const rels='word/_rels/document.xml.rels',asset='word/vendor/note.bin';
const unselected='<mc:Choice Requires="other"><w:t>Other</w:t><other:note xmlns:r="'+ns.relationshipAttributes+
  '" r:id="rIdOther">Private text</other:note></mc:Choice>';
function mixedLabel() {
  const s=shape();
  change(s,'Gate');
  const mixed=alternateLabel(s,xml=>xml.replace('<mc:Choice ',unselected+'<mc:Choice ')
    .replace('<w:txbxContent><w:p ','<w:txbxContent><w:p w14:textId="11111111" ')
    .replace('<w:t xml:space="preserve">Gate','<w:t other:tag="intact">Gate'));
  const data=unzipSync(mixed.serialize());
  mixed.close();s.close();
  assert.ok(!data[rels]);
  data[rels]=strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
    '<Relationship Id="rIdOther" Type="urn:label:other" Target="vendor/note.bin"/>'+
    '<Relationship Id="rIdAlias" Type="urn:label:other" Target="vendor/note.bin"/></Relationships>');
  data[asset]=strToU8('Independent branch');
  data['[Content_Types].xml']=strToU8(strFromU8(data['[Content_Types].xml']).replace('</Types>',
    '<Override PartName="/'+asset+'" ContentType="application/octet-stream"/></Types>'));
  return Buffer.from(zipSync(data));
}

test('a mixed alternative edits only the selected native label across two saves and three reading profiles',()=>{
  const input=mixedLabel(),old=unzipSync(input);
  let s=open(file,input);
  const fallback=projectedLabel(strFromU8(old[path]),noShapes);
  assert.equal(fallback.text,'Gate');
  for(const value of [' Hold <1> & 2 ','再次确认']){
    const initial=s.ast(),previous=projectedLabel(s.readPart(path).toString(),SUPPORTED_DOCX_NAMESPACES);
    assert.deepEqual(change(s,value).changedParts,[path]);
    const updated=s.ast();
    assert.ok(s.undo());assert.equal(s.ast(),initial);assert.equal(read(s).shapeLabel.text,previous.text);
    assert.ok(s.redo());assert.equal(s.ast(),updated);assert.equal(read(s).shapeLabel.text,value);
    const saved=s.save();
    for(const bytes of [saved,compileDocxArchive(updated,s.entries(),'full')]){
      const data=unzipSync(bytes),xml=strFromU8(data[path]);
      const primary=projectedLabel(xml,SUPPORTED_DOCX_NAMESPACES);
      assert.deepEqual(primary.branch,[1]);assert.equal(primary.text,value);
      assert.equal(primary.id,previous.id);assert.notEqual(primary.version,previous.version);
      assert.match(primary.version,/^[0-7][\dA-F]{7}$/u);
      assert.deepEqual(projectedLabel(xml,noShapes),fallback);
      const vendor=processMarkupCompatibility(parseOoxmlXml(xml,path),
        new Set([...SUPPORTED_DOCX_NAMESPACES,'urn:independent']),{validateOrder:true});
      assert.equal(findOoxmlElements(vendor,ns.wordprocessingml,'t').at(-1).children[0].value,'Other');
      assert.ok(xml.includes(unselected));assert.ok(xml.includes('other:tag="intact"'));
      assert.deepEqual(data[rels],old[rels]);assert.deepEqual(data[asset],old[asset]);
      const cold=open(file,bytes);assert.equal(read(cold).shapeLabel.text,value);cold.close();
    }
    s.close();s=open(file,saved);
  }
  s.close();
});

test('mixed alternatives pin every inactive branch, opaque label data and local resource before commit and on output',t=>{
  const input=mixedLabel(),data=unzipSync(input),s=open(file,input);
  t.after(()=>s.close());
  const original=s.ast(),loss={code:'docx-text-extension-loss'};
  for(const [name,from,to] of [
    [path,'>Other<','>Wrong<'],[path,'Private text','Altered'],[path,unselected,''],
    [path,unselected,unselected+unselected],[path,'Requires="other"','Requires="sh"'],
    [path,'>Gate</w:t></w:r></w:p></w:txbxContent></v:textbox>','>Wrong</w:t></w:r></w:p></w:txbxContent></v:textbox>'],
    [path,'other:tag="intact"','other:tag="wrong"'],[path,'w:val="FFFFFF"','w:val="001122"'],
    [path,'r:id="rIdOther"','r:id="rIdAlias"'],[rels,'urn:label:other','urn:label:wrong'],
    [rels,'vendor/note.bin','./vendor/note.bin'],[asset,'Independent branch','Changed resource'],
  ]) {
    const text=strFromU8(data[name]),edit=text.replace(from,to);
    assert.notEqual(edit,text,from);
    const entries=new Map(Object.entries(data));
    entries.set(name,strToU8(edit));
    const draft=parseDocxDocumentAst(entries,file,{source:original});
    assert.throws(()=>assertTextMarkup(draft,draft.container,entries),loss,from);
    for(const mode of ['incremental','full'])assert.throws(()=>compileDocxArchive(draft,entries,mode),loss,from);
  }
  assert.equal(s.ast(),original);assert.deepEqual(s.serialize(),input);
});

test('an earlier supported text choice leaves even a simple native label in a later choice protected',t=>{
  const data=unzipSync(mixedLabel());
  const xml=strFromU8(data[path]).replace('Requires="other"','Requires="w14"');
  data[path]=strToU8(xml);
  const input=Buffer.from(zipSync(data)),s=open(file,input);
  t.after(()=>s.close());
  const before=s.ast(),selected=[];
  processMarkupCompatibility(parseOoxmlXml(xml,path),SUPPORTED_DOCX_NAMESPACES,{
    validateOrder:true,onAlternate:item=>selected.push(item.selected),
  });
  assert.deepEqual(selected,[0]);
  const entries=new Map(Object.entries(data));
  entries.set(path,strToU8(xml.replace('>Gate<','>Wrong<')));
  const draft=parseDocxDocumentAst(entries,file,{source:before});
  const loss={code:'docx-text-extension-loss'};
  assert.throws(()=>assertTextMarkup(draft,draft.container,entries),loss);
  for(const mode of ['incremental','full'])assert.throws(()=>compileDocxArchive(draft,entries,mode),loss);
  assert.equal(s.ast(),before);assert.deepEqual(s.serialize(),input);
});

function layoutBox(transform=xml=>xml) {
  const s=open(file,Buffer.from(createBlankDocx()));
  s.apply({kind:'word.insertTextBox',name:'Brief',text:'Ready',width:252,height:144,direction:'horz'});
  const peer=alternateLabel(s,xml=>transform(xml.replace('<v:shape id="Shape 1">',
    '<v:shape id="Brief" o:spt="202" style="height:2in; v-text-anchor:top; WIDTH : 252.00PT ;visibility:visible;">')));
  s.close();
  return peer;
}
const fallbackXml=xml=>xml.match(/<mc:Fallback>.*?<\/mc:Fallback>/su)[0];
function applyLayout(s,change) {
  const command={drawingId:'1',kind:change.direction?'word.setTextBoxDirection':'word.setImageProperties',...change};
  const before=s.ast();
  assert.deepEqual(s.apply(command).changedParts,[path]);
  const after=s.ast();
  assert.ok(s.undo());assert.equal(s.ast(),before);
  assert.ok(s.redo());assert.equal(s.ast(),after);
}
test('a uniquely paired inline text box updates only matching layout values in their original units',()=>{
  let s=layoutBox();
  const first=fallbackXml(s.readPart(path).toString());
  let expected=first;
  for (const [width,height,direction] of [[216,108,'eaVert'],[180,144,'horz']]){
    applyLayout(s,{width});
    expected=expected.replace(width===216?'252.00PT':'216PT',width+'PT');
    assert.equal(fallbackXml(s.readPart(path).toString()),expected);
    applyLayout(s,{height});
    expected=expected.replace(height===108?'2in':'1.5in',height/72+'in');
    assert.equal(fallbackXml(s.readPart(path).toString()),expected);
    applyLayout(s,{direction});
    expected=expected.replace(direction==='eaVert'?'<v:textbox>':'<v:textbox style="layout-flow:vertical-ideographic">',
      '<v:textbox style="layout-flow:'+(direction==='eaVert'?'vertical-ideographic':'horizontal')+'">');
    const saved=s.save();
    for(const bytes of [saved,compileDocxArchive(s.ast(),s.entries(),'full')]){
      const xml=strFromU8(unzipSync(bytes)[path]);
      assert.equal(fallbackXml(xml),expected);
      const primary=projectedLabel(xml,SUPPORTED_DOCX_NAMESPACES),legacy=projectedLabel(xml,noShapes);
      assert.deepEqual(primary.branch,[0]);assert.deepEqual(legacy.branch,['fallback']);
      assert.deepEqual({...primary,branch:legacy.branch},legacy);
      const cold=open(file,bytes),box=read(cold);
      assert.deepEqual([box.width,box.height,box.box.direction],[width,height,direction]);
      cold.close();
    }
    s.close();s=open(file,saved);
  }
  s.close();
});

test('unproven, manually divergent or non-representable layout edits leave the whole fallback unchanged',()=>{
  const samples=[
    ['different width','252.00PT','253.00PT'],
    ['different height','2in','1.9in'],
    ['rounded lookalike','252.00PT','252.00001PT'],
    ['unitless','252.00PT','252'],
    ['other unit','252.00PT','21pc'],
    ['repeated width','252.00PT','252.00PT;width:252pt'],
    ['relative size','2in','2in;mso-height-percent:500'],
    ['unsupported style','2in','2in;independent:keep'],
    ['independent flow','<v:textbox>','<v:textbox style="layout-flow:vertical-ideographic">'],
    ['second flow','<v:textbox>','<v:textbox style="layout-flow:horizontal;layout-flow:horizontal">'],
    ['unrelated shape','id="Brief"','id="Another"'],
    ['wrong type','o:spt="202"','o:spt="1"'],
    ['foreign attribute','o:spt="202"','o:spt="202" other:tag="keep"'],
    ['unknown style on box','<v:textbox>','<v:textbox style="independent:yes">'],
    ['lock','<v:textbox>','<o:lock v:ext="edit" aspectratio="t"/><v:textbox>'],
    ['linked','<v:textbox>','<v:textbox style="mso-next-textbox:#next">'],
    ['different identity','<v:textbox><w:txbxContent><w:p ','<v:textbox><w:txbxContent><w:p w14:textId="12345678" '],
    ['missing peer identifier','<v:textbox><w:txbxContent><w:p w14:paraId=','<v:textbox><w:txbxContent><w:p w14:textId='],
    ['another legacy object','<v:shape ','<v:shape id="Companion"/><v:shape '],
    ['legacy object with different type reference','<v:shape ','<v:shapetype id="A" o:spt="202"/><v:shape type="#D" '],
    ['secondary anchor disagrees','<v:shape ','<v:shapetype id="A" o:spt="202" w14:anchorId="12345678"/><v:shape type="#A" '],
    ['second run','>Ready</w:t></w:r>','>Ready</w:t></w:r><w:r><w:t>extra</w:t></w:r>'],
    ['other paragraph','<v:textbox><w:txbxContent><w:p ','<v:textbox><w:txbxContent><w:p/><w:p '],
    ['shape offset','<a:off x="0"','<a:off x="11"'],
    ['unmatched transform','<a:ext cx="3200400"','<a:ext cx="3200401"'],
    ['independent text','>Ready<','>Other<'],
  ];
  for (const [tag,from,to]of samples){
    const s=layoutBox(xml=>{
      const next=xml.replace(from,to);
      assert.notEqual(xml,next,tag);
      return next;
    });
    const original=fallbackXml(s.readPart(path).toString());
    for (const change of [{width:216,height:108},{direction:'eaVert'}]){
      applyLayout(s,change);
      for(const bytes of [s.save(),compileDocxArchive(s.ast(),s.entries(),'full')]){
        const xml=strFromU8(unzipSync(bytes)[path]);
        assert.equal(fallbackXml(xml),original,tag);
      }
    }
    s.close();
  }
  const s=layoutBox(),before=fallbackXml(s.readPart(path).toString());
  // 100 pt is not an exact finite decimal in inches. Never update half a size pair.
  applyLayout(s,{width:216,height:100});
  assert.equal(fallbackXml(s.readPart(path).toString()),before);
  s.close();
});

test('a choice requiring an unrecognized profile continues to block text box layout writes',()=>{
  const s=layoutBox(xml=>xml.replace('<mc:Choice ','<mc:Choice Requires="other"><other:payload/></mc:Choice><mc:Choice '));
  const base=s.ast(),raw=s.serialize();
  for(const command of [{kind:'word.setImageProperties',width:216},{kind:'word.setTextBoxDirection',direction:'eaVert'}]){
    assert.throws(()=>s.apply({drawingId:'1',...command}),{code:'docx-text-extension-loss',part:path});
    assert.equal(s.ast(),base);
    assert.deepEqual(s.serialize(),raw);
    assert.ok(!s.undo());
  }
  s.close();
});

test('a failed layout operation leaves the matched fallback, revision and history intact',()=>{
  const s=layoutBox();
  const initial=s.ast(),data=s.serialize(),revision=s.state().revision;
  for(const command of [
    {kind:'word.setImageProperties',drawingId:'1',width:216,height:-9},
    {kind:'word.setTextBoxDirection',drawingId:'1',direction:'vert270'},
  ]){
    assert.throws(()=>s.apply(command));
    assert.equal(s.ast(),initial);
    assert.equal(s.state().revision,revision);
    assert.deepEqual(s.serialize(),data);
    assert.ok(!s.undo());
  }
  s.close();
});

const boxRange=(startOffset,endOffset,change,paragraphIndex=0)=>({
  kind:'word.editTextBoxParagraph',drawingId:'1',paragraphIndex,startOffset,endOffset,...change,
});
function editBox(s,command) {
  const before=s.ast();
  assert.deepEqual(s.apply(command).changedParts,[path]);
  const after=s.ast();
  assert.ok(s.undo());assert.equal(s.ast(),before);
  assert.ok(s.redo());assert.equal(s.ast(),after);
}
function pairedStories(xml) {
  const select=profile=>{
    const root=processMarkupCompatibility(parseOoxmlXml(xml,path),profile,{validateOrder:true});
    const boxes=findOoxmlElements(root,ns.wordprocessingml,'txbxContent');
    assert.equal(boxes.length,1);
    return boxes[0];
  };
  const owner=select(SUPPORTED_DOCX_NAMESPACES);
  assert.deepEqual(select(noShapes),owner);
  return findOoxmlElements(owner,ns.wordprocessingml,'p');
}

test('paired text box ranges keep stamps, formatting, splits and the following edit across both writes',()=>{
  let s=layoutBox(xml=>xml.replaceAll('<w:txbxContent><w:p ','<w:txbxContent><w:p w14:textId="12223344" ')
    .replaceAll('<w:r><w:t xml:space="preserve">Ready',
      '<w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t xml:space="preserve">Ready')
    .replaceAll('Ready</w:t>', 'Re</w:t></w:r><w:r w:rsidR="11882233"><w:t>ad</w:t></w:r><w:r><w:t>y</w:t>'));
  const xml=()=>s.readPart(path).toString();
  const shell=str=>fallbackXml(str).replace(/<w:txbxContent>.*?<\/w:txbxContent>/su,'');
  const before=shell(xml());
  function verify(expected){
    const [first]=pairedStories(xml());
    const saved=s.save();
    for(const bytes of [saved,compileDocxArchive(s.ast(),s.entries(),'full')]){
      const part=strFromU8(unzipSync(bytes)[path]);
      const paragraphs=pairedStories(part);
      assert.equal(shell(part),before);
      assert.equal(paragraphs.length,expected.length);
      const cold=open(file,bytes);
      const id=cold.read({scope:'stories'}).word.items.find(x=>x.kind==='text-box').id;
      assert.deepEqual(cold.read({scope:'stories',id}).word.items.map(p=>p.preview),expected);
      cold.close();
    }
    s.close();s=open(file,saved);
    return [getOoxmlAttribute(first,ns.word2010,'paraId'),getOoxmlAttribute(first,ns.word2010,'textId')];
  }
  const [id,stamp]=verify(['Ready']);
  editBox(s,boxRange(2,4,{text:'u\u0308'}));
  const [same,next]=verify(['Reu\u0308y']);
  assert.equal(same,id);assert.match(next,/^[0-7][\dA-F]{7}$/u);assert.notEqual(next,stamp);
  const initial=s.ast(),state=s.state();
  assert.throws(()=>s.apply({kind:'document.batch',commands:[
    boxRange(0,1,{text:'r'}),boxRange(3,4,{text:'x'}),
  ]}),/grapheme cluster/);
  assert.equal(s.ast(),initial);assert.deepEqual(s.state(),state);
  editBox(s,boxRange(1,4,{format:{bold:true,color:'804000'}}));
  assert.match(fallbackXml(xml()),/<w:color w:val="804000"/u);
  assert.deepEqual(verify(['Reu\u0308y']),[id,next]);
  editBox(s,boxRange(2,2,{split:true,text:''}));
  const [first,split]=verify(['Re','u\u0308y']);
  assert.equal(first,id);assert.notEqual(split,next);
  editBox(s,boxRange(2,3,{text:'Z'},1));
  assert.deepEqual(verify(['Re','u\u0308Z']),[id,split]);
  editBox(s,boxRange(1,2,{endParagraphIndex:1,text:'\t & '}));
  verify(['R\t & Z']);
  s.close();
});

test('a whole replacement and an empty text box retain the paired story for the next command',()=>{
  const s=layoutBox();
  editBox(s,{kind:'word.setTextBoxText',drawingId:'1',text:'一\n二'});
  assert.equal(pairedStories(s.readPart(path).toString()).length,2);
  editBox(s,boxRange(0,1,{text:''}));
  pairedStories(s.readPart(path).toString());
  editBox(s,boxRange(0,0,{text:'新'}));
  const saved=s.save(),cold=open(file,saved);
  const part=cold.readPart(path).toString();
  assert.equal(pairedStories(part).length,2);
  assert.match(fallbackXml(part),/>新</u);
  cold.close();s.close();
});

test('ambiguous, locked, marked or non-text branches stay independent even when both stories look alike',()=>{
  for(const [name,change] of [
    ['lock',xml=>xml.replace('<v:textbox>','<o:lock v:ext="edit" text="t"/><v:textbox>')],
    ['different name',xml=>xml.replace('id="Brief"','id="Another"')],
    ['different style',xml=>xml.replace('<w:r><w:t xml:space="preserve">Ready','<w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">Ready')],
    ['unrelated text',xml=>xml.replace(fallbackXml(xml),fallbackXml(xml).replace('Ready</w:t>','Draft</w:t>'))],
    ['duplicate paragraph',xml=>xml.replaceAll(/<w:txbxContent>(.*?)<\/w:txbxContent>/gsu,'<w:txbxContent>$1$1</w:txbxContent>')],
    ['foreign attribute',xml=>xml.replaceAll('>Ready</w:t>',' other:key="1">Ready</w:t>')],
    ['unknown attribute',xml=>xml.replaceAll('>Ready</w:t>',' w:other="1">Ready</w:t>')],
    ['properties',xml=>xml.replaceAll('<w:r><w:t xml:space="preserve">Ready',
      '<w:r><w:rPr><w:color w:val="FFFFFF" other:hint="yy"/></w:rPr><w:t xml:space="preserve">Ready')],
    ['duplicate property',xml=>xml.replaceAll('<w:r><w:t xml:space="preserve">Ready',
      '<w:r><w:rPr><w:i/><w:i/></w:rPr><w:t xml:space="preserve">Ready')],
    ['marker',xml=>xml.replaceAll('Ready</w:t></w:r>','Ready</w:t></w:r><w:proofErr w:type="spellStart"/>')],
    ['field',xml=>xml.replaceAll('Ready</w:t></w:r>','Ready</w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>7</w:t></w:r></w:fldSimple>')],
  ]){
    const s=layoutBox(change);
    const original=fallbackXml(s.readPart(path).toString());
    editBox(s,boxRange(0,1,{text:'r'}));
    for(const bytes of [s.save(),compileDocxArchive(s.ast(),s.entries(),'full')]){
      const xml=strFromU8(unzipSync(bytes)[path]);
      assert.equal(fallbackXml(xml),original,name);
      const active=processMarkupCompatibility(parseOoxmlXml(xml,path),SUPPORTED_DOCX_NAMESPACES,{validateOrder:true});
      const [content]=findOoxmlElements(active,ns.wordprocessingml,'txbxContent');
      assert.ok(findOoxmlElements(content,ns.wordprocessingml,'t').map(t=>t.children[0].value).join('').startsWith('ready'),name);
    }
    s.close();
  }
});

test('text box edits address only the selected alternate and identify unsynchronized branches',()=>{
  const s=layoutBox(xml=>xml.replace(/<mc:Choice .*?<\/mc:Choice>/su,main=>
    main.replace('Requires="sh"', 'Requires="other sh"').replace('id="1"', 'id="39"')
      .replace('Ready</w:t>', 'Hidden</w:t>') + main));
  try {
    const original=s.serialize(), before=s.ast(), state=s.state();
    const command=boxRange(0,1,{text:'r'});
    const hidden={...command,drawingId:'39'};
    const change={kind:'word.setTextBoxText',drawingId:'39',text:'Lost'};
    for (const op of [hidden,change,{kind:'document.batch',commands:[command,hidden]}]) {
      assert.throws(()=>s.apply(op),/当前显示的文本框/);
      assert.equal(s.ast(),before);
      assert.deepEqual(s.state(),state);
      assert.deepEqual(s.serialize(),original);
    }
    const raw=s.readPart(path).toString();
    const first=xml=>xml.match(/<mc:Choice .*?<\/mc:Choice>/su)[0];
    const notices=[{reason:'text-box-alternates-preserved',id:'1',selected:1,preserved:[0,'fallback']}];
    assert.deepEqual(s.apply(command).diagnostics,notices);
    const after=s.ast();
    assert.ok(s.undo());assert.equal(s.ast(),before);
    assert.ok(s.redo());assert.equal(s.ast(),after);
    for (const bytes of [s.save(),compileDocxArchive(s.ast(),s.entries(),'full')]) {
      const xml=strFromU8(unzipSync(bytes)[path]);
      assert.equal(first(xml),first(raw));
      assert.equal(fallbackXml(xml),fallbackXml(raw));
      assert.ok(xml.includes('ready</w:t>'));
      const cold=open(file,bytes);
      try {
        assert.throws(()=>cold.apply(hidden),/当前显示的文本框/);
        const result=cold.apply({kind:'document.batch',commands:[boxRange(1,2,{text:'E'}),boxRange(2,3,{text:'A'})]});
        assert.deepEqual(result.diagnostics,[...notices,...notices]);
      } finally {cold.close()}
    }
  } finally {s.close()}
});

test('only independent text box stories need a preservation notice',()=>{
  const matched=layoutBox();
  const independent=layoutBox(xml=>xml.replace(fallbackXml(xml),fallbackXml(xml).replace('Ready</w:t>','Draft</w:t>')));
  try {
    const edit=boxRange(1,3,{format:{italic:true}});
    assert.equal(matched.apply(edit).diagnostics,undefined);
    const change=independent.apply(edit);
    assert.deepEqual(change.diagnostics,[{reason:'text-box-alternates-preserved',id:'1',selected:0,preserved:['fallback']}]);
    assert.ok(fallbackXml(independent.readPart(path).toString()).includes('Draft</w:t>'));
  } finally {matched.close();independent.close()}
});
