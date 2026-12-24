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
import { input as testRoot } from './fixture.mjs';
import { editableOrderSample } from '../../docx-control-design-cases.mjs';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {scene,w,w14,w15,main,open,act,append,roundtrip,edit,nodes,at,attr,tree,drop,sha,record,parsed,sample} from './fixture.mjs';
const rows=[];
const selected=process.env.MOKREW_DOCX_CASE;
const ctrl=(id,pr,text,block=false)=>'<w:sdt><w:sdtPr><w:id w:val="'+id+'"/>'+pr+'</w:sdtPr><w:sdtContent>'+
  (block?text:'<w:r><w:rPr><w:color w:val="CC0077"/></w:rPr><w:t>'+text+'</w:t></w:r>')+'</w:sdtContent></w:sdt>';
const p=body=>'<w:p>'+body+'</w:p>';
const get=(ast,id)=>ast.word.contentControls.find(c=>c.id===String(id));
const colour='<w15:color w:val="00AF71"/>';
const prompt='<w:placeholder><w:docPart w:val="EmptySlot"/></w:placeholder><w:showingPlcHdr/>';
const cb='<w14:checkbox><w14:checkedState w14:val="2611" w14:font="Symbol A"/><w14:uncheckedState w14:val="25A1" w14:font="Symbol B"/></w14:checkbox>';
const date='<w:date w:fullDate="2026-12-16T00:00:00Z"><w:dateFormat w:val="yyyy-MM-dd"/><w:lid w:val="en-US"/><w:calendar w:val="gregorian"/></w:date>';
const multi=ctrl(15,'<w15:repeatingSection/>',ctrl(16,'<w15:repeatingSectionItem/>',p(ctrl(17,'<w:text/>','Inside')),true),true);
const fields=app=>p(ctrl(11,cb,'□'))+p(ctrl(12,date,'2026-12-16'))+
 p(ctrl(13,prompt+'<w15:appearance w15:val="'+app+'"/>'+colour+'<w:text/>','Type here'))+multi+
 p(ctrl(18,'<z:checkbox/><z:appearance z:val="hidden"/>','Unrelated'))+p('<w:r><w:t>Outside</w:t></w:r>');
if(!selected||selected==='form'){
 for(const [index,app] of ['tags','hidden','boundingBox'].entries()){
   const bytes=scene(fields(app));
   const changed=edit(bytes,main,root=>{attr(at(root,'calendar',w)).value='umalqura'});
   const expected=index!==1;
   rows.push(roundtrip('form-'+app,changed,s=>{
    const document=s.ast(),c=get(document,11);
    assert.equal(c.checked,false);
    assert.equal(get(document,18).type,'rich-text');assert.equal(get(document,18).appearance,undefined);
    assert.equal(get(document,13).controlColor,'00AF71');
    const cmd={kind:'word.updateContentControl',contentControlId:c.contentControlId,checked:true};
    assert.throws(()=>s.apply({...cmd,contentControlId:get(document,12).contentControlId}));
    assert.strictEqual(s.ast(),document);
    act(s,cmd);if(!expected)act(s,{...cmd,checked:false});
    const noExtra=edit(s.serialize(),main,root=>{
      for(const parent of nodes(root,'sdtPr',w))parent.children=parent.children.filter(node=>![w14,w15].includes(node.name?.namespaceUri));
      drop(at(root,'date',w),at(root,'calendar',w));
    });
    const legacy=open('legacy.docx',noExtra);
    const visible=legacy.ast().word.contentControls.filter(c=>['11','12','13','17'].includes(c.id)).map(c=>c.text);
    assert.deepEqual(visible,[expected?'☑':'□','2026-12-16','Type here','Inside']);legacy.close();
    return {input:sha(bytes),calendar:'gregorian',before:c.checked,rejected:'date.checked',legacy:sha(noExtra),visible};
   },ast=>{
     const controls=ast.word.contentControls;
     assert.deepEqual(controls.map(c=>c.type),['checkbox','date','plain-text','repeating-section','repeating-section-item','plain-text','rich-text']);
     const c=get(ast,11),a=get(ast,13),d=get(ast,12);
     assert.equal(c.checked,expected);assert.equal(c.text,expected?'☑':'□');
     assert.deepEqual(c.checkedState,{code:'2611',font:'Symbol A'});assert.deepEqual(c.uncheckedState,{code:'25A1',font:'Symbol B'});
     const xml=tree(ast);
     assert.equal(attr(at(xml,'rFonts',w),'ascii').value,expected?'Symbol A':'Symbol B');
     assert.equal(a.showingPlaceholder,true);assert.equal(a.placeholderDocumentPart,'EmptySlot');
     assert.equal(a.text,'Type here');assert.equal(a.appearance,app);assert.equal(a.controlColor,'00AF71');
     assert.ok(nodes(xml,'color',w).every(n=>attr(n).value==='CC0077'));
     assert.equal(d.date.calendar,'umalqura');assert.equal(d.date.format,'yyyy-MM-dd');assert.equal(d.date.fullDate,'2026-12-16T00:00:00Z');
     assert.equal(d.text,'2026-12-16');assert.equal(get(ast,17).text,'Inside');
     return {types:controls.map(c=>c.type),appearance:a.appearance,color:a.controlColor,prompt:a.text,date:d.date,fallback:d.text,checked:c.checked,
       symbols:[c.checkedState,c.uncheckedState],glyph:c.text};
   }));
 }
 for(const locked of [false,true]){
   // The child names belong to w15, but CT_String and CT_OnOff are WML.
   // Foreign names in the same control must never set a title or lock.
   const flag=Number(locked),foreign='urn:foreign';
   const property='<z:repeatingSection><z:sectionTitle z:val="Other"/><z:doNotAllowInsertDeleteSection z:val="'+(1-flag)+'"/></z:repeatingSection>'+
     '<w15:repeatingSection z:roundtrip="retained"><w15:sectionTitle z:val="Wrong" w:val="Gate"/>'+
     '<w15:doNotAllowInsertDeleteSection z:val="'+(1-flag)+'" w:val="'+flag+'"/></w15:repeatingSection>';
   const data=scene(fields('tags').replace('<w15:repeatingSection/>',property)
     .replace('<w14:checkbox>','<w14:checkbox><w14:checked z:val="1" w14:val="0"/>')
     .replace('<w:calendar ','<w:calendar z:custom="retain" '));
   rows.push(roundtrip('form-ns-'+flag,data,s=>{
     const initial=s.ast(),check=get(initial,11),section=get(initial,15);
     assert.equal(check.checked,false);
     assert.deepEqual(section.repeatingSection,{title:'Gate',allowInsertDelete:!locked,itemCount:1});
     const change={kind:'word.insertRepeatingSectionItem',contentControlId:section.contentControlId,itemIndex:0,position:'after'};
     if(locked){
       assert.throws(()=>s.apply(change),/locked/u);assert.strictEqual(s.ast(),initial);
     }else act(s,change);
     act(s,{kind:'word.updateContentControl',contentControlId:check.contentControlId,checked:true});
     return {locked,initial:false,wordProperties:'Gate'};
   },ast=>{
     const document=tree(ast),section=get(ast,15),check=get(ast,11);
     assert.equal(check.checked,true);assert.equal(check.text,'☑');
     assert.deepEqual(section.repeatingSection,{title:'Gate',allowInsertDelete:!locked,itemCount:locked?1:2});
     assert.equal(attr(at(document,'checked',w14),'val',foreign).value,'1');
     assert.equal(attr(at(document,'repeatingSection',w15),'roundtrip',foreign).value,'retained');
     assert.equal(attr(at(document,'calendar',w),'custom',foreign).value,'retain');
     assert.equal(attr(at(document,'sectionTitle',foreign),'val',foreign).value,'Other');
     return {section:section.repeatingSection,calendar:get(ast,12).date.calendar,glyph:check.text,extension:'retained'};
   }));
 }
}
if(!selected||selected==='bound'){
 const source=readFileSync(join(testRoot,'__echoink_docx_e2e__','sample1-content-controls-e2e.docx'));
 const prop=(n,id)=>nodes(n,'sdtPr',w).find(c=>nodes(c,'id',w).some(a=>attr(a).value===id));
 const input=edit(editableOrderSample(source),main,root=>{
   const section=prop(root,'8200');
   const lock=at(parsed('<w:lock xmlns:w="'+w+'" w:val="sdtLocked"/>'),'lock',w);
   section.children.splice(1,0,lock);
 });
 rows.push(roundtrip('bound',input,s=>{
   const group=get(s.ast(),8200);assert.equal(group.lock,'control');
   const ids=s.ast().word.contentControls.map(c=>c.id);
   act(s,{kind:'word.insertRepeatingSectionItem',contentControlId:group.contentControlId,itemIndex:0,position:'after'});
   const all=s.ast().word.contentControls,extra=all.filter(c=>!ids.includes(c.id)).map(c=>[c.id,c.type]);
   assert.deepEqual(extra.map(t=>t[1]),['repeating-section-item','plain-text']);
   assert.equal(new Set(all.map(c=>c.id)).size,all.length);
   const copy=get(s.ast(),extra[1][0]);
   assert.equal(copy.title,'订单标题');assert.equal(copy.repeatingSectionItemIndex,1);
   act(s,{kind:'word.updateContentControl',contentControlId:copy.contentControlId,value:'Backup'});
   act(s,{kind:'word.deleteRepeatingSectionItem',contentControlId:group.contentControlId,itemIndex:0});
   return {original:sha(source),ids,extra,deleted:['8201','8211']};
 },ast=>{
   const group=get(ast,8200);
   assert.equal(group.lock,'control');assert.equal(group.dataBinding.connected,true);assert.equal(group.dataBinding.xpath,'/c:customer/c:orders/c:order');
   assert.equal(group.dataBinding.matchedNodeCount,2);assert.equal(group.repeatingSection.itemCount,2);assert.ok(!get(ast,8201)&&!get(ast,8211));
   const titles=ast.word.contentControls.filter(c=>c.title==='订单标题').map(c=>[c.id,c.text,c.dataBinding.value]);
   assert.equal(titles[0][1],'Backup');assert.equal(titles[0][2],'Backup');assert.deepEqual(titles[1],['8212','Pen','Pen']);
   return {lock:group.lock,xpath:group.dataBinding.xpath,titles};
 }));
}

if(!selected||selected==='mapping'){
 const source=sample('docx-76-xml-control-mapping.docx');
 const first='/n1:inspection[1]/n1:station[1]',second='/n1:inspection[1]/n1:station[2]';
 const command=xpath=>({kind:'word.setContentControlBinding',contentControlId:'word:content-control:word/document.xml:76101',
   storeItemId:'{91C44FB0-7601-4ADC-B252-05BF8F760001}',xpath,prefixMappings:'xmlns:n1="urn:echoink:inspection:forms"'});
 const s=open('mapping.docx',source);act(s,command(first));const mapped=s.serialize();s.close();
 const untouched='/fac:inspection[1]/fac:dispatch[1]/fac:reference[1]';
 const missing=edit(mapped,main,n=>{attr(at(n,'dataBinding',w),'xpath').value=first.replace('[1]/n1:station[1]','[1]/n1:noSuch[1]')});
 const m=open('missing.docx',missing);
 const bad=get(m.ast(),76101);
 assert.equal(bad.dataBinding.connected,false);assert.match(bad.dataBinding.xpath,/noSuch/);
 assert.equal(get(m.ast(),76102).dataBinding.connected,true);m.close();
 rows.push(roundtrip('mapping',mapped,s=>{
  const before=get(s.ast(),76101);
  assert.equal(before.dataBinding.connected,true);assert.equal(before.dataBinding.xpath,first);
  act(s,command(second));return {source:sha(source),negative:sha(missing),disconnected:bad.id,path:bad.dataBinding.xpath};
 },ast=>{
   const a=get(ast,76101),b=get(ast,76102);
   assert.equal(a.text,'Dry dock console West');assert.equal(a.dataBinding.xpath,second);
   assert.equal(a.dataBinding.prefixMappings,command(second).prefixMappings);
   assert.equal(b.dataBinding.xpath,untouched);assert.equal(b.dataBinding.value,'HK-2601');
   assert.equal(b.dataBinding.prefixMappings,'xmlns:fac="urn:echoink:inspection:forms"');
   assert.equal(a.dataBinding.customXmlPartPath,b.dataBinding.customXmlPartPath);
   return [a,b].map(c=>[c.id,c.dataBinding.xpath,c.dataBinding.prefixMappings,c.text]);
 }));
 const picker=edit(mapped,main,n=>{
   const property=nodes(n,'sdtPr',w).find(p=>nodes(p,'id',w).some(a=>attr(a).value==='76102'));
   const label=at(property,'text',w);
   const tag=at(parsed('<w14:entityPicker xmlns:w14="'+w14+'"/>'),'entityPicker',w14);
   property.children[property.children.indexOf(label)]=tag;
 });
 rows.push(roundtrip('picker',picker,s=>act(s,command(second)),ast=>{
   const a=get(ast,76102);assert.equal(a.entityPicker,true);assert.equal(a.dataBinding.xpath,untouched);
   assert.equal(a.text,'HK-2601');assert.equal(a.dataBinding.value,a.text);assert.equal(get(ast,76101).entityPicker,undefined);
   return {id:a.id,element:a.entityPicker,text:a.text,xpath:a.dataBinding.xpath};
 }));
}
if(!selected||selected==='people'){
 const src=sample('docx-91-reviewer-presence-register.docx');
 const target='word/review/panel-people.xml';
 const added=edit(src,target,root=>{
   const group=at(root,'people',w15);
   const other=structuredClone(at(root,'person',w15));
   attr(at(other,'presenceInfo',w15),'userId',w15).value='offline-002';
   group.children.push(other);
   const foreign=structuredClone(other);foreign.name.namespaceUri='urn:other';foreign.name.qualifiedName='z:person';foreign.name.prefix='z';
   const namespace=at(parsed('<z:person xmlns:z="urn:other"/>'),'person','urn:other').attributes[0];
   foreign.attributes.push(namespace);group.children.push(foreign);
 });
 rows.push(roundtrip('people',added,s=>{append(s);return {original:sha(src)}},ast=>{
   const p=ast.word.people;assert.equal(p.partPath,target);assert.equal(p.records.length,3);
   const ids=p.records.filter(r=>r.author==='Nora Lew').map(r=>r.presence.userId);
   assert.deepEqual(ids,['S-1-5-21-91-91-91-1104','offline-002']);
   assert.deepEqual(ids.map(k=>p.records.find(r=>r.presence?.providerId==='AD'&&r.presence.userId===k).author),['Nora Lew','Nora Lew']);
   return {partPath:p.partPath,records:p.records.length,sameName:ids.map(v=>sha(v))};
 }));
}
record('controls-'+(selected??'all'),rows);
