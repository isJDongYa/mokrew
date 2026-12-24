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
import {sample,scene,w,w14,w15,main,settings,open,act,append,roundtrip,edit,nodes,at,attr,tree,exact,drop,sha,record} from './fixture.mjs';

const rows=[];
const source14='13579BDF',source15='{7C621D22-81F4-4A38-887C-B7124DB16FFA}';
const raw='http://schemas.microsoft.com/office/word';
const flag=(name,value,uri=raw)=>value===undefined?'':'<w:compatSetting w:name="'+name+'" w:uri="'+uri+'" w:val="'+value+'"/>';
const settingsData=(enable,mode,conflict,allow,legacy)=>{
 const compat=flag('compatibilityMode',mode)+flag('compatibilityMode','other','urn:foreign')+
   flag('enableOpenTypeFeatures',enable)+flag('enableOpenTypeFeatures',1,'urn:foreign')+
   flag('allowHyphenationAtTrackBottom',allow)+flag('useWord2013TrackBottomHyphenation',legacy)+flag('usePre2018iOSMacLayout',0);
 return {role:'settings',body:'<w:compat>'+compat+'</w:compat><w14:docId w14:val="'+source14+'"/>'+
 '<w14:defaultImageDpi w14:val="220"/><w14:discardImageEditingData w14:val="0"/>'+
 (conflict===undefined?'':'<w14:conflictMode w14:val="'+conflict+'"/>')+
 '<w15:docId w15:val="'+source15+'"/><z:docId z:val="deadbeef"/>'};
};
const text='Oct23';
const baseline='<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:b/><w:color w:val="223344"/><w:sz w:val="28"/>';
const effects='<w14:glow w14:rad="38100"><w14:srgbClr w14:val="ABCDEF"/></w14:glow>'+
'<w14:shadow w14:blurRad="12700" w14:dist="25400" w14:dir="2700000"><w14:srgbClr w14:val="CF1F3A"/></w14:shadow>'+
'<w14:reflection w14:blurRad="6350" w14:stA="42000" w14:dist="12700" w14:dir="5400000"/>'+
'<w14:textOutline w14:w="25400"><w14:solidFill><w14:srgbClr w14:val="009933"/></w14:solidFill></w14:textOutline>'+
'<w14:textFill><w14:solidFill><w14:srgbClr w14:val="EE3300"/></w14:solidFill></w14:textFill>'+
'<w14:scene3d><w14:camera w14:prst="orthographicFront"/><w14:lightRig w14:rig="threePt" w14:dir="t"/></w14:scene3d>'+
'<w14:props3d w14:extrusionH="45200" w14:prstMaterial="plastic"><w14:bevelT w14:w="12700" w14:h="12700" w14:prst="circle"/></w14:props3d>';
const p=(body,pr='',props='')=>'<w:p '+props+'>'+(pr?'<w:pPr>'+pr+'</w:pPr>':'')+body+'</w:p>';
const run=(body,prop='')=>'<w:r>'+(prop?'<w:rPr>'+prop+'</w:rPr>':'')+'<w:t>'+body+'</w:t></w:r>';
const features=(spacing,form,alts)=>'<w14:ligatures w14:val="standardContextual"/><w14:numForm w14:val="'+form+'"/>'+
 '<w14:numSpacing w14:val="'+spacing+'"/><w14:stylisticSets><w14:styleSet w14:id="6"/><w14:styleSet w14:id="2" w14:val="0"/>'+
 '<w14:styleSet w14:id="20" w14:val="1"/></w14:stylisticSets><w14:cntxtAlts w14:val="'+alts+'"/>';
const h=n=>sha(JSON.stringify(exact(n)));
const selected=process.env.MOKREW_DOCX_CASE;
if(!selected||selected==='run'){
const body=extra=>p(run(text,baseline+extra))+p(run('Control',baseline));
const base=scene(body(effects));
const before=open('base.docx',base);
const tags=['glow','shadow','reflection','textOutline','textFill','scene3d','props3d'];
const signatures=ast=>Object.fromEntries(tags.filter(k=>nodes(tree(ast),k,w14).length).map(k=>[k,h(at(tree(ast),k,w14))]));
const sig=signatures(before.ast());assert.deepEqual(Object.keys(sig),tags);
before.close();
const standard=run=>[run.fontFamily,run.fontSize,run.bold,run.color];
const fallback=open('fallback.docx',scene(body('<z:shadow/><z:glow/>')));
const appearance=standard(fallback.ast().word.blocks[0].runs[0]);
assert.deepEqual(appearance.map(v=>String(v).toLowerCase()),['arial','14','true','#223344']);
assert.equal(fallback.ast().word.blocks[0].runs[0].glyphGlow,undefined);
fallback.close();
rows.push(roundtrip('effects',base,s=>{
 const paragraphId=s.ast().word.blocks[0].id;
 act(s,{kind:'word.editTextSelection',paragraphId,startOffset:2,endOffset:3,text:'X'});
 assert.deepEqual(signatures(s.ast()),sig);
 act(s,{kind:'word.setRunFormat',paragraphId,startOffset:0,endOffset:text.length,format:{glyphGlow:false}});
 return {prior:sig,fallback:appearance};
},ast=>{
 const [first,other]=ast.word.blocks;
 assert.equal(first.text,'OcX23');assert.equal(other.text,'Control');
 const {glow,...rest}=sig;assert.deepEqual(signatures(ast),rest);
 for(const r of first.runs){
   assert.deepEqual(standard(r),appearance);
   assert.equal(r.glyphGlow,undefined);
   assert.ok(r.glyphShadow && r.glyphReflection && r.glyphDepth);
   assert.ok(r.glyphOutline && r.glyphFill);
 }
 return {signatures:rest,base:appearance,text:first.text};
}));
}
if(!selected||selected==='settings'){
const longWord='electromagnetohydrodynamics';
const fixture=scene(p(run('fi51',features('tabular','oldStyle',0)))+p(run('77',features('proportional','lining',1)))+
 p(run(longWord)+'<w:r><w:br w:type="column"/></w:r>')+p(run('after'))+'<w:sectPr><w:cols w:num="2"/></w:sectPr>',
 [settingsData(1,15,1,0,0)]);
const change=(root,name,value)=>{
 const field=nodes(root,'compatSetting',w).find(s=>attr(s,'name').value===name&&attr(s,'uri').value===raw);
 if(value===undefined)drop(at(root,'compat',w),field);
 else attr(field).value=String(value);
};
for(const [label,mode,conflict,allow,legacy,expected] of [
 ['default',undefined,undefined,undefined,undefined,undefined],['known',15,1,0,0,'moveWord'],
 ['unknown',71,0,1,0,'allow'],['legacy',15,1,0,1,'moveLine'],['allow',15,0,1,1,'allow'],['absent',15,0,0,undefined,'moveLine']]){
 const input=edit(fixture,settings,root=>{
  change(root,'enableOpenTypeFeatures',0);
  if(mode!==15)change(root,'compatibilityMode',mode);
  if(allow!==0)change(root,'allowHyphenationAtTrackBottom',allow);
  if(legacy!==0)change(root,'useWord2013TrackBottomHyphenation',legacy);
  const c=at(root,'conflictMode',w14);
  if(conflict===undefined)drop(at(root,'settings',w),c);
  else attr(c).value=String(conflict);
 });
 const on=open('input.docx',fixture),before=on.ast().word.blocks.slice(0,2).map(b=>b.runs[0]);
 assert.ok(before.every(r=>r.openTypeEnabled));on.close();
 rows.push(roundtrip('settings-'+label,input,s=>{append(s);return {original:sha(fixture),before:before.map(r=>r.openType)}},ast=>{
  const doc=ast.word,flags=doc.settings.officeSettings,opts=doc.settings.compatibility;
  assert.equal(flags.docId2010,source14);assert.equal(flags.docId2012,source15);
  assert.equal(flags.defaultImageDpi,220);assert.equal(flags.discardImageEditingData,false);
  assert.equal(flags.conflictMode,conflict===undefined?undefined:!!conflict);
  assert.equal(flags.trackBottomHyphenation,expected);
  assert.equal(doc.settings.compatibilityMode,mode===undefined?undefined:String(mode));
  assert.equal(flags.enableOpenTypeFeatures,false);
  for(const [name,v] of Object.entries({usePre2018iOSMacLayout:0,allowHyphenationAtTrackBottom:allow,useWord2013TrackBottomHyphenation:legacy})){
   assert.equal(opts.find(f=>f.name===name&&f.uri===raw)?.value,v===undefined?undefined:String(v));
  }
  assert.equal(doc.blocks[2].text.trim(),longWord);assert.equal(nodes(tree(ast),'br',w).length,1);
  for(const [i,r] of doc.blocks.slice(0,2).map(b=>b.runs[0]).entries()){
    assert.deepEqual(r.openType,before[i].openType);assert.equal(r.openTypeEnabled,false);
    assert.deepEqual(r.directFormat.openType,{ligatures:'standardContextual',numForm:i?'lining':'oldStyle',numSpacing:i?'proportional':'tabular',cntxtAlts:!!i,
     stylisticSets:[{id:6,enabled:true},{id:2,enabled:false},{id:20,enabled:true}]});
  }
  return {flags,mode:doc.settings.compatibilityMode,compatibility:opts};
 }));
}
}

if(!selected||selected==='sections'){
const cols=(num,f)=>'<w:sectPr><w:cols w:num="'+num+'"/><w15:footnoteColumns w:val="'+f+'"/><z:footnoteColumns w:val="7"/></w:sectPr>';
const ref='<w:r><w:footnoteReference w:id="18"/></w:r>';
const bytes=scene(p(run('Head'),'<w:outlineLvl w:val="0"/><w15:collapsed/>','w14:noSpellErr="1"')+
  p(run('first')+ref,cols(3,1))+p(run('second'),'<w15:collapsed w:val="0"/>','w14:noSpellErr="0"')+cols(1,2),
  [{role:'footnotes',body:'<w:footnote w:id="18">'+p('<w:r><w:footnoteRef/></w:r>'+run('Foot'))+'</w:footnote>'}]);
const read=ast=>ast.word.sections.map(({pageLayout:l})=>[l.columns.count,l.footnoteColumns]);
const doc=open('foot.docx',bytes);
assert.deepEqual(read(doc.ast()),[[3,1],[1,2]]);assert.equal(doc.ast().word.footnotes[0].text.trim(),'Foot');doc.close();
for(const label of ['clear','zero']){
 const input=edit(bytes,main,root=>{
   const override=at(root,'footnoteColumns',w15,1);
   if(label==='clear')drop(at(root,'sectPr',w,1),override);else attr(override).value='0';
 });
 rows.push(roundtrip('section-'+label,input,s=>{
   assert.equal(s.ast().word.outline[0].level,0);
   act(s,{kind:'word.setParagraphFormat',paragraphId:s.ast().word.blocks[0].id,paragraphFormat:{outlineLevel:2}});
   return {input:sha(bytes),columns:[[3,1],[1,2]],outline:0};
 },ast=>{
   const d=ast.word;
   const cols=read(ast);assert.deepEqual(cols,[[3,1],[1,label==='zero'?0:undefined]]);
   const texts=d.blocks.map(b=>b.text);assert.equal(texts[0],'Head');assert.ok(texts[1].includes('first'));assert.equal(texts[2],'second');
   const folded=d.blocks.map(b=>b.paragraphFormat?.collapsed);
   assert.deepEqual(folded,[true,undefined,false]);assert.equal(d.outline[0].level,2);assert.equal(d.outline[0].paragraphId,d.blocks[0].id);
   const spelling=nodes(tree(ast),'p',w).map(n=>attr(n,'noSpellErr',w14)?.value);
   assert.deepEqual(spelling,['1',undefined,'0']);
   assert.equal(d.footnotes[0].text.trim(),'Foot');assert.equal(nodes(tree(ast),'footnoteColumns','urn:foreign').length,2);
   return {cols,texts,folded,spelling,level:2,notes:d.footnotes.map(n=>n.text)};
 }));
}
}
if(!selected||selected==='numbers'){
const num=(id,section=false)=>p(run('Item '+id),'<w:numPr><w:ilvl w:val="0"/><w:numId w:val="'+id+'"/></w:numPr>'+(section?'<w:sectPr/>':''));
const abstract='<w:abstractNum w:abstractNumId="4" w15:restartNumberingAfterBreak="1">'+
 '<w:lvl w:ilvl="0"><w:start w:val="3"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>';
const inst=(id,over)=>'<w:num w:numId="'+id+'"><w:abstractNumId w:val="4"/>'+
 (over?'<w:lvlOverride w:ilvl="0"><w:startOverride w:val="8"/></w:lvlOverride>':'')+'</w:num>';
const bytes=scene(num(1)+num(2,true)+num(1)+num(2)+'<w:sectPr/>',[{role:'numbering',body:abstract+inst(1)+inst(2,true)}]);
for(const flag of [true,false,undefined]){
 const input=flag?bytes:edit(bytes,'word/numbering.xml',root=>{
   const a=attr(at(root,'abstractNum',w),'restartNumberingAfterBreak',w15);
   if(flag===false)a.value='0';else a.name.namespaceUri='urn:foreign',a.name.prefix='z',a.name.qualifiedName='z:restartNumberingAfterBreak';
 });
 rows.push(roundtrip('numbering-'+flag,input,s=>append(s),ast=>{
    const n=ast.word.numbering,b=ast.word.blocks.slice(0,4);
    const markers=b.map(t=>t.listMarker?.text);
    assert.deepEqual(markers,flag?['3.','8.','3.','8.']:['3.','8.','4.','9.']);
    assert.deepEqual(b.map(t=>t.numberingId),['1','2','1','2']);
    assert.deepEqual(n.instances.map(({id,abstractId,levels})=>[id,abstractId,levels[0].index,levels[0].start]),[['1','4',0,3],['2','4',0,8]]);
    assert.equal(n.abstracts[0].restartNumberingAfterBreak,flag);
    return {markers,instances:n.instances.map(i=>[i.id,i.abstractId]),flag:flag??'foreign'};
 }));
}
}
if(!selected||selected==='source'){
 const src=sample('docx-94-canal-shift-smartart-hierarchy.docx');
 const extra=edit(src,settings,root=>{
   const setting=at(root,'compatSetting',w);
   const legacy=structuredClone(setting);
   attr(legacy,'name').value='usePre2018iOSMacLayout';attr(legacy).value='1';
   at(root,'compat',w).children.push(legacy);
 });
 rows.push(roundtrip('source',extra,s=>{append(s);return {input:sha(src)}},ast=>{
   const {officeSettings:ids,compatibility:compat}=ast.word.settings;
   assert.equal(ids.docId2010,'78F14A2D');assert.equal(ids.docId2012,'{9FC4BA40-7F43-4A4B-95B8-6645D2029D97}');
   assert.equal(ids.trackBottomHyphenation,'moveWord');assert.equal(ids.enableOpenTypeFeatures,true);
   const flag=compat.find(e=>e.name==='usePre2018iOSMacLayout'&&e.uri===raw);
   assert.equal(flag.value,'1');return {ids,flag};
 }));
}
record('office-'+(selected??'all'),rows);
