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
import { tree } from './document-check.mjs';
// DG-044/064/074/286/287. Source variants and independently addressable
// package probes are built here, every user edit goes through the live AST.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';
import {unzipSync,zipSync} from 'fflate';

const fixtures=resolve(process.argv[2]),out=resolve(process.argv[3]);
mkdirSync(out,{recursive:true});
const load=name=>import(pathToFileURL(join(tree,'node_modules/@mokrew',name)));
const {createPptxDocumentSession:open}=await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const {readPptxAgentView}=await load('growth.document.pptx/dist/engine/pptxRuntime/ast/agentView.js');
const {readOoxmlArchive}=await load('document/dist/opc/opc/package.js');
const {validateOoxmlSchema}=await load('document/dist/opc/ooxml/schemaValidation.js');
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const sources={
  P001:'comparison-32-e240.pptx', P052:'pptx-07-tables-and-charts.pptx',
  P084:'pptx-37-strict-channel-survey.pptx',
  P171:'regressions/relationship-witnesses/pptx-relationships-strict-html-compatibility.pptx',
};
const styleId='{5940675A-B579-460E-94D1-54222C63F5DA}';
const customId='{38612D82-14C1-439B-835D-AA2711F1BC01}';
const styles='ppt/tableStyles.xml',colors='ppt/presProps.xml',view='ppt/viewProps.xml';
const metadata=['[Content_Types].xml','ppt/_rels/presentation.xml.rels'];
const change=(doc,cmd)=>{
  const start=doc.ast();
  doc.preflight(cmd);
  assert.strictEqual(doc.ast(),start);
  const edit=doc.apply(cmd);
  assert.equal(edit.changed,true);
  const next=doc.ast();
  assert.ok(doc.undo());assert.strictEqual(doc.ast(),start);
  assert.ok(doc.redo());assert.strictEqual(doc.ast(),next);
  return edit.changedParts;
};
const inspect=doc=>{
  const agent=readPptxAgentView(doc.ast(),{scope:'overview',detail:true}).pptx;
  const ast=doc.ast().presentation;
  assert.equal(agent.defaultTableStyleId,ast.tableStyles.defaultId);
  assert.deepEqual(agent.recentColors?.items,ast.recentColors);
  assert.deepEqual(agent.viewProperties?.slideViewport,ast.viewProperties?.slideViewport);
  return {style:agent.defaultTableStyleId,colors:agent.recentColors?.items,scale:agent.viewProperties?.slideViewport?.scale};
};
function variants(parts,variant) {
  const xml=key=>Buffer.from(parts[key]).toString();
  if(variant==='create') {
    for (const file of [colors,styles]) {
      delete parts[file];
      for(const key of metadata) {
        const next=xml(key).replace(/<(?:\w+:)?(?:Override|Relationship)\s[^>]+\/>/gu,
          item=>item.includes(file.slice(4))?'':item);
        assert.notEqual(next,xml(key));
        parts[key]=Buffer.from(next);
      }
    }
  }
  if(variant==='mixed'){
    const ns=xml(styles).match(/xmlns:a="([^"]+)"/u)[1];
    const sat=ns.includes('purl')?'25%':'25000';
    const list='<p:clrMru xmlns:a="'+ns+'"><a:prstClr val="red"/><a:sysClr val="window" lastClr="DAC8B0"/>'
      +'<a:hslClr hue="120" sat="'+sat+'" lum="'+sat+'"/><a:schemeClr val="accent1"><a:inv/></a:schemeClr>'
      +'<a:scrgbClr r="'+sat+'" g="'+sat+'" b="'+sat+'"/><a:srgbClr val="224488"><a:tint val="'+sat+'"/></a:srgbClr></p:clrMru>';
    parts[colors]=Buffer.from(xml(colors).replace('<p:extLst>',list+'<p:extLst>'));
    parts[styles]=Buffer.from(xml(styles).replace(/\s*\/>/u,'><a:tblStyle styleId="'+customId+'" styleName="Custom Alpha"/>'
      +'<a:tblStyle styleId="'+customId.replace('01}','02}')+'" styleName="Custom Beta"/></a:tblStyleLst>'));
  }
  return parts;
}
const result=(id,detail)=>writeFileSync(join(out,id+'.json'),JSON.stringify(detail,null,2)+'\n');
const cmd=fields=>({kind:'presentation.setDocumentDefaults',...fields});
const value=['#000000','#abCdEf','#ffffff'];
for(const [name,path] of Object.entries(sources)) {
  const ratio=name==='P001'||name==='P171';
  const strict=name==='P084'||name==='P171';
  const source=readFileSync(join(fixtures,path));
  for(const variant of ratio?['zoom']:['original','create','mixed']) {
    const id=name+'-'+variant;
    test(id+' preserves unrelated parts across both writers and checks a cold session',async()=>{
      const bytes=['mixed','create'].includes(variant)?zipSync(variants(unzipSync(source),variant)):source;
      const original=unzipSync(bytes);
      const input=join(out,id+'-source.pptx');
      writeFileSync(input,bytes);
      const doc=open(input,readFileSync(input));
      try{
        const before=inspect(doc),mixed=variant==='mixed',writes=[];
        const baseline=await doc.validateSchema({});
        assert.equal(baseline.invalidParts,name==='P001'?1:0,JSON.stringify(baseline.issues.slice(0,2)));
        if(name==='P001')assert.ok(baseline.issues.every(issue=>issue.part==='ppt/charts/chart1.xml'));
        const first=doc.ast().presentation.slides[0];
        if(mixed){
          assert.deepEqual(before.colors.map(row=>row.kind),['prstClr','sysClr','hslClr','schemeClr','scrgbClr','srgbClr']);
          assert.deepEqual(before.colors[3].transforms,[{name:'inv'}]);
          assert.equal(before.colors[5].transforms[0].value,strict?'25%':'25000');
          assert.equal(before.colors[1].components.lastClr,'DAC8B0');
        }
        if(ratio)assert.deepEqual(before.scale,{x:{numerator:124,denominator:100},y:{numerator:124,denominator:100}});
        const compare=async(stage,changed)=>{
          const state=inspect(doc);
          for(const archiveMode of ['full','incremental']){
            const file=id+'-'+stage+'-'+archiveMode+'.pptx',output=join(out,file);
            writeFileSync(output,doc.serialize({archiveMode}));
            const saved=readFileSync(output),parts=unzipSync(saved);
            const keys=new Set([...Object.keys(original),...Object.keys(parts)]);
            const diff=[...keys].filter(key=>!parts[key]||!original[key]||!Buffer.from(parts[key]).equals(original[key])).sort();
            assert.deepEqual(diff,[...changed].sort());
            const cold=open(output,saved);
            try{
              assert.deepEqual(inspect(cold),state);
              const report=await cold.validateSchema({});
              assert.equal(report.invalidParts,baseline.invalidParts,JSON.stringify(report.issues.slice(0,2)));
              assert.deepEqual(report.issues,baseline.issues);
              writes.push({stage,file,changed:diff,sha256:sha(saved),checked:report.checkedParts,state});
            }finally{cold.close()}
          }
        };
        change(doc,{kind:'presentation.setSlideHidden',slideId:first.id,hidden:!first.hidden});
        await compare('neighbor',[first.partPath]);
        doc.undo();
        assert.deepEqual(inspect(doc),before);
        const style=mixed?customId:styleId;
        const action=ratio?{kind:'presentation.setViewProperties',zoomPercent:174}:cmd({recentColors:value,defaultTableStyleId:style});
        if(!ratio)for(const bad of [{},{recentColors:'red'},{recentColors:['#123']},{recentColors:value,defaultTableStyleId:'absent'}]){
          const snapshot=doc.ast();
          assert.throws(()=>doc.apply(cmd(bad)));
          assert.strictEqual(doc.ast(),snapshot);
        }
        const changed=ratio?[view]:[colors,styles,...(variant==='create'?metadata:[])];
        assert.deepEqual(change(doc,action),changed.sort());
        const current=inspect(doc);
        if(ratio)assert.deepEqual(current.scale,{x:{numerator:174,denominator:100},y:{numerator:174,denominator:100}});
        else{
          assert.equal(current.style,style);
          assert.deepEqual(current.colors.map(row=>row.components.val),['000000','ABCDEF','FFFFFF']);
          assert.equal(doc.apply(action).changed,false);
        }
        await compare('edit',changed);
        if(mixed){
          change(doc,cmd({recentColors:[]}));
          assert.deepEqual(inspect(doc).colors,[]);
          await compare('empty',changed);
        }
        result(id,{id,path,strict,source:sha(bytes),before,writes});
      }finally{doc.close()}
    });
  }
}

const viewSources={
  P196:'regressions/xsd-comment-extensions/pptx-vendor-design-revision-owners.pptx',
  P213:'regressions/xsd-modify-verifier/pptx-strict-portable-modify-verifier.pptx',
  P217:'regressions/xsd-modify-verifier/pptx-transitional-portable-modify-verifier.pptx',
  P236:'regressions/xsd-vendor-transitions/ms-pptx-guide-attributes.pptx',
};
for(const [name,path] of Object.entries(viewSources))for(const variant of name==='P236'?['notes']:['advice','combined','missing']){
  const id=name+'-'+variant;
  test(id+' reports only actual changes to view, presentation settings and guide parts',async()=>{
    const source=readFileSync(join(fixtures,path));
    const parts=unzipSync(source);
    if(variant==='missing'){
      delete parts[colors];
      for(const key of metadata)parts[key]=Buffer.from(Buffer.from(parts[key]).toString().replace(
        /<(?:\w+:)?(?:Override|Relationship)\s[^>]+\/>/gu,tag=>tag.includes('presProps.xml')?'':tag));
    }
    const bytes=variant==='missing'?zipSync(parts):source, input=join(out,id+'-source.pptx');
    writeFileSync(input,bytes);
    const doc=open(input,readFileSync(input));
    try{
      const read=d=>readPptxAgentView(d.ast(),{scope:'overview',detail:true}).pptx.viewProperties;
      const protectedFile=name==='P213'||name==='P217';
      const before=read(doc);
      const action={kind:'presentation.setViewProperties',...(variant==='notes'
        ?{showNotesGuides:true,notesGuides:[...before.notesGuides.items,{orientation:'vertical',position:2300}]}
        :{readOnlyRecommended:!before.readOnlyRecommended,...(variant!=='advice'?{zoomPercent:179}:{})})};
      if(protectedFile){
        assert.throws(()=>doc.apply(action),/密码/u);
        doc.assertEditable('Mokrew 口令🧪 sample');
      }
      const changed=change(doc,action);
      if(variant==='notes')assert.equal(read(doc).notesGuides.items.length,2);
      else assert.equal(read(doc).readOnlyRecommended,!before.readOnlyRecommended);
      const expected=variant==='notes'?[view,'ppt/presentation.xml']:[colors,...(variant==='advice'?[]:[view,...metadata])];
      assert.deepEqual(changed,expected.sort());
      const writes=[];
      for(const archiveMode of ['full','incremental']){
        const file=id+'-'+archiveMode+'.pptx',output=join(out,file);
        writeFileSync(output,doc.serialize({archiveMode}));
        const saved=readFileSync(output),savedParts=unzipSync(saved);
        const diff=[...new Set([...Object.keys(parts),...Object.keys(savedParts)])].filter(
          key=>!parts[key]||!savedParts[key]||!Buffer.from(savedParts[key]).equals(parts[key])).sort();
        assert.deepEqual(diff,changed);
        const cold=open(output,saved);
        try{
          if(protectedFile)assert.throws(()=>cold.assertEditable(),/密码/u);
          assert.deepEqual(read(cold),read(doc));
          const report=await cold.validateSchema({});
          assert.equal(report.invalidParts,0,JSON.stringify(report.issues.slice(0,3)));
          writes.push({file,changed:diff,sha256:sha(saved),checked:report.checkedParts});
        }finally{cold.close()}
      }
      result(id,{id,path,strict:name==='P213',source:sha(bytes),protectedFile,writes});
    }finally{doc.close()}
  });
}

const adviceUri='{1BD7E111-0CB8-44D6-8891-C1BB2F81B7CC}';
const adviceNs='http://schemas.microsoft.com/office/powerpoint/2017/10/main';
const adviceFlag='<hint:readonlyRecommended xmlns:hint="'+adviceNs+'" val="true"/>';
const adviceSlot=(payload,uri=adviceUri)=>'<p:ext uri="'+uri+'">'+payload+'</p:ext>';
function withRecommendation(replacement,check){
  const parts=unzipSync(readFileSync(join(fixtures,viewSources.P196)));
  const source=Buffer.from(parts[colors]).toString();
  const original=adviceSlot(adviceFlag.replaceAll('hint','p511'));
  assert.ok(source.includes(original));
  parts[colors]=Buffer.from(source.replace(original,replacement));
  const doc=open('recommendation.pptx',zipSync(parts));
  try{check(doc)}finally{doc.close()}
}
const protectedSettings=doc=>doc.ast().source.opaqueMarkup
  .filter(record=>record.partPath===colors).map(({name,lexical})=>[name,lexical]);
test('P196 edits only the direct recommendation and retains private attributes, children and lookalikes',()=>{
  const payload='<v:payload>retain me</v:payload>';
  const flag=adviceFlag.replace('val="true"/>','xmlns:v="urn:private" v:val="0" v:owner="vendor" val="true">'+payload+'</hint:readonlyRecommended>');
  const nested='<v:wrapper xmlns:v="urn:private">'+adviceFlag+'</v:wrapper>';
  const foreign=adviceFlag.replace(adviceNs,'urn:other');
  const settings=adviceSlot(flag+nested+foreign,adviceUri.toLowerCase())+adviceSlot(adviceFlag,'urn:wrong-slot');
  withRecommendation(settings,doc=>{
    const retained=protectedSettings(doc);
    assert.deepEqual(retained,[
      ['v:val','v:val="0"'],['v:owner','v:owner="vendor"'],['v:payload',payload],['v:wrapper',nested],
      ['hint:readonlyRecommended',adviceFlag],['hint:readonlyRecommended',foreign],['hint:readonlyRecommended',adviceFlag],
    ]);
    assert.equal(doc.ast().presentation.viewProperties.readOnlyRecommended,true);
    assert.deepEqual(change(doc,{kind:'presentation.setViewProperties',readOnlyRecommended:false}),[colors]);
    for(const archiveMode of ['full','incremental']){
      const cold=open('retained.pptx',doc.serialize({archiveMode}));
      try{
        assert.equal(cold.ast().presentation.viewProperties.readOnlyRecommended,false);
        assert.deepEqual(protectedSettings(cold),retained);
      }finally{cold.close()}
    }
  });
});
test('P196 inserts a missing recommendation without repurposing a foreign extension',()=>{
  withRecommendation(adviceSlot(adviceFlag,'urn:unrelated'),doc=>{
    const retained=[['hint:readonlyRecommended',adviceFlag]];
    assert.deepEqual(protectedSettings(doc),retained);
    assert.equal(doc.ast().presentation.viewProperties.readOnlyRecommended,false);
    assert.deepEqual(change(doc,{kind:'presentation.setViewProperties',readOnlyRecommended:true}),[colors]);
    const cold=open('inserted.pptx',doc.serialize({archiveMode:'incremental'}));
    try{
      assert.equal(cold.ast().presentation.viewProperties.readOnlyRecommended,true);
      assert.deepEqual(protectedSettings(cold),retained);
    }finally{cold.close()}
  });
});
for(const [label,settings] of [
  ['duplicate lists',adviceSlot(adviceFlag)+'</p:extLst><p:extLst>'+adviceSlot(adviceFlag)],
  ['duplicate flags',adviceSlot(adviceFlag+adviceFlag)],
  ['duplicate slots',adviceSlot(adviceFlag)+adviceSlot(adviceFlag,adviceUri.toLowerCase())],
])test('P196 rejects ambiguous read-only recommendations with '+label+' before mutating the document',()=>{
  withRecommendation(settings,doc=>{
    const before=doc.ast();
    assert.equal(before.presentation.viewProperties.conflictingRecommendation,true);
    assert.deepEqual(protectedSettings(doc),Array(2).fill(['hint:readonlyRecommended',adviceFlag]));
    const edit={kind:'presentation.setViewProperties',readOnlyRecommended:false};
    assert.throws(()=>doc.preflight(edit),/Ambiguous PPTX read-only recommendation/u);
    assert.throws(()=>doc.apply(edit),/Ambiguous PPTX read-only recommendation/u);
    assert.strictEqual(doc.ast(),before);
  });
});

for(const [type,name,viewer] of [['T','P052','P001'],['S','P084','P171']])test(type+' native declaration probes',()=>{
  const strict=type==='S', label=strict?'Strict':'Transitional',family=strict?'strict':'transitional';
  const options=[{}],env=process.env.MOKREW_OOXML_2026_SCHEMA_DIR;
  if(env)options.push({iso2026:readFileSync(join(env,'OfficeOpenXML-XMLSchema-'+label+'.zip'))});
  const entries=readOoxmlArchive(readFileSync(join(out,name+'-mixed-source.pptx')));
  const v=readOoxmlArchive(readFileSync(join(out,viewer+'-zoom-source.pptx')));
  const probes=[];
  function probe(path,check,pattern,replacement,valid=false){
    const archive=path===view?v:entries;
    const previous=archive.get(path),original=Buffer.from(previous).toString();
    const xml=pattern?original.replace(pattern,replacement):original;
    if(pattern)assert.notEqual(xml,original,check);
    archive.set(path,Buffer.from(xml));
    const diagnostics=options.map(settings=>{
      const report=validateOoxmlSchema(archive,[{path,contentType:'application/xml'}],family,undefined,settings);
      assert.equal(report.checkedParts,1);
      assert.equal(report.invalidParts,valid?0:1,check+' '+JSON.stringify(report.issues.slice(0,1)));
      if(!valid)assert.ok(report.issues.some(issue=>issue.part===path&&issue.xpath));
      return report.issues[0]?.xpath??null;
    });
    archive.set(path,previous);
    const file=type+'-'+check+'.xml';
    writeFileSync(join(out,file),xml);
    probes.push({path,file,check,valid,sha256:sha(xml),diagnostics});
  }
  for(const node of ['sx','sy']){
    const tag='<a:'+node+' n="124" d="100"/>';
    probe(view,node+'-origin',null,null,true);
    probe(view,node+'-absent',tag,'');
    probe(view,node+'-duplicate',tag,tag+tag);
    probe(view,node+'-wrong-ns',tag,tag.replace('a:','p:'));
    probe(view,node+'-alien',tag,tag.replace('/>',' unknown="1"/>'));
    for(const key of ['n','d']){
      const val=key==='n'?'124':'100';
      const old=' '+key+'="'+val+'"';
      probe(view,node+key+'-omit',tag,tag.replace(old,''));
      for(const [keyValue,valid] of [['-9223372036854775808',true],['9223372036854775807',true],['0',true],
        ['-9223372036854775809',false],['9223372036854775808',false],['1.25',false]]) {
        probe(view,node+key+'-'+keyValue,tag,tag.replace(old,' '+key+'="'+keyValue+'"'),valid);
      }
    }
  }
  probe(view,'swapped',/(<a:sx [^>]+>)(<a:sy [^>]+>)/u,'$2$1');
  probe(view,'scale-unknown','</p:scale>','<a:scale/></p:scale>');
  probe(view,'scale-attr','<p:scale>','<p:scale d="2">');
  probe(colors,'all-colors',null,null,true);
  probe(colors,'empty-colors',/<p:clrMru.*?<\/p:clrMru>/u,'<p:clrMru/>',true);
  probe(colors,'color-order',/(<p:clrMru.*?<\/p:clrMru>)(<p:extLst>.*<\/p:extLst>)/u,'$2$1');
  probe(colors,'color-unknown','</p:clrMru>','<a:color/></p:clrMru>');
  probe(colors,'color-text','</p:clrMru>','x</p:clrMru>');
  probe(colors,'color-attribute','<p:clrMru ','<p:clrMru val="1" ');
  for(const kind of ['scrgbClr','srgbClr','hslClr','sysClr','schemeClr','prstClr']){
    probe(colors,'color-'+kind,'<a:'+kind+' ','<a:'+kind+' unknown="bad" ');
  }
  probe(styles,'style-list',null,null,true);
  probe(styles,'style-empty',/<a:tblStyle .*<\/a:tblStyleLst>/u,'</a:tblStyleLst>',true);
  probe(styles,'style-required',/ def="[^"]+"/u,'');
  probe(styles,'style-invalid',/ def="[^"]+"/u,' def="invalid"');
  probe(styles,'style-extra','<a:tblStyleLst ','<a:tblStyleLst ID="1" ');
  probe(styles,'style-name',/ styleName="[^"]+"/u,'');
  probe(styles,'style-ns','<a:tblStyle ','<a:tblStyle xmlns:a="urn:wrong" ');
  probe(styles,'style-nested','</a:tblStyleLst>','<a:tblStyleLst def="'+styleId+'"/></a:tblStyleLst>');
  probe(colors,'style-host','</p:clrMru>','<a:tblStyleLst def="'+styleId+'"/></p:clrMru>');
  result(type+'-probes',probes);
});
