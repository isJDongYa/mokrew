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
import { documentCheck, installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';

const checkFiles = documentCheck('docx', 'unit-sources');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const fixtures=checkFiles.fixtures;
const out=checkFiles.output;
const read=name=>readFileSync(join(fixtures,name));
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const archive=parts=>zipSync(parts,{level:2,mtime:new Date(2020,0,1)});
const main='word/document.xml';
function record(name,values){

  writeFileSync(join(out,name+'.json'),JSON.stringify(values,null,2)+'\n');
}

async function cycle(name,input,command,verify){
  const session=open(name,input);
  let cold;
  try {
    const old=session.ast();
    await verify(session,false);
    session.apply(command);
    const edited=session.ast();
    assert.notStrictEqual(edited,old);
    await verify(session,true);
    assert.equal(session.undo(),true);assert.strictEqual(session.ast(),old);
    assert.equal(session.redo(),true);assert.strictEqual(session.ast(),edited);
    const bytes=session.save();
    assert.equal(session.state().dirty,false);
    session.close();
    cold=open(name,bytes);
    await verify(cold,true);
    return bytes;
  } finally {
    if(!cold)session.close();
    cold?.close();
  }
}

test('WM-12 signed paper edges, required attributes and fallback stay distinct after a body edit',async()=>{
  const rows=[];
  const command={kind:'word.insertParagraph',text:'Measured on the page edge.'};
  for(const [name,family] of [['docx-95-strict-web-handover.docx','strict'],['docx-95-transitional-print-handover.docx','transitional']]){
    const source=read(name);
    for(const key of ['top','right','bottom','left','header','footer','gutter',null]){
      const parts=unzipSync(source);
      const tag=/<w:pgMar\b[^>]+\/>/u;
      const xml=strFromU8(parts[main]);
      const before=xml.match(tag)[0];
      const prefix=before.replace(/w:top="[^"]+"/u,'w:top="-180"').replace(/w:gutter="[^"]+"/u,'w:gutter="240"');
      const value=key?prefix.replace(new RegExp(' w:'+key+'="[^"]+"','u'),''):prefix;
      if(key)assert.notEqual(prefix,value);
      parts[main]=strToU8(xml.replace(tag,value));
      const input=archive(parts);
      const row={name,family,source:sha(source),input:sha(input),missing:key,raw:value};
      const output=await cycle(name,input,command,async(s,changed)=>{
        const w=s.ast().word,layout=w.pageLayout;
        assert.equal(w.blocks.filter(b=>b.text===command.text).length,Number(changed));
        assert.deepEqual([layout.width,layout.height,layout.orientation],[612,792,'portrait']);
        assert.deepEqual(layout.margins,{top:key==='top'?72:-9,bottom:key==='bottom'?72:-6,left:72,right:72});
        assert.deepEqual([layout.headerDistance,layout.footerDistance,layout.gutter],
          [key==='header'?36:12,key==='footer'?36:12,key==='gutter'?0:12]);
        const report=await s.validateSchema();
        assert.equal(report.family,family);
        assert.equal(report.issues.length,Number(!!key),JSON.stringify(report.issues.slice(0,3)));
        if(key){
          const [issue]=report.issues;
          assert.equal(issue.part,main);
          assert.ok(issue.xpath.endsWith('/w:pgMar'));
          assert.ok(issue.detail.includes('}'+key+"'"),issue.detail);
          row.diagnostic=issue.detail;
        }
        row.effective=layout;
      });
      const packed=unzipSync(output);
      assert.equal(strFromU8(packed[main]).match(tag)[0],value);
      for(const part of Object.keys(parts))if(part!==main)assert.deepEqual(packed[part],parts[part]);
      row.saved=sha(output);
      rows.push(row);
    }
  }
  record('wm12',rows);
});

test('HX-01 EX-01 independent style roots are located by relationship, not file name',async()=>{
  const name='docx-18-named-style-inheritance.docx',source=read(name);
  const rel='word/_rels/document.xml.rels',types='[Content_Types].xml';
  const mainStyle='word/definitions/base.xml',effectStyle='word/definitions/effect.xml';
  const glow='<w14:glow w14:rad="63500"><w14:srgbClr w14:val="2366AA"/></w14:glow>';
  const replace=(parts,key,pattern,sub)=>{
    const old=strFromU8(parts[key]),next=old.replace(pattern,sub);
    assert.notEqual(next,old);
    parts[key]=strToU8(next);
  };
  const rows=[];
  for(const paired of [true,false]){
    const parts=unzipSync(source);
    for(const [file,target] of [['word/styles.xml',mainStyle],['word/stylesWithEffects.xml',effectStyle]]){
      parts[target]=parts[file];delete parts[file];
      replace(parts,rel,'Target="'+file.slice(5)+'"','Target="'+target.slice(5)+'"');
      replace(parts,types,'PartName="/'+file+'"','PartName="/'+target+'"');
    }
    if(paired){
      replace(parts,effectStyle,/(<w:style [^>]*w:styleId="TransferNote"[\s\S]*?<w:rPr>[\s\S]*?)<\/w:rPr>/u,'$1'+glow+'</w:rPr>');
    }else{
      delete parts[effectStyle];
      replace(parts,rel,/<Relationship [^>]+Target="definitions\/effect.xml"\/>/u,'');
      replace(parts,types,/<Override PartName="\/word\/definitions\/effect.xml" [^>]+\/>/u,'');
    }
    const input=archive(parts);
    const cmd={kind:'word.updateStyle',styleId:'TransferNote',basedOn:'ReleaseBase'};
    let beforeIssues;
    const row={name,source:sha(source),paired,input:sha(input),snapshots:[]};
    const output=await cycle(name,input,cmd,async(s,changed)=>{
      const {word}=s.ast();
      assert.equal(word.styleSheet.partPath,mainStyle);
      const companions=word.styleCompanions??[];
      assert.deepEqual(companions.map(p=>[p.owner,p.partPath,p.type.split('/').at(-1)]),paired?[[main,effectStyle,'stylesWithEffects']]:[]);
      const style=word.styleSheet.styles.find(s=>s.id===cmd.styleId);
      assert.equal(style.basedOn,changed?'ReleaseBase':'MeasurementBase');
      const p=word.blocks.find(p=>p.text?.startsWith('Transfer entry'));
      if(changed)assert.equal(p.runs[0].fontSize,17);
      const {issues}=await s.validateSchema();
      if(!changed)beforeIssues=issues;
      else assert.deepEqual(issues,beforeIssues);
      row.snapshots.push({changed,primary:word.styleSheet.partPath,companions,basedOn:style.basedOn,size:p.runs[0].fontSize,issues:issues.length});
    });
    const after=unzipSync(output);
    for(const key of [rel,types,main])assert.deepEqual(after[key],parts[key]);
    assert.deepEqual(Object.keys(after).sort(),Object.keys(parts).sort());
    assert.equal(!!after[effectStyle],paired);
    for(const file of paired?[mainStyle,effectStyle]:[mainStyle]){
      const xml=strFromU8(after[file]);
      assert.match(xml,/<w:styles\b/u);
      const style=xml.match(/<w:style [^>]*w:styleId="TransferNote"[\s\S]*?<\/w:style>/u)[0];
      assert.ok(style.includes('w:val="ReleaseBase"'));
      assert.ok(style.includes(file===mainStyle?'ShiftTransfer':'EffectsAlias'));
      assert.equal(style.includes(glow),file===effectStyle);
    }
    row.saved=sha(output);
    rows.push(row);
  }
  record('style-parts',rows);
});

test('MX-006 WM-10 mixed Word 2012 and WML bindings share the selected element while preserving source names',async()=>{
  const name='docx-76-xml-control-mapping.docx',source=read(name);
  const store='customXml/item76.xml';
  const ns='http://schemas.microsoft.com/office/word/2012/wordml';
  const values=[];
  for(const [prefix,editedTitle] of [['w15','Dispatch reference'],['ext','Inspection station']]){
    const parts=unzipSync(source),original=strFromU8(parts[main]);
    const binding=original.match(/<w:dataBinding [^>]+\/>/u)[0];
    const alias=binding.replace('w:dataBinding',prefix+':dataBinding').replaceAll('fac:','ref:').replace('xmlns:fac','xmlns:ref');
    const xml=original.replace('<w:document ','<w:document xmlns:'+prefix+'="'+ns+'" ')
      .replace('mc:Ignorable="','mc:Ignorable="'+prefix+' ').replace(binding,alias)
      .replace('<w:text/>',binding+'<w:text/>').replace('Choose station','HK-2601');
    parts[main]=strToU8(xml);
    const input=archive(parts);
    const titleToId={'Dispatch reference':76102,'Inspection station':76101};
    const cmd={kind:'word.updateContentControl',contentControlId:'word:content-control:word/document.xml:'+titleToId[editedTitle],value:'HK-3107'};
    const row={name,source:sha(source),prefix,editedTitle,input:sha(input),snapshots:[]};
    const bytes=await cycle(name,input,cmd,async(s,changed)=>{
      const controls=s.ast().word.contentControls;
      assert.equal(controls.length,2);
      for(const c of controls){
        const map=c.dataBinding;
        assert.ok(map?.connected,c.title+' must be connected');
        const q=c.title==='Dispatch reference'?'ref':'fac';
        assert.equal(map.xpath,'/'+q+':inspection[1]/'+q+':dispatch[1]/'+q+':reference[1]');
        assert.equal(map.storeItemId,'{91C44FB0-7601-4ADC-B252-05BF8F760001}');
        assert.equal(map.prefixMappings,'xmlns:'+q+'="urn:echoink:inspection:forms"');
        assert.equal(map.customXmlPartPath,store);
        assert.equal(map.value,changed?'HK-3107':'HK-2601');
        assert.equal(c.text,map.value);
      }
      row.snapshots.push(controls.map(c=>[c.title,c.text,c.dataBinding]));
    });
    const packed=unzipSync(bytes);
    const saved=strFromU8(packed[main]);
    assert.equal(saved.split('<'+prefix+':dataBinding ').length,2);
    assert.equal(saved.split('<w:dataBinding ').length,2);
    assert.match(strFromU8(packed[store]),/<fac:reference>HK-3107<\/fac:reference>/u);
    for(const key of Object.keys(parts))if(![store,main].includes(key))assert.deepEqual(packed[key],parts[key]);
    row.saved=sha(bytes);
    values.push(row);
  }
  record('bindings',values);
});

test('WM-10 WC-158 unresolved data keeps its display cache and a failed mapping is atomic',async()=>{
  const name='docx-76-xml-control-mapping.docx',source=read(name);
  const xmlStore='customXml/item76.xml',properties='customXml/itemProps76.xml';
  const key='{91C44FB0-7601-4ADC-B252-05BF8F760001}';
  const path='/fac:inspection[1]/fac:dispatch[1]/fac:reference[1]';
  const rows=[];
  const endings=['reference[','reference[1','reference[]','reference[1]oops','reference[1]/','reference[1]]','reference[@id="x]'];
  for(const reason of ['invalid syntax','missing node','missing store',...endings]){
    const parts=unzipSync(source);
    const xpath=endings.includes(reason)?path.replace('reference[1]',reason):
      reason==='invalid syntax'?path.replace('[1]','['):reason==='missing node'?path.replace('reference','missing'):path;
    const requested=reason==='missing store'?key.replace('760001','761997'):key;
    parts[main]=strToU8(strFromU8(parts[main]).replace(path,xpath.replaceAll('"','&quot;')).replace(key,requested));
    const input=archive(parts);
    const row={name,source:sha(source),reason,requested,xpath,input:sha(input)};
    const saved=await cycle(name,input,{kind:'word.insertParagraph',text:'Unrelated note.'},async(s,changed)=>{
      const ast=s.ast(),state=s.state();
      const {word}=ast;
      assert.equal(word.blocks.filter(b=>b.text==='Unrelated note.').length,Number(changed));
      const c=word.contentControls.find(c=>c.title==='Dispatch reference');
      assert.equal(c.text,'HK-2601');
      assert.equal(c.dataBinding.connected,false);
      assert.equal(c.dataBinding.matchedNodeCount,0);
      assert.equal(c.dataBinding.xpath,xpath);
      assert.equal(c.dataBinding.storeItemId,requested);
      if(reason==='invalid syntax'||endings.includes(reason))assert.match(c.dataBinding.diagnostic,/XPath/u);
      const actual=word.customXmlParts.find(p=>p.storeItemId===key);
      assert.equal(actual.partPath,xmlStore);
      assert.equal(actual.propertiesPartPath,properties);
      const missing='/fac:inspection[1]/fac:unknown[1]';
      assert.throws(()=>s.apply({kind:'word.setContentControlBinding',contentControlId:c.contentControlId,storeItemId:key,
        prefixMappings:c.dataBinding.prefixMappings,xpath:missing}),e=>{row.rejected=e.message;return e.message.includes(missing)});
      assert.throws(()=>s.apply({kind:'word.updateContentControl',contentControlId:c.contentControlId,value:'No match'}),/disconnected|XPath/u);
      assert.strictEqual(s.ast(),ast);assert.deepEqual(s.state(),state);
      row.cache=c.text;
      row.binding=c.dataBinding;
    });
    const packed=unzipSync(saved);
    for(const key of [xmlStore,properties,'customXml/_rels/item76.xml.rels'])assert.deepEqual(packed[key],parts[key]);
    const binding=/<w:dataBinding [^>]+\/>/u;
    assert.equal(strFromU8(packed[main]).match(binding)[0],strFromU8(parts[main]).match(binding)[0]);
    row.saved=sha(saved);rows.push(row);
  }
  record('missing-binding',rows);
});

test('MX-006 rich bindings never save a display-only update, quoted path delimiters stay inside a predicate',async()=>{
  const name='docx-76-xml-control-mapping.docx',source=read(name);
  const store='customXml/item76.xml';
  const rows=[];
  for(const rich of [true,false]){
    const parts=unzipSync(source);
    const xml=strFromU8(parts[main]).replace('<w:document ','<w:document xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" ')
      .replace('mc:Ignorable="','mc:Ignorable="w15 ').replace('<w:dataBinding ','<w15:dataBinding ');
    if(rich) {
      parts[main]=strToU8(xml.replace('/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>HK-2601',
        '/><w:richText/></w:sdtPr><w:sdtContent><w:r><w:t>HK-2601'));
    } else {
      parts[store]=strToU8(strFromU8(parts[store]).replace('<fac:reference>','<fac:reference zone="North]/West">'));
      parts[main]=strToU8(xml.replace('fac:reference[1]',"fac:reference[@zone='North]/West'][1]"));
    }
    const input=archive(parts),row={name,source:sha(source),rich,input:sha(input)};
    const edit={kind:'word.updateContentControl',contentControlId:'word:content-control:word/document.xml:76102',value:'HK-3123'};
    const saved=await cycle(name,input,rich?{kind:'word.insertParagraph',text:'Retain formatted source'}:edit,(s,changed)=>{
      const prior=s.ast(),state=s.state();
      const control=prior.word.contentControls.find(c=>c.title==='Dispatch reference');
      assert.ok(control.dataBinding?.connected);
      assert.equal(control.text,rich||!changed?'HK-2601':edit.value);
      assert.equal(control.text,control.dataBinding.value);
      if(rich){
        assert.throws(()=>s.apply(edit),err=>{row.rejected=err.message;return /富文本控件/u.test(err.message)});
        assert.strictEqual(s.ast(),prior);
        assert.deepEqual(s.state(),state);
      }
      row.binding=control.dataBinding;
    });
    if(rich)assert.deepEqual(unzipSync(saved)[store],parts[store]);
    else assert.ok(strFromU8(unzipSync(saved)[store]).includes('>HK-3123</fac:reference>'));
    row.saved=sha(saved);
    rows.push(row);
  }
  record('binding-kinds',rows);
});
