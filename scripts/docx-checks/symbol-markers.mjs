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
import { installed, buildId, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'symbol-markers');
// Follow-up to check-docx-writing-closure: explicit supplementary symbol
// identity versus unmarked text, stale marks, and foreign extension attributes.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import { join } from 'node:path';
import {strFromU8,strToU8,zipSync,unzipSync} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { readDocxAgentView } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/agentView.js');
const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');

const root=checkFiles.fixtures;
const out=checkFiles.output;
mkdirSync(out,{recursive:true});
const report={build:buildId(),cases:[]};
const sha=data=>createHash('sha256').update(data).digest('hex');
const mc='http://schemas.openxmlformats.org/markup-compatibility/2006';
const uri='urn:mokrew:word-identifiers:2026';
const foreign='urn:registrar:custom-word-fields';
const glyph='𝛂';
const familyName='Cambria Math';
const props='<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math" w:eastAsia="Cambria Math" w:cs="Cambria Math" w:hint="default"/></w:rPr>';
const tagged=(uri,value)=>'<w:t xmlns:mc="'+mc+'" xmlns:mkid="'+uri+'" mc:Ignorable="mkid" mkid:symbol="'+value+'">'+glyph+'</w:t>';
const marker=(s)=>s.match(/\bmkid:symbol="[A-F0-9]+"/gu)??[];
for(const [family,name,path] of [
  ['transitional','docx-04-multilingual-formatting.docx','word/document.xml'],
  ['strict','docx-37-canal-service-notice-strict.docx','brief.xml'],
]){
  const src=join(root,name),input=readFileSync(src);
  const doc=bytes=>strFromU8(unzipSync(bytes)[path]);
  for(const [variant,atom] of [
    ['plain','<w:t>'+glyph+'</w:t>'],['foreign',tagged(foreign,'1D6C2')],['stale',tagged(uri,'1D11E')],
  ]){
    const entries=unzipSync(input),original=doc(input),ordinary='<w:r>'+props+atom+'</w:r>';
    // Add a normal character to the second paragraph of an isolated input
    // copy. Its four explicit font slots intentionally match the symbol run.
    let n=0;
    const inserted=original.replace(/<w:p(?:\s[^>]*)?>/gu,s=>++n===2?s+ordinary:s);
    assert.notEqual(inserted,original);
    entries[path]=strToU8(inserted);
    const seed=Buffer.from(zipSync(entries)),chain={family,name,path,variant,sha256:sha(input),observations:[],refusals:[]};
    const state=(stage,bytes,symbol,expect=ordinary)=>{
      const file=family+'-'+variant+'-'+stage+'.docx';
      const target=join(out,file);writeFileSync(target,bytes);bytes=readFileSync(target);
      const parts=unzipSync(bytes),xml=doc(bytes);
      const validation=validateOoxmlSchema(new Map(Object.entries(parts)),[{path,
        contentType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'}],family);
      assert.equal(validation.checkedParts,1);assert.deepEqual(validation.issues,[]);
      for(const [part,data] of Object.entries(parts))if(part!==path)assert.equal(sha(data),sha(entries[part]));
      if(expect)assert.ok(xml.includes(expect),stage+' lost ordinary text or its unknown attributes');
      const native=open(name,bytes);
      try{
        const ast=native.ast(),p=ast.word.blocks[1];
        const view=readDocxAgentView(ast,{scope:'paragraph',id:p.id}).word;
        const wanted=symbol?[symbol]:[];
        for(const block of [view,p])assert.deepEqual(block.runs.filter(r=>r.symbol).map(r=>r.symbol.codePoint),wanted);
        assert.equal(sha(native.serialize()),sha(bytes));
        const owned=xml.replace(expect??'','');
        assert.deepEqual(marker(owned),symbol>65535?['mkid:symbol="'+symbol.toString(16).toUpperCase()+'"']:[]);
        if(symbol>65535)assert.ok(owned.includes('mc:Ignorable="mkid"'));
        else assert.doesNotMatch(owned,/<w:t\s[^>]*mc:Ignorable="mkid"/u);
        if(symbol===0x266b)assert.ok(owned.includes('w:char="266B"'));
        chain.observations.push({stage,file,digest:sha(bytes),checked:validation.checkedParts,issues:validation.issues,
          preserved:expect?sha(expect):undefined,markers:marker(owned),symbols:wanted,text:p.text.slice(0,24),id:p.id});
      }finally{native.close()}
      return bytes;
    };
    const check=state('seed',seed);
    const s=open(name,check),first=s.ast().word.blocks[0],p=s.ast().word.blocks[1],paragraphId=p.id;
    const update={kind:'word.updateSymbol',paragraphId,offset:0,codePoint:0x1d11e,fontFamily:'Noto Music'};
    const remove={kind:'word.deleteSymbol',paragraphId,offset:0};
    for(const command of [update,remove]){
      const prior=s.ast();
      assert.throws(()=>s.apply(command),e=>{chain.refusals.push(e.message);return /symbol/iu.test(e.message)});
      assert.strictEqual(s.ast(),prior);assert.equal(sha(s.serialize()),sha(seed));
    }
    assert.ok(s.apply({kind:'word.setParagraph',paragraphId:first.id,runs:[{text:'Independent change'}]}).changed);
    state('unrelated',s.serialize());s.close();
    const change=(stage,bytes,command,symbol,expect)=>{
      const ns=open(name,bytes);
      try{
        assert.ok(ns.apply(command).changed);
        return state(stage,ns.serialize(),symbol,expect);
      }finally{ns.close()}
    };
    if(variant==='plain'){
      const changed=change('ordinary',seed,{kind:'word.replaceText',search:glyph,replacement:'O',all:false},undefined,null);
      assert.ok(!doc(changed).includes(glyph));
    }
    const added=change('insert',seed,{kind:'word.insertSymbol',paragraphId,offset:2,codePoint:0x1d6c2,fontFamily:familyName},0x1d6c2);
    const updated=change('update',added,{...update,offset:2},0x1d11e);
    change('delete',updated,{...remove,offset:2});
    change('bmp',updated,{...update,offset:2,codePoint:0x266b},0x266b);
    report.cases.push(chain);
    console.log(family,variant,chain.observations.length,'schema + AST round trips');
  }
  assert.equal(sha(readFileSync(src)),sha(input));
}
assert.equal(buildId(),report.build);
writeFileSync(join(out,'symbols.json'),JSON.stringify(report,null,2)+'\n');
