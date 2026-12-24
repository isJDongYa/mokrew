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
import { installed, treeLock } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {join,resolve} from 'node:path';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {unzipSync,zipSync,strFromU8} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const dir=resolve(process.argv[2]),root=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','docx');
mkdirSync(dir,{recursive:true});
const sha=data=>createHash('sha256').update(data).digest('hex');
const build=sha(readFileSync(treeLock));
function start(name){
  const path=join(dir,name),input=readFileSync(join(root,name));
  writeFileSync(path,input);
  const s=open(path,readFileSync(path)),proof={name,build,original:sha(input),steps:[]};
  const step=(label,detail)=>proof.steps.push({label,detail});
  const change=(operation,verify)=>{
    const prev=s.ast(),before=sha(s.serialize());
    const result=s.apply(operation),current=s.ast(),after=sha(s.serialize());
    assert.equal(result.changed,true);
    assert.notEqual(before,after);
    verify(result);
    assert.ok(s.undo());
    assert.equal(s.ast(),prev);
    assert.equal(sha(s.serialize()),before);
    assert.ok(s.redo());
    assert.equal(s.ast(),current);
    assert.equal(sha(s.serialize()),after);
    step('applied-undo-redo',{operation,before,after,diagnostics:result.diagnostics});
  };
  const finish=(label,verify)=>{
    const file=join(dir,label+'.docx');
    const saved=s.save();
    writeFileSync(file,saved);
    s.close();
    const again=open(file,readFileSync(file));
    verify(again,unzipSync(saved));
    assert.equal(sha(readFileSync(join(root,name))),proof.original);
    proof.saved=sha(saved);
    const first=again.ast().word.blocks[0];
    assert.ok(again.apply({kind:'word.editTextSelection',paragraphId:first.id,startOffset:0,endOffset:0,text:'+'}).changed);
    assert.ok(again.undo());
    again.close();
    writeFileSync(join(dir,label+'.json'),JSON.stringify(proof,null,2)+'\n');
    console.log(label,proof.saved);
  };
  return {s,path,input,step,change,finish};
}
{
  const {s,input,path,step,change,finish}=start('docx-36-north-weir-package-ledger.docx');
  const main='manuscript/pages/field-ledger.xml',unknown='ledger/scan-index.bin';
  const parts=unzipSync(input);
  assert.ok(!parts['word/document.xml']);
  const rootRels=strFromU8(parts['_rels/.rels']),relations=strFromU8(parts['manuscript/pages/_rels/field-ledger.xml.rels']);
  assert.ok(rootRels.includes(main));
  assert.ok(relations.includes('../assets/ledger-styles.xml'));
  const verify=(book,title)=>{
    const ast=book.ast();
    assert.equal(ast.mainPart.path,main);
    assert.equal(ast.word.documentPart,main);
    assert.equal(ast.word.blocks[0].text,title);
    assert.ok(ast.word.styles.find(style=>style.id==='Title'));
    assert.equal(ast.word.sections[0].pageLayout.margins.top,54);
    assert.equal(ast.xmlParts.some(part=>part.path===unknown),false);
    const pkg=book.read({scope:'package'}).word;
    assert.equal(pkg.items.find(item=>item.path===unknown)?.representation,'opaque-part');
    assert.equal(book.read({scope:'paragraph',id:ast.word.blocks[0].id}).word.text,title);
    step('resolve',{rootRels,relations,main,title,section:ast.word.sections[0].pageLayout,parts:pkg.items.map(v=>[v.path,v.representation])});
  };
  const first=s.ast().word.blocks[0];
  verify(s,'North Weir | Field Ledger');
  change({kind:'word.editTextSelection',paragraphId:first.id,startOffset:0,endOffset:5,text:'South'},()=>verify(s,'South Weir | Field Ledger'));
  // The original file descriptor has closed. Replace only this private copy.
  const replacement=Buffer.from('REPLACEMENT-09');
  writeFileSync(path,zipSync({...parts,[unknown]:replacement}));
  const second=open(path,readFileSync(path));
  const prior=s.readPart(unknown),latest=second.readPart(unknown);
  assert.equal(sha(prior),sha(parts[unknown]));
  assert.equal(sha(latest),sha(replacement));
  assert.notEqual(sha(prior),sha(latest));
  step('late-read',{unknown,originalPart:sha(parts[unknown]),old:sha(prior),new:sha(latest),newPackage:sha(readFileSync(path))});
  second.close();
  finish('ledger',(book,saved)=>{
    verify(book,'South Weir | Field Ledger');
    assert.equal(sha(book.readPart(unknown)),sha(prior));
    const delta=Object.keys(parts).filter(key=>sha(parts[key])!==sha(saved[key]));
    assert.deepEqual(delta,[main]);
    step('diff',{delta,parts:Object.keys(saved)});
  });
}
{
  const {s,input,path,step,change,finish}=start('arch07-input-40d44dea189d.docx');
  const read=book=>book.ast().word.fields.map(({id})=>book.read({scope:'fields',id}).word);
  const key=entries=>entries.map(({field,syntax})=>[field.instruction,field.locked,field.sourcePartPath,syntax]);
  const values=book=>read(book).map(e=>e.field.result);
  const before=s.ast(),original=read(s);
  assert.equal(original.length,5);
  assert.ok(original.every(v=>v.field.result==='9876' && !v.field.locked && v.field.hasCachedResult && v.field.sourcePartPath==='word/document.xml'));
  assert.equal(s.ast(),before);
  assert.equal(sha(s.serialize()),sha(input));
  assert.equal(sha(readFileSync(path)),sha(input));
  const tree=({syntax:{expression:{root,nodes}}})=>{
    const show=i=>nodes[i].operands.length?[nodes[i].token,...nodes[i].operands.map(show)]:nodes[i].token;
    return show(root);
  };
  assert.deepEqual(tree(original[0]),['+','2',['*','3','4']]);
  assert.deepEqual(tree(original[1]),['*',['+','2','3'],'4']);
  step('initial',original);
  const expected=['14','20','GOOD','#DIV/0!','42'];
  const command={kind:'word.refreshFields',report:true,locale:'zh-CN'};
  change(command,r=>{
    assert.deepEqual(values(s),expected);
    assert.deepEqual(key(read(s)),key(original));
    assert.equal(r.diagnostics[3].reason,'field-formula-division-by-zero');
    assert.equal(r.diagnostics[3].message,'公式的除数不能为零');
    assert.ok(r.diagnostics.filter((_,i)=>i!==3).every(d=>d.reason==='field-updated'));
    step('refresh',read(s));
  });
  const table=s.ast().word.blocks.find(b=>b.type==='table');
  const [top,other]=table.rows.map(row=>row.cells[0].blocks[0]);
  assert.deepEqual([top.text,other.text],['34','8']);
  change({kind:'word.editTextSelection',paragraphId:top.id,startOffset:0,endOffset:2,text:'35'},()=>{
    const after=read(s);
    assert.deepEqual(after.map(f=>f.dependencies.dirty),[false,false,false,false,true]);
    assert.deepEqual(after[4].dependencies.sources.map(v=>v.key),[top.id,other.id]);
    step('edited',after);
  });
  change({...command,changedParagraphIds:[top.id]},()=>{
    assert.deepEqual(values(s),[...expected.slice(0,-1),'43']);
    assert.ok(read(s).every(f=>!f.dependencies.dirty));
  });
  finish('fields',(book,saved)=>{
    assert.deepEqual(values(book),[...expected.slice(0,-1),'43']);
    assert.deepEqual(key(read(book)),key(original));
    const codes=parts=>strFromU8(parts['word/document.xml']).match(/<w:instrText\b[^>]*>[^<]*<\/w:instrText>|<w:fldChar\b[^>]*>/gu);
    assert.deepEqual(codes(saved),codes(unzipSync(input)));
    step('reopen',read(book));
  });
}
