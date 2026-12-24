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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { documentCheck, installed } from '../document-check.mjs';

const { fixtures, output } = documentCheck('docx','text-preservation');
const { createDocxDocumentSession:open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { parseDocxDocumentAst } = await installed('growth.document.docx/dist/engine/docxRuntime/parser/document.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const modes = ['incremental','full'];
const note = '<vendor:note vendor:key="N-1" r:id="rIdNote">保留原值</vendor:note>';
const namespace = 'xmlns:vendor="urn:docx-test:private-note"';
const loss = {code:'docx-text-extension-loss'};
const single = (source,from,to)=>{
  assert.equal(source.split(from).length,2,from);
  return source.replace(from,to);
};
const paragraphs = doc=>doc.ast().word.blocks.filter(b=>b.type==='paragraph');
const rename = p=>({kind:'word.setParagraph',paragraphId:p.id,runs:[{text:'Changed'}]});
const change = p=>({kind:'word.editTextSelection',paragraphId:p.id,startOffset:2,endOffset:3,text:'X'});
const bold = p=>({kind:'word.setRunFormat',paragraphId:p.id,startOffset:0,endOffset:p.text.length,format:{bold:true}});

function example(strict,shape) {
  const name = strict ? 'docx-37-canal-service-notice-strict.docx' : 'docx-01-operations-handbook.docx';
  const main = strict ? 'brief.xml' : 'word/document.xml';
  const rels = strict ? '_rels/brief.xml.rels' : 'word/_rels/document.xml.rels';
  const asset = (strict ? '' : 'word/')+'vendor/note.bin';
  const title = strict ? 'Canal Service Notice' : '北湾观测站运行手册';
  const text = (strict ? '<w:t xml:space="preserve">' : '<w:t>')+title+'</w:t>';
  const run = '<w:r>'+text+'</w:r>';
  const markup = {
    property:'<w:r><w:rPr>'+note+'</w:rPr>'+text+'</w:r>',
    inline:'<w:r>'+note+text+'</w:r>',
    separate:'<w:r>'+note+'</w:r>'+run,
    style:'<w:r><w:rPr><w:b vendor:key="N-1"/></w:rPr>'+text+'</w:r>',
    link:'<w:hyperlink vendor:key="N-1" w:anchor="Local">'+run+'</w:hyperlink>',
    unknown:'<w:r unknown="N-1">'+text+'</w:r>',
    attribute:'<w:r vendor:key="N-1">'+text+'</w:r>',
    literal:'<w:r>'+text.replace('<w:t','<w:t vendor:key="N-1"')+'</w:r>',
    alternative:'<w:r><mc:AlternateContent><mc:Choice Requires="vendor">'+note+
      '</mc:Choice><mc:Fallback>'+text+'</mc:Fallback></mc:AlternateContent></w:r>',
  }[shape];
  const data = unzipSync(readFileSync(join(fixtures,name)));
  const rules = namespace+' mc:PreserveElements="vendor:note" mc:PreserveAttributes="vendor:key"';
  const xml = strFromU8(data[main]);
  const authored = strict
    ? single(xml,'<w:document ','<w:document xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="vendor" '+rules+' ')
    : single(xml,'mc:Ignorable="w14 wp14"','mc:Ignorable="w14 wp14 vendor" '+rules);
  data[main] = strToU8(single(authored,run,markup));
  data[rels] = strToU8(single(strFromU8(data[rels]),'</Relationships>',
    '<Relationship Id="rIdNote" Type="urn:docx-test:note-resource" Target="vendor/note.bin"/></Relationships>'));
  const types = '[Content_Types].xml';
  data[types] = strToU8(single(strFromU8(data[types]),'</Types>',
    '<Override PartName="/'+asset+'" ContentType="application/octet-stream"/></Types>'));
  data[asset] = strToU8('Independent resource');
  const input = Buffer.from(zipSync(data,{mtime:new Date('2024-01-03T00:00:00Z')}));
  return {name,data,main,asset,rels,title,input,markup};
}

for (const strict of [false,true]) {
  const family = strict ? 'Strict' : 'Transitional';
  for (const shape of ['property','inline','separate','attribute','literal','style','link','alternative','unknown']) {
    test(family+' retains '+shape+' across a neighbor edit and rejects destructive rewrites before commit',async t=>{
      const {name,data,main,rels,asset,title,input,markup} = example(strict,shape);
      const doc = open(name,input);
      t.after(()=>doc.close());
      const before = doc.ast(), [target,neighbor] = paragraphs(doc);
      assert.equal(target.text,title);
      const issues = (await doc.validateSchema(undefined,main)).issues;
      assert.equal(issues.length,shape==='unknown'?1:0);
      assert.deepEqual(doc.save(),input);
      doc.apply(change(neighbor));
      const after = doc.ast(), expected = paragraphs(doc)[1].text;
      assert.notEqual(expected,neighbor.text);
      assert.ok(doc.undo());
      assert.equal(doc.ast(),before);
      const original = doc.state();
      for (const method of ['plan','apply']) {
        assert.throws(()=>doc[method](rename(target)),loss);
        if (['property','attribute','literal','style','unknown'].includes(shape)) {
          assert.throws(()=>doc[method]({...bold(target),startOffset:2,endOffset:3}),loss);
        }
        const batch = {kind:'document.batch',commands:[change(neighbor),rename(target)]};
        assert.throws(()=>doc[method](batch),e=>e.commandIndex===1 && e.cause?.code===loss.code);
        assert.equal(doc.ast(),before);
        assert.deepEqual(doc.state(),original);
        assert.deepEqual(doc.serialize(),input);
      }
      assert.ok(doc.redo());
      assert.equal(doc.ast(),after);
      for (const mode of modes) {
        const bytes = mode==='incremental' ? doc.save() : compileDocxArchive(after,doc.entries(),mode);
        writeFileSync(join(output,[family,shape,mode].join('-')+'.docx'),bytes);
        const out = unzipSync(bytes);
        assert.ok(strFromU8(out[main]).includes(markup));
        const marker = shape==='unknown' ? 'unknown' : 'vendor:key';
        assert.equal(strFromU8(out[main]).split(marker+'="N-1"').length,2);
        assert.equal(strFromU8(out[rels]).split('Id="rIdNote"').length,2);
        assert.deepEqual(out[asset],data[asset]);
        const cold = open(name,bytes);
        try {
          assert.deepEqual(paragraphs(cold).slice(0,2).map(p=>p.text),[title,expected]);
          assert.deepEqual((await cold.validateSchema(undefined,main)).issues,issues);
          assert.throws(()=>cold.apply(rename(paragraphs(cold)[0])),loss);
        } finally { cold.close(); }
      }
    });
  }

  test(family+' permits local replacements and whole-run style changes without copying the extension',t=>{
    const {name,main,asset,title,input,data} = example(strict,'property');
    const doc = open(name,input);
    t.after(()=>doc.close());
    const [p] = paragraphs(doc);
    doc.apply(change(p));
    const text = title.slice(0,2)+'X'+title.slice(3);
    assert.equal(paragraphs(doc)[0].text,text);
    doc.apply({kind:'word.replaceText',search:text,replacement:title,all:false});
    doc.apply(bold(p));
    for (const mode of modes) {
      const bytes = compileDocxArchive(doc.ast(),doc.entries(),mode);
      const out = unzipSync(bytes);
      assert.equal(strFromU8(out[main]).split(note).length,2);
      assert.deepEqual(out[asset],data[asset]);
      const cold = open(name,bytes);
      try {
        const [first] = paragraphs(cold);
        assert.equal(first.text,title);
        assert.equal(first.runs[0].bold,true);
      } finally { cold.close(); }
    }
  });

  test(family+' validates actual output against the original relationship, bytes and multiplicity',t=>{
    const {name,data,main,rels,asset,input} = example(strict,'property');
    const doc = open(name,input);
    t.after(()=>doc.close());
    const ast = doc.ast();
    for (const [path,from,to] of [
      [main,note,''],[main,note,note+note],[main,'保留原值','其他值'],
      [rels,'urn:docx-test:note-resource','urn:docx-test:other'],
      [rels,'vendor/note.bin','./vendor/note.bin'],
      [asset,'Independent resource','Different resource'],
      ['[Content_Types].xml','/'+asset+'" ContentType="application/octet-stream','/'+asset+'" ContentType="application/custom'],
    ]) {
      const entries = new Map(Object.entries(data));
      entries.set(path,strToU8(single(strFromU8(data[path]),from,to)));
      const draft = parseDocxDocumentAst(entries,name,{source:ast});
      for (const mode of modes) assert.throws(()=>compileDocxArchive(draft,entries,mode),loss);
    }
    assert.throws(()=>compileDocxArchive({...ast,sourceTextMarkup:[]},doc.entries()),{code:'docx-projection-mismatch'});
    assert.deepEqual(doc.serialize(),input);
  });
}
