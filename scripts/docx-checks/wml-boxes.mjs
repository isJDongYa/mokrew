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
import { buildId, installed } from '../document-check.mjs';
// X-289. Preserve both branches of an existing MC box while editing a
// sibling VML shape by id. Only the isolated in-memory copy is extended.
import assert from 'node:assert/strict';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const { parseOoxmlXml } = await installed('document/dist/opc/ooxml/xmlAst.js');
import {main,sha} from '../docx-edition-inputs.mjs';

const [root,out]=process.argv.slice(2).map(p=>resolve(p));
const donor=join(root,'__echoink_document_fixtures__','docx','docx-98-alternate-content-text-box.docx');
const bytes=readFileSync(donor),source=sha(bytes);
assert.ok(source.startsWith('59effe5793d8'));
const parts=unzipSync(bytes);
const p=text=>'<w:p><w:r><w:t>'+text+'</w:t></w:r></w:p>';
const table=text=>'<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="600"/></w:tblGrid><w:tr><w:tc>'+p(text)+'</w:tc></w:tr></w:tbl>';
const carrier=(id,inner)=>'<w:p><w:r><w:pict><v:shape id="'+id+'" style="width:90pt;height:70pt">'+
  '<v:textbox><w:txbxContent>'+inner+'</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>';
const added=carrier('box-edit',p('Amber'))+carrier('box-other',table('Green')+p('Pearl')+table('Gold')+p('Rain'));
parts[main]=strToU8(strFromU8(parts[main]).replace('<w:sectPr>',added+'<w:sectPr>'));
const pkg=Buffer.from(zipSync(parts,{level:1,mtime:new Date(2001,0,1)}));
const qname=node=>node.name.qualifiedName;
function snapshot(xml,target){
  const tree=parseOoxmlXml(strFromU8(xml),main);
  const select=(n,tag)=>(n.children??[]).flatMap(c=>c.kind!=='element'?[]:qname(c)===tag?[c]:select(c,tag));
  const text=n=>select(n,'w:t').map(t=>t.children.map(c=>c.value).join('')).join('');
  const generated=['http://schemas.microsoft.com/office/word/2010/wordml','http://www.w3.org/2000/xmlns/','urn:mokrew:word-identifiers:2026'];
  const canonical=n=>n.kind==='text'?n.value:[n.name.namespaceUri,n.name.localName,
    n.attributes.filter(a=>!generated.includes(a.name.namespaceUri)).map(a=>[a.name.namespaceUri,a.name.localName,a.value]).sort(),
    n.children.filter(c=>c.kind==='element'||c.kind==='text').map(canonical)];
  const branch=tag=>{
    const list=select(tree,tag);
    assert.equal(list.length,1);
    assert.match(text(list[0]),/XML TEXT BOX EXTENSION WITNESS/u);
    return sha(JSON.stringify(canonical(list[0])));
  };
  const shapes=select(tree,'v:shape');
  const box=id=>shapes.find(n=>n.attributes.some(a=>a.name.localName==='id'&&a.value===id));
  assert.equal(text(box('box-edit')),target);
  const other=box('box-other');
  assert.equal(text(other),'GreenPearlGoldRain');
  const order=select(other,'w:txbxContent')[0].children.filter(c=>c.kind==='element').map(qname);
  assert.deepEqual(order,['w:tbl','w:p','w:tbl','w:p']);
  return {order,other:sha(JSON.stringify(canonical(other))),choice:branch('mc:Choice'),fallback:branch('mc:Fallback')};
}
const initial=snapshot(parts[main],'Amber');
mkdirSync(out,{recursive:true});
const session=open('box-group.docx',pkg);
const report={id:'X-289',build:buildId(),source,package:sha(pkg),initial,outputs:[]};
try{
  const original=session.ast();
  assert.ok(session.serialize().equals(pkg));
  const command={kind:'word.updateDrawing',drawingId:'box-edit',text:'Amethyst'};
  const delta=session.apply(command);
  assert.ok(delta.changed);
  report.command=command;report.changedParts=delta.changedParts;
  const changed=session.ast();
  assert.ok(session.undo());assert.strictEqual(session.ast(),original);
  assert.ok(session.redo());assert.strictEqual(session.ast(),changed);
  for(const mode of ['incremental','full']){
    const file=join(out,'box-group-'+mode+'.docx');
    writeFileSync(file,compileDocxArchive(changed,readOoxmlArchive(pkg),mode));
    const actual=readFileSync(file),cold=open('box-saved.docx',actual);
    try{
      const part=unzipSync(actual)[main],after=snapshot(part,'Amethyst');
      assert.deepEqual(after,initial);
      assert.ok(cold.serialize().equals(actual));
      const w=cold.ast().word;
      const active=JSON.stringify(w.blocks);
      assert.ok(active.includes('Amethyst'));
      assert.ok(!active.includes('Amber'));
      report.outputs.push({mode,package:sha(actual),xml:sha(part),text:'Amethyst',after});
    }finally{cold.close()}
  }
}finally{session.close()}
assert.equal(sha(readFileSync(donor)),source);
writeFileSync(join(out,'D147.json'),JSON.stringify(report,null,2)+'\n');
console.log('X-289 passed',report.build);
