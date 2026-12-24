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
// Native XML-AST test only. The session's unrelated body edit remains a
// separate history check. Never mutate the ZIP or an active AST in place.
import assert from 'node:assert/strict';
import {unzipSync,strFromU8} from 'fflate';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
const { parseDocxDocumentAst } = await installed('growth.document.docx/dist/engine/docxRuntime/parser/document.js');
const { editDocxSubtree } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/xmlPart.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const { parseOoxmlXml } = await installed('document/dist/opc/ooxml/xmlAst.js');
import {sha} from '../docx-edition-inputs.mjs';

const snippets={
  settings:'<w:defaultTabStop w:val="2940"/>',
  webSettings:'<w:pixelsPerInch w:val="147"/>',
  styles:'<w:style w:type="paragraph" w:styleId="ControlStyle"><w:name w:val="ControlStyle"/></w:style>',
  glossaryDocument:'<w:docPart><w:docPartPr><w:name w:val="NewBlock"/></w:docPartPr><w:docPartBody><w:p/></w:docPartBody></w:docPart>',
  comments:'<w:comment w:id="73" w:author="Test"><w:p><w:r><w:t>Draft</w:t></w:r></w:p></w:comment>',
  hdr:'<w:p><w:r><w:t>Draft</w:t></w:r></w:p>',
  ftr:'<w:p><w:r><w:t>Draft</w:t></w:r></w:p>',
  footnotes:'<w:footnote w:id="73"><w:p><w:r><w:t>Draft</w:t></w:r></w:p></w:footnote>',
  endnotes:'<w:endnote w:id="73"><w:p><w:r><w:t>Draft</w:t></w:r></w:p></w:endnote>',
  recipients:'<w:recipientData><w:active w:val="0"/><w:column w:val="0"/><w:uniqueTag w:val="UDI="/></w:recipientData>',
};
function check(word,root){
  if(root==='settings')return word.defaultTabStop===147;
  if(root==='webSettings')return word.webSettings.values.pixelsPerInch===147;
  if(root==='styles')return word.styles.some(style=>style.id==='ControlStyle'||style.name==='ControlStyle');
  if(root==='glossaryDocument')return word.glossary.some(x=>x.name==='NewBlock');
  if(root==='recipients')return word.mailMergeSource?.excludedRecords?.includes(1)??false;
  if(root==='hdr'||root==='ftr')return word.sections[0][root==='hdr'?'headers':'footers'][0].blocks.some(b=>b.text==='Draft');
  return word[root].some(x=>x.id==='73'&&x.text==='Draft');
}
function signature(tree){
  const walk=n=>n.kind==='text'?n.value:[n.name.namespaceUri,n.name.localName,
    n.attributes.filter(a=>a.name.namespaceUri!=='http://www.w3.org/2000/xmlns/').map(a=>[a.name.namespaceUri,a.name.localName,a.value]).sort(),
    n.children.filter(c=>c.kind==='element'||c.kind==='text').map(walk)];
  return sha(JSON.stringify(walk(tree.children.find(n=>n.kind==='element'))));
}
export function probePart(pkg,root,directory){
  const {bytes,path}=pkg,entries=readOoxmlArchive(bytes);
  const initial=parseDocxDocumentAst(entries,'initial.docx');
  const source=initial.xmlParts.find(p=>p.path===path);assert.ok(source,path);
  const rootAt=source.tree.children.findIndex(n=>n.kind==='element');
  const original=signature(source.tree);
  assert.ok(!check(initial.word,root),'unexpected starting value '+root);
  const replacement=editDocxSubtree(source,[rootAt],node=>{
    const ns=node.name.namespaceUri;
    const parsed=parseOoxmlXml('<w:wrapper xmlns:w="'+ns+'">'+snippets[root]+'</w:wrapper>',path);
    const child=parsed.children[0].children[0];
    const find=name=>node.children.find(n=>n.name?.localName===name);
    if(root==='settings'){
      const tab=find('defaultTabStop');
      if(tab)node.children.splice(node.children.indexOf(tab),1,child);
      else node.children.push(child);
    }else if(root==='webSettings'){
      const dpi=find('pixelsPerInch');
      if(dpi)node.children.splice(node.children.indexOf(dpi),1,child);
      else {
        const before=node.children.findIndex(n=>['targetScreenSz','saveSmartTagsAsXml'].includes(n.name?.localName));
        node.children.splice(before===-1?node.children.length:before,0,child);
      }
    }else if(root==='glossaryDocument'){
      const collection=find('docParts');
      if(collection)collection.children.push(child);
      else node.children.push({...child,name:{...child.name,localName:'docParts',qualifiedName:'w:docParts'},children:[child]});
    }else node.children.push(child);
  });
  assert.ok(replacement.modified);
  const target=signature(replacement.tree);
  assert.notEqual(original,target);
  const options = { xmlParts: [replacement], source: initial };
  const stop = new AbortController();
  stop.abort();
  assert.throws(() => parseDocxDocumentAst(entries, 'cancelled.docx', { ...options, signal: stop.signal }),
    { name: 'AbortError' });
  assert.throws(() => parseDocxDocumentAst(entries, 'invalid.docx', [replacement]), TypeError);
  const edited = parseDocxDocumentAst(entries, 'changed.docx', options);
  assert.deepEqual(edited.sourceMissingTargets, initial.sourceMissingTargets);
  assert.equal(edited.sourceReferenceProblems, initial.sourceReferenceProblems);
  assert.equal(edited.embeddedWorkbooks, initial.embeddedWorkbooks);
  assert.ok(check(edited.word,root),'expected updated '+root);
  assert.equal(signature(source.tree),original);
  const outputs=[];
  for(const mode of ['incremental','full']){
    const file=join(directory,'ast-'+root+'-'+mode+'.docx');
    writeFileSync(file,compileDocxArchive(edited,entries,mode));
    const saved=readFileSync(file),part=unzipSync(saved)[path];
    assert.equal(signature(parseOoxmlXml(strFromU8(part),path)),target);
    const s=open('cold.docx',saved);
    try{assert.ok(check(s.ast().word,root));outputs.push({mode,package:sha(saved),part:sha(part)})}finally{s.close()}
  }
  return {original,target,outputs};
}
