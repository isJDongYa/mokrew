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
import {readFileSync, existsSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {sample, engine, sha, out, save, compile} from './support/runtime.mjs';
import {apply, ref, dict, name, obj, patch, strict} from './support/standard-session.mjs';
const {readPdfAstContentStream:content}=await engine('document/pdfDocumentAst');
const {parsePdfContentStreamAst:program}=await engine('content/pdfContentStream');
const {replacePdfContentStreamAstNodes:replace}=await engine('document/pdfDocumentContentAst');
const {decodePdfEmbeddedStreamData:decode}=await engine('filters/pdfEmbeddedStreamData');
const {readPdfDocumentBuffer:view}=await engine('pdfEngine');
const {extractPdfLogicalStructure:structure}=await engine('document/pdfLogicalStructure');
const original=(id)=>'pdf-archival-pdf-ua-1-'+id+'.pdf';
function alter(input,num,edit,objects) {
  const bytes=decode(input.model.objects,input.model.resolve(ref(num)));
  const commands=edit(bytes.toString('latin1'));
  const ast=replace(content(input,ref(num)),program(Buffer.from(commands,'latin1')).nodes);
  return compile(apply(input,{contentStreams:[{ref:ref(num),ast}],objects}));
}
async function fixture(id,source,bytes) {
  const key=sha(bytes),file='pdf-ua1-'+id+'-'+key.slice(0,14)+'.pdf';
  const path=join(out,file);
  if(!existsSync(path))writeFileSync(path,bytes,{flag:'wx'});
  assert.equal(sha(readFileSync(path)),key);
  const d=strict(readFileSync(path)),page=(await view(file,bytes)).pages[0];
  const result={source,origin:sha(sample(source)),file,key,structure:structure(d.model),marked:page.markedContent,text:page.text};
  save('ua1-'+id,result);
  console.log(file,page.text);
  return result;
}
{
  const source=original('031a313b2249b'),d=strict(sample(source));
  const base=Math.max(...[...d.objectNodes.values()].map(n=>n.ref.objectNumber))+1;
  const para=(n,mcid,Lang)=>obj(n,dict({Type:name('StructElem'),P:ref(27),Pg:ref(35),S:name('P'),K:mcid,Lang}));
  const bytes=alter(d,37,s=>s.replace(/(\/H2 [\s\S]*?Td\n)\[.*?\]TJ/u,'$1<010B1105100813> Tj')+
    '\n/P <</MCID 4>> BDC BT /TT0 12 Tf 56.8 619 Td <010B1105100812> Tj ET EMC\n'+
    '/P <</MCID 5>> BDC BT /TT0 12 Tf 56.8 580 Td <0F050A070B0C0D0814> Tj ET EMC\n',[
    patch(d,24,{Lang:'es-ES'}),para(base,4,'es-ES'),para(base+1,5,'en-US'),
    patch(d,27,{K:[ref(22),ref(23),ref(24),ref(base),ref(25),ref(base+1)]}),
    patch(d,21,{Nums:[0,[ref(22),ref(23),ref(24),ref(25),ref(base),ref(base+1)]]}),
  ]);
  const witness=await fixture('headings',source,bytes);
  assert.deepEqual(witness.structure.elements.slice(2).map(item=>[item.type,item.effectiveLanguage]),
    [['H1','en-US'],['H2','es-ES'],['P','es-ES'],['H3','en-US'],['P','en-US']]);
}
for(const [id,tag] of [['illustration','7bac7b7ceb9a9'],['replacement','e5c35e68436ec']]) {
  const source=original(tag),d=strict(sample(source));
  const bytes=alter(d,32,s=>s+'\n/Artifact <</Type /Layout>> BDC q 1 w 0.4 G 55 666 m 436 666 l S Q EMC\n',[]);
  const witness=await fixture(id,source,bytes);
  assert.ok(witness.marked.some(item=>item.artifact));
}
