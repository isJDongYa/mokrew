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
import assert from 'node:assert/strict';
import {writeFileSync} from 'node:fs';
import {join} from 'node:path';
import { out, save, compile, engine, parse, sample, sha, read } from './support/runtime.mjs';
import {fixture} from './support/commands.mjs';

const {applyPdfDocumentAstMutation,readPdfDocumentContentStreamAst,replacePdfContentStreamAstNodes}=await engine('document/pdfDocumentAst');
const {pdfDict:dict,pdfRef:ref,pdfName:name,maxPdfObjectNumber}=await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const bytes=sample(fixture(51)),base=parse(bytes),model=base.model;
const entries=n=>model.resolve(ref(n)).entries;
assert.equal(entries(10).S.value,'H1');
assert.equal(entries(11).S.value,'Table');
assert.equal(entries(11).K.length,2);
const row=ref(maxPdfObjectNumber(model)+1);
const objects=[
  {ref:ref(9),value:dict({...entries(9),K:entries(9).K.slice(1)})},
  {ref:ref(10),value:dict({...entries(10),S:name('TH'),P:row,A:dict({O:name('Table'),ColSpan:2,Scope:name('Column')})})},
  {ref:ref(11),value:dict({...entries(11),K:[row,...entries(11).K]})},
  {ref:row,value:dict({Type:name('StructElem'),S:name('TR'),P:ref(11),K:[ref(10)]})},
];
const stream=ref(6),original=readPdfDocumentContentStreamAst(model,model.resolve(stream),{ref:stream});
const [heading,...body]=original.nodes;
assert.equal(heading.operands[0].value,'H1');
const op=(operator,...operands)=>({operator,operands});
const line=(x,y,x2,y2)=>[op('m',x,y),op('l',x2,y2),op('S')];
const program=[{...heading,operands:[name('TH'),heading.operands[1]]},...body,op('q'),op('w',.5),
  ...[130,170,220,284].flatMap(y=>line(37,y,265,y)),
  ...[37,265].flatMap(x=>line(x,130,x,284)),...line(152.5,130,152.5,220),op('Q')];
const changed=applyPdfDocumentAstMutation(base,{objects,contentStreams:[{ref:stream,ast:replacePdfContentStreamAstNodes(original,program)}]});
const output=compile(changed,{mode:'full'});
const cells=read(parse(output),{scope:'tables',page:1}).items;
assert.equal(cells.length,5);
assert.equal(cells[0].columnSpan,2);
assert.equal(cells.at(-1).text,'940 kg');
const outputName='pdf-core-design2-20261218-b1fe91-merged-harbor.pdf';
const path=join(out,outputName);
writeFileSync(path,output);
const reference=sample(outputName);
assert.equal(sha(output),sha(reference));
save('generated',{name:outputName,sha256:sha(output),original:sha(reference)});
