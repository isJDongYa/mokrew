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
import { installed } from '../document-check.mjs';
import {writeFileSync} from 'node:fs';
import {join} from 'node:path';
import { out, save, compile, engine, parse, sample, sha } from './support/runtime.mjs';
import {fixture} from './support/commands.mjs';

const {applyPdfDocumentAstMutation:patch}=await engine('document/pdfDocumentAst');
const {pdfDict:d,pdfStream:stream,pdfRef:r,pdfName:n,maxPdfObjectNumber:max}=await installed('document/dist/pdf/syntax/pdfObjectValues.js');

const base=sample(fixture(44)),child=sample(fixture(50)),tree=parse(base),model=tree.model;
const ref=model.catalog.entries.Names.entries.EmbeddedFiles;
const parent=model.resolve(ref);
const pg=model.getPageTree().pages[0];
const objects=[];
let next=max(model)+1;
function add(value) {
  const ref=r(next++);
  objects.push({ref,value});
  return ref;
}
const name='folio-child.pdf';
const payload=add(stream(child,{Type:n('EmbeddedFile'),Subtype:n('application/pdf'),Params:d({Size:child.length})}));
const file=add(d({Type:n('Filespec'),F:name,UF:name,EF:d({F:payload,UF:payload})}));
const leaf=add(d({Limits:[name,name],Names:[name,file]}));
objects.push({ref,value:d({...parent.entries,Kids:[leaf,...parent.entries.Kids]})});
function annotation(x,label,extra={}){
  return add(d({Type:n('Annot'),Subtype:n('Link'),Rect:[x,35,x+104,55],Contents:label,P:pg.pageRef,Border:[0,0,1],
    A:d({S:n('GoToE'),D:[1,n('Fit')],T:d({R:n('C'),N:name}),...extra})}));
}
objects.push({ref:pg.pageRef,value:d({...pg.dict.entries,Annots:[
  ...model.resolve(pg.dict.entries.Annots),
  annotation(16,'Local child'),
  annotation(145,'Relative target',{F:'../folio-child.pdf'}),
  annotation(272,'Missing child',{T:d({R:n('C'),N:'../folio-child.pdf'})})
]})});
const bytes=compile(patch(tree,{objects}));
const outputName='pdf-core-design2-20261218-b635c4-gotoe.pdf';
const path=join(out,outputName);
writeFileSync(path,bytes);
const reference=sample(outputName);
assert.equal(sha(bytes),sha(reference));
save('generated',{name:outputName,sha256:sha(bytes),original:sha(reference)});
