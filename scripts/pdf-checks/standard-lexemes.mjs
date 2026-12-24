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
import {installed} from '../document-check.mjs';
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {execFileSync} from 'node:child_process';
import {engine, save, sha, sample, out, parse, read, compile} from './support/runtime.mjs';

const {applyPdfDocumentAstMutation: mutate} = await engine('document/pdfDocumentAst');
const file = 'pdf-36-lexical-objects-and-extensions.pdf';
const bytes = sample(file);
const input = bytes.toString('latin1');
const ref = (objectNumber, generationNumber = 0) => ({ kind:'ref', objectNumber, generationNumber });
const obj = (ast, id, gen = 0) => ast.model.resolve(ref(id, gen));
const fields = (ast, id = 8, gen = 0) => read(ast, {scope:'node',nodeId:'pdf:object:'+id+':'+gen,depth:4}).node.value.entries;
const tokens = (ast, n = '8:0') => ast.model.inspectObjectSyntax(n).tokens;
const strict = b => {
  const ast = parse(b, {strictPageTree:true, repairPageTree:false});
  assert.deepEqual(ast.source.crossReferenceRepairs, []);
  assert.deepEqual(ast.pageTreeRepairs, []);
  return ast;
};
const change = (ast, id, delta, gen=0) => mutate(ast, {objects:[{
  ref:ref(id,gen), value:{kind:'dict',entries:{...obj(ast,id,gen).entries,...delta}},
}]});

// Recompute the classic xref after varying one lexical boundary in fixture 36.
// Object, literal string and stream bytes outside the replacement are copied.
function variant(...changes) {
  let text = input;
  for (const [before, after] of changes) {
    assert.equal(text.split(before).length, 2, before);
    text = text.replace(before, () => after);
  }
  const xref = text.indexOf('xref\n0 11');
  assert.ok(xref > 0);
  let id = 0;
  const rebuilt = text.slice(xref).replace(/^(\d{10}) (\d{5}) n /gmu, (_, _offset, g) => {
    const start = text.indexOf(++id+' '+Number(g)+' obj');
    assert.ok(start > 0);
    return String(start).padStart(10,'0')+' '+g+' n ';
  }).replace(/startxref\n\d+/u,'startxref\n'+xref);
  assert.equal(id,10);
  return Buffer.from(text.slice(0,xref)+rebuilt,'latin1');
}

const echo = (label, data) => {
  const path = join(out,label+'.pdf');
  writeFileSync(path,data);
  return readFileSync(path);
};
const pixels = label => {
  const path = join(out,label);
  execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',
    ['-f','1','-r','88','-singlefile','-png',path+'.pdf',path], {stdio:['ignore','pipe','pipe']});
  const png = readFileSync(path+'.png');
  assert.ok(png.length>1000);
  return sha(png);
};

function roundtrip(id, source, verify, edit = a => change(a,8,{TestMarker:id})) {
  const original = strict(echo(id+'-original',source));
  const before = verify(original,source);
  const edited = edit(original);
  assert.ok(edited.revision > original.revision);
  assert.deepEqual(verify(original,source),before);
  assert.deepEqual(compile(original),source);
  const data = echo(id+'-saved',compile(edited));
  assert.ok(data.length>source.length && data.subarray(0,source.length).equals(source));
  const opened = strict(data);
  assert.equal(opened.model.xref.revisions.length,2);
  const after = verify(opened,data);
  if (id !== 'S01-006') assert.equal(fields(opened).TestMarker,id);
  const raster = pixels(id+'-original');
  assert.equal(pixels(id+'-saved'),raster);
  return {file,source:sha(source),saved:sha(data),version:opened.source.effectiveVersion,
    revision:edited.revision,updates:[...edited.pendingObjects.keys()],before,after,raster};
}

test('PDF-S01-004 only token boundaries follow the selected end-of-line sequence',()=>{
  const trace = {};
  for (const [key,eol] of Object.entries({CR:'\r', LF:'\n', CRLF:'\r\n'})) {
    const source=variant(['+00017 -.625 40.0 -3',['+00017','-.625','40.0','-3'].join(eol)],
      ['dictionary note begins here\r\n','dictionary note begins here'+eol]);
    trace[key]=roundtrip('S01-004-'+key,source,(a,b)=>{
      const {Numbers,Newlines}=fields(a);
      assert.deepEqual(Numbers,[17,-.625,40,-3]);
      assert.equal(Newlines,'first\nsecond\nthird');
      assert.equal(Buffer.compare(obj(a,9).data,Buffer.from('harbor\0streamÿ\r\nraw','latin1')),0);
      const array=tokens(a).find(t=>t.kind==='array');
      const raw=b.toString('latin1',array.span.startOffset,array.span.endOffset);
      if (a.model.xref.revisions.length===1) assert.ok(raw.includes('-.625'+eol+'40.0'));
      return {Numbers,Newlines,array,raw,opaque:sha(obj(a,9).data)};
    });
  }
  save('S01-004',trace);
});

test('PDF-S01-005 NUL whitespace and comments end at the next token but percent in stream is literal',()=>{
  const source=variant(['/Numbers [','/Numbers%ignore /Bogus 2 0 R\r\0['],['harbor\0stream','har%or\0stream']);
  const record=roundtrip('S01-005',source,(a,b)=>{
    const x=fields(a), stream=obj(a,9);
    assert.deepEqual(x.Numbers,[17,-.625,40,-3]);
    assert.equal(x.Bogus,undefined);
    assert.equal(x.Opaque.objectNumber,9);
    assert.equal(stream.data.toString('latin1'),'har%or\0streamÿ\r\nraw');
    const comment=tokens(a).filter(t=>t.kind==='comment').find(t=>b.toString('latin1',t.span.startOffset,t.span.endOffset).includes('Bogus'));
    if (a.model.xref.revisions.length===1) {
      assert.ok(comment);
      assert.equal(b[comment.span.endOffset+1],0);
    }
    return {comment,Numbers:x.Numbers,stream:stream.source.dataSpan,opaque:sha(stream.data)};
  });
  save('S01-005',record);
});

test('PDF-S01-006 escaped dictionary and content names resolve to the same font across recompilation',async()=>{
  const {parsePdfContentStreamAst}=await engine('content/pdfContentStream');
  const source=variant(['/Font << /F1','/Font << /F#20#231'],['BT /F1','BT /F#20#231'],['\n94\n','\n100\n']);
  const record=roundtrip('S01-006',source,(a,b)=>{
    const page=a.model.getPages()[0];
    const entries=fields(a,7,3).Font.entries;
    const font=page.resources.entries.Font.entries['F #1'];
    assert.deepEqual(font,ref(6));
    assert.deepEqual(font,entries['F #1']);
    assert.equal(a.model.resolve(font).entries.BaseFont.value,'Helvetica');
    const token=tokens(a,'7:3').find(t=>b.toString('latin1',t.span.startOffset,t.span.endOffset)==='/F#20#231');
    assert.ok(token);
    const content=parsePdfContentStreamAst(obj(a,4).data);
    const tf=content.nodes.find(node=>node.operator==='Tf');
    assert.equal(tf.operands[0].value,'F #1');
    return {font,token,resource:tf.operands[0],content:tf.span};
  },a=>change(a,7,{ProcSet:[{kind:'name',value:'PDF'},{kind:'name',value:'Text'}]},3));
  assert.equal(fields(strict(readFileSync(join(out,'S01-006-saved.pdf'))),7,3).ProcSet[1].value,'Text');
  save('S01-006',record);
});

test('PDF-S01-008 nested parentheses, octal bytes and escaped line continuations have exact spans',()=>{
  const raw='(one (nested) \\050octal\\051\\\r\nA\\\rB\\\nC)';
  const source=variant(['(one (nested) \\050octal\\051)',raw]);
  const record=roundtrip('S01-008',source,(a,b)=>{
    const value=fields(a)['Harbor Call#'];
    assert.equal(value,'one (nested) (octal)ABC');
    const token=tokens(a).find(t=>t.kind==='literal-string');
    const literal=b.toString('latin1',token.span.startOffset,token.span.endOffset);
    if (a.model.xref.revisions.length===1) assert.equal(literal,raw);
    return {value,token,literal};
  });
  const bad=variant(['(one (nested) \\050octal\\051)',raw.slice(0,-1)]);
  assert.throws(()=>strict(bad),e=>{
    record.missingClose={code:e.code,offset:e.offset,message:e.message};
    return /literal string/u.test(e.message) && Number.isInteger(e.offset);
  });
  save('S01-008',record);
});

test('PDF-S01-011 object identity includes generation and stale references resolve to null',()=>{
  const source=variant(['/Array [ true\0false\fnull /Pilot 7 3 R ]','/Array [ true\0false\fnull /Pilot 7 3 R 7 0 R 7 4 R ]']);
  const record=roundtrip('S01-011',source,a=>{
    const refs=fields(a).Array.slice(-3);
    assert.deepEqual(refs,[ref(7,3),ref(7),ref(7,4)]);
    const resolved=refs.map(r=>a.model.resolve(r)?.entries.Font.entries.F1 ?? null);
    assert.deepEqual(resolved,[ref(6),null,null]);
    assert.ok(!a.objectNodes.has('7 0') && !a.objectNodes.has('7 4'));
    return {refs,resolved,object:a.objectNodes.get('7 3').source.objectSpan};
  });
  save('S01-011',record);
});

test('PDF-S01-007 duplicate escaped keys retain locations and block lossy writes', async()=>{
  const {planPdfCompilation:plan}=await engine('document/pdfDocumentCompiler');
  const cases=[];
  for(const [owner, target, replacement, first, second] of [
    ['8 0','/First 9','/First 9 /Fi#72st 13','/First 9','/Fi#72st'],
    ['9 0','/Length 19','/Length 19 /Le#6Egth 19','/Length 19','/Le#6Egth'],
    ['trailer','/Size 11','/Size 11 /Siz#65 11','/Size 11','/Siz#65'],
  ]){
    const changed=variant([target,replacement]);
    const source=echo('S01-007-'+owner.replace(' ','-'),changed);
    const offsets={owner,firstOffset:source.indexOf(first),offset:source.indexOf(second),key:first.split(' ')[0].slice(1)};
    assert.throws(()=>parse(source,{strictSyntax:true}),error=>{
      assert.equal(error.code,'duplicate-key');
      assert.deepEqual(error.detail,offsets);
      return true;
    });
    const a=parse(source);
    const issue=a.diagnostics.find(issue=>issue.code==='pdf-dictionary.duplicate-key');
    assert.deepEqual(issue.detail,offsets);
    assert.deepEqual(compile(a),source);
    const changedAst=owner==='8 0' ? change(a,8,{Changed:true}) : owner==='9 0'
      ? mutate(a,{objects:[{ref:ref(9),value:{...obj(a,9),dict:{kind:'dict',entries:{...obj(a,9).dict.entries,Changed:true}}}}]})
      : change(a,8,{Changed:true});
    for (const mode of ['incremental','full']) {
      assert.ok(plan(changedAst,mode).blockers.some(b=>b.code==='duplicate-key'));
      assert.throws(()=>compile(changedAst,{mode}),{code:'duplicate-key'});
    }
    cases.push({issue,sha256:sha(source),preservedOriginal:true,blocked:['incremental','full']});
  }
  // Same key in two different dictionaries must not cause a conflict.
  const bytes=variant(['/First 9','/First 9 /Other << /Fi#72st 11 >> /__proto__ (normal name)']);
  const ok=parse(bytes,{strictSyntax:true});
  assert.ok(Object.hasOwn(obj(ok,8).entries.Ordered.entries,'__proto__'));
  assert.equal(obj(ok,8).entries.Ordered.entries.Other.entries.First,11);
  const saved=echo('S01-007-clean',compile(change(ok,8,{Changed:true})));
  const reopened=parse(saved,{strictSyntax:true});
  assert.equal(obj(reopened,8).entries.Ordered.entries.__proto__,'normal name');
  assert.equal(obj(reopened,8).entries.Ordered.entries.First,9);
  save('S01-007',{file,cases,clean:sha(saved)});
});
test('inline image dictionaries keep their own token boundaries',async()=>{
  const {parsePdfContentStreamAst,validatePdfContentStreamAst}=await engine('content/pdfContentStream');
  const nodes=parsePdfContentStreamAst('q BI /W 1 /H 1 /BPC 8 /CS /G ID a EI Q');
  assert.deepEqual(nodes.nodes.map(n=>n.operator),['q','BI','Q']);
  assert.ok(nodes.nodes[1].inlineImage);
  assert.deepEqual(validatePdfContentStreamAst(nodes),[]);
});
const pdfName=value=>({kind:'name',value});
const pdfDict=entries=>({kind:'dict',entries});
const {createPdfIncrementalUpdate:adversarial}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const {decodePdfTextString:decode,encodePdfTextStringHex:encode}=await installed('document/dist/pdf/syntax/pdfTextString.js');
const {inspectPdfReferenceCycles:cycles}=await installed('document/dist/pdf/document/pdfObjectGraph.js');
const {describePdfDate:date}=await engine('syntax/pdfDate');

test('PDF-S01-003 developer extensions retain independent levels, version and private entries',()=>{
  const a=strict(bytes),extensions=obj(a,1).entries.Extensions.entries;
  const extra=pdfDict({Type:pdfName('DeveloperExtensions'),BaseVersion:pdfName('1.7'),ExtensionLevel:7,XXUnknown:'payload'});
  const draft=change(a,1,{Extensions:pdfDict({...extensions,XXMK:extra})});
  const output=echo('S01-003-saved',compile(draft));
  const reopened=strict(output);
  const actual=obj(reopened,1).entries.Extensions.entries;
  assert.deepEqual(actual,{...extensions,XXMK:extra});
  const declared=reopened.source.extensions;
  const identity=declared.map(x=>[x.prefix,x.baseVersion,x.level]);
  assert.deepEqual(identity,[['ISO_','2.0',32004],['ISO_','2.0',24064],['HRBR','1.7',9],['XXMK','1.7',7]]);
  assert.equal(declared[1].revisionMatches,false);
  assert.equal(declared[3].support,'unimplemented');
  assert.equal(declared[3].versionMatches,true);
  const invalid=pdfDict({...extra.entries,BaseVersion:pdfName('3.0')});
  const wrong=echo('S01-003-future',compile(change(reopened,1,{Extensions:pdfDict({...actual,XXMK:invalid})})));
  const check=strict(wrong).source.extensions;
  assert.deepEqual(check.slice(0,-1),declared.slice(0,-1));
  assert.equal(check.at(-1).versionMatches,false);
  save('S01-003',{file,before:a.source.extensions,after:declared,check,object:reopened.objectNodes.get('1 0').source,
    revision:draft.revision,source:sha(bytes),saved:sha(output)});
});
test('PDF-S01-010 preserve numeric token kinds, reject exponents, serialize tiny reals as decimals',()=>{
  const data=variant(['+00017 -.625 40.0 -3','+00017 -.625 +40.0 -3']);
  const a=strict(echo('S01-010-original',data));
  const items=tokens(a).filter(n=>n.raw&&['+00017','-.625','+40.0','-3'].includes(n.raw));
  assert.deepEqual(items.map(n=>n.kind),['integer','real','real','integer']);
  assert.deepEqual(obj(a,8).entries.Numbers,[17,-.625,40,-3]);
  const numbers=[17,1e-8,-1.2e-9,40.01];
  const draft=change(a,8,{Numbers:numbers});
  const output=echo('S01-010-saved',compile(draft));
  const opened=strict(output);
  assert.deepEqual(obj(opened,8).entries.Numbers,numbers);
  assert.deepEqual(tokens(opened).filter(n=>['integer','real'].includes(n.kind)).slice(0,4).map(n=>n.raw),
    ['17','0.00000001','-0.0000000012','40.01']);
  const rejected=[];
  for(const raw of ['1.7e+1','17E0']){
    const invalid=echo('S01-010-invalid-'+raw,variant(['+00017',raw]));
    for(const strictSyntax of [false,true])assert.throws(()=>parse(invalid,{strictSyntax}),error=>{
      assert.match(error.message,/Scientific notation/u);
      rejected.push({strictSyntax,raw,message:error.message,offset:error.offset,source:sha(invalid)});return true;
    });
  }
  save('S01-010',{file,items,numbers,rejected,source:sha(data),saved:sha(output),revision:draft.revision,
    after:tokens(opened).filter(n=>['integer','real'].includes(n.kind)).slice(0,4),version:opened.source.effectiveVersion});
});
test('PDF-S01-013 switch encodings without interpreting a signature byte string',()=>{
  const data=variant(['/First 9','/First 9 /Signature << /Type /Sig /Contents <00FFFEFF00F09F00> >>']);
  const a=strict(echo('S01-013-original',data));
  const before=obj(a,8).entries;
  assert.equal(decode(before.DocEncoding),'Deck•€');
  assert.equal(decode(before.Unicode16),'港口 🚢');
  const binary=before.Ordered.entries.Signature.entries.Contents;
  assert.equal(Buffer.from(binary,'latin1').toString('hex'),'00fffeff00f09f00');
  const utf16=Buffer.from(encode('Deck•€'),'hex').toString('latin1');
  const draft=change(a,8,{DocEncoding:utf16,Unicode16:before.DocEncoding});
  const output=echo('S01-013-saved',compile(draft));
  const opened=strict(output);
  const after=obj(opened,8).entries;
  assert.equal(decode(after.DocEncoding),decode(before.DocEncoding));
  assert.equal(decode(after.Unicode16),'Deck•€');
  assert.equal(after.Ordered.entries.Signature.entries.Contents,binary);
  save('S01-013',{file,source:sha(data),saved:sha(output),revision:draft.revision,version:opened.source.effectiveVersion,
    before:[decode(before.DocEncoding),decode(before.Unicode16)],after:[decode(after.DocEncoding),decode(after.Unicode16)],
    binary:sha(Buffer.from(binary,'latin1')),object:opened.objectNodes.get('8 0').source});
});
test('PDF-S01-014 a UTF-8 title requires 2.0, a lower version needs a text conversion',()=>{
  const a=strict(bytes),text='港湾 🚢 𠮷';
  const utf8=Buffer.concat([Buffer.from([239,187,191]),Buffer.from(text,'utf8')]).toString('latin1');
  const draft=change(a,10,{Title:utf8});
  const output=echo('S01-014-saved',compile(draft));
  const opened=parse(output,{strictPageTree:true,strictFields:true});
  assert.equal(opened.source.effectiveVersion,'2.0');
  assert.equal(decode(obj(opened,10).entries.Title),text);
  const lower={...obj(opened,1).entries,Version:pdfName('1.7')};
  assert.throws(()=>change(opened,1,lower),{code:'pdf-field.version'});
  const malformed=echo('S01-014-version',adversarial(opened.model,{objects:[{ref:ref(1),value:pdfDict(lower)}]}));
  const warning=parse(malformed).diagnostics.find(d=>d.code==='pdf-field.version');
  assert.equal(warning.detail.owner.objectNumber,10);
  assert.deepEqual(warning.detail.path,['Title']);
  assert.throws(()=>parse(malformed,{strictFields:true}),{code:'pdf-field.version'});
  const converted=change(opened,10,{Title:Buffer.from(encode(text),'hex').toString('latin1')});
  const lowered=echo('S01-014-converted',compile(change(converted,1,lower)));
  const after=parse(lowered,{strictFields:true,strictPageTree:true});
  assert.equal(after.source.effectiveVersion,'1.7');
  assert.equal(decode(obj(after,10).entries.Title),text);
  save('S01-014',{file,text,warning,source:sha(bytes),saved:sha(output),converted:sha(lowered),revision:draft.revision,
    title:opened.objectNodes.get('10 0').source,version:after.source.effectiveVersion});
});
test('PDF-S01-015 date offset and month precision are independent',()=>{
  const file='pdf-43-harbor-xmp-and-output-intents.pdf';
  const data=sample(file),a=strict(data);
  const delta={CreationDate:"D:20240229225959-03'30'",ModDate:'D:202612'};
  const draft=change(a,13,delta);
  const output=echo('S01-015-saved',compile(draft));
  const opened=parse(output,{strictFields:true,strictPageTree:true});
  const info=obj(opened,13).entries;
  const creation=date(info.CreationDate),mod=date(info.ModDate);
  assert.equal(creation.offsetMinutes,-210);
  assert.equal(creation.epochMs,Date.UTC(2024,2,1,2,29,59));
  assert.deepEqual(mod,{state:'valid',precision:'month',display:'2026-12'});
  const bad={...info,ModDate:'D:202613'};
  assert.throws(()=>change(opened,13,bad),{code:'pdf-field.date'});
  const negative=echo('S01-015-invalid',adversarial(opened.model,{objects:[{ref:ref(13),value:pdfDict(bad)}]}));
  assert.throws(()=>parse(negative,{strictFields:true}),{code:'pdf-field.date'});
  const issue=parse(negative).diagnostics.find(d=>d.code==='pdf-field.date');
  assert.deepEqual(issue.detail.path,['ModDate']);
  save('S01-015',{file,delta,creation,mod,issue,revision:draft.revision,source:sha(data),saved:sha(output),
    version:opened.source.effectiveVersion,object:opened.objectNodes.get('13 0').source});
});
test('PDF-S01-018 cycle path distinguishes self references from repeated resources',()=>{
  const a=strict(bytes),resource=ref(7,3);
  const saved=echo('S01-018-saved',compile(change(a,7,{XXParent:resource,XXAlternate:ref(6)},3)));
  const opened=strict(saved);
  const list=cycles(opened.model.objectReferences);
  const issue=list.cycles.find(c=>c.closingPath.includes('XXParent'));
  assert.deepEqual(issue.objectRefs,['7:3','7:3']);
  assert.equal(list.truncated,false);
  const fixed=change(opened,7,{XXParent:ref(6)},3);
  const clean=echo('S01-018-shared',compile(fixed));
  const after=strict(clean);
  const shared=obj(after,7,3).entries;
  assert.equal(after.model.resolve(shared.XXParent),after.model.resolve(shared.XXAlternate));
  assert.ok(!cycles(after.model.objectReferences).cycles.some(c=>c.closingPath.includes('XXParent')));
  assert.ok(!after.model.objectReferences.unresolved.length);
  save('S01-018',{file,issue,revision:fixed.revision,source:sha(bytes),saved:sha(saved),shared:sha(clean),
    object:opened.objectNodes.get('7 3').source,version:after.source.effectiveVersion});
});
test('PDF-S01-017 adjacent label ranges sort by page number across two leaves',async()=>{
  const file='pdf-09-page-organization.pdf';
  const data=sample(file),a=strict(data);
  const {extractPdfPageLabels:labels}=await engine('document/pdfPageLabelStructure');
  const {collectPdfNumberTree:tree}=await engine('document/pdfCatalogResources');
  const pages=obj(a,2).entries;
  const blanks=Array.from({length:6},(_,i)=>({ref:ref(23+i),value:pdfDict({Type:pdfName('Page'),Parent:ref(2),
    MediaBox:[0,0,100,100],Resources:pdfDict({})})}));
  const old=obj(a,1).entries;
  const label=(P,St=1)=>pdfDict({P,S:pdfName('D'),St});
  const original=old.PageLabels.entries.Nums;
  const left={ref:ref(29),value:pdfDict({Nums:[...original,9,label('Z-')],Limits:[0,9]})};
  const right={ref:ref(30),value:pdfDict({Nums:[10,label('A-',4)],Limits:[10,10]})};
  const draft=mutate(a,{objects:[...blanks,left,right,
    {ref:ref(1),value:pdfDict({...old,PageLabels:pdfDict({Kids:[left.ref,right.ref]})})},
    {ref:ref(2),value:pdfDict({...pages,Count:12,Kids:[...pages.Kids,...blanks.map(o=>o.ref)]})}]});
  const output=echo('S01-017-saved',compile(draft));
  const opened=strict(output);
  const inspect=(ast,strict=true)=>tree(ast.model,ast.model.catalog.entries.PageLabels,{strict});
  const structure=inspect(opened);
  assert.deepEqual(structure.entries.map(e=>e.key),[0,2,3,9,10]);
  assert.deepEqual(structure.entries.slice(-2).map(e=>e.sourceNodeRef),['29:0','30:0']);
  const read=ast=>labels(ast.model).pageLabels.map(x=>x.label);
  assert.deepEqual(read(opened),read(draft));
  assert.deepEqual(read(opened).slice(-4),['CAL-13','Z-1','A-4','A-5']);
  const bad=pdfDict({Kids:[right.ref,left.ref]});
  const malformed=echo('S01-017-order',adversarial(opened.model,{objects:[{ref:ref(1),value:pdfDict({...old,PageLabels:bad})}]}));
  const parsed=strict(malformed);
  assert.throws(()=>inspect(parsed),{code:'pdf-number-tree.order'});
  const diagnostics=inspect(parsed,false).diagnostics;
  assert.deepEqual(diagnostics.map(d=>[d.ref,d.previous,d.key]),[['29:0',10,0]]);
  assert.deepEqual(read(parsed),read(opened));
  save('S01-017',{file,source:sha(data),saved:sha(output),revision:draft.revision,structure,labels:read(opened),diagnostics,
    version:opened.source.effectiveVersion,objects:['29 0','30 0'].map(k=>opened.objectNodes.get(k).source)});
});
