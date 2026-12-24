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
import { environmentBonds, raster } from './support/raster.mjs';
import { engine, parse, sample, read, sha, save, out, fixtures, verifier } from './support/runtime.mjs';
import { packageFile } from '../document-check.mjs';
import { desktopOutputs } from './support/desktop-outputs.mjs';
import { fileURLToPath } from 'node:url';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import { fixture, standardFixture } from '../pdf-core-standard-input.mjs';

const {resolvePdfSystemFont:resolve}=await engine('font/pdfSystemFonts');
const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const {planPdfCompilation:plan}=await engine('document/pdfDocumentCompiler');
const cohort=JSON.parse(readFileSync(new URL('../pdf-core-baseline.json',import.meta.url)));
const editor=desktopOutputs('pdfCoreStandard');

test('PDF-K-223/230 exact glyph names in all eight bundled faces, including lowercase l',()=>{
  const faces=[];
  for(const name of ['Helvetica','Helvetica-Bold','Helvetica-Oblique','Helvetica-BoldOblique',
    'Times-Roman','Times-Bold','Times-Italic','Times-BoldItalic']){
    const f=resolve(name,environmentBonds,undefined,{base14:true});
    assert.equal(f.packaged,true);
    assert.equal(sha(readFileSync(f.path)),f.sha256);
    for(const c of 'abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ'){
      const gid=f.cffFont.glyphIndexForGlyphName(c);
      assert.ok(gid>0);
      assert.equal(gid,f.cffFont.glyphIndexForCodePoint(c.codePointAt(0)),name+' '+c);
    }
    faces.push({name,face:f.substituteName,sha256:f.sha256,lowerL:f.cffFont.glyphIndexForGlyphName('l')});
  }
  assert.equal(new Set(faces.map(f=>f.sha256)).size,8);
  assert.equal(faces[0].lowerL,73);
  save('faces',faces);
});

test('PDF-K-223/230 original files and minimal missing-resource sibling through AST and actual desktop output',async()=>{
  const tasks=[{name:fixture,fromText:'ill',toText:'lil'},...cohort.sampled.filter(t=>/^pdf-(67|84)-/.test(t.name))];
  assert.equal(tasks.length,3);
  const results=[];
  for(const {name,fromText,toText} of tasks){
    const bytes=sample(name);
    if(name===fixture)assert.deepEqual(bytes,standardFixture());
    else assert.equal(sha(bytes),cohort.cases.find(t=>t.name===name).sha256);
    const s=open(name,bytes,{environmentBonds}),a=s.ast();
    const rows=ast=>read(ast,{scope:'text',page:1,order:'drawing',glyphDetails:true},{environmentBonds}).items;
    const old=rows(a),target=old.find(t=>t.text===fromText);
    if(name===fixture)assert.deepEqual(old.map(t=>Math.round(t.width*1000)),[7326,31108,19332]);
    assert.equal(plan(a).strategy,'original');
    assert.deepEqual(Buffer.from(s.serialize()),bytes);
    const before=await raster(name,a,1,2);
    s.apply({operation:'replaceText',pageNumber:1,target:target.editTarget,text:toText});
    const b=s.ast(),p=plan(b);
    assert.notEqual(b,a);
    assert.equal(p.strategy,'incremental');
    const repair=!name.startsWith('pdf-84');
    assert.deepEqual(p.objects.map(o=>[o.key,o.reason]),[
      ...(repair?[['2 0','supply-inherited-empty-resources']]:[]),
      [name===fixture?'5 0':'4 0','content-operations']]);
    s.undo();
    assert.equal(s.ast(),a);
    assert.deepEqual(Buffer.from(s.serialize()),bytes);
    s.redo();
    const saved=Buffer.from(s.save());
    s.close();
    assert.deepEqual(saved.subarray(0,bytes.length),bytes);
    const desktop=readFileSync(join(editor,'checked-'+name));
    assert.deepEqual(desktop,saved);
    const reopened=parse(desktop,{environmentBonds});
    assert.deepEqual(rows(reopened).map(t=>t.text),old.map(t=>t.text===fromText?toText:t.text));
    const after=await raster(name,reopened,1,2);
    assert.notDeepEqual(before,after);
    for(const [label,data] of [['before.png',before],['after.png',after],['saved.pdf',saved]])
      writeFileSync(join(out,name+'.'+label),data);
    execFileSync(process.env.MOKREW_TEST_QPDF ?? packageFile('sand.process/qpdf/bin/qpdf'),['--check',join(out,name+'.saved.pdf')]);
    results.push({name,fromText,toText,source:sha(bytes),desktop:sha(desktop),native:sha(saved),plan:p.objects,repair});
  }
  save('reopened',results);
  execFileSync(verifier,
    [fileURLToPath(new URL('./support/bundled-faces.py',import.meta.url)),fixtures,out],{stdio:'inherit'});
});
