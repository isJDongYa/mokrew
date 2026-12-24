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
import { raster, environmentBonds } from './support/raster.mjs';
import { read, parse, sample, sha, out, save, fixtures, verifier } from './support/runtime.mjs';
import { packageFile } from '../document-check.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { join } from 'node:path';
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

const cohort=JSON.parse(readFileSync(new URL('../pdf-core-baseline.json',import.meta.url)));
const inspect=phase=>execFileSync(verifier,[
  fileURLToPath(new URL('./support/hidden-ink.py',import.meta.url)),fixtures,out,phase,packageFile('growth.document.pdf/assets/standard-fonts')],{stdio:'inherit'});

test('PDF-K-223 explain each channel outlier using hidden-text controls without changing the original metric',async()=>{
  const index=[];
  for(const spec of cohort.sampled){
    const bytes=sample(spec.name);
    const digest=sha(bytes);
    assert.equal(digest,cohort.cases.find(f=>f.name===spec.name).sha256);
    const marked=parse(bytes,{environmentBonds});
    const items=read(marked,{scope:'text',page:1,order:'drawing',glyphDetails:true,fontDiagnostics:true},{environmentBonds}).items;
    const code=spec.name.slice(4,6);
    const runs=items.map(r=>{
      assert.equal(r.glyphOutlineStatus,'rendered');
      assert.equal(r.renderingMode,0);
      return {font:r.fontName,fontFile:r.fontDiagnostics.sha256,face:r.fontDiagnostics.matched,size:r.fontSize,
        glyphs:r.glyphs.map(g=>[r.text.slice(g.start,g.end),...g.baseline]),address:r.astSelection.nodeId};
    });
    index.push({code,name:spec.name,digest,runs});
    writeFileSync(join(out,code+'-original.png'),await raster(spec.name,marked,1,cohort.pixelPolicy.scale));
  }
  save('index',index);
  inspect('controls');
  for(const {code,name} of index){
    const doc=parse(readFileSync(join(out,code+'-hidden.pdf')),{environmentBonds});
    const items=read(doc,{scope:'text',page:1},{environmentBonds}).items;
    assert.ok(items.every(i=>i.glyphOutlineStatus==='not-painted'));
    writeFileSync(join(out,code+'-hidden.png'),await raster(name,doc,1,cohort.pixelPolicy.scale));
  }
  inspect('compare');
  const checks=JSON.parse(readFileSync(join(out,'causes.json')));
  assert.equal(checks.length,8);
  assert.equal(checks.reduce((n,r)=>n+r.glyphs,0),684);
  for(const r of checks){
    assert.equal(r.unexplained,0);
    assert.ok(r.maxBaselineError<.02);
  }
  console.log('Measured glyph origins and differences in original files',checks.map(r=>[r.code,r.glyphs,r.maxBaselineError,r.fontPixels,r.imagePixels,r.unexplained]));
});
