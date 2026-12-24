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
import {witness} from './support/standard-sources.mjs';
import assert from 'node:assert/strict';
import {writeFileSync, readFileSync, mkdirSync} from 'node:fs';
import {join} from 'node:path';
import {out, sha, compile, save} from './support/runtime.mjs';
import {strict, ref, dict, entries, obj, apply} from './support/standard-session.mjs';

const folder=join(out,'corrected');
mkdirSync(folder,{recursive:true});
const manifest={};
for(const file of ['F050','F177','F189']) {
  const input=witness(file),d=strict(input);
  const root=d.model.trailer.entries.Root,cat=entries(d,root);
  const objects=[];
  let change;
  if (file==='F050') {
    assert.equal(cat.Version.value,d.source.headerVersion);
    const {Version,...values}=cat;
    change='Remove a redundant catalog Version to isolate the header in version tests';
    objects.push(obj(root,dict(values)));
  } else {
    const code=file==='F177'?'pdf-field.reference-form':'pdf-field.type';
    assert.equal(d.diagnostics[0].code,code);
    if(file==='F177') {
      const i=d.model.trailer.entries.Size;
      change='Indirect representation of the unchanged Threads array';
      objects.push(obj(root,dict({...cat,Threads:ref(i)})),obj(i,cat.Threads));
    } else {
      const info=d.model.trailer.entries.Info,fields=entries(d,info);
      assert.equal(entries(d,fields.Keywords).Type.value,'Font');
      const {Keywords,...values}=fields;
      change='Remove the invalid font reference in Keywords, preserve AAPL:Keywords';
      objects.push(obj(info,dict(values)));
    }
  }
  const revised=apply(d,{objects}),bytes=compile(revised),hash=sha(bytes);
  const filename='pdf-std-'+file.toLowerCase()+'-'+hash.slice(0,14)+'.pdf';
  const target=join(folder,filename);
  writeFileSync(target,bytes);
  assert.deepEqual(readFileSync(target),bytes);
  const a=strict(readFileSync(target));
  assert.equal(a.source.effectiveVersion,d.source.effectiveVersion);
  assert.deepEqual(a.diagnostics,[]);
  if(file==='F177')assert.deepEqual(a.model.resolve(a.model.catalog.entries.Threads),cat.Threads);
  if(file==='F189')assert.deepEqual(entries(a,15)['AAPL:Keywords'],entries(d,15)['AAPL:Keywords']);
  manifest[file]={file:filename,original:sha(input),sha:hash,change,diagnostics:d.diagnostics,version:a.source.effectiveVersion,
    objects:objects.map(x=>x.ref),revision:revised.revision};
}
save('corrections',manifest);
