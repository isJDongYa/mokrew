import assert from 'node:assert/strict';
import {existsSync,writeFileSync,readFileSync,mkdirSync} from 'node:fs';
import {join} from 'node:path';
import {out,sha,compile,save} from './pdf-core-runtime.mjs';
import {strict,ref,dict,entries,obj,apply} from './pdf-standard-session.mjs';

const fixtures=process.argv[2],folder=join(out,'corrected');
mkdirSync(folder,{recursive:true});
const manifest={};
for(const file of ['F050','F177','F189']) {
  const input=readFileSync(join(process.argv[4],file+'.pdf')),d=strict(input);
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
  const filename='pdf-std-'+file.toLowerCase()+'-'+hash.slice(0,14)+'.pdf',path=join(fixtures,filename);
  if(!existsSync(path))writeFileSync(path,bytes,{flag:'wx'});
  assert.deepEqual(readFileSync(path),bytes);
  const target=join(folder,file+'.pdf');
  writeFileSync(target,bytes);
  const a=strict(readFileSync(target));
  assert.equal(a.source.effectiveVersion,d.source.effectiveVersion);
  assert.deepEqual(a.diagnostics,[]);
  if(file==='F177')assert.deepEqual(a.model.resolve(a.model.catalog.entries.Threads),cat.Threads);
  if(file==='F189')assert.deepEqual(entries(a,15)['AAPL:Keywords'],entries(d,15)['AAPL:Keywords']);
  manifest[file]={file:filename,original:sha(input),sha:hash,change,diagnostics:d.diagnostics,version:a.source.effectiveVersion,
    objects:objects.map(x=>x.ref),revision:revised.revision};
}
save('corrections',manifest);
