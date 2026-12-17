import assert from 'node:assert/strict';
import test from 'node:test';
import {readFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {release,arch,platform} from 'node:os';
import {createRequire} from 'node:module';
import {sample,sha,parse,read,save} from './pdf-core-runtime.mjs';
import {raster} from './pdf-core-raster.mjs';

const require=createRequire(import.meta.url);
const desktop=resolve(process.env.MOKREW_PDF_DESKTOP_RESULTS);
const cli=resolve(process.env.MOKREW_PDF_NATIVE_RESULTS);
const build=readFileSync(resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','tree-lock.sha256'),'utf8').trim();
const environment={platform:platform(),arch:arch(),release:release(),locale:Intl.DateTimeFormat().resolvedOptions().locale,
  node:process.version,electron:require('electron/package.json').version,canvas:require('@napi-rs/canvas/package.json').version};
const results=[];
for(const [kind,fixture,nativeCase,nativeFile,electronCase,electronFile,expected] of [
  ['field','pdf-core-mokrew-k155-cid-widgets-20261214-8caf.pdf','core-fields','cid-filled.pdf','pdfCoreFields','cid-desktop.pdf','中e\u0301'],
  ['table','pdf-core-mokrew-k113-ledger-20261214-d2c1.pdf','core-tables','replaced.pdf','pdfCoreTables','table-desktop.pdf','123456789012'],
]) {
  test('PDF-K-220 compare saved AST results between Electron and Node for '+kind,async()=>{
    const data=(dir,name,file)=>readFileSync(join(dir,name,file));
    const record=JSON.parse(data(cli,nativeCase,'run.json'));
    assert.equal(record.build,build);
    assert.equal(record.code,0);
    assert.equal(data(desktop,electronCase,'build.sha256').toString().trim(),build);
    assert.equal(data(desktop,electronCase,'exit-status.txt').toString().trim(),electronCase+' 0');
    const source=sample(fixture),original=parse(source);
    const a=data(cli,nativeCase,nativeFile),b=data(desktop,electronCase,electronFile);
    const summary=ast=>kind==='field'?read(ast,{scope:'fields'}).items.find(f=>f.name==='contact.city').value:
      read(ast,{scope:'tables',page:1,tableColumn:3}).items[1].text;
    const before=summary(original);
    assert.notEqual(before,expected);
    const witnesses=[];
    for(const bytes of [a,b]){
      const tree=parse(bytes);
      assert.equal(summary(tree),expected);
      assert.equal(tree.pages.length,original.pages.length);
      assert.equal(tree.model.objectReferences.unresolved.length,0);
      assert.ok(bytes.subarray(0,source.length).equals(source));
      const pixels=[];
      for (let page=1;page<=tree.pages.length;page++) pixels.push(sha(await raster(fixture,tree,page,1)));
      witnesses.push({digest:sha(bytes),value:summary(tree),pages:tree.pages.length,
        revisions:tree.model.xref.revisions.length,pixels});
    }
    assert.deepEqual(witnesses[0],witnesses[1]);
    assert.deepEqual(a,b);
    results.push({kind,fixture,source:sha(source),before,nativeCase,nativeFile,electronCase,electronFile,witnesses});
    save('comparison',{environment,build,results,comparisonRenderer:'Node Canvas, 72 dpi both saved outputs',
      desktop,native:cli,unverified:['Windows','Linux','independent native display backends']});
  });
}
