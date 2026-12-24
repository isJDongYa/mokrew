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
import {engine, fixtures as root, out as output, sha, parse, sample} from './support/runtime.mjs';
import {environmentBonds, paintPage} from './support/raster.mjs';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';

import {mkdirSync, readFileSync, readdirSync, writeFileSync} from 'node:fs';

import {basename, join, resolve} from 'node:path';
import {test} from 'node:test';

const fixtures=join(root,'arlington-official');
const { createPdf2DocumentSession }=await engine('editing/pdfDocumentSession');
const { countPdfSignatures }=await engine('editing/pdfSignatureEditingPolicy');
const options={environmentBonds};
const title='mokrew native metadata round-trip';
const sources=JSON.parse(readFileSync(join(fixtures,'sources.json'),'utf8'));
assert.ok(sources.length>0);
assert.deepEqual(readdirSync(fixtures).filter(name=>name.endsWith('.pdf')).sort(),
  sources.map(entry=>entry.file).sort());

async function echoRaster(path,ast,pageNumber) {
  const {canvas,page}=await paintPage(path,ast,pageNumber,1);
  assert.equal(page.pageNumber,pageNumber);
  assert.ok(page.width>0 && page.height>0 && canvas.width>1 && canvas.height>1);
  return {png:canvas.toBuffer('image/png'),drawOperations:page.renderOps.length};
}

function popplerRaster(path,pageNumber) {
  return execFileSync('pdftoppm',['-cropbox','-r','36','-f',String(pageNumber),'-l',String(pageNumber),'-singlefile','-png',path],
    {maxBuffer:8*1024*1024});
}

for (const {file:filename,sha256} of sources) {
  test(filename,async()=>{
    const source=join(fixtures,filename);
    const bytes=sample(join('arlington-official',filename));
    assert.equal(sha(bytes),sha256);
    const current=parse(bytes);
    const original=current.model;
    const folder=join(output,basename(filename,'.pdf'));
    mkdirSync(folder,{recursive:true});
    const pages=original.getPages().length;
    assert.ok(pages>0);
    const evidence={source,sourceSha256:sha(bytes),pages,renderedPages:[]};
    const signed=Boolean(countPdfSignatures(original));
    let saved, native, next;
    if (signed) {
      assert.throws(()=>createPdf2DocumentSession(filename,bytes,options),{code:'PDF_SIGNED_EDITING_BLOCKED'});
      evidence.nativeOperation='signed-read-only';
    } else {
      const session=createPdf2DocumentSession(filename,bytes,options);
      assert.equal(session.apply({kind:'pdf.setMetadata',values:{Title:title}}).changed,true);
      native=session.serialize();
      assert.notEqual(sha(native),evidence.sourceSha256);
      saved=join(folder,'native-reopened.pdf');
      writeFileSync(saved,native);
      next=parse(readFileSync(saved));
      const reopened=next.model;
      assert.equal(reopened.resolve(reopened.trailer.entries.Info).entries.Title,title);
      assert.deepEqual(reopened.getPages().map(page=>page.pageRef),original.getPages().map(page=>page.pageRef));
      evidence.nativeOperation='AST-save-and-reopen';
      evidence.nativeSha256=sha(native);
    }
    for (let index=1;index<=pages;index++) {
      const front=await echoRaster(source,current,index);
      const independent=popplerRaster(source,index);
      writeFileSync(join(folder,'echo-'+index+'.png'),front.png);
      writeFileSync(join(folder,'poppler-'+index+'.png'),independent);
      if (saved) {
        const again=await echoRaster(saved,next,index);
        assert.deepEqual(again.png,front.png,'mokrew native save preserves the page paint');
        assert.deepEqual(popplerRaster(saved,index),independent,'independent PDF reader preserves the page paint');
      }
      evidence.renderedPages.push({number:index,drawOperations:front.drawOperations,echoPngSha256:sha(front.png),popplerPngSha256:sha(independent)});
    }
    assert.deepEqual(readFileSync(source),bytes);
    writeFileSync(join(folder,'evidence.json'),JSON.stringify(evidence,null,2)+'\n');
  });
}
