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
import {readFileSync, writeFileSync} from 'node:fs';
import {basename,join} from 'node:path';
import {unzipSync} from 'fflate';
import { sha256 as hash } from '../pptx-external-agent-roundtrip.mjs';
import { decks, session } from './support/deck.mjs';

const { read, build, output } = decks('preserved-features');
const { createPptxDocumentSession } = await session();
const evidence = { build, files: [] };
for(const [file,title,pattern] of [
  ['regressions/relationship-witnesses/pptx-relationships-apache-poi-SimpleMacro.pptm','This is a macro slideshow!!',/vbaProject|\.rels$/u],
  ['pptx-51-ole-embedded-linked-and-fallback.pptx','Static previews of embedded objects',/embeddings|ole-|\.rels$/u],
  ['pptx-63-legacy-vml-static-control.pptx','Legacy intake panel',/activeX|legacyIndicator|\.rels$/u],
]) {
  const bytes=read(file),original=unzipSync(bytes);
  const document=createPptxDocumentSession(file,bytes);
  const get=doc=>doc.ast().presentation.slides[0];
  const titleOf=doc=>get(doc).elements.find(s=>s.id==='2').text;
  function checkBindings(doc) {
    if(file.endsWith('pptm')) {
      assert.deepEqual(doc.ast().presentation.package.specialParts.macros,['ppt/vbaProject.bin']);
      assert.throws(()=>doc.saveAs('wrong.pptx'),/宏/u);
      assert.throws(()=>doc.readPreviewResource('ppt/vbaProject.bin'));
    } else if(file.startsWith('pptx-51')) {
      const objects=get(doc).elements.filter(s=>s.type==='embedded-object');
      assert.equal(objects.length,2);
      for(const s of objects) {
        const fallback=s.embeddedObject.fallback.resourceId;
        assert.deepEqual(doc.readPreviewResource(fallback).bytes,Buffer.from(original[fallback]));
      }
    } else {
      const {legacy}=get(doc);
      assert.equal(legacy.controls[0].persistence.partPath,'ppt/activeX/legacyIndicator1.xml');
      assert.equal(legacy.preview.length,1);
      assert.equal(legacy.preview[0].legacyVml,true);
    }
  }
  const updated='Reviewed '+title;
  assert.equal(titleOf(document),title);
  checkBindings(document);
  const change=document.apply({kind:'presentation.replaceText',slideId:get(document).id,search:title,replacement:updated,matchCase:true});
  assert(change.changed);assert.equal(titleOf(document),updated);
  assert(document.undo());assert.equal(titleOf(document),title);
  assert(document.redo());assert.equal(titleOf(document),updated);
  checkBindings(document);
  const report={file,original:hash(bytes),changedPart:get(document).partPath,outputs:[]};
  for(const archiveMode of ['full','incremental']) {
    const changed=document.serialize({archiveMode});
    const destination=join(output,archiveMode+'-'+basename(file));
    writeFileSync(destination,changed);
    const actual=readFileSync(destination),result=unzipSync(actual);
    const preserved=Object.keys(original).filter(name=>!name.endsWith('/'));
    assert.deepEqual(Object.keys(result).filter(name=>!name.endsWith('/')).sort(),[...preserved].sort());
    assert.deepEqual(preserved.filter(name=>!Buffer.from(original[name]).equals(result[name])),[report.changedPart]);
    const rebuilt=createPptxDocumentSession(destination,actual);
    try {
      checkBindings(rebuilt);assert.equal(titleOf(rebuilt),updated);
      assert.deepEqual(get(rebuilt).elements.filter(x=>x.type==='embedded-object'),get(document).elements.filter(x=>x.type==='embedded-object'));
      assert.deepEqual(get(rebuilt).legacy,get(document).legacy);
    } finally {rebuilt.close()}
    report.outputs.push({archiveMode,sha256:hash(actual),partHashes:Object.fromEntries(
      preserved.filter(name=>pattern.test(name)).map(name=>[name,hash(result[name])]))});
  }
  assert.equal(hash(read(file)),report.original);
  document.close();
  evidence.files.push(report);
}
writeFileSync(join(output,'preserved-features.json'),JSON.stringify(evidence,null,2)+'\n');
console.log('Verified X22 X23. Only the text slide changed in both archive modes for macro, OLE and legacy control copies.');
