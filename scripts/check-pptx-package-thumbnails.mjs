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
import { mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { after, test } from 'node:test';
import { unzipSync } from 'fflate';
import { installed } from './document-check.mjs';
import { sha256 as sha } from './pptx-external-agent-roundtrip.mjs';
import { decks, session } from './pptx-checks/support/deck.mjs';
import { archiveModes, editions, writeCopy } from './pptx-checks/support/native-edits.mjs';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';

assert.ok(process.argv[2], 'Pass the PPTX source catalog folder');
const records=JSON.parse(readFileSync(join(process.argv[2],'源包与编译.json'))).records;
const { read, output:directory, build }=decks('package-thumbnails');
const output=mkdtempSync(join(directory,'run-'));
const ids=['P001','P022','P052','P171'];
const originals=ids.map(id=>records.find(row=>row.id===id));
for(const {id,name,hash} of originals) {
  const bytes=read(name);
  assert.equal(sha(bytes),hash,id);
  writeFileSync(join(output,id+'.pptx'),bytes);
}
verifyParts('thumbnail-cases',[output,...ids],{schemas:false});
const { createPptxDocumentSession:open }=await session();
const { validatePptxSchema }=await installed('growth.document.pptx/dist/engine/pptxRuntime/presentation/packageInspection.js');
const { readOoxmlArchive }=await installed('document/dist/opc/opc/package.js');
const results=[];
const overview=d=>d.inspectPackage({section:'overview'}).rows[0].detail;
const slides=d=>d.ast().presentation.slides;
const cover=d=>d.preview({view:'pptx-agent-page',selector:{page:1,width:256}}).metadata.sha256;

for (const {tag,base,error} of JSON.parse(readFileSync(join(output,'plan.json')))) {
  test('PK-11 '+tag,async()=>{
    const path=join(output,tag+'.pptx');
    const before=readFileSync(path);
    const source=readOoxmlArchive(readFileSync(join(output,base+'.pptx')));
    const checks=[],saved=[];
    const report={tag,base,sha256:sha(before),checks,saved};
    for (const edition of editions) {
      const result=await validatePptxSchema(before,{edition,part:'_rels/.rels'},undefined,source);
      assert.deepEqual(result.issues.map(issue=>issue.code),error?[error]:[]);
      if (error) {
        assert.equal(result.issues[0].origin,'introduced');
        assert.equal(result.issues[0].sourcePart,'/');
        assert.ok(result.issues[0].relationshipId);
        assert.ok(result.issues[0].xpath);
      }
      checks.push({edition,issues:result.issues});
    }
    if (!error) {
      const data=unzipSync(before);
      const d=open(path,before);
      try {
        const packageLinks=Number(!['-orphan','-part-only'].some(suffix=>tag.endsWith(suffix)) && tag!=='P052');
        const partLinks=Number(['-root-part','-part-only'].some(suffix=>tag.endsWith(suffix)));
        const image=base==='P022'?'docProps/transfer-thumbnail.png':'docProps/thumbnail.jpeg';
        const mime=base==='P022'?'image/png':'image/jpeg';
        const inspect=(doc,replaced)=>{
          const info=overview(doc);
          assert.deepEqual([info.thumbnailCount,info.partThumbnailCount,info.thumbnailProblems],[packageLinks,partLinks,0]);
          assert.equal(info.thumbnail,packageLinks?image:'');
          assert.equal(info.thumbnailType,packageLinks?mime:'');
          assert.equal(info.thumbnailPolicy,packageLinks?'thumbnail-preserve':'thumbnail-no-create');
          assert.equal(info.thumbnailRefreshed,packageLinks?false:undefined);
          assert.equal(info.coverReplaced,packageLinks?replaced:undefined);
          const paths=doc.ast().presentation.package.specialParts.thumbnails;
          assert.deepEqual(paths,packageLinks||partLinks?[image]:[]);
          const rows=doc.inspectPackage({section:'relationships',query:'metadata/thumbnail'}).rows;
          assert.equal(rows.length,packageLinks+partLinks);
          assert.ok(rows.every(row=>row.detail.thumbnailType===mime && row.detail.thumbnailProblems===0));
          return info.thumbnailPolicy;
        };
        const initial=cover(d);
        const original=d.ast();
        const policy=inspect(d,false);
        const command={kind:'presentation.moveSlide',slideId:slides(d)[1].id,position:0};
        assert.ok(d.preflight(command).changed);
        assert.equal(d.ast(),original);
        assert.ok(d.apply(command).changed);
        const applied=d.ast();
        const changed=cover(d);
        assert.notEqual(initial,changed);
        inspect(d,true);
        assert.ok(d.undo());
        assert.equal(d.ast(),original);
        assert.equal(cover(d),initial);
        inspect(d,false);
        assert.ok(d.redo());
        assert.equal(d.ast(),applied);
        assert.equal(cover(d),changed);
        inspect(d,true);
        Object.assign(report,{packageLinks,partLinks,initial,changed,policy});
        for (const archiveMode of archiveModes) {
          const file=tag+'-'+archiveMode;
          const checks=[];
          for(const edition of editions) {
            const report=await d.validateSchema({purpose:'delivery',edition,archiveMode});
            assert.equal(report.origins.introduced,0,JSON.stringify(report.issues.slice(0,3)));
            assert.equal(report.origins.unclassified,0);
            checks.push({edition,origins:report.origins,sha256:report.sha256});
          }
          const location=join(output,file+'.pptx');
          const bytes=writeCopy(d,location,archiveMode);
          assert.ok(checks.every(item=>item.sha256===sha(bytes)));
          // A slide move changes the displayed cover. Existing preview bytes
          // and their package or slide relationships must stay in place.
          const parts=unzipSync(bytes);
          for(const key of Object.keys(data)) {
            if(key.endsWith('.rels') || (key.startsWith('docProps/') && key.includes('thumbnail')))
              assert.deepEqual(parts[key],data[key],key);
          }
          const reopened=open(location,bytes);
          try {
            assert.equal(cover(reopened),changed);
            assert.equal(slides(reopened)[0].id,command.slideId);
            assert.equal(inspect(reopened,false),policy);
            saved.push({file,archiveMode,cover:slides(reopened)[0].partPath,sha256:sha(bytes),checks});
          } finally { reopened.close(); }
        }
      } finally { d.close(); }
    }
    results.push(report);
  });
}

after(()=>{
  writeFileSync(join(output,'thumbnails.json'),JSON.stringify({build,results}));
  assert.equal(results.length,22);
  assert.equal(results.flatMap(row=>row.saved).length,20);
  for(const {name,hash} of originals) assert.equal(sha(read(name)),hash);
});
