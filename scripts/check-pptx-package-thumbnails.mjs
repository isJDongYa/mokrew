import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { join,resolve } from 'node:path';
import { readFileSync,writeFileSync } from 'node:fs';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const load=path=>import(pathToFileURL(join(tree,'node_modules/@mokrew',path)));
const runtime='growth.document.pptx/dist/engine/pptxRuntime/';
const {createPptxDocumentSession}=await load(runtime+'session.js');
const {validatePptxSchema}=await load(runtime+'presentation/packageInspection.js');
const {readOoxmlArchive}=await load('document/dist/opc/opc/package.js');
const output=resolve(process.argv[2]);
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const editions=['ecma-2016','iso-2026'];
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
      const d=createPptxDocumentSession(path,before);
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
      const changed=cover(d);
      assert.notEqual(initial,changed);
      inspect(d,true);
      assert.ok(d.undo());
      assert.equal(cover(d),initial);
      inspect(d,false);
      assert.ok(d.redo());
      assert.equal(cover(d),changed);
      inspect(d,true);
      Object.assign(report,{packageLinks,partLinks,initial,changed,policy});
      for(const archiveMode of ['incremental','full']) {
        const file=tag+'-'+archiveMode;
        const checks=[];
        for(const edition of editions) {
          const report=await d.validateSchema({purpose:'delivery',edition,archiveMode});
          assert.equal(report.origins.introduced,0,JSON.stringify(report.issues.slice(0,3)));
          assert.equal(report.origins.unclassified,0);
          checks.push({edition,origins:report.origins,sha256:report.sha256});
        }
        const bytes=d.serialize({archiveMode});
        const location=join(output,file+'.pptx');
        writeFileSync(location,bytes);
        assert.ok(checks.every(item=>item.sha256===sha(bytes)));
        const reopened=createPptxDocumentSession(location,readFileSync(location));
        try {
          assert.equal(cover(reopened),changed);
          assert.equal(slides(reopened)[0].id,command.slideId);
          assert.equal(inspect(reopened,false),policy);
          saved.push({file,archiveMode,cover:slides(reopened)[0].partPath,sha256:sha(bytes),checks});
        } finally { reopened.close(); }
      }
      d.close();
    }
    writeFileSync(join(output,tag+'.json'),JSON.stringify(report));
  });
}
