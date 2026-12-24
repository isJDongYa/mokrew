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
import { setup, sample, save, sha, out, parse, read, verifier, engine } from './support/runtime.mjs';
import { installed, packageFile } from '../document-check.mjs';
import test from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
const file='pdf-09-page-organization.pdf';
const {pdfComparisonPlan,alignPdfPages,comparePdfNodes}=await installed('growth.document.pdf/dist/compare-ast.js');
const ids=pairs=>pairs.map(row=>[row.left?.page??0,row.right?.page??0,row.changes]);
test('PDF-K-207 comparison freezes saved and active ASTs, pairs inserts and moves, locates changes without committing',()=>setup(async({open,send,query,project})=>{
  const {id,path}=await open(file);
  const status=()=>send('document.status',{id});
  const edit=async edit=>send('document.pdfEdit',{id,revision:(await status()).revision,edit});
  const undo=()=>send('document.command',{id,direction:'undo'});
  const plan={view:'compare-pdf',referenceId:id,pdfSource:'saved',referencePdfSource:'active',align:true};
  const report={};
  async function check(label,pairIndex,extra={}) {
    const before=await status();
    const r=await send('document.preview',{id,...plan,...extra,pairIndex});
    const {alignment,changedPixels,changes}=r.content;
    const pair=alignment.pair;
    assert.deepEqual(r.pdfOutput.pages,pair.left?[pair.left.page]:[]);
    assert.deepEqual(r.pdfOutput.reference.pages,pair.right?[pair.right.page]:[]);
    for(const side of ['left','right']){
      for(const item of alignment.pairs){
        if(!item[side])continue;
        assert.ok(item[side].handle.nodeId.startsWith('pdf:page:'));
        assert.ok(item[side].handle.documentId);
        assert.ok(Number.isInteger(item[side].handle.revision));
      }
    }
    assert.deepEqual(await status(),before);
    assert.deepEqual(readFileSync(path),sample(file));
    report[label]={alignment,changedPixels,changes,pdfOutput:r.pdfOutput};
    save('alignment',report);
    return report[label];
  }
  await edit({operation:'insertBlankPage',position:3,width:390,height:610});
  const insertion=await check('insert',2);
  assert.deepEqual(ids(insertion.alignment.pairs),[[1,1,[]],[2,2,[]],[0,3,['inserted']],[3,4,[]],[4,5,[]],[5,6,[]],[6,7,[]]]);
  assert.equal((await check('next',3)).changedPixels,0);
  const reverse=await check('delete',2,{pdfSource:'active',referencePdfSource:'saved'});
  assert.deepEqual(reverse.alignment.pair.changes,['deleted']);
  await undo();
  await edit({operation:'movePage',pageNumber:1,position:4});
  const moved=await check('move',3);
  assert.deepEqual(moved.alignment.pairs.filter(p=>p.changes.length).map(p=>p.changes),[['moved']]);
  assert.equal(moved.changedPixels,0);
  await undo();
  const line=(await query(id,'text',{page:1})).items.find(r=>r.text==='Foreword');
  await edit({operation:'replaceText',pageNumber:1,target:line.editTarget,text:'Preface'});
  const edited=await check('edited',0);
  assert.ok(edited.changedPixels>0);
  assert.ok(edited.alignment.pair.changes.includes('text'));
  assert.match(JSON.stringify(edited.changes),/Preface/);
  const [op]=edited.alignment.pair.textNodes;
  assert.equal(op.before,line.astSelection.nodeId);
  const locator={...edited.alignment.pair.right.handle,nodeId:op.after};
  const located=await query(id,'node',{handle:locator});
  assert.equal(located.node.nodeId,op.after);
  await undo();
  await edit({operation:'addShapeAnnotation',pageNumber:1,shapeType:'Square',geometry:[24,36,90,100]});
  const annotated=await check('objects',0);
  assert.ok(annotated.changedPixels>0);
  assert.deepEqual(annotated.alignment.pair.changes,['objects']);
  assert.ok(annotated.alignment.pair.objectNodes.some(o=>o.after));
  await undo();
  const recompressed=join(project,'recompressed.pdf');
  execFileSync(process.env.MOKREW_TEST_QPDF ?? packageFile('sand.process/qpdf/bin/qpdf'),['--stream-data=uncompress','--object-streams=disable',path,recompressed]);
  const other=await send('document.open',{path:recompressed,editor:true});
  const another=await send('document.status',{id:other.id});
  const repacked=await check('reencoded',0,{referenceId:other.id});
  assert.equal(repacked.changedPixels,0);
  assert.deepEqual(repacked.alignment.pair.changes,['reencoded']);
  assert.deepEqual(await send('document.status',{id:other.id}),another);
  assert.equal((await status()).dirty,false);
}));

test('PDF-K-207 different local fallback fonts change real pixels without a source edit',async()=>{
  const name='pdf-36-lexical-objects-and-extensions.pdf';
  const bytes=sample(name);
  const { resolvePdfSystemFont } = await engine('font/pdfSystemFonts');
  const font = process.env.MOKREW_TEST_PDF_LOCAL_FONT ?? resolvePdfSystemFont('Times New Roman',environmentBonds)?.path;
  assert.ok(font, 'Set MOKREW_TEST_PDF_LOCAL_FONT to a contrasting TrueType face');
  const alternate={requireById:key=>key==='mokrew.trait.environment.process'?{environment:()=>({
    ECHO_PDF_SYSTEM_FONT_PATHS:'substitute:Helvetica='+font})}:environmentBonds.requireById(key)};
  const pages=[];
  for(const bonds of [environmentBonds,alternate]){
    const ast=parse(bytes,{environmentBonds:bonds});
    const options={environmentBonds:bonds};
    const id=read(ast,{scope:'text',page:1,fontDiagnostics:true},options).items[0].fontDiagnostics;
    const image=await raster(name,ast,1,2,bonds);
    const plan=await pdfComparisonPlan(ast,options,new AbortController().signal);
    writeFileSync(join(out,'font-'+pages.length+'.png'),image);
    pages.push({id:id.sha256,source:sha(bytes),image:sha(image),plan});
  }
  assert.notEqual(pages[0].image,pages[1].image);
  assert.notEqual(pages[0].id,pages[1].id);
  const [pair]=alignPdfPages(pages[0].plan,pages[1].plan);
  const pixels=Number(execFileSync(verifier,['-c',`from PIL import Image,ImageChops
import sys
a,b=[Image.open(s).convert("RGBA") for s in sys.argv[1:]]
print(sum(v!=(0,0,0,0) for v in ImageChops.difference(a,b).get_flattened_data()))`,join(out,'font-0.png'),join(out,'font-1.png')]));
  assert.ok(pixels>0);
  const diff=comparePdfNodes(pair,pixels);
  save('render-environment',{name,pages,pixels,diff});
  assert.deepEqual(diff.changes,['render-environment']);
});
