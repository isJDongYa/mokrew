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
import { installed, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'vml-anchors');
import {assertVmlTitleDiagnostic,validateQualifiedVmlTitle} from '../docx-vml-image-title.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures=checkFiles.fixtures;
const output=checkFiles.output;
const { RunningTree }=await installed('tree/dist/startup.js');
const filename='docx-82-vml-anchor-survey.docx';
const oldTemplate='file:///C:/Archive/Observations%20Register.dot';
const amendment='The archival survey positions were retained during review.';
const documentPart='word/document.xml';
const sourceShape=/<w:pict>[\s\S]*?<\/w:pict>/u;
const sourceMargin=/<w:pgMar\b[^>]*\/>/u;

test('DOCX-P186 P187 P188 P193 retain VML placement, wraps, signed measurement lexicals and old template attributes', async () => {
  const base=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-docx-82-')));
  const source=join(fixtures,filename);
  const path=join(base,filename);
  copyFileSync(source,path);
  await validateQualifiedVmlTitle(readFileSync(source));
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(base,'default');
  const runtime=new RunningTree(join(base,'state'));
  try {
    const workspace=await runtime.dispatch('workspace.add',{ path:base,name:'VML archives' });
    const scope={ workspace:workspace.id,homeWorkspace:workspace.id };
    const call=(action,args)=>runtime.dispatch(action,{ ...scope,...args });
    const preview=async (id,view)=>(await call('document.preview',{ id,view })).content;
    const check=async id=>{
      const { word }=await preview(id);
      const { pageLayout,settings }=word;
      assert.deepEqual([pageLayout.width,pageLayout.height],[612,792]);
      assert.deepEqual(pageLayout.margins,{ top:18/25.4*72,right:72,bottom:-6,left:72 });
      assert.deepEqual([pageLayout.gutter,pageLayout.headerDistance,pageLayout.footerDistance],[36,12,12]);
      const drawings=word.blocks.filter(block=>block.compatibilityMode==='vml');
      assert.deepEqual(drawings.map(item=>[item.drawingId,item.anchor.wrap]),
        [['square-marker','square'],['through-photo','through'],['tight-marker','tight'],['top-band','top-bottom'],['behind-marker','none']]);
      const [square,photo,tight,band,back]=drawings.map(item=>item.anchor);
      assert.deepEqual(square.horizontal,{ relativeFrom:'margin',offset:48 });
      assert.deepEqual(square.vertical,{ relativeFrom:'page',offset:84 });
      assert.deepEqual([square.locked,square.side],[true,'right']);
      assert.deepEqual(square.distances,{ left:6,top:4,right:0,bottom:0 });
      assert.deepEqual(photo.horizontal,{ relativeFrom:'page',percent:55 });
      assert.deepEqual(photo.polygon,{ points:[{x:0,y:0},{x:21600,y:0},{x:18000,y:21600},{x:0,y:21600}],edited:true });
      assert.equal(drawings[1].resourceId,'word/media/historical-sluice.png');
      assert.deepEqual(tight.horizontal,{ relativeFrom:'page',align:'center' });
      assert.equal(tight.side,'largest');
      assert.deepEqual(band.horizontal,{ relativeFrom:'margin',align:'right' });
      assert.deepEqual([back.relativeHeight,back.behindText],[-42,true]);
      assert.deepEqual(settings.template,{ id:'rLegacyTemplate',
        type:'http://schemas.openxmlformats.org/officeDocument/2006/relationships/attachedTemplate',
        target:oldTemplate,targetMode:'External' });
      assert.equal(settings.flags.linkStyles,true);
      assertVmlTitleDiagnostic(await preview(id,'word-schema-validation'),
        '/w:document/w:body/w:p[2]/w:r[2]/w:pict/v:shape/v:imagedata');
      return word;
    };
    const id=(await call('document.open',{ path })).id;
    await check(id);
    await call('document.mode',{ id,edit:true });
    await call('document.command',{ id,command:{ kind:'word.insertParagraph',text:amendment } });
    await call('document.save',{ id });
    const before=unzipSync(readFileSync(source)), after=unzipSync(readFileSync(path));
    assert.deepEqual(Object.keys(after).sort(),Object.keys(before).sort());
    assert.deepEqual(Object.keys(before).filter(key=>!Buffer.from(before[key]).equals(Buffer.from(after[key]))),[documentPart]);
    const revision=Buffer.from(after[documentPart]).toString(), original=Buffer.from(before[documentPart]).toString();
    for (const marker of [sourceShape,sourceMargin]) assert.equal(revision.match(marker)[0],original.match(marker)[0]);
    await call('document.discard',{ id });
    const reopened=(await call('document.open',{ path })).id;
    const saved=await check(reopened);
    assert.ok(saved.blocks.some(block=>block.text===amendment));
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,'docx-82-native-reopened.docx'));
  } finally {
    await runtime.close();
    rmSync(base,{recursive:true,force:true});
  }
});
