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
import { execFileSync, spawn } from 'node:child_process';
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { pathToFileURL } from 'node:url';
import { buildId, installed, packageFile } from '../document-check.mjs';
import { engine, parse, sha as hash } from './support/runtime.mjs';
import { canvas as drawingCanvas } from './support/raster.mjs';
import { checkModelViews } from './support/model-file.mjs';
import { buildModel } from './support/model-window.mjs';

const { createPdf2DocumentSession } = await engine('editing/pdfDocumentSession');
const { readPdfInitialModelSource, snapshotPdfSpecialAnnotation } = await engine('document/pdfSpecialAnnotationStructure');
const { renderPdfInitialModelView } = await engine('model3d/pdfModelPreview');
const { createCanvas, DOMMatrix, Image } = drawingCanvas;
const drawing = { context: async () => ({ createCanvas, DOMMatrix, Image }) };
const poppler = process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm';
const { create } = await installed('growth.document.pdf/dist/format.js');

await checkModelViews(buildModel(), 4, check);

async function check(source, bytes, manifest, output) {
  const qpdf = process.env.MOKREW_TEST_QPDF ?? packageFile('sand.process/qpdf/bin/qpdf');
  const chrome = process.env.MOKREW_CHROME ?? '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome';
  const driver = create(drawing, { existsSync, readFileSync }, { spawn });

  function summary(file) {
      execFileSync(qpdf,['--check',file]);
      const model=parse(readFileSync(file)).model;
      assert.equal(model.header.version,'2.0');
      const page=model.getPages()[0];
      const ref=model.resolve(page.dict.entries.Annots)[0];
      const annotationId=`annot:${ref.objectNumber}:${ref.generationNumber}`;
      const details=snapshotPdfSpecialAnnotation(model,ref,'RichMedia',page);
      assert.equal(details.controls.style,'Windowed');
      assert.deepEqual(details.controls.window,{width:{default:300,min:220,max:360},height:{default:210,min:180,max:270},
          position:{horizontal:'Near',vertical:'Far',x:27,y:21}});
      const asset=details.assets[0];
      assert.equal(asset.format,'STEP');
      const initial=readPdfInitialModelSource(model,annotationId,asset.ref);
      assert.equal(hash(initial.bytes),manifest.assetSha256);
      assert.deepEqual(initial.bytes,readFileSync(join(output,'input','maintenance-rail.stp')));
      return {annotationId,details,initial};
  }

  async function state(file,id,expectedTitle) {
      const graph=summary(file);
      await driver.open({id,name:manifest.filename,bytes:readFileSync(file),history:[],cursor:0,cleanCursor:0});
      const snapshot=await driver.project(id,{page:1});
      const annotation=snapshot.annotationIndex[0];
      assert.equal(annotation.id,graph.annotationId);
      assert.deepEqual(annotation.specialized.controls,graph.details.controls);
      const assetRef=graph.details.assets[0].ref;
      const model=await driver.project(id,{view:'model-preview',annotationId:annotation.id,assetRef});
      assert.equal(model.name,expectedTitle);
      assert.equal(model.initialCamera,'document');
      assert.equal(model.projection,'O');
      assert.equal(graph.initial.view.renderingMode,'Wireframe');
      assert.equal(model.renderedPrimitives,9);
      const direct=await renderPdfInitialModelView(graph.initial,drawing,new AbortController().signal);
      assert.equal(direct.image,model.image);
      writeFileSync(join(output,id+'-model.png'),Buffer.from(model.image,'base64'));
      const poster=execFileSync(poppler,['-r','72','-singlefile','-png',file]);
      writeFileSync(join(output,id+'-poster.png'),poster);
      return {model,annotation,settings:graph.details.controls.window,poster:hash(poster)};
  }

  function browser(label,annotation,model) {
      const url = file => pathToFileURL(packageFile(file)).href;
      const catalog = url('growth.document.pdf/dist/ui/office-pdf-catalog.js');
      const theme = url('growth.web/assets/workbench.css');
      const panels = url('growth.web/assets/panels.css');
      const entry = readFileSync(packageFile('growth.web/assets/index.html'), 'utf8');
      const { imports } = JSON.parse(entry.match(/<script type="importmap">([\s\S]*?)<\/script>/u)[1]);
      for (const [key, path] of Object.entries(imports)) {
        assert.ok(path.startsWith('/_pkg/'), path);
        imports[key] = url(path.slice('/_pkg/'.length));
      }
      const html=join(output,label+'-ui.html');
      writeFileSync(html,`<!doctype html><meta charset="utf-8"><title>mokrew 3D placement proof</title>
  <script type="importmap">${JSON.stringify({ imports })}</script>
  <link rel="stylesheet" href="${theme}">
  <link rel="stylesheet" href="${panels}">
  <script type="module">
  import {showPdfSpecialAnnotations} from ${JSON.stringify(catalog)};
  const witness=${JSON.stringify({annotation,model}).replace(/</gu,'\\u003c')};
  const must=(value,message)=>{if(!value) throw new Error(message);};
  async function run() {
    showPdfSpecialAnnotations({language:'en-US'},[witness.annotation],undefined,undefined,async()=>witness.model);
    const dialog=document.querySelector('dialog[open]');
    must(dialog && !dialog.querySelector('[data-pdf-media-window]'),'No model window before activation');
    dialog.querySelector('button[data-pdf-model-format=STEP]').click();
    await Promise.resolve();
    const windowed=dialog.querySelector('[data-pdf-media-window]'), surface=windowed?.querySelector('[data-pdf-media-surface]');
    const picture=surface?.querySelector('img[data-pdf-model-format=STEP]');
    must(picture && !dialog.querySelector('fieldset img'),'STEP geometry should be in its requested window');
    await picture.decode();
    const rect=surface.getBoundingClientRect();
    must(rect.width===400 && rect.height===280 && rect.left===49 && innerHeight-rect.bottom===41,'Declared dimensions or alignment differ: '+JSON.stringify(rect));
    const canvas=document.createElement('canvas'); canvas.width=picture.naturalWidth; canvas.height=picture.naturalHeight;
    const context=canvas.getContext('2d');
    context.drawImage(picture,0,0);
    const rgba=context.getImageData(0,0,canvas.width,canvas.height).data;
    let ink=0;
    for (let offset=0;offset<rgba.length;offset+=4) if (rgba[offset]<50 && rgba[offset+1]>60 && rgba[offset+2]>100) ink++;
    must(ink>1000,'STEP edge raster is empty');
    must(picture.alt.includes(witness.model.name),'Unexpected active 3D view');
    windowed.querySelector('button[aria-label=Close]').click();
    must(dialog.open && !dialog.querySelector('[data-pdf-media-window]'),'Closing 3D window should preserve the inspector');
    dialog.querySelector('button[data-pdf-model-format=STEP]').click();
    await Promise.resolve();
    must(dialog.querySelectorAll('[data-pdf-media-window]').length===1,'Reopening should produce one model window');
    document.body.dataset.result='passed';
    document.body.dataset.ink=String(ink);
    document.body.dataset.bounds=JSON.stringify([rect.left,rect.width,rect.height,innerHeight-rect.bottom]);
  }
  run().catch(error=>{document.body.dataset.result='failed';document.body.dataset.error=String(error);});
  </script><body></body>
  `);
      const profile = mkdtempSync(join(tmpdir(), 'mokrew-model-'));
      const args=['--headless','--disable-gpu','--allow-file-access-from-files','--no-first-run','--no-default-browser-check',
          '--window-size=1320,950','--user-data-dir='+profile,'--virtual-time-budget=2500','--dump-dom',
          pathToFileURL(html).href];
      let content;
      try {
        content = execFileSync(chrome, args, { encoding: 'utf8', timeout: 45000, maxBuffer: 4*1024*1024, stdio: ['ignore','pipe','pipe'] });
      } finally {
        rmSync(profile, { recursive: true, force: true, maxRetries: 3 });
      }
      const outcome=content.match(/<body[^>]+>/u)?.[0]??'Browser did not report a result';
      assert.ok(/data-result="passed"/u.test(outcome),outcome);
      return {ink:Number(/data-ink="(\d+)"/u.exec(content)[1]),placement:[49,400,280,41]};
  }

  try {
      const first=await state(source,'original','Top inspection');
      const before=browser('before',first.annotation,first.model);
      const next=first.annotation.specialized.views[1];
      const session=createPdf2DocumentSession(source,bytes);
      const command={kind:'pdf.setRichMediaInitialView',annotationId:first.annotation.id,pageNumber:1,viewRef:next.ref};
      assert.equal(session.apply(command).changed,true);
      assert.equal(session.undo(),true);
      assert.equal(session.redo(),true);
      const saved=Buffer.from(session.save());
      session.close();
      const reopened=join(output,'native-window-reopened.pdf');
      writeFileSync(reopened,saved);
      const after=await state(reopened,'reopened','Oblique mounting view');
      assert.notEqual(hash(first.model.image),hash(after.model.image));
      assert.equal(after.poster,first.poster);
      assert.deepEqual(after.settings,first.settings);
      const replay=browser('after',after.annotation,after.model);
      assert.deepEqual(replay.placement,before.placement);
      assert.deepEqual(readFileSync(source),bytes);
      const treeLock = buildId();
      writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock,files:1,verified:1,unverified:0},
          results:[{status:'verified',source,sourceSha256:hash(bytes),reopened,reopenedSha256:hash(saved),
              version:'2.0',pages:1,renderers:['native','chromium','poppler'],sourceRender:{...before,view:first.model.name,poster:first.poster},
              reopenedRender:{...replay,view:after.model.name,poster:after.poster}}]},null,2)+'\n');
      console.log('Verified Windowed STEP geometry in Chromium and a native change of initial view after reopen.');
  } finally {
      await driver.release();
  }
}
