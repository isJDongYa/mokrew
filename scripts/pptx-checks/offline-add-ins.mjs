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
import { Socket } from 'node:net';
import { test } from 'node:test';
import { utf8, replace } from '../pptx-native-drawing-data.mjs';
import { sha256 as hash } from '../pptx-external-agent-roundtrip.mjs';
import { apply, cmd, drawingCopies, shape, slide } from './support/drawing-copies.mjs';

const { evidence, exercise, finish }=drawingCopies('offline-add-ins');
const source='regressions/relationship-witnesses/pptx-relationships-transitional-metadata.pptx';
const inspection='package/hall/inspection.xml';
const ownerRels='package/hall/_rels/inspection.xml.rels';
const appPart='ppt/webextensions/relationship-extension.xml';
const poster='ppt/media/relationship-webextension.png';
const pane='ppt/webextensions/relationship-taskpanes.xml';
test('HX-19 offline add-in ownership and snapshots survive native saves without network access',()=>{
  const connections=Socket.prototype.connect,request=globalThis.fetch;
  let attempts=0;
  try {
    globalThis.fetch=Socket.prototype.connect=()=>{attempts++;throw Error('Unexpected external request')};
    for(const mode of ['keep','shared','last']) {
      const amend=mode!=='last'?undefined:pkg=>{
        delete pkg[pane];delete pkg['ppt/webextensions/_rels/relationship-taskpanes.xml.rels'];
        replace(pkg,'_rels/.rels',/<(?:ns0:)?Relationship\s+[^>]*?Id="rWebTaskpanes"[^>]*\/>/u,'');
        replace(pkg,'[Content_Types].xml',/<(?:ns0:)?Override\s+[^>]*?relationship-taskpanes.xml[^>]*\/>/u,'');
      };
      exercise({
        file:source,name:'offline-app-'+mode,code:'HX-19',amend,onlySlide:mode==='keep',
        prepare(doc) {
          const info=shape(doc,'97').officeAddIn;
          assert.equal(info.status,'preserved');assert.equal(info.execution,'disabled');assert.equal(info.referenceId,'RelationshipFixture');
          assert.equal(info.version,'1.0');assert.equal(info.storeType,'Filesystem');assert.equal(info.snapshotRelationshipId,'rWebPoster');
          assert.equal(info.references.length,mode==='last'?1:2);assert(!JSON.stringify(info).includes('./none'));
          const original=shape(doc,'97'),raster=hash(doc.readPreviewResource(original.resourceId).bytes);
          const change=mode==='keep'?cmd('setShapeAltText','97',{description:'Preserve offline'}):cmd('deleteShape','97');
          const next=()=>mode==='keep'?assert.deepEqual(shape(doc,'97').officeAddIn,info):
            assert(!slide(doc).elements.some(element=>element.id==='97'));
          apply(doc,change,()=>assert.deepEqual(shape(doc,'97').officeAddIn,info),next);
          return {info,raster,resource:original.resourceId};
        },
        verify(doc,data) {
          assert.equal(hash(doc.readPreviewResource(data.resource).bytes),data.raster);
          const preview=doc.preview({view:'pptx-agent-page',selector:{page:1,width:384}});
          assert.equal(hash(preview.bytes),preview.metadata.sha256);
          if(mode==='keep')assert.deepEqual(shape(doc,'97').officeAddIn,data.info);
          else assert(!slide(doc).elements.some(element=>element.id==='97'));
          assert.equal(attempts,0);
        },
        check(pkg,original) {
          const exists=mode!=='last';
          for(const path of [appPart,poster,'ppt/webextensions/_rels/relationship-extension.xml.rels']) {
            if(exists)assert.deepEqual(pkg[path],original[path]);else assert(!pkg[path],path);
          }
          assert.equal(utf8(pkg[inspection]).includes('we:webextensionref'),mode==='keep');
          assert.equal(utf8(pkg[ownerRels]).includes('rContentExtension'),mode==='keep');
          if(exists)for(const path of [pane,'ppt/webextensions/_rels/relationship-taskpanes.xml.rels'])
            assert.deepEqual(pkg[path],original[path]);
        },
      });
    }
  } finally { globalThis.fetch=request;Socket.prototype.connect=connections }
  evidence.networkCalls=attempts;
  assert.equal(attempts,0);
  assert.equal(evidence.files.length,3);
  finish();
});
