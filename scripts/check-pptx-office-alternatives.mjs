import assert from 'node:assert/strict';
import { Socket } from 'node:net';
import { unzipSync,zipSync } from 'fflate';
import { utf8,replace } from './pptx-native-drawing-data.mjs';
import { hash,evidence,shape,slide,bytes,cmd,apply,round,finish } from './pptx-drawing-roundtrip.mjs';

const source='regressions/relationship-witnesses/pptx-relationships-transitional-metadata.pptx';
const inspection='package/hall/inspection.xml';
const ownerRels='package/hall/_rels/inspection.xml.rels';
const appPart='ppt/webextensions/relationship-extension.xml';
const poster='ppt/media/relationship-webextension.png';
const pane='ppt/webextensions/relationship-taskpanes.xml';
const connections=Socket.prototype.connect,request=globalThis.fetch;
let attempts=0;
try {
  globalThis.fetch=Socket.prototype.connect=()=>{attempts++;throw Error('Unexpected external request')};
  for(const mode of ['keep','shared','last']) {
    let input;
    if(mode==='last'){
      const pkg=unzipSync(bytes(source));
      delete pkg[pane];delete pkg['ppt/webextensions/_rels/relationship-taskpanes.xml.rels'];
      replace(pkg,'_rels/.rels',/<(?:ns0:)?Relationship\s+[^>]*?Id="rWebTaskpanes"[^>]*\/>/u,'');
      replace(pkg,'[Content_Types].xml',/<(?:ns0:)?Override\s+[^>]*?relationship-taskpanes.xml[^>]*\/>/u,'');
      input=zipSync(pkg);
    }
    round(source,'offline-app-'+mode,'HX-19',input,doc=>{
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
    },(doc,data)=>{
      assert.equal(hash(doc.readPreviewResource(data.resource).bytes),data.raster);
      doc.preview({view:'pptx-agent-page',selector:{page:1,width:384}});
      if(mode==='keep')assert.deepEqual(shape(doc,'97').officeAddIn,data.info);
      else assert(!slide(doc).elements.some(element=>element.id==='97'));
      assert.equal(attempts,0);
    },(pkg,original)=>{
      const exists=mode!=='last';
      for(const path of [appPart,poster,'ppt/webextensions/_rels/relationship-extension.xml.rels']) {
        if(exists)assert.deepEqual(pkg[path],original[path]);else assert(!pkg[path],path);
      }
      assert.equal(utf8(pkg[inspection]).includes('we:webextensionref'),mode==='keep');
      assert.equal(utf8(pkg[ownerRels]).includes('rContentExtension'),mode==='keep');
      if(exists)for(const path of [pane,'ppt/webextensions/_rels/relationship-taskpanes.xml.rels'])
        assert.deepEqual(pkg[path],original[path]);
    },mode==='keep');
  }
} finally { globalThis.fetch=request;Socket.prototype.connect=connections }
evidence.networkCalls=attempts;
finish('office-alternatives');
