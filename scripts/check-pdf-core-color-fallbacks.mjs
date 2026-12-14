import {test} from 'node:test';
import assert from 'node:assert/strict';
import {createCanvas,Image} from '@napi-rs/canvas';
import {readFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {parse,read,save,sample,engine,sha,setup} from './pdf-core-runtime.mjs';
import {iccFixture,assertIccPixels} from './pdf-icc-intent-fixture.mjs';
const {renderPdfPageToCanvas:paint}=await import(pathToFileURL(join(resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree'),
  'node_modules/@mokrew/document/dist/canvas/pdfCanvasDevice.js')));
const {createPdfPreviewDocumentSourceFromAst:project}=await engine('pdfEngine');
const facilities={'mokrew.trait.environment.filesystem':{readFileSync},'mokrew.trait.environment.module':{createRequire}};
const environmentBonds={requireById:key=>facilities[key]};
const warnings=rows=>rows.filter(d=>d.code==='pdf-color.icc-fallback');
test('PDF-K-076 invalid, absent and mismatched ICC inputs bind to the individual AST drawing, screen and print',()=>setup(async ctx=>{
  const {id}=await ctx.open(iccFixture);
  const base=sample(iccFixture);
  const observations=[];
  for(const [reason,key,replace] of [
    ['invalid-header'],
    ['missing-profile','/Broken [/ICCBased 8','/Broken [/ICCBased 0'],
    ['invalid-components','8 0 obj\n<< /N 3','8 0 obj\n<< /N 2']
  ]) {
    const bytes=Buffer.from(base);
    if(key){
      assert.ok(bytes.includes(key)&&key.length===replace.length);
      bytes.write(replace,bytes.indexOf(key),'latin1');
    }
    const ast=parse(bytes);
    const rows=warnings(read(ast,{scope:'text',page:1},{environmentBonds}).contentDiagnostics);
    assert.equal(rows.length,1);
    const [event]=rows;
    assert.deepEqual([event.reason,event.alternate,event.objectNumber,event.target],[reason,'DeviceRGB',reason==='missing-profile'?0:8,'sRGB']);
    assert.equal(!!event.derivedFromOperands,reason==='missing-profile');
    assert.deepEqual(event.affected.map(v=>v.operatorIndex),[42]);
    assert.deepEqual(event.colorOperators.map(v=>v.operatorIndex),[39,40]);
    for(const v of [...event.colorOperators,...event.affected]){
      assert.equal(read(ast,{scope:'node',nodeId:v.nodeId}).node.operator,v.operator);
      assert.deepEqual(v.stream,[4,0]);
    }
    if(!key)assert.deepEqual(warnings((await ctx.query(id,'text',{page:1})).contentDiagnostics),rows);
    for(const usage of ['View','Print']) {
      const source=project(iccFixture,ast,{environmentBonds,layers:{usage}});
      const {pages:[page],renderResources}=await source.createPreviewSnapshot((_,id)=>id);
      assert.equal(page.colorTarget.space,'sRGB');
      assert.equal(page.colorTarget.usage,usage);
      assert.deepEqual(warnings(page.diagnostics),rows);
      for(const image of page.images){
        const {buffer,mimeType}=await source.readImageResourceBuffer(image.resourceId);
        image.imageUrl='data:'+mimeType+';base64,'+buffer.toString('base64');
      }
      const canvas=createCanvas(1,1);
      await paint({canvas,page,renderResources,scale:1,browserRuntime:{document:{createElement:()=>createCanvas(1,1)},window:{Image}}});
      assertIccPixels((x,y)=>[...canvas.getContext('2d').getImageData(x,y,1,1).data],reason+usage);
      observations.push({reason,usage,source:sha(bytes),pixels:sha(canvas.toBuffer('image/png')),rows});
    }
  }
  assert.equal(new Set(observations.map(r=>r.pixels)).size,1);
  save('fallbacks',observations);
}));
