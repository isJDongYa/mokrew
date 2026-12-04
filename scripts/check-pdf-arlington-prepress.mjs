import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { inflateSync } from 'node:zlib';
import { test } from 'node:test';
import { createCanvas, DOMMatrix, Image, loadImage } from '@napi-rs/canvas';
import UTIF from 'utif';

const input=resolve(process.argv[2]??'dist/test-results/pdf-arlington-prepress/input');
const output=resolve(process.argv[3]??'dist/test-results/pdf-arlington-prepress/native');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const native=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=(base,file)=>import(pathToFileURL(join(base,file)).href);
const {parsePdfDocumentModel}=await load(native,'document/pdfDocumentModel.js');
const {createPdf2DocumentSession}=await load(native,'editing/pdfDocumentSession.js');
const {createPdfPreviewDocumentSource,readPdfDocumentBuffer}=await load(native,'pdfEngine.js');
const {renderPdfPageToCanvas}=await load(join(tree,'node_modules/@mokrew/document/dist/canvas'),'pdfCanvasDevice.js');
const {replacePdfImageUrls}=await load(join(tree,'node_modules/@mokrew/document/dist/canvas'),'images.js');
const qpdf=process.env.MOKREW_QPDF??join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const environmentBonds={requireById:id=>({
  'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
  'mokrew.trait.environment.module':{createRequire},
}[id])};
const options={environmentBonds};
const browserRuntime={window:{Image,DOMException,DOMMatrix},document:{createElement:()=>createCanvas(1,1)}};
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const sample=(canvas,x,y)=>[...canvas.getContext('2d').getImageData(x,canvas.height-y,1,1).data].slice(0,3);
const close=(actual,expected,tolerance=8)=>actual.every((v,i)=>Math.abs(v-expected[i])<=tolerance);
const recordList=JSON.parse(readFileSync(join(input,'prepress-source.json'),'utf8')).records;
const pixels=[
  [20,120,200],[227,104,37],[31,156,109],[166,46,104],
];
const entries=(model,value)=>model.resolve(value).entries;
const pageResources=model=>model.getPages()[0].resources.entries;
const firstModelPage=(file,data,layers)=>readPdfDocumentBuffer(file,data,{...options,layers});
const graphImage=(model,id)=>model.resolve(entries(model,pageResources(model).XObject)[id]);

async function echo(file,bytes,layers) {
  const source=createPdfPreviewDocumentSource(file,bytes,options);
  const snapshot=await source.createPreviewSnapshot((_,id)=>'echo-resource:'+id,{pageLimit:1,layers});
  const page=await replacePdfImageUrls(snapshot.pages[0],async id=>{
    const resource=await source.readImageResourceBuffer(id);
    return 'data:'+resource.mimeType+';base64,'+Buffer.from(resource.buffer).toString('base64');
  });
  const canvas=createCanvas(1,1);
  await renderPdfPageToCanvas({canvas,page,scale:1,renderResources:snapshot.renderResources,browserRuntime});
  return {canvas,png:canvas.toBuffer('image/png')};
}
async function poppler(file) {
  const png=execFileSync('pdftoppm',['-r','72','-f','1','-l','1','-singlefile','-png',file]);
  const image=await loadImage(png);
  const canvas=createCanvas(image.width,image.height);
  canvas.getContext('2d').drawImage(image,0,0);
  return {canvas,png};
}
function checkPixels(canvas,probes,tolerance=8) {
  for(const [x,y,expected] of probes){
    const actual=sample(canvas,x,y);
    assert.ok(close(actual,expected,tolerance),JSON.stringify({x,y,actual,expected,tolerance}));
  }
}
function checkCompanion(record,filename) {
  const bytes=readFileSync(join(input,filename));
  assert.equal(filename,record.companion.filename);
  assert.equal(sha(bytes),record.companion.sha256);
  const tiff=UTIF.decode(bytes)[0];
  UTIF.decodeImage(bytes,tiff);
  assert.deepEqual([tiff.width,tiff.height,tiff.t282[0],tiff.t283[0]],[240,160,300,300]);
  const image=UTIF.toRGBA8(tiff);
  for(const [index,[x,y]] of [[10,10],[230,10],[10,150],[230,150]].entries()){
    const offset=(y*tiff.width+x)*4;
    assert.deepEqual([...image.subarray(offset,offset+4)],pixels[index].concat(255));
  }
}
const renderedProxy=canvas=>checkPixels(canvas,[[100,141,pixels[0]],[260,141,pixels[1]],[100,88,pixels[2]],[260,88,pixels[3]]]);
const checks={
  'pdf-opi13-image-proxy-v13.pdf':{
    paint:renderedProxy,
    graph(model,snapshot,record){
      const image=graphImage(model,'Proxy');
      const info=image.dict.entries.OPI.entries['1.3'].entries;
      assert.equal(image.dict.entries.Subtype.value,'Image');
      assert.deepEqual(info.CropRect,[0,0,240,160]);
      assert.deepEqual(info.Position,[42,67,42,174,338,174,338,67]);
      assert.deepEqual(info.ImageType,[3,8]);
      assert.equal(info.Version,1.3);
      checkCompanion(record,info.F);
      assert.equal(snapshot.pages[0].images.length,1);
    },
  },
  'pdf-opi20-form-proxy-v13.pdf':{
    paint:renderedProxy,
    graph(model,snapshot,record){
      const form=graphImage(model,'Proxy');
      const info=form.dict.entries.OPI.entries['2.0'].entries;
      assert.equal(form.dict.entries.Subtype.value,'Form');
      assert.equal(info.Version,2);
      assert.deepEqual(info.IncludedImageDimensions,[24,16]);
      assert.deepEqual(info.CropRect,[0,0,240,160]);
      assert.equal(info.Inks.value,'full_color');
      checkCompanion(record,info.F.entries.F);
      assert.equal(snapshot.pages[0].images.length,1);
    },
  },
  'pdf-type3-latin-descriptor-v15.pdf':{
    paint:canvas=>checkPixels(canvas,[[79,145,[33,115,181]],[120,114,[33,115,181]],[119,143,[255,255,255]],[153,143,[33,115,181]]]),
    graph(model,snapshot){
      const font=entries(model,entries(model,pageResources(model).Font).Letterpress);
      const specification=entries(model,font.FontDescriptor);
      assert.equal(font.Subtype.value,'Type3');
      assert.equal(specification.FontName.value,font.Name.value);
      assert.deepEqual([specification.FontWeight,specification.StemV,specification.StemH],[700,135,110]);
      assert.equal(model.resolve(font.CharProcs.entries.H).data.toString().split('\n')[0],'750 0 0 0 650 730 d1');
      assert.ok(snapshot.pages[0].text.includes('\nH\n'),snapshot.pages[0].text);
    },
  },
  'pdf-trap-network-approval-v16.pdf':{
    layers:{usage:'Print'},
    paint:canvas=>checkPixels(canvas,[[180,110,[31,156,171]],[227,110,[59,28,69]],[271,110,[230,117,41]]]),
    graph(model,snapshot){
      const page=model.getPages()[0];
      const annotation=entries(model,page.dict.entries.Annots.at(-1));
      const form=model.resolve(annotation.AP.entries.N.entries[annotation.AS.value]);
      assert.equal(annotation.Subtype.value,'TrapNet');
      assert.equal(annotation.F,68);
      assert.equal(annotation.LastModified,page.dict.entries.LastModified);
      assert.equal(form.dict.entries.PCM.value,'DeviceRGB');
      assert.equal(form.dict.entries.DL,inflateSync(form.data).length);
      const parsed=snapshot.pages[0].annotations.find(a=>a.subtype==='TrapNet');
      assert.equal(parsed?.specialized.processColorModel,'DeviceRGB');
      assert.equal(parsed?.specialized.styles,'Neutral overlap along the carton colour boundary');
    },
  },
  'pdf-mask-colors-and-filter-v17.pdf':{
    paint:canvas=>checkPixels(canvas,[
      [80,133,[18,150,117]],[179,133,[235,235,235]],[80,82,[235,235,235]],
      [301,127,[181,199,232]],[395,127,[73,126,225]],
    ],12),
    graph(model,snapshot){
      const {dict:stencil,data}=graphImage(model,'Stencil');
      const image=graphImage(model,'Soft');
      const soft=model.resolve(image.dict.entries.SMask);
      assert.deepEqual([...inflateSync(data)],[15,15,255,255]);
      assert.equal(stencil.entries.ImageMask,true);
      assert.equal(stencil.entries.DL,4);
      assert.equal(soft.dict.entries.ImageMask,false);
      assert.equal(soft.dict.entries.Intent.value,'RelativeColorimetric');
      assert.equal(soft.dict.entries.Name.value,'AlphaWitness');
      assert.deepEqual([...inflateSync(soft.data)],[64,192,64,192]);
      assert.ok(snapshot.pages[0].renderOps.some(op=>op.type==='drawImageMask'));
      assert.ok(snapshot.pages[0].renderOps.some(op=>op.type==='drawImage'));
    },
  },
  'pdf-calibrated-and-sampled-colors-v15.pdf':{
    paint(canvas){
      const swatch=sample(canvas,113,110);
      const [left,mid,right]=[277,340,419].map(x=>sample(canvas,x,111));
      assert.ok(swatch[1]>swatch[0]+60&&swatch[1]>swatch[2]+40&&swatch[1]>160,
        JSON.stringify({swatch,left,mid,right}));
      assert.ok(left[2]>left[0]+115&&right[0]>right[2]+80&&mid[1]>mid[2]+15,
        JSON.stringify({swatch,left,mid,right}));
    },
    graph(model,snapshot){
      const rgb=entries(model,pageResources(model).ColorSpace).DefaultRGB;
      assert.equal(rgb[0].value,'CalRGB');
      assert.deepEqual(rgb[1].entries.BlackPoint,[.012,.013,.014]);
      const form=graphImage(model,'Plot');
      const shading=entries(model,form.dict.entries.Resources.entries.Shading.entries.Ramp);
      const sampled=model.resolve(shading.Function);
      assert.equal(sampled.dict.entries.FunctionType,0);
      assert.equal(sampled.dict.entries.Order,1);
      assert.equal(sampled.dict.entries.DL,12);
      assert.deepEqual([...inflateSync(sampled.data)],[24,148,215,31,180,165,220,130,51,180,42,64]);
      assert.ok(snapshot.pages[0].renderOps.some(op=>op.type==='paintShading'));
    },
  },
  'pdf-image-matte-comparison-v17.pdf':{
    paint(canvas,renderer){
      const background=[235,235,235];
      for(const [row,y] of [178,135,92,49].entries()) {
        const original=[66,113,160,208].map(x=>sample(canvas,x,y));
        const preblended=[290,337,384,432].map(x=>sample(canvas,x,y));
        assert.ok(close(original[0],background,5),JSON.stringify({renderer,row,original}));
        assert.ok(!close(original[2],background,25)&&!close(original[1],original[3],22),
          JSON.stringify({renderer,row,original}));
        // Poppler 26.11 processes the direct reference in all four spaces, and its RGB and CMYK matte variants.
        // Compare mokrew's ICC and Indexed matte variants with the independent direct references below.
        if(renderer==='echo' || row<2) {
          for(const [index,probe] of original.entries()) {
            assert.ok(close(probe,preblended[index],7),JSON.stringify({renderer,row,index,probe,actual:preblended[index]}));
          }
        }
      }
    },
    compare(echoCanvas,popplerCanvas){
      for(const y of [178,92,49]) {
        for(const x of [66,113,160,208]) {
          const expected=sample(popplerCanvas,x,y);
          const actual=sample(echoCanvas,x+224,y);
          assert.ok(close(actual,expected,5),JSON.stringify({x,y,actual,expected}));
        }
      }
    },
    graph(model,snapshot){
      const spaces=['DeviceRGB','DeviceCMYK','ICCBased','Indexed'];
      const channels={DeviceRGB:3,DeviceCMYK:4,ICCBased:3,Indexed:1};
      assert.equal(snapshot.pages[0].images.length,8);
      for(const [row,label] of spaces.entries()) {
        for(const [column,blended] of [false,true].entries()) {
          const image=graphImage(model,`Matte${row}${column}`);
          const {ColorSpace,SMask}=image.dict.entries;
          const mask=model.resolve(SMask);
          const keys=mask.dict.entries;
          const size=[image.dict.entries.Width,image.dict.entries.Height];
          assert.deepEqual([keys.Width,keys.Height],size);
          assert.equal((Array.isArray(ColorSpace) ? ColorSpace[0]:ColorSpace).value,label);
          assert.equal(keys.BitsPerComponent,8);
          assert.deepEqual(keys.Decode,label==='DeviceCMYK' ? [1,0] : undefined);
          assert.equal(keys.Matte?.length,blended ? channels[label] : undefined);
        }
      }
    },
  },
};

mkdirSync(output,{recursive:true});
for(const record of recordList) test(record.filename,async()=>{
  const {filename,title,version}=record;
  const check=checks[filename];
  const source=join(input,filename);
  const original=readFileSync(source);
  const model=parsePdfDocumentModel(original);
  assert.equal(sha(original),record.sha256);
  assert.equal(model.header.version,version);
  const before=await firstModelPage(source,original,check.layers);
  await check.graph(model,before,record,source,original);
  const nativeSession=createPdf2DocumentSession(source,original,options);
  const titleAfter='Native reopen - '+title;
  assert.equal(nativeSession.apply({kind:'pdf.setMetadata',values:{Title:titleAfter}}).changed,true);
  assert.equal(nativeSession.undo(),true);
  assert.equal(nativeSession.redo(),true);
  const saved=Buffer.from(nativeSession.save());
  nativeSession.close();
  assert.deepEqual(saved.subarray(0,original.length),original);
  const target=join(output,filename.replace('.pdf','-native-reopened.pdf'));
  writeFileSync(target,saved);
  execFileSync(qpdf,['--check',target]);
  const reopened=parsePdfDocumentModel(saved);
  assert.equal(reopened.header.version,version);
  const info=model.trailer.entries.Info;
  assert.equal(entries(reopened,reopened.trailer.entries.Info).Title,titleAfter);
  for(const [key,object] of model.objects) {
    if(key!==`${info.objectNumber} ${info.generationNumber}`) assert.deepEqual(reopened.objects.get(key).value,object.value,key);
  }
  const after=await firstModelPage(target,saved,check.layers);
  await check.graph(reopened,after,record,target,saved);
  assert.deepEqual(after.pages[0].renderOps,before.pages[0].renderOps);
  const comparisons=[
    ['echo',await echo(source,original,check.layers),await echo(target,saved,check.layers)],
    ['poppler',await poppler(source),await poppler(target)],
  ];
  for(const [renderer,beforeRaster,afterRaster] of comparisons){
    check.paint(beforeRaster.canvas,renderer);
    check.paint(afterRaster.canvas,renderer);
    assert.deepEqual(beforeRaster.png,afterRaster.png,renderer);
    writeFileSync(join(output,filename.replace('.pdf',`-${renderer}.png`)),afterRaster.png);
  }
  check.compare?.(comparisons[0][2].canvas,comparisons[1][2].canvas);
  writeFileSync(join(output,filename.replace('.pdf','-evidence.json')),JSON.stringify({sample:filename,version,
    sourceSha256:sha(original),reopenSha256:sha(saved),witnesses:record.witnesses,
    edit:'mokrew native incremental Info Title update, undo, redo, saved and reopened; feature dictionaries and render operations intact.'},
  null,2)+'\n');
});
