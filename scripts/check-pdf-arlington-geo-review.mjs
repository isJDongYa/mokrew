import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const input=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-geo-review');
const output=resolve(process.argv[3]??'dist/test-results/pdf-arlington-geo-review97/package');
const stage=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const runtime=join(stage,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=(root,file)=>import(pathToFileURL(join(root,file)).href);
const {parsePdfDocumentModel}=await load(runtime,'document/pdfDocumentModel.js');
const {readPdfPageMeasurements}=await load(runtime,'document/pdfAnnotationMeasurement.js');
const {createPdf2DocumentSession}=await load(runtime,'editing/pdfDocumentSession.js');
const {readPdfDocumentBuffer,createPdfPreviewDocumentSource}=await load(runtime,'pdfEngine.js');
const {renderPdfPageToCanvas}=await load(join(stage,'node_modules/@mokrew/document/dist/canvas'),'pdfCanvasDevice.js');
const qpdf=process.env.MOKREW_QPDF??join(stage,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const environmentBonds={requireById:id=>({
  'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
  'mokrew.trait.environment.module':{createRequire},
}[id])};
const options={environmentBonds};
const browserRuntime={window:{Image,DOMMatrix,DOMException},document:{createElement:()=>createCanvas(1,1)}};
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const entry=(model,number)=>model.objects.get(number+' 0').value.entries;
const id=number=>'annot:'+number+':0';
const expectedRgb=source=>source.split(' ').map(value=>Math.round(Number(value)*255));
const pixel=(canvas,x,y)=>[...canvas.getContext('2d').getImageData(x,canvas.height-y,1,1).data].slice(0,3);
const approx=(left,right,tolerance=8)=>left.every((channel,index)=>Math.abs(channel-right[index])<=tolerance);
const manifest=JSON.parse(readFileSync(join(input,'geo-review-source.json'),'utf8'));
const {filename,version,notes,review}=manifest;
const ink=notes.find(row=>row.type==='Ink');
const circle=notes.find(row=>row.type==='Circle');
const markedText=notes.find(row=>row.type==='Text');
const moveX=81;
const processView=(snapshot,page,number)=>snapshot.pages[page-1].annotations.find(annotation=>annotation.id===id(number));

function geoLocation(point,frame,measure) {
  const [x,y]=point;
  const [x0,y0,x1,y1]=frame;
  const [sLat,west,nLat,,,east,]=measure.entries.GPTS;
  return [sLat+(y-y0)/(y1-y0)*(nLat-sLat),west+(x-x0)/(x1-x0)*(east-west)];
}
function inspect(model,snapshot,edited) {
  assert.equal(model.header.version,version);
  assert.equal(model.getPages().length,manifest.pages);
  for(const [index,page] of model.getPages().entries()) {
    const [viewport]=page.dict.entries.VP.map(ref=>model.resolve(ref));
    const measure=model.resolve(viewport.entries.Measure);
    assert.equal(measure.entries.GCS.entries.EPSG,4326);
    assert.deepEqual(viewport.entries.BBox,manifest.mapExtents);
    assert.deepEqual(readPdfPageMeasurements(model,page.dict),
      [{box:manifest.mapExtents,calibration:{subtype:'GEO'},label:'Harbor synthetic survey frame'}]);
    for(const row of notes.filter(note=>note.page===index+1)) {
      const raw=entry(model,row.object);
      const projected=processView(snapshot,row.page,row.object);
      assert.equal(raw.ExData.entries.Subtype.value,'MarkupGeo');
      assert.equal(projected.subtype,row.type);
      assert.equal(projected.contents,row.text);
      assert.match(projected.richText,/<span style="font-weight:bold">/u);
      assert.ok(projected.richText.includes(row.text));
      if(row.generic) assert.equal(projected.intent,row.type);
      const [x0,y0,x1,y1]=projected.rect;
      const coords=geoLocation([(x0+x1)/2,(y0+y1)/2],viewport.entries.BBox,measure);
      if(edited&&row.type==='Ink') {
        assert.deepEqual(projected.rect,row.rect.map((v,i)=>v+(i%2?0:moveX)));
        assert.ok(coords[1]>row.point[1] && Math.abs(coords[0]-row.point[0])<1e-9);
        assert.equal(projected.path[0][0],row.rect[0]+moveX+15);
      } else {
        assert.deepEqual(projected.rect,row.rect);
        assert.ok(coords.every((v,i)=>Math.abs(v-row.point[i])<1e-9),JSON.stringify({row,coords}));
      }
    }
  }
  const popup=processView(snapshot,review.page,review.popup);
  const parent=processView(snapshot,markedText.page,markedText.object);
  assert.equal(popup.open,edited);
  assert.deepEqual(popup.rect,edited?[86,206,257,261]:[82,204,253,259]);
  assert.equal(popup.parentRef,markedText.object+':0');
  assert.equal(parent.popupRef,review.popup+':0');
  assert.equal(entry(model,review.popup).AP,undefined);
  for(const [num,mode,state] of [
    [review.review,'Review',edited?'Completed':'Accepted'],
    [review.marked,'Marked',edited?'Unmarked':'Marked'],
  ]) {
    const mark=entry(model,num);
    assert.deepEqual([mark.StateModel,mark.State,mark.IRT.objectNumber,mark.RT.value],[mode,state,markedText.object,'R']);
    const indexEntry=snapshot.annotationIndex.find(mark=>mark.id===id(num));
    if(mode==='Review') assert.deepEqual([indexEntry.stateModel,indexEntry.state,indexEntry.inReplyToRef,indexEntry.replyType],
      [mode,state,markedText.object+':0','R']);
    else assert.equal(indexEntry,undefined);
  }
  const authoredCircle=processView(snapshot,circle.page,circle.object);
  assert.deepEqual(authoredCircle.borderEffect,{style:'C',intensity:1});
  assert.equal(authoredCircle.subject,edited?'Verified clearance limits':'Hydrographic survey review');
  const file=notes.find(row=>row.type==='FileAttachment');
  const attachment=model.resolve(entry(model,file.object).FS).entries;
  assert.equal(attachment.AFRelationship.value,'Data');
  assert.match(model.resolve(attachment.EF.entries.F).data.toString(),/outer-berth,60.1684,24.941,3.5/u);
}
async function echo(file,bytes,page) {
  const src=createPdfPreviewDocumentSource(file,bytes,options);
  const projected=await src.createPreviewSnapshot(()=>'',{pageOffset:page-1,pageLimit:1});
  const canvas=createCanvas(1,1);
  await renderPdfPageToCanvas({canvas,page:projected.pages[0],renderResources:projected.renderResources,browserRuntime,scale:1});
  return {canvas,png:canvas.toBuffer('image/png')};
}
async function poppler(file,page) {
  const png=execFileSync('pdftoppm',['-r','72','-f',String(page),'-l',String(page),'-singlefile','-png',file]);
  const image=await loadImage(png);
  const canvas=createCanvas(image.width,image.height);
  canvas.getContext('2d').drawImage(image,0,0);
  return {canvas,png};
}
function closeMark(canvas,x,y,expected,label) {
  for (let dx=-2;dx<=2;dx++) for(let dy=-2;dy<=2;dy++) {
    if(approx(pixel(canvas,x+dx,y+dy),expected)) return;
  }
  assert.fail(JSON.stringify({x,y,expected,actual:pixel(canvas,x,y),label}));
}

mkdirSync(output,{recursive:true});
const source=join(input,filename);
const original=readFileSync(source);
assert.equal(hash(original),manifest.sha256);
const model=parsePdfDocumentModel(original);
const snapshot=await readPdfDocumentBuffer(source,original,options);
inspect(model,snapshot,false);
const session=createPdf2DocumentSession(source,original,options);
const edits=[
  {kind:'pdf.moveAnnotation',annotationId:id(ink.object),pageNumber:ink.page,x:ink.rect[0]+moveX,y:ink.rect[1]},
  {kind:'pdf.updateAnnotationReviewMetadata',annotationId:id(circle.object),pageNumber:circle.page,subject:'Verified clearance limits'},
  {kind:'pdf.updatePopupAnnotation',annotationId:id(review.popup),pageNumber:review.page,x:86,y:206,width:171,height:55,open:true},
  {kind:'pdf.setAnnotationState',annotationId:id(review.review),pageNumber:review.page,stateModel:'Review',state:'Completed'},
  {kind:'pdf.setAnnotationState',annotationId:id(review.marked),pageNumber:review.page,stateModel:'Marked',state:'Unmarked'},
];
for(const edit of edits) assert.equal(session.apply(edit).changed,true,edit.kind);
assert.equal(session.undo(),true);
assert.equal(entry(parsePdfDocumentModel(session.serialize()),review.marked).State,'Marked');
assert.equal(session.redo(),true);
const saved=Buffer.from(session.save());
session.close();
assert.deepEqual(saved.subarray(0,original.length),original);
const target=join(output,filename.replace('.pdf','-native-reopened.pdf'));
writeFileSync(target,saved);
execFileSync(qpdf,['--check',target]);
const reopened=parsePdfDocumentModel(saved);
const after=await readPdfDocumentBuffer(target,saved,options);
inspect(reopened,after,true);
for(const row of notes) for(const key of ['IT','ExData','RC','CreationDate','Contents']) {
  assert.deepEqual(entry(model,row.object)[key],entry(reopened,row.object)[key],row.type+' '+key);
}
const artifacts=[];
for(let page=1;page<=manifest.pages;page++) {
  const echoBefore=await echo(source,original,page), echoAfter=await echo(target,saved,page);
  const popplerBefore=await poppler(source,page), popplerAfter=await poppler(target,page);
  for(const [engine,before,changed] of [['echo',echoBefore,echoAfter],['poppler',popplerBefore,popplerAfter]]) {
    for(const row of notes.filter(note=>note.page===page)){
      const [x,y,rgb]=row.probe;
      const sample=expectedRgb(rgb);
      const expected=row.type==='Highlight'?sample.map((c,i)=>Math.round(c*[.93,.96,.97][i])):sample;
      closeMark(before.canvas,x,y,expected,engine+' '+row.type+' original');
      const moved=page===ink.page&&row.type==='Ink';
      closeMark(changed.canvas,x+(moved?moveX:0),y,expected,engine+' '+row.type+' reopened');
      if(moved) closeMark(changed.canvas,x,y,expectedRgb('.93 .96 .97'),engine+' former ink position');
    }
    if(page===ink.page) assert.notDeepEqual(before.png,changed.png);
    else assert.deepEqual(before.png,changed.png);
    for(const [phase,raster] of [['original',before],['reopened',changed]]) {
      const file=`page-${page}-${engine}-${phase}.png`;
      writeFileSync(join(output,file),raster.png);
      artifacts.push(file);
    }
  }
}
const lock=join(stage,'tree-lock.json');
const sourceProof={status:'verified',source,sourceSha256:hash(original),reopened:target,reopenedSha256:hash(saved),
  pages:manifest.pages,operation:'native markup movement, review metadata, pop-up and state edit'};
writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock:existsSync(lock)?hash(readFileSync(lock)):undefined,
  fixtures:1,verified:1},results:[sourceProof]},null,2)+'\n');
writeFileSync(join(output,'geo-review-evidence.json'),JSON.stringify({sourceProof,edits,version,artifacts,
  scope:'Actual markup appearance and geographic viewport placement checked. Explicit matching subtype IT is the standard generic intent, and is not a proprietary action.'},null,2)+'\n');
console.log('Verified 3 atlas pages with mokrew native annotation edits, Poppler and pinned geographic context.');
