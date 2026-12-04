import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {copyFileSync,existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {dirname,join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {test} from 'node:test';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const input=resolve(process.argv[2]??'dist/test-results/pdf-arlington-review-actions/input');
const output=resolve(process.argv[3]??'dist/test-results/pdf-arlington-review-actions/native');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const native=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=(base,file)=>import(pathToFileURL(join(base,file)).href);
const {parsePdfDocumentModel}=await load(native,'document/pdfDocumentModel.js');
const {createPdf2DocumentSession}=await load(native,'editing/pdfDocumentSession.js');
const {createPdfPreviewDocumentSource,readPdfDocumentBuffer}=await load(native,'pdfEngine.js');
const {renderPdfPageToCanvas}=await load(join(tree,'node_modules/@mokrew/document/dist/canvas'),'pdfCanvasDevice.js');
const qpdf=process.env.MOKREW_QPDF??join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const environmentBonds={requireById:id=>({
  'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
  'mokrew.trait.environment.module':{createRequire},
}[id])};
const options={environmentBonds};
const browserRuntime={window:{Image,DOMException,DOMMatrix},document:{createElement:()=>createCanvas(1,1)}};
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const entries=(model,ref)=>model.resolve(ref).entries;
const raw=(model,object)=>model.objects.get(object+' 0').value.entries;
const annotation=(snapshot,object)=>snapshot.pages[0].annotations.find(item=>item.id===id(object));
const id=object=>'annot:'+object+':0';
const pixel=(canvas,x,y)=>[...canvas.getContext('2d').getImageData(x,canvas.height-y,1,1).data].slice(0,3);
function color(canvas,x,y,wanted) {
  const actual=pixel(canvas,x,y);
  assert.ok(actual.every((c,index)=>Math.abs(c-wanted[index])<=7),JSON.stringify({x,y,actual,wanted}));
}
async function echo(file,bytes,pageIndex,layers){
  const reader=createPdfPreviewDocumentSource(file,bytes,options);
  const view=await reader.createPreviewSnapshot(()=>'',{pageOffset:pageIndex-1,pageLimit:1,layers});
  const canvas=createCanvas(1,1);
  await renderPdfPageToCanvas({canvas,page:view.pages[0],scale:1,renderResources:view.renderResources,browserRuntime});
  return {canvas,png:canvas.toBuffer('image/png')};
}
async function poppler(file,page){
  const png=execFileSync('pdftoppm',['-r','72','-f',String(page),'-l',String(page),'-singlefile','-png',file]);
  const image=await loadImage(png);
  const canvas=createCanvas(image.width,image.height);
  canvas.getContext('2d').drawImage(image,0,0);
  return {canvas,png};
}
function flattenedActions(action){
  const byId=new Map(action.linkedActions.map(node=>[node.id,node]));
  const walk=list=>list.flatMap(id=>{
    const {action,next}=byId.get(id);
    return [action,...walk(next)];
  });
  return [action,...walk(action.next)];
}
const field=(snapshot,name)=>snapshot.formFields.find(field=>field.name===name);

function formGraph(model,snapshot,record,resetApplied){
  const {refs,formStorage}=record;
  const form=model.catalog.entries.AcroForm;
  assert.equal(form.kind,formStorage);
  assert.equal(entries(model,form).NeedAppearances,resetApplied ? false : undefined);
  assert.equal(raw(model,refs.group).TM,'inspectionReport');
  const callSign=field(snapshot,'Inspection.CallSign');
  assert.equal(callSign.value,resetApplied?'ECHO-52':'UNSET-17');
  assert.equal(callSign.widgets.length,2);
  assert.equal(raw(model,refs.callSign).TM,'vesselCallSign');
  for(const [name,value] of [['Departure','north'],['Verified','Yes'],['Shift','Day']]){
    assert.equal(field(snapshot,'Inspection.'+name).value,value);
  }
  const push=annotation(snapshot,refs.reset);
  assert.equal(push.action.type,'ResetForm');
  assert.deepEqual(push.action.fieldRefs,[refs.callSign+':0']);
  assert.deepEqual(flattenedActions(push.action).map(step=>step.type),['ResetForm','Hide','Hide','Hide']);
  assert.deepEqual(push.additionalActions.map(entry=>entry.event),['E','X','D','U','PO','PC','PV']);
  assert.deepEqual(push.additionalActions.map(entry=>entry.action.hidden),[false,true,false,true,true,true,false]);
  assert.equal(snapshot.additionalActions.find(entry=>entry.event==='DC').action.type,'JavaScript');
  if(resetApplied) {
    for(const widget of raw(model,refs.callSign).Kids) {
      const appearance=model.resolve(entries(model,widget).AP.entries.N);
      assert.match(appearance.data.toString(),/ECHO-52|4543484[fF]2[dD]3532/u);
    }
  }
}
async function navGraph(model,snapshot,record,documentFile){
  const {refs,companion}=record;
  const jump=annotation(snapshot,refs.inFile).action;
  assert.deepEqual([jump.destination.pageRef,jump.destination.pageNumber],[refs.destination+':0',2]);
  const [local,transition,toggle,hide,show]=flattenedActions(jump);
  assert.deepEqual([local.type,transition.type,toggle.type,hide.type,show.type],['GoTo','Trans','SetOCGState','Hide','Hide']);
  assert.equal(transition.transition.style,'Dissolve');
  assert.equal(transition.transition.duration,.3);
  assert.deepEqual(toggle.states,[{operation:'Toggle',groupId:'ocg:'+refs.group+':0'}]);
  assert.deepEqual([hide.hidden,show.hidden],[true,false]);
  for(const [number,type] of [[refs.localFile,'GoToR'],[refs.outerFile,'GoToE']]){
    const {action}=annotation(snapshot,number);
    assert.equal(action.type,type);
    assert.equal(action.file.path,companion.filename);
    assert.equal(action.destination.pageIndex,0);
    assert.equal(action.linkedActions[0].action.type,'Hide');
  }
  const annexPath=join(dirname(documentFile),companion.filename);
  const annex=readFileSync(annexPath);
  assert.equal(sha(annex),companion.sha256);
  assert.equal(parsePdfDocumentModel(annex).getPages().length,1);
  const annexPreview=await readPdfDocumentBuffer(annexPath,annex,options);
  assert.match(annexPreview.pages[0].text,/Pier annex local destination/u);
  const screen=annotation(snapshot,refs.screen);
  assert.equal(screen.subtype,'Screen');
  assert.deepEqual(screen.additionalActions.map(a=>a.event),['E','X','D','U','PO','PC','PI']);
  assert.equal(raw(model,refs.screen).AS.value,'Idle');
}
function checkDefaultPaint(canvas,filename,page,edited){
  if(filename.includes('inspection-form')){
    const y=page===1?225:215;
    color(canvas,230,y,edited?[235,240,247]:[89,82,122]);
    if(page===1) {
      color(canvas,464,87,[26,97,176]);
      color(canvas,65,93,[26,138,105]);
    }
  } else if(filename.includes('navigation')){
    if(page===1) {
      color(canvas,220,210,[41,112,163]);
      color(canvas,220,159,[59,122,107]);
    } else color(canvas,340,125,[212,74,41]);
  } else color(canvas,371,143,[46,143,110]);
}
const roster=JSON.parse(readFileSync(join(input,'review-actions-source.json'),'utf8')).records;

mkdirSync(output,{recursive:true});
for(const record of roster) test(record.filename,async()=>{
  const {filename,version,refs}=record;
  const form=filename.includes('inspection-form');
  const navigation=filename.includes('navigation');
  const file=join(input,filename);
  const before=readFileSync(file);
  const original=parsePdfDocumentModel(before);
  assert.equal(sha(before),record.sha256);
  assert.equal(original.header.version,version);
  assert.equal(original.getPages().length,record.pages);
  const projection=await readPdfDocumentBuffer(file,before,options);
  if(form) formGraph(original,projection,record,false);
  if(navigation) await navGraph(original,projection,record,file);

  const session=createPdf2DocumentSession(file,before,options);
  const direct=form && record.formStorage==='dict';
  if(direct) assert.equal(session.apply({kind:'pdf.setCatalogMetadata',language:'en-CA'}).changed,true);
  const command=form
    ? {kind:'pdf.executeFormAction',fieldName:'Inspection.Reset',widgetId:id(refs.reset)}
    : {kind:'pdf.setMetadata',values:{Title:'Review reopened - '+record.title}};
  assert.equal(session.apply(command).changed,true);
  assert.equal(session.undo(),true);
  if(form) {
    const undone=parsePdfDocumentModel(session.serialize());
    assert.equal(raw(undone,refs.callSign).V,'UNSET-17');
    assert.equal(undone.catalog.entries.AcroForm.kind,record.formStorage);
    if(direct) assert.equal(undone.catalog.entries.Lang,'en-CA');
  }
  assert.equal(session.redo(),true);
  const saved=Buffer.from(session.save());
  session.close();
  assert.deepEqual(saved.subarray(0,before.length),before);
  const target=join(output,filename.replace('.pdf','-native-reopened.pdf'));
  writeFileSync(target,saved);
  execFileSync(qpdf,['--check',target]);
  const reopened=parsePdfDocumentModel(saved);
  assert.equal(reopened.header.version,version);
  const after=await readPdfDocumentBuffer(target,saved,options);
  if(form) {
    formGraph(reopened,after,record,true);
    assert.deepEqual(raw(original,refs.reset),raw(reopened,refs.reset));
    assert.deepEqual(entries(reopened,reopened.catalog.entries.AcroForm),{
      ...entries(original,original.catalog.entries.AcroForm),NeedAppearances:false,
    });
    if(direct) {
      assert.deepEqual(reopened.catalog.entries,{
        ...original.catalog.entries,Lang:'en-CA',AcroForm:reopened.catalog.entries.AcroForm,
      });
    }
    for(const otherField of raw(original,refs.group).Kids) {
      if(otherField.objectNumber===refs.callSign) continue;
      const originalField=entries(original,otherField);
      assert.deepEqual(entries(reopened,otherField),originalField);
      for(const widget of originalField.Kids ?? []) assert.deepEqual(entries(reopened,widget),entries(original,widget));
    }
  } else {
    assert.equal(after.documentInfo.Title,command.values.Title);
    if(navigation) {
      copyFileSync(join(input,record.companion.filename),join(output,record.companion.filename));
      await navGraph(reopened,after,record,target);
    }
    const info=original.trailer.entries.Info;
    for(const [key,object] of original.objects) {
      if(key!==info.objectNumber+' '+info.generationNumber) assert.deepEqual(reopened.objects.get(key).value,object.value);
    }
  }
  const renditions=[];
  for(let page=1;page<=record.pages;page++){
    const fo=await echo(file,before,page), fa=await echo(target,saved,page);
    const po=await poppler(file,page), pa=await poppler(target,page);
    for(const [renderer,snapshot,final] of [['echo',fo,fa],['poppler',po,pa]]){
      checkDefaultPaint(snapshot.canvas,filename,page,false);
      checkDefaultPaint(final.canvas,filename,page,form);
      if(form) assert.notDeepEqual(snapshot.png,final.png);
      else assert.deepEqual(snapshot.png,final.png);
      for(const [state,r] of [['source',snapshot],['reopened',final]]){
        const artifact=filename.replace('.pdf',`-page-${page}-${renderer}-${state}.png`);
        writeFileSync(join(output,artifact),r.png);
        renditions.push({renderer,page,state,artifact});
      }
    }
  }
  if(form || navigation) {
    const appearanceId=id(form ? refs.reset : refs.screen);
    const pressed=await echo(target,saved,1,{annotationAppearance:{id:appearanceId,phase:'D'}});
    color(pressed.canvas,form?464:220,form?87:159,form?[153,69,41]:[150,77,46]);
    writeFileSync(join(output,filename.replace('.pdf','-pressed-echo.png')),pressed.png);
  }
  if(form) {
    const rollover=await echo(target,saved,1,{annotationAppearance:{id:id(refs.reset),phase:'R'}});
    color(rollover.canvas,464,87,[43,140,184]);
    writeFileSync(join(output,filename.replace('.pdf','-rollover-echo.png')),rollover.png);
  }
  if(navigation) {
    const layer=await echo(target,saved,2,{visibility:{['ocg:'+refs.group+':0']:false}});
    color(layer.canvas,340,125,[232,242,247]);
    writeFileSync(join(output,filename.replace('.pdf','-layer-hidden-echo.png')),layer.png);
  }
  writeFileSync(join(output,filename.replace('.pdf','-evidence.json')),JSON.stringify({version,sourceSha256:sha(before),
    savedSha256:sha(saved),witnesses:record.witnesses,operation:command.kind,render:renditions,
    ...(form || navigation ? {scope:'Additional events and ordered Next actions are parsed and preserved. Reset, pressed appearances and explicit layer visibility are exercised independently.'}:{}),
  },null,2)+'\n');
});
