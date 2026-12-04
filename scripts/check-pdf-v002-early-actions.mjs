import assert from 'node:assert/strict';
import {execFile,execFileSync,spawn} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {basename,join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {promisify} from 'node:util';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';
import {build} from 'esbuild';

const [mode,sourceArg,proofArg]=process.argv.slice(2);
const source=resolve(sourceArg??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-v002-early-actions');
const proof=resolve(proofArg??'dist/test-results/pdf-v002-early-actions/verified');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const packages=join(tree,'node_modules/@mokrew');
const pdf=join(packages,'growth.document.pdf/dist');
const load=file=>import(pathToFileURL(join(pdf,file)).href);
const {create}=await load('format.js');
const {parsePdfDocumentModel}=await load('engine/pdfRuntime/document/pdfDocumentModel.js');
const {writePdfWithFullCrossReference}=await load('engine/pdfRuntime/document/pdfIncrementalUpdate.js');
const {effectivePdfVersion}=await load('engine/pdfRuntime/document/pdfDocumentHeader.js');
const qpdf=process.env.MOKREW_QPDF??join(packages,'sand.process/qpdf/bin/qpdf');
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const key=ref=>`${ref.objectNumber}:${ref.generationNumber}`;
const id=ref=>'annot:'+key(ref);
const fileNames=['pdf12-inspection-action-chain.pdf','pdf12-external-gauge-article.pdf'];
const article='Gauge maintenance report';
const width=510,height=330,version='1.2';
const signal=new AbortController().signal;

function author(title,makePage) {
  const objects=[];
  const add=value=>{
    const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
    objects.push({ref,value});
    return ref;
  };
  const set=(ref,value)=>{ objects[ref.objectNumber-1].value=value; };
  const stream=(payload,entries={})=>add({kind:'stream',dict:dict(entries),data:Buffer.from(payload)});
  const root=add(null),pages=add(null),page=add(null);
  const font=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Courier'),Encoding:name('WinAnsiEncoding')}));
  const resources=dict({Font:dict({F1:font})});
  const text=(label,x,y,size=12)=>`BT /F1 ${size} Tf ${x} ${y} Td (${label}) Tj ET\n`;
  const rect=(color,x,y,w,h)=>`${color} rg ${x} ${y} ${w} ${h} re f\n`;
  const poster=(label,color,w,h)=>stream(rect(color,0,0,w,h)+'.13 .27 .34 rg '+text(label,10,13),
    {Type:name('XObject'),Subtype:name('Form'),FormType:1,Name:name('Poster'+objects.length),BBox:[0,0,w,h],
      Matrix:[1,0,0,1,0,0],Resources:resources});
  const {refs,catalog={},pageEntries,words,addPages}=makePage({add,set,pages,page,text,rect,poster,stream,resources});
  const contents=stream(rect('.96 .98 .99',0,0,width,height)+'.13 .27 .34 rg '+text(title,25,287,24)+
    rect('.31 .57 .61',25,273,460,2)+'.13 .27 .34 rg '+words);
  set(page,dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,width,height],Resources:resources,Contents:contents,...pageEntries}));
  const additional=addPages?.() ?? {kids:[],count:0};
  set(pages,dict({Type:name('Pages'),Kids:[page,...additional.kids],Count:1+additional.count}));
  set(root,dict({Type:name('Catalog'),Pages:pages,...catalog}));
  const info=add(dict({Title:title}));
  const fingerprint={kind:'hex-bytes',data:createHash('sha256').update(title).digest().subarray(0,16)};
  const bytes=Buffer.from(writePdfWithFullCrossReference(objects,{Root:root,Info:info,ID:[fingerprint,fingerprint]},version));
  return {bytes,refs};
}

function generate() {
  const activation=author('Gauge inspection handoff',({add,set,pages,text,rect,poster,stream,resources})=>{
    const deck=add(null),hidden=add(null),visible=add(null),last=add(null);
    const idle=poster('Ready for inspection','.67 .81 .87',205,39);
    const selected=poster('Inspection selected','.72 .86 .72',205,39);
    const target=add(dict({Type:name('Annot'),Subtype:name('Text'),Rect:[25,139,230,178],Contents:'Gauge review state',
      AS:name('Idle'),AP:dict({N:dict({Idle:idle,Selected:selected})}),Open:false}));
    const follow=add(dict({Type:name('Action'),S:name('Thread'),F:fileNames[1],D:article,B:1}));
    const action=add(dict({Type:name('Action'),S:name('SetState'),T:target,AS:name('Selected'),Next:follow}));
    const link=add(dict({Type:name('Annot'),Subtype:name('Link'),Rect:[25,205,280,241],Border:[0,0,0],A:action}));
    const hiddenLink=add(dict({Type:name('Annot'),Subtype:name('Link'),Rect:[25,77,270,112],Border:[0,0,0],Dest:[hidden,name('Fit')]}));
    function addPages() {
      const define=(pointer,parent,label,color,extra={})=>{
        const contents=stream(rect(color,0,0,width,height)+'.10 .20 .25 rg '+text(label,25,280,24));
        set(pointer,dict({Type:name('Page'),Parent:parent,MediaBox:[0,0,width,height],Resources:resources,Contents:contents,...extra}));
      };
      define(hidden,deck,'Direct-link gauge appendix','.89 .78 .67');
      define(visible,deck,'Presentation summary','.72 .86 .74',{Hid:false});
      define(last,pages,'Reader-only checklist','.75 .81 .91',{Hid:true});
      set(deck,dict({Type:name('Pages'),Parent:pages,Kids:[hidden,visible],Count:2,Hid:true}));
      return {kids:[deck,last],count:3};
    }
    return {refs:{target,link,action,follow,hidden,visible,last,deck,hiddenLink},pageEntries:{Annots:[link,target,hiddenLink],Dur:.08},addPages,
      words:text('Select the gauge and enter the maintenance article.',25,219)+text('Stored annotation appearance',25,192)+
        text('Open the gauge appendix in the reader.',25,92)};
  });
  const destination=author(article,({add,set,page,text,rect,poster})=>{
    const thread=add(null),first=add(null),second=add(null);
    const firstRect=[25,160,485,221],secondRect=[25,69,485,132];
    set(thread,dict({Type:name('Thread'),F:first,I:dict({Title:article})}));
    set(first,dict({Type:name('Bead'),T:thread,N:second,V:second,P:page,R:firstRect}));
    set(second,dict({Type:name('Bead'),T:thread,N:first,V:first,P:page,R:secondRect}));
    const note=add(dict({Type:name('Annot'),Subtype:name('Text'),Rect:[374,18,485,57],Contents:'Paper record',
      AP:dict({N:poster('Paper record','.67 .81 .87',111,39)}),Open:false}));
    const words=rect('.91 .94 .97',25,160,460,61)+rect('.89 .94 .9',25,69,460,63)+'.13 .27 .34 rg '+
      text('Inspect the mounting bracket for visible damage.',39,189)+text('Record the readings at the second survey bead.',39,99);
    return {refs:{thread,first,second,note},catalog:{Threads:[thread]},pageEntries:{B:[first,second],Annots:[note]},words};
  });
  mkdirSync(source,{recursive:true});
  const files=[activation,destination].map(({bytes,refs},index)=>{
    const filename=fileNames[index];
    writeFileSync(join(source,filename),bytes);
    return {filename,refs,pages:index===0?4:1,sha256:hash(bytes)};
  });
  writeFileSync(join(source,'manifest.json'),JSON.stringify({version,files,reference:{actionTable:6.22,threadTable:6.28,
    stateTable:6.33,hiddenPage:'6.4.1.2',source:'https://opensource.adobe.com/dc-acrobat-sdk-docs/pdfstandards/pdfreference1.2.pdf'}},null,2)+'\n');
}

async function render(driver,docId,file,page=1) {
  execFileSync(qpdf,['--check',file],{stdio:['ignore','pipe','pipe']});
  const native=Buffer.from((await driver.render(docId,page,signal)).bytes);
  const independent=execFileSync('pdftoppm',['-r','72','-f',String(page),'-l',String(page),'-singlefile','-png',file],{stdio:['ignore','pipe','pipe']});
  return {echo:native,poppler:independent};
}

async function probe(png,x,y,expected) {
  const image=await loadImage(png),canvas=createCanvas(image.width,image.height);
  const context=canvas.getContext('2d');
  context.drawImage(image,0,0);
  const [r,g,b]=context.getImageData(Math.floor(x*image.width/width),Math.floor((height-y)*image.height/height),1,1).data;
  assert.ok([r,g,b].every((value,index)=>Math.abs(value-expected[index])<=2),`${x},${y} expected ${expected}, found ${r},${g},${b}`);
}

const exerciseSlideshow=String.raw`async function exerciseSlideshow(data,automatic,page,expect) {
  const app={language:'en-US',tr:key=>key,alert:error=>{throw error;}};
  async function wait(test,description) {
    for(let attempt=0;attempt<160;attempt++) {
      if(test()) return;
      await new Promise(resolve=>setTimeout(resolve,15));
    }
    throw new Error(description);
  }
  const dialog=()=>document.querySelector('.pdf-presentation');
  const button=label=>dialog()?.querySelector('button[aria-label="'+label+'"]');
  const visible=()=>Number(dialog()?.querySelector('.pdf-presentation-page:last-child')?.dataset.page);
  const ready=()=>dialog()?.querySelector('.pdf-presentation-stage')?.getAttribute('aria-busy')==='false';
  const observed=[];
  EchoPresentation.startPdfPresentation(app,{
    page,count:data.pages.length,signal:new AbortController().signal,layers:{},radioGroups:[],closed:()=>{},
    settings:page=>data.pages[page-1]??{},
    read:async page=>{
      observed.push(page);
      const image=new Image();
      image.src='data:image/png;base64,'+data.rasters[page-1];
      await image.decode();
      const canvas=document.createElement('canvas');
      canvas.width=image.width;
      canvas.height=image.height;
      canvas.getContext('2d').drawImage(image,0,0);
      return canvas;
    },
  });
  if (!automatic) button('Advance by page duration')?.click();
  await wait(()=>document.fullscreenElement===dialog()&&ready()&&visible()===page,'failed to enter presentation page '+page);
  if (automatic) await wait(()=>ready()&&visible()===3,'timed advance did not skip hidden page');
  if (!automatic&&page===1) {
    button('nextPage').click();
    await wait(()=>ready()&&visible()===3,'next did not skip inherited hidden page');
    if (!button('nextPage').disabled) throw new Error('last visible page allowed sequential advance into a hidden page');
    button('previousPage').click();
    await wait(()=>ready()&&visible()===1,'previous did not skip inherited hidden page');
  }
  if (observed.join(',')!==expect.join(',')) throw new Error('unexpected presentation reads '+observed.join(','));
  return observed;
}`;

async function verifySlideshow(cases) {
  const entry=process.env.MOKREW_HID_WEB_MODULE??join(packages,'growth.web/dist/ui/pdf-presentation.js');
  const module=await build({entryPoints:[entry],bundle:true,platform:'browser',format:'iife',globalName:'EchoPresentation',write:false,
    nodePaths:[join(tree,'node_modules')]});
  const script=join(proof,'historical-presentation.electron.cjs');
  writeFileSync(script,`
const {app,BrowserWindow}=require('electron');
app.on('window-all-closed',()=>{});
app.whenReady().then(async()=>{
  try {
    const rows={};
    const cases=${JSON.stringify(cases)};
    for(const [phase,data] of Object.entries(cases)) {
      rows[phase]={};
      for(const [kind,automatic,page,expect] of [['manual',false,1,[1,3,1]],['timed',true,1,[1,3]],['selected',false,2,[2]]]) {
        const window=new BrowserWindow({show:false,width:730,height:460,webPreferences:{backgroundThrottling:false,nodeIntegration:false,sandbox:true}});
        await window.loadURL('data:text/html,<!doctype html><title>Historical PDF presentation proof</title>');
        await window.webContents.executeJavaScript(${JSON.stringify(module.outputFiles[0].text)});
        const call=${JSON.stringify('('+exerciseSlideshow+')')}+'('+[data,automatic,page,expect].map(value=>JSON.stringify(value)).join(',')+')';
        rows[phase][kind]=await window.webContents.executeJavaScript(call,true);
        window.destroy();
      }
    }
    console.log(JSON.stringify(rows));
    app.exit(0);
  } catch(error) { console.error(error); app.exit(1); }
});`);
  const electron=process.env.MOKREW_ELECTRON??resolve('node_modules/electron/dist/Electron.app/Contents/MacOS/Electron');
  const {stdout}=await promisify(execFile)(electron,[script,'--headless','--disable-gpu','--disable-background-networking'],{timeout:45000});
  const observed=JSON.parse(stdout.trim());
  assert.deepEqual(observed.source,observed.reopened);
  writeFileSync(join(proof,'slideshow.json'),JSON.stringify(observed,null,2)+'\n');
}

async function verify() {
  const {files}=JSON.parse(readFileSync(join(source,'manifest.json'),'utf8'));
  mkdirSync(proof,{recursive:true});
  const driver=create({context:async()=>({createCanvas,DOMMatrix,Image})},{readFileSync,existsSync},{spawn});
  const records=[];
  const slideshow={};
  async function inspect(fileName,bytes,docId) {
    const model=parsePdfDocumentModel(bytes);
    assert.equal(effectivePdfVersion(model),version);
    assert.equal(model.getPages().length,files.find(file=>file.filename===fileName).pages);
    await driver.open({id:docId,name:fileName,bytes,history:[],cursor:0,cleanCursor:0});
    const page=await driver.project(docId,{page:1});
    const registry=await driver.project(docId,{view:'actions'});
    assert.equal(registry.limited,false);
    assert.equal(page.openAction,undefined);
    assert.equal(page.additionalActions,undefined);
    return {model,page,registry};
  }
  async function inspectPair(records) {
    const [sourceRecord,targetRecord]=records;
    const {model:sourceModel,page:sourcePage,registry}=sourceRecord;
    const {model:targetModel,page:targetPage}=targetRecord;
    const {target,link,action,follow,hidden,deck,hiddenLink,last}=files[0].refs;
    const {thread,second}=files[1].refs;
    assert.equal(registry.actions.length,1);
    const [registered]=registry.actions;
    assert.deepEqual(registered.trigger,{scope:'annotation',page:1,owner:key(link),key:'A',event:'activate'});
    assert.deepEqual(registry.definitions.find(definition=>definition.type==='SetState'),{type:'SetState',since:version,onlyVersion:version});
    assert.deepEqual([registered.action.type,registered.action.targets,registered.action.appearanceState],['SetState',[key(target)],'Selected']);
    assert.deepEqual(registered.continuations,[{event:'after-action',after:key(action),action:key(follow),order:1}]);
    const [{action:continuation}]=registered.action.linkedActions;
    assert.deepEqual(continuation,{type:'Thread',file:{path:fileNames[1]},thread:{name:article},bead:{index:1}});
    assert.deepEqual(sourceModel.resolve(action).entries.Next,follow);
    assert.equal(sourceModel.resolve(follow).entries.F,fileNames[1]);
    const annotation=sourcePage.annotationIndex.find(({id:rowId})=>rowId===id(target));
    assert.equal(annotation.appearanceState,'Idle');
    assert.equal(sourceModel.resolve(target).entries.AS.value,'Idle');
    assert.deepEqual(sourcePage.pageSizes.map(({presentation})=>presentation?.hidden),[undefined,true,false,true]);
    assert.equal(sourceModel.resolve(hidden).entries.Hid,undefined);
    assert.equal(sourceModel.resolve(deck).entries.Hid,true);
    assert.equal(sourceModel.resolve(last).entries.Hid,true);
    const local=sourcePage.pages[0].annotations.find(({id:rowId})=>rowId===id(hiddenLink));
    assert.equal(local.destination.pageNumber,2);
    const [threadProjection]=targetPage.catalogResources.articleThreads;
    assert.deepEqual([threadProjection.ref,threadProjection.title,threadProjection.closed,threadProjection.beads.length],
      [key(thread),article,true,2]);
    const bead=threadProjection.beads[continuation.bead.index];
    assert.deepEqual([bead.ref,bead.pageNumber,bead.rect],[key(second),1,[25,69,485,132]]);
    assert.deepEqual(targetModel.resolve(second).entries.T,thread);
  }
  try {
    const original=await Promise.all(files.map(async (file,index)=>{
      const path=join(source,file.filename),bytes=readFileSync(path),docId='source-'+index;
      assert.equal(hash(bytes),file.sha256);
      return {bytes,path,docId,...await inspect(file.filename,bytes,docId)};
    }));
    await inspectPair(original);
    const reopened=[];
    for(const [index,item] of original.entries()) {
      const target=index===0?files[index].refs.target:files[index].refs.note;
      const [x,y,right,top]=item.model.resolve(target).entries.Rect;
      const expected=[x,y-8,right,top-8];
      const sourceRasters=await render(driver,item.docId,item.path);
      if (index===0) {
        slideshow.source={pages:item.page.pageSizes.map(page=>page.presentation),rasters:[sourceRasters.echo.toString('base64')]};
        for(let page=2;page<=4;page++) {
          const images=await render(driver,item.docId,item.path,page);
          if(page===2) {
            for(const [renderer,png] of Object.entries(images)) {
              await probe(png,467,280,[227,199,171]);
              writeFileSync(join(proof,`source-hidden-page-${renderer}.png`),png);
            }
          }
          slideshow.source.rasters.push(images.echo.toString('base64'));
        }
      }
      assert.equal(driver.apply(item.docId,{kind:'pdf.moveAnnotation',pageNumber:1,annotationId:id(target),x,y:y-8}).changed,true);
      assert.equal(driver.undo(item.docId),true);
      assert.equal(driver.redo(item.docId),true);
      const bytes=Buffer.from(await driver.serialize(item.docId,false));
      assert.ok(bytes.subarray(0,item.bytes.length).equals(item.bytes));
      const filename=files[index].filename;
      const reopenedFile=join(proof,filename.replace('.pdf','-native-reopened.pdf'));
      writeFileSync(reopenedFile,bytes);
      const reopenedId='reopened-'+index;
      const revised=await inspect(filename,bytes,reopenedId);
      reopened.push(revised);
      assert.deepEqual(revised.model.resolve(target).entries.Rect,expected);
      const phaserenders={};
      const reopenedRasters=await render(driver,reopenedId,reopenedFile);
      if (index===0) {
        slideshow.reopened={pages:revised.page.pageSizes.map(page=>page.presentation),rasters:[reopenedRasters.echo.toString('base64')]};
        for(let page=2;page<=4;page++) {
          const images=await render(driver,reopenedId,reopenedFile,page);
          assert.equal(images.echo.toString('base64'),slideshow.source.rasters[page-1]);
          slideshow.reopened.rasters.push(images.echo.toString('base64'));
        }
        assert.equal(driver.apply(reopenedId,{kind:'pdf.movePage',pageNumber:2,position:3}).changed,true);
        const reordered=Buffer.from(await driver.serialize(reopenedId,false));
        const reorderedProjection=await inspect(filename,reordered,'reordered');
        assert.deepEqual(reorderedProjection.page.pageSizes.map(({presentation})=>presentation?.hidden),[undefined,false,true,true]);
        assert.equal(reorderedProjection.model.resolve(files[index].refs.hidden).entries.Hid,true);
      }
      for(const [phase,rasters,position] of [['source',sourceRasters,y],
        ['reopened',reopenedRasters,y-8]]) {
        phaserenders[phase]={};
        for(const [renderer,png] of Object.entries(rasters)) {
          const px=right-7;
          await probe(png,px,position+3,[171,207,222]);
          await probe(png,px,position+(phase==='source'?-5:44),[245,250,252]);
          writeFileSync(join(proof,`${basename(filename,'.pdf')}-${phase}-${renderer}.png`),png);
          phaserenders[phase][renderer]=hash(png);
        }
      }
      records.push({status:'verified',source:item.path,sourceSha256:files[index].sha256,reopened:reopenedFile,reopenedSha256:hash(bytes),
        version,pages:files[index].pages,renderers:['mokrew native page','Poppler page'],operation:'pdf.moveAnnotation',renders:phaserenders});
    }
    await inspectPair(reopened);
  } finally {
    await driver.release();
  }
  await verifySlideshow(slideshow);
  const lock=join(tree,'tree-lock.sha256');
  writeFileSync(join(proof,'roundtrip.json'),JSON.stringify({summary:{treeLock:existsSync(lock)?readFileSync(lock,'utf8').trim():undefined,
    files:records.length,verified:records.length,unverified:0},results:records},null,2)+'\n');
  console.log('Verified PDF 1.2 SetState continuation and external Thread file, title and bead index before and after native save.');
}

if (mode==='generate') generate();
else if (mode==='verify') await verify();
else throw new Error('Use generate or verify.');
