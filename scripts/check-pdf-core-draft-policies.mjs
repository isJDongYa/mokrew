import test,{after} from 'node:test';
import {registerHooks} from 'node:module';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {setup,save,sha,out,sample,parse,read} from './pdf-core-runtime.mjs';

const barrier=Symbol.for('mokrew.pdf.test.projectionReady');
const hooks=registerHooks({load(url,context,next){
  const actual=next(url,context);
  if(!url.endsWith('/growth.documents/dist/documents.js') || actual.format!=='module')return actual;
  const source=Buffer.from(actual.source).toString();
  const projections=source.match(/const content = await provider\.project\(id, [^\n]+, signal\);(?=\s+verify\(this\.get\(id\)\);)/gu);
  assert.equal(projections?.length,1);
  const [marker]=projections;
  return {...actual,source:source.replace(marker,marker+'if(request.view==="ocr-write-preview")await globalThis[Symbol.for("mokrew.pdf.test.projectionReady")]?.(id,content);')};
}});
after(()=>{hooks.deregister();delete globalThis[barrier]});

const labelled='pdf-09-page-organization.pdf',mixed='pdf-ui-mixed-native-ocr-line-20261211.pdf';
const draft={operation:'setPageLabelRange',pageNumber:6,style:'D',prefix:'DRAFT-',start:11};

test('PDF-K00-005/006/007 range previews are private, revision-bound and reversible',()=>setup(async({send,open,query,tool})=>{
  const {id,path}=await open(labelled);
  const status=()=>send('document.status',{id});
  const labels=async()=> (await query(id,'overview')).pages.map(p=>p.label);
  const preview=(page,edit)=>send('document.preview',{id,view:'page-label-draft',page,edit});
  const src=sha(sample(labelled)),before=await status(),original=await labels();
  assert.equal(original[5],'CAL-10');
  const candidate=(await preview(6,draft)).content.labels;
  assert.equal(candidate.length,1);assert.equal(candidate[0].label,'DRAFT-11');
  assert.deepEqual(await labels(),original);
  await assert.rejects(preview(5,draft),/起始页/);
  await assert.rejects(preview(6,{...draft,operation:'deletePage'}),/起始页/);
  assert.equal(sha(readFileSync(path)),src);assert.deepEqual(await status(),before);
  await tool('document_edit',{id,revision:before.revision,edit:{operation:'insertBlankPage',position:2,width:480,height:500}});
  const inserted=await labels(),newer=await status();
  assert.equal(inserted.length,7);assert.notEqual(newer.revision,before.revision);
  let expired;
  await assert.rejects(send('document.pdfEdit',{id,revision:before.revision,edit:draft}),e=>{
    expired={code:e.code,reason:e.message};return /修改|变化|变更|重新|修订/.test(e.message);
  });
  assert.deepEqual(await labels(),inserted);
  assert.deepEqual(await status(),newer);
  await send('document.command',{id,direction:'undo'});
  assert.deepEqual(await labels(),original);
  const renewed=(await preview(6,draft)).content.labels;
  assert.deepEqual(renewed,candidate);
  await send('document.pdfEdit',{id,revision:(await status()).revision,edit:draft});
  const applied=await labels();
  assert.deepEqual(applied,[...original.slice(0,5),'DRAFT-11']);
  await send('document.command',{id,direction:'undo'});assert.deepEqual(await labels(),original);
  await send('document.command',{id,direction:'redo'});assert.deepEqual(await labels(),applied);
  await send('document.save',{id});
  const bytes=readFileSync(path);
  writeFileSync(join(out,'labels.pdf'),bytes);
  await send('document.discard',{id});
  const fresh=read(parse(bytes,{repairPageTree:false}),{scope:'overview'}).pages.map(p=>p.label);
  assert.deepEqual(fresh,applied);assert.equal(sha(sample(labelled)),src);
  save('label-drafts',{labelled,src,original,candidate,inserted,expired,renewed,applied,undo:true,redo:true,fresh,saved:sha(bytes)});
}));

test('PDF-K00-001/002/003 stale OCR results cannot cross page, binding or copy permission',()=>setup(async({send,open,query,project})=>{
  const {id,path}=await open(mixed);
  const status=()=>send('document.status',{id});
  const text=async()=> (await query(id,'text',{page:1})).items.map(x=>x.text);
  const preview=(target,page,edit)=>send('document.preview',{id:target,view:'ocr-write-preview',page,edit});
  const src=sha(sample(mixed)),original=await text();
  const initial=await status();
  const item=(await send('document.preview',{id,view:'ocr',page:1,languages:['en-US']})).content;
  const edit={operation:'writeOcrTextLayer',pages:[item]};
  const positive=(await preview(id,1,edit)).content;
  assert.equal(positive.page,1);assert.ok(positive.width>0&&positive.height>0);
  const frame=Buffer.from(positive.image,'base64');
  assert.equal(frame.subarray(0,8).toString('hex'),'89504e470d0a1a0a');
  writeFileSync(join(out,'ocr-proposed.png'),frame);
  assert.deepEqual(await text(),original);assert.deepEqual(await status(),initial);
  await assert.rejects(preview(id,1,{...edit,pages:[{...item,pageNumber:2}]}),/识别页/);
  const locked=join(project,'restricted.pdf'),password='test-reader';
  await send('document.pdfProtect',{id,path:locked,method:'password',permissions:['content'],userPassword:password,
    ownerPassword:'test-draft-owner',encryptMetadata:true,revision:initial.revision});
  const restricted=(await send('document.open',{path:locked,editor:true,password})).id;
  const access=(await send('document.preview',{id:restricted,view:'security'})).content;
  let denied;
  await assert.rejects(preview(restricted,1,edit),e=>{
    denied={message:e.message,code:e.code,payload:Object.keys(e)};
    return /不允许识别/.test(e.message) && !/SCANNED|ALPHA|candidateId|image|resourceId|runs|bounds/i.test(JSON.stringify(e));
  },'restricted PDF returned preview');
  assert.deepEqual(await text(),original);assert.deepEqual(await status(),initial);
  // Delay the real projection at the provider boundary, after the image was
  // created and before Documents validates the original binding and revision.
  const release=Promise.withResolvers(),waiting=Promise.withResolvers();
  let captured;
  globalThis[barrier]=async(key,result)=>{
    if(key===id){
      captured=sha(Buffer.from(result.image,'base64'));waiting.resolve();
      await release.promise;
    }
  };
  const timer=setTimeout(()=>waiting.reject(new Error('OCR projection did not reach its handoff')),12000);
  let late;
  try {
    const pending=preview(id,1,edit).finally(()=>waiting.reject(new Error('No real projection was captured')));
    const checked=assert.rejects(pending,e=>{late={code:e.code,message:e.message};return e.code==='DOCUMENT_STALE_RESULT'},'old page projection accepted at stale revision');
    await waiting.promise;
    await send('document.pdfEdit',{id,revision:initial.revision,edit:{operation:'insertBlankPage',position:1,width:480,height:500}});
    release.resolve();await checked;
  }finally{clearTimeout(timer);release.resolve();delete globalThis[barrier]}
  assert.equal(captured,sha(frame));assert.deepEqual(await text(),[]);
  const moved=await status();assert.notEqual(moved.revision,initial.revision);
  assert.deepEqual((await query(id,'text',{page:2})).items.map(x=>x.text),original);
  assert.equal((await query(id,'ocr-candidates',{page:1})).stage,'none');
  await assert.rejects(preview(id,1,edit),/识别建议已失效/u);
  assert.deepEqual(await status(),moved);
  await send('document.command',{id,direction:'undo'});
  assert.deepEqual(await text(),original);
  assert.equal(sha(readFileSync(path)),src);
  save('ocr-drafts',{mixed,src,original,candidateId:item.candidateId,frame:captured,denied,access,
    revision:initial.revision,movedRevision:moved.revision,late,undo:true});
}));
