import assert from 'node:assert/strict';
import fs from 'node:fs';
import {join} from 'node:path';
import {out,read,parse,setup,sample,sha,save} from './pdf-core-runtime.mjs';

const control='arch07-input-ba7b2d2b1be5.pdf';
const fields=read(parse(sample(control)),{scope:'fields',limit:10}).items;
assert.deepEqual(fields.map(x=>x.name),['Amount','Approved']);
for(const field of fields){
  assert.equal(field.calculation,undefined);
  assert.equal(field.additionalActions,undefined);
}
save('no-actions',{source:control,sha:sha(sample(control)),fields});
const file='pdf-04-annotations-and-attachment.pdf';
await setup(async({open,send})=>{
  const {id,path}=await open(file);
  const preview=async(view,args={})=>(await send('document.preview',{id,view,...args})).content;
  const inventory=await preview('clean-copy-options');
  assert.equal(inventory.attachments.length,1);
  assert.ok(inventory.metadataKeys.length>1 && inventory.metadataKeys.includes('Author'));
  assert.equal(inventory.scopes.discussion,2);
  const exports=[];
  for(const [label,options,handled,retained] of [
    ['none',{},[],['metadata','embeddedFiles','attachmentReferences','discussion']],
    ['author',{metadataKeys:['Author']},['metadata'],['metadata','embeddedFiles','attachmentReferences','discussion']],
    ['attachment',{attachmentIds:[inventory.attachments[0].id]},['embeddedFiles','attachmentReferences'],['metadata','discussion']],
    ['notes',{scopes:['discussion']},['discussion'],['metadata','embeddedFiles','attachmentReferences']],
  ]){
    const {base64,coverage}=await preview('clean-copy',options);
    assert.equal(coverage.verified,true);
    assert.deepEqual(coverage.handled,['history',...handled]);
    assert.deepEqual(coverage.retained,retained);
    assert.equal(coverage.remainingAttachments,Number(label!=='attachment'));
    assert.equal(coverage.remaining.discussion,label==='notes'?0:2);
    const bytes=Buffer.from(base64,'base64');
    assert.equal(parse(bytes).model.xref.revisions.length,1);
    fs.writeFileSync(join(out,label+'.pdf'),bytes,{flag:'wx'});
    exports.push({label,options,sha:sha(bytes),coverage});
  }
  assert.deepEqual(fs.readFileSync(path),sample(file));
  assert.deepEqual(await preview('clean-copy-options'),inventory);
  save('selection',{file,sha:sha(sample(file)),inventory,exports});
});

const layer=process.argv[4];
if(layer){
  const data=fs.readFileSync(layer);
  const text=read(parse(data),{scope:'text',page:2,lastPage:2,order:'reading'});
  assert.deepEqual(text.items.map(x=>x.text),['箱号归零']);
  save('reading-order',{sha:sha(data),text});
}
