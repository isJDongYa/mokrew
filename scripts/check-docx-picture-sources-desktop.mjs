import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strToU8,strFromU8} from 'fflate';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {pictures} from './check-docx-picture-alignment-desktop.mjs';
import {arrangePictures,arrangementSource as name} from './docx-picture-arrangement-fixture.mjs';

const replacement='docx-87-fallback-certificate.png',sourcePhoto='docx-72-berth-route.png';
export const fixtures=[name,replacement,sourcePhoto];
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const main='word/document.xml',rels='word/_rels/document.xml.rels',primary='word/media/image1.png',original='word/media/before.png';
const frame=id=>'.document-body .office-page [data-word-picture="'+id+'"]';
const rel=(id,path,external=false)=>'<Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Id="'+id+
  '" Target="'+path+'"'+(external?' TargetMode="External"':'')+'/>';
const link='https://example.invalid/deferred-image.png';
const originalMarkup='<a:extLst><a:ext uri="BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B"><a14:imgProps xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">'+
  '<a14:imgLayer r:embed="rSource"><a14:imgEffect><a14:brightnessContrast bright="25000" contrast="0"/></a14:imgEffect></a14:imgLayer>'+
  '</a14:imgProps></a:ext></a:extLst>';
const inputPicture='<a:blip r:embed="rId10"/>';
const linkPicture='<a:blip r:embed="rId10" r:link="rLinked">'+originalMarkup+'</a:blip>';
const fixturesByMode={
  sources:{blips:[linkPicture,linkPicture,'<a:blip r:link="rLinked"/>'],relations:rel('rSource','media/before.png')+rel('rLinked',link,true)},
  repair:{blips:['<a:blip r:embed="rBroken"/>','<a:blip r:embed="rAbsent"/>',inputPicture],
    relations:rel('rBroken','media/truncated.png')+rel('rAbsent','media/absent.png')},
};
export const pictureSources=c=>run(c,'sources');
export const pictureRepair=c=>run(c,'repair');

async function run(c,mode) {
  const t=probe(c,name),events=[],fixture=fixturesByMode[mode];
  const evaluate=expr=>c.evaluate(expr==='new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))'
    ? 'Promise.race(['+expr+',new Promise(r=>setTimeout(r,180))])':expr);
  const d=pictures({...c,evaluate});
  const local=file=>readFileSync(join(c.project,file));
  const source=hash(local(name)),asset=hash(local(replacement)),sourceImage=hash(local(sourcePhoto));
  assert.ok(source.startsWith('07aca519153f'));
  t.prepare((xml,parts)=>{
    parts[rels]=strToU8(strFromU8(parts[rels]).replace('</Relationships>',fixture.relations+'</Relationships>'));
    if(mode==='repair')parts['word/media/truncated.png']=parts[primary].slice(0,28);
    else parts[original]=local(sourcePhoto);
    let which=0;
    const edited=arrangePictures(xml).replaceAll(inputPicture,()=>fixture.blips[which++])
      .replace('<a:xfrm>','<a:xfrm rot="900000">').replace('<a:stretch>', '<a:srcRect l="8000" r="9000" t="2000" b="1000"/><a:stretch>');
    assert.equal(which,3);
    return edited;
  });
  const initial=unzipSync(local(name)),media=hash(initial[primary]);
  await t.open();
  const read=async()=>Promise.all(['1','2','3'].map(async id=>(await t.read({scope:'drawings',id})).item));
  const snapshot=async label=>{
    const items=await read(),{revision,cursor,dirty}=await d.status();
    const visible=await c.until(async()=>{
      const rows=await c.evaluate(`[...document.querySelectorAll('.document-body .office-page [data-word-picture]')].map(el=>{
        const image=el.querySelector('.word-picture-surface img');
        return {id:el.dataset.wordPicture,issue:el.dataset.wordPictureIssue,placeholder:el.querySelector('.word-picture-unavailable')?.textContent,
          width:image?.naturalWidth,height:image?.naturalHeight};
      })`);
      rows.sort((a,b)=>a.id.localeCompare(b.id));
      return rows.length===3&&rows.every((row,index)=>{
        const item=items[index];
        return row.id===item.id && row.issue===item.pictureUnavailable &&
          (row.issue || row.width===item.pictureSources.preview.width && row.height===item.pictureSources.preview.height);
      })&&rows;
    },label+' all local or marked unavailable');
    assert.deepEqual(visible.map(v=>v.issue),items.map(i=>i.pictureUnavailable));
    assert.ok(visible.filter(v=>v.issue).every(v=>v.placeholder));
    const text=(await t.pages(label+'-paper'))[0].items.map(i=>i.text).join(' ');
    assert.ok(text.includes('Three separate plots'));
    events.push({label,cursor,revision,dirty,hash:hash(local(name)),items,visible,text});
    t.report('resources',{source,sourceImage,asset,media,events});
    return items;
  };
  const before=await snapshot('open');
  await c.shot(mode+'-input');
  const [first,second,third]=before;
  assert.equal(first.rotation,15);
  assert.deepEqual(first.crop,{left:8,right:9,top:2,bottom:1});
  if(mode==='repair'){
    assert.equal(first.pictureUnavailable,'invalid-png');assert.equal(second.pictureUnavailable,'missing-part');
    assert.equal(third.resourceId,primary);
    assert.ok(first.operations.includes('word.replaceImage')&&second.operations.includes('word.replaceImage'));
  }else{
    assert.equal(first.resourceId,primary);assert.equal(second.resourceId,primary);
    assert.equal(first.pictureSources.preview.mimeType,'image/png');
    assert.equal(first.pictureSources.linked.externalTarget,link);
    assert.deepEqual(first.pictureSources.original,{relationshipId:'rSource',partPath:original,mimeType:'image/png',width:510,height:270});
    assert.deepEqual(first.pictureSources.effects,['brightnessContrast']);
    assert.equal(third.pictureUnavailable,'linked-image');
  }
  const mutate=async(tag,index)=>{
    const prior=await read(),disk=hash(local(name));
    const id=String(index+1);
    await d.selected(id);
    const state=await d.status();
    await d.tool('替换图片');await d.observe(d.picker);
    await c.shot(tag+'-picker');await d.pick(replacement);
    await c.until(async()=>(await d.status()).cursor===state.cursor+1,'one replacement');
    const changed=await snapshot(tag+'-edited');
    assert.equal(changed[index].pictureUnavailable,undefined);
    assert.deepEqual([changed[index].pictureSources.preview.width,changed[index].pictureSources.preview.height],[660,240]);
    assert.equal(changed[index].pictureSources.linked,undefined);assert.equal(changed[index].pictureSources.original,undefined);
    assert.equal(changed[index].pictureSources.preview.issue,undefined);
    for(const [i,item] of changed.entries()){
      if(i!==index)assert.deepEqual(item,prior[i]);
      else for(const key of ['rotation','anchor','crop','width','height','placement','paragraphId'])assert.deepEqual(item[key],prior[i][key]);
    }
    await c.shot(tag+'-repaired');
    for(const [op,items,offset] of [['撤销',prior,0],['重做',changed,1]]){
      await d.history(op);
      await c.until(async()=>(await d.status()).cursor===state.cursor+offset,tag+op);
      assert.deepEqual(await snapshot(tag+op),items);assert.equal(hash(local(name)),disk);
    }
    await t.reopen();
    copyFileSync(join(c.project,name),join(c.savedChecklistSamples,tag+'.docx'));
    const archive=unzipSync(local(name));
    assert.equal(hash(archive[primary]),media);
    assert.equal(hash(archive[changed[index].resourceId]),asset);
    if(mode==='sources'){
      assert.equal(hash(archive[original]),sourceImage);
      assert.equal(strFromU8(archive[main]).match(/<a14:imgProps\b/g)?.length,1);
      assert.ok(strFromU8(archive[rels]).includes(link));
    } else {
      assert.equal(archive['word/media/truncated.png'],undefined);
      assert.ok(!strFromU8(archive[rels]).includes('rBroken'));
      if(index===1)assert.ok(!strFromU8(archive[rels]).includes('rAbsent'));
    }
    assert.deepEqual(await snapshot(tag+'-reopened'),changed);
    await c.shot(tag+'-reopened');
    const edit='button.document-mode[aria-label="编辑"]';
    if(await d.node(edit,'!!n'))await d.click(edit);
    await d.observe('.document-body[data-word-paper-editor]');
  };
  await mutate(mode+'-first',0);
  if(mode==='repair')await mutate(mode+'-second',1);
  c.passed(mode==='repair'?'OB-12':'DR-02 OX-008');
}
