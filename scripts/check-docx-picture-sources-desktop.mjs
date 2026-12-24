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
import {createHash} from 'node:crypto';
import {readFileSync,copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strToU8,strFromU8} from 'fflate';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {pictures} from './check-docx-picture-alignment-desktop.mjs';
import {arrangePictures,arrangementSource as name} from './docx-picture-arrangement-fixture.mjs';

const replacement='docx-87-fallback-certificate.png',sourcePhoto='docx-72-berth-route.png';
export const fixtures=[name,replacement,sourcePhoto];
const svg='docx-96-intake-signal.svg';
export const vectorFiles=[...fixtures,svg];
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
const svgBlip=(preview,vector)=>'<a:blip r:embed="'+preview+'"><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">'+
  '<asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="'+vector+'"/></a:ext></a:extLst></a:blip>';
const fixturesByMode={
  vector:{blips:[svgBlip('rId10','rMissingSvg'),svgBlip('rMissingPng','rActiveSvg'),inputPicture],
    relations:rel('rMissingSvg','media/missing.svg')+rel('rMissingPng','media/missing.png')+rel('rActiveSvg','media/active.svg')},
  sources:{blips:[linkPicture,linkPicture,'<a:blip r:link="rLinked"/>'],relations:rel('rSource','media/before.png')+rel('rLinked',link,true)},
  repair:{blips:['<a:blip r:embed="rBroken"/>','<a:blip r:embed="rAbsent"/>',inputPicture],
    relations:rel('rBroken','media/truncated.png')+rel('rAbsent','media/absent.png')},
};
export const vectorRepair=c=>run(c,'vector');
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
    if(mode==='vector'){
      assert.equal(hash(local(svg)),'1e8ea59db482651c2526428f1fef0b0fcca6d7a7c1582dc2a546d4ce5def0a2a');
      assert.match(local(svg).toString(),/<svg[^>]*width="160" height="100"/u);
      parts['word/media/active.svg']=local(svg);
      const types='[Content_Types].xml';
      const override=(file,mime)=>'<Override PartName="/word/media/'+file+'" ContentType="image/'+mime+'"/>';
      parts[types]=strToU8(strFromU8(parts[types]).replace('</Types>',
        override('missing.svg','svg+xml')+override('active.svg','svg+xml')+override('missing.png','png')+'</Types>'));
    }else if(mode==='repair')parts['word/media/truncated.png']=parts[primary].slice(0,28);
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
    let measured;
    const visible=await c.until(async()=>{
      const rows=await c.evaluate(`[...document.querySelectorAll('.document-body .office-page [data-word-picture]')].map(el=>{
        const image=el.querySelector('.word-picture-surface img');
        return {id:el.dataset.wordPicture,issue:el.dataset.wordPictureIssue,placeholder:el.querySelector('.word-picture-unavailable')?.textContent,
          width:image?.naturalWidth,height:image?.naturalHeight};
      })`);
      rows.sort((a,b)=>a.id.localeCompare(b.id));
      measured=rows;
      return rows.length===3&&rows.every((row,index)=>{
        const item=items[index];
        const source=item.resourceId==='word/media/active.svg'?{width:160,height:100}:item.pictureSources.preview;
        return row.id===item.id && row.issue===item.pictureUnavailable &&
          (row.issue || row.width===source.width && row.height===source.height);
      })&&rows;
    },label+' all local or marked unavailable').catch(error=>{t.report('resources-failed',{label,items,measured});throw error});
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
  if(mode==='vector'){
    assert.equal(first.pictureSources.vector.issue,'missing-part');
    assert.equal(first.resourceId,primary);
    assert.equal(second.pictureSources.preview.issue,'missing-part');
    assert.equal(second.resourceId,'word/media/active.svg');
    assert.equal(third.resourceId,primary);
    for(const item of before)assert.equal(item.pictureUnavailable,undefined);
  }else if(mode==='repair'){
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
    if(mode==='vector'){
      const content=strFromU8(archive['[Content_Types].xml']),relations=strFromU8(archive[rels]);
      assert.equal(changed[index].pictureSources.vector,undefined);
      for(const text of [content,relations]){
        assert.ok(!text.includes('media/missing.svg'));
        assert.equal(text.includes('media/missing.png'),index===0);
        assert.equal(text.includes('media/active.svg'),index===0);
      }
      if(index===0)assert.equal(hash(archive['word/media/active.svg']),hash(local(svg)));
      else assert.equal(archive['word/media/active.svg'],undefined);
    }else if(mode==='sources'){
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
  if(mode!=='sources')await mutate(mode+'-second',1);
  c.passed(mode==='vector'?'EX-05':mode==='repair'?'OB-12':'DR-02 OX-008');
}
