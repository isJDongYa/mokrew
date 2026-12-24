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
import {register,attachments,metadata,withMedia,attributes,printer,printerMime,wave,alias,movie} from './docx-shared-resources.mjs';
import {setup} from './check-docx-region-transfer-desktop.mjs';
import {links,frames,transform,letter,web,webLinks,settings,settingsLinks,chapter,description,columns,rows,xsl,
  frameDocument,transformDocument,headerDocument} from './docx-linked-settings.mjs';

export const framesFiles=[frames],transformFiles=[transform],headerFiles=[letter];
async function cycle(c,name,tag,derive,properties,targets,inspect,preserved){
  const d=await setup(c,name,tag,derive);
  const {mouseClick,evaluate,until,shot,valueOf}=c;
  const text='Check external references in '+tag+'.';
  const show=async stage=>{
    const edit='button.document-mode[aria-label="编辑"]';
    if(await evaluate('Boolean(document.querySelector('+JSON.stringify(edit)+'))'))await mouseClick(edit);
    await d.observe('.document-ribbon:not([hidden])');
    await mouseClick('.office-file-menu');
    const command='[role=menuitem][aria-label="文档属性"]';
    await d.observe(command);
    await until(()=>evaluate('('+function(css){
      const button=document.querySelector(css);
      button.scrollIntoView({block:'center',behavior:'instant'});
      const r=button.getBoundingClientRect();
      return button.contains(document.elementFromPoint(r.x+r.width/2,r.y+r.height/2));
    }+')('+JSON.stringify(command)+')'),'visible properties command');
    await mouseClick(command);
    const painted=await until(()=>evaluate('('+function(expected,targets){
      const table=[...document.querySelectorAll('.office-properties:not([hidden]) .office-property')];
      const selected=expected.map(parts=>table.find(item=>parts.every(word=>item.innerText.includes(word))));
      if(selected.some(row=>!row||!row.getClientRects().length))return;
      selected[Math.floor(selected.length/2)].scrollIntoView({block:'center'});
      const requests=performance.getEntriesByType('resource').filter(entry=>targets.some(t=>entry.name.includes(t)));
      return {visible:selected.map(row=>row.innerText),requests:requests.map(request=>request.name),
        imported:[...document.querySelectorAll('.document-body p')].some(p=>p.textContent.includes('Downstream Lift Gate Procedure'))};
    }+')('+JSON.stringify(properties)+','+JSON.stringify(targets)+')'),tag+' external references in properties');
    assert.deepEqual(painted.requests,[]);
    assert.equal(painted.imported,false);
    await d.step('properties-'+stage,painted);
    await shot(tag+'-properties-'+stage);
    await mouseClick('.office-properties:not([hidden]) .office-side-title button');
  };
  const verify=async updated=>{
    const current=await d.word();
    assert.equal(current.blocks.filter(b=>b.text===text).length,Number(updated));
    await inspect(current);
  };
  await verify(false);
  await show('open');
  await mouseClick('[role=tab][aria-label="插入"]');
  await d.command('插入段落');await d.observe('.form-popover textarea');
  await valueOf('.form-popover textarea',text);
  await mouseClick('.form-popover button[type=submit]');
  await d.count(1);await verify(true);
  await d.back('撤销',0);await verify(false);
  await d.back('重做',1);await verify(true);
  const surface=name===transform?'.document-body article[data-word-layout="web"]':undefined;
  const saved=await d.save(/^word\/document\.xml$/u,surface);
  for(const p of preserved??(name===frames?[web,webLinks]:[settings,settingsLinks])){
    assert.ok(d.before[p],p);
    assert.deepEqual(saved[p],d.before[p],p);
  }
  await verify(true);await show('cold');
}

export async function linkedFrames(c){
  await cycle(c,frames,'pt13-15-web',frameDocument,[
    ['框架集','Lift gate handover','按行排列'],['框架','Operation log',chapter,'rFrameLog'],
    ['框架集','Relief team','按列排列'],['框架','Relief archive','Unassigned terminal','rFrameArchiveMissing'],
    ['框架说明',description,'rReliefNote'],['Web 设置部件',web],['网页编码','GB18030'],
    ['缺失外部关系','rFrameArchiveMissing',webLinks],
  ],[chapter,description],word=>{
    assert.equal(word.webSettings.partPath,web);
    assert.equal(word.webSettings.encoding,'GB18030');
  });
  c.passed('PT-13','PT-15');
}
export async function linkedTransform(c){
  await cycle(c,transform,'pt19-xslt',transformDocument,[
    ['XML 保存转换',xsl,'WestReachNotice','rTransform'],['另存为 XML 时使用转换','已启用'],
  ],[xsl],word=>{
    assert.equal(word.settings.saveTransform.targetMode,'External');
    assert.equal(word.settings.saveTransform.target,xsl);
    assert.equal(word.settings.flags.useXSLTWhenSaving,true);
    assert.equal(word.settings.saveTransform.resourceId,undefined);
  });
  c.passed('PT-19');
}
export async function linkedHeader(c){
  await cycle(c,letter,'pt18-header',headerDocument,[
    ['邮件合并数据源',rows,'rId88'],['邮件合并表头源',columns,'rHeader'],
  ],[rows,columns],word=>{
    const {dataSource,headerSource,odso}=word.settings.mailMerge;
    assert.deepEqual([dataSource.target,dataSource.targetMode],[rows,'External']);
    assert.deepEqual([headerSource.target,headerSource.targetMode],[columns,'External']);
    assert.deepEqual(odso.fieldMappings.map(m=>[m.name,m.mappedName,m.column]),[['Recipient','Unique',0]]);
    assert.equal(odso.firstRowHeader,false);
    assert.equal(word.mailMergeSource.kind,'external');
  });
  c.passed('PT-18');
}

export const registerFiles=[register],mediaFiles=[attachments];
export async function wordCharacteristics(c){
  await cycle(c,register,'dr09-characteristics',metadata,[
    ['附加特性','InspectionPrecision ≥ 0.1','urn:canal:inspection'],
    ['附加特性','RegistryRevision = A48'],['附加特性','Ledger ≤ 0'],
    ['附加特性','Minimum > 2'],['附加特性','Maximum < 9'],
    ['子文档',chapter,'rGateChapter'],['缺失外部关系','rUnlistedChapter'],
  ],[chapter],word=>{
    const title=word.blocks.find(p=>p.text==='Master Canal Maintenance Register').runs[0];
    assert.deepEqual([title.language,title.eastAsiaLanguage,title.bidiLanguage],['en-CA','zh-Hant-TW','ar-EG']);
  },[attributes,links,'docProps/app.xml']);
  c.passed('DR-09');
}
export async function retainedMedia(c){
  await cycle(c,attachments,'dr10-objects',withMedia,[
    ['嵌入包','word/embeddings/river-reading.xlsx','rEmbedSheet'],
    ['外链对象','rRemoteSheet','按扩展名推断'],['嵌入对象','rOpaqueCapsule','archive-report.bin'],
    ['打印机设置',printer,printerMime],['嵌入音频',wave,'audio/wav'],
    ['外链视频',movie,'movie'],['嵌入视频',alias,'text/plain','内容类型不匹配'],
  ],[movie,'example.org/river/reading.xlsx'],async word=>{
    const item=word.blocks.find(b=>b.drawingKind==='embedded-object');
    assert.equal(item.programId,'Word.Document.8');
    const selector='[data-word-embedded-object="archive-capsule-preview"] img[src]';
    await c.until(()=>c.evaluate('('+function(css){
      const img=document.querySelector(css);
      return img?.naturalWidth>0&&img.naturalHeight>0&&img.alt==='Archive capsule verification scan';
    }+')('+JSON.stringify(selector)+')'),'original opaque object preview');
  },[links,'word/embeddings/river-reading.xlsx','word/embeddings/archive-report.bin','word/media/image1.png',wave,printer,alias]);
  c.passed('DR-10');
}
