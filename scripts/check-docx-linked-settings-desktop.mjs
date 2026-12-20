import assert from 'node:assert/strict';
import {setup} from './check-docx-region-transfer-desktop.mjs';
import {frames,transform,letter,web,webLinks,settings,settingsLinks,chapter,description,columns,rows,xsl,
  frameDocument,transformDocument,headerDocument} from './docx-linked-settings.mjs';

export const framesFiles=[frames],transformFiles=[transform],headerFiles=[letter];
async function cycle(c,name,tag,derive,properties,targets,inspect){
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
    inspect(current);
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
  for(const p of name===frames?[web,webLinks]:[settings,settingsLinks]){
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
