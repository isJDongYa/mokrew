import assert from 'node:assert/strict';
import {readFileSync,existsSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {useMacInput} from './check-pdf-ime-desktop.mjs';
import {monitorLocalWriting} from './check-docx-local-writing-desktop.mjs';

export const fixtures=['docx-01-operations-handbook.docx','docx-21-valve-handover-table-layout.docx'];
export async function checkMenus(c){
  const d=localDocxDriver(c),[name,other]=fixtures;
  const helper=process.env.MOKREW_DOCX_NATIVE_MENU_HELPER;
  assert.ok(helper&&process.platform==='darwin'&&process.env.MOKREW_TEST_DESKTOP_VISIBLE==='1');
  const path=join(c.savedChecklistSamples,'menu-items.json');
  const menu=()=>existsSync(path)?JSON.parse(readFileSync(path,'utf8')):[];
  const rows=[];
  const find=(label,enabled=true)=>c.until(async()=>menu().find(item=>item.route.at(-1)===label&&item.enabled===enabled&&item.visible),
    'native menu '+label+' enabled='+enabled);
  const snapshot=()=>c.evaluate('({text:getSelection().toString(),direction:getSelection().direction})');
  const bytes=()=>readFileSync(join(c.project,name));
  const xml=()=>strFromU8(unzipSync(bytes())['word/document.xml']);
  const control=readFileSync(join(c.project,other));
  await monitorLocalWriting(c.evaluate);
  await d.scenario(name);
  const line=d.line('E0000000');
  await d.clickGlyph(line,1);
  const original=await d.text(line),before=await d.status(),prior=await d.word();
  const block=word=>word.blocks.find(x=>x.id==='word:para:E0000000');
  assert.equal(original,'北湾观测站运行手册');
  const title=value=>'北湾'+value+'运行手册';
  const styles=b=>(b.runs??[]).map(r=>[r.text,r.bold,r.fontSize,r.color,r.eastAsiaFont]);
  let updated,formatted,flags;
  const restored=await useMacInput(helper,c.desktopPid,async send=>{
    async function invoke(command,label,shortcut){
      const item=await find(label),id=rows.length+1;
      if(shortcut)assert.equal(item.accelerator,'Command+'+shortcut);
      rows.push({id,...item,command});
      d.record('native-dispatch',null,rows);
      await send(command);
    }
    await find('无法撤销',false);await find('无法重做',false);
    d.record('native-initial',null,menu());
    await d.select(line,line,2,5,true);
    const selection=await snapshot();
    assert.deepEqual(selection,{text:'观测站',direction:'backward'});
    await d.typing('值班台');await d.expect(line,title('值班台'));
    for(const method of ['menu','shortcut']){
      await invoke(method+'Undo','撤销','Z');
      await d.expect(line,original);await find('无法撤销',false);
      assert.equal((await d.status()).cursor,before.cursor);
      assert.deepEqual(styles(block(await d.word())),styles(block(prior)));
      assert.deepEqual(await snapshot(),selection);
      await invoke(method+'Redo','重做','Y');
      await d.expect(line,title('值班台'));await find('无法重做',false);
      assert.equal((await d.status()).cursor,before.cursor+1);
      await c.shot('native-'+method+'-redo');
    }
    await invoke('shortcutUndo','撤销','Z');await d.expect(line,original);await find('重做');
    await d.typing('巡检站');updated=title('巡检站');await d.expect(line,updated);
    await find('无法重做',false);
    await send('shortcutRedo');await d.expect(line,updated);assert.equal((await d.status()).cursor,before.cursor+1);
    const caret=await d.cursor();
    await invoke('shortcutSave','保存','S');
    await c.until(async()=>!(await d.status()).dirty,'keyboard saved');
    assert.deepEqual(await d.cursor(),caret);
    assert.ok(xml().includes('巡检站'));assert.ok(!xml().includes('值班台'));
    await d.select(line,line,2,5,true);
    const beforeFormat=await d.word();
    const firstStyle=block(beforeFormat).runs[0]?.bold;
    const cursor=(await d.status()).cursor;
    await invoke('menuBold','加粗');
    await c.until(async()=>(await d.status()).cursor===cursor+1,'toggle selected glyphs');
    formatted=block(await d.word());
    flags=formatted.runs.flatMap(r=>Array.from(r.text,()=>!!r.bold));
    assert.deepEqual(flags.slice(1,6),[!!firstStyle,!firstStyle,!firstStyle,!firstStyle,!!firstStyle]);
    await c.shot('native-menu-bold');
    await invoke('menuUndo','撤销');await c.until(async()=>(await d.status()).cursor===cursor,'native undo');
    await invoke('menuRedo','重做');await c.until(async()=>(await d.status()).cursor===cursor+1,'native redo');
    await find('无法重做',false);const range=await snapshot();
    await invoke('menuSave','保存','S');await c.until(async()=>!(await d.status()).dirty,'menu saved');
    assert.deepEqual(await snapshot(),range);
  });
  await c.reopenSavedOffice(name,line);
  await d.expect(line,updated);
  const saved=await d.word();
  assert.deepEqual(styles(block(saved)),styles(formatted));
  assert.deepEqual(saved.blocks.slice(1).map(styles),prior.blocks.slice(1).map(styles));
  assert.deepEqual(readFileSync(join(c.project,other)),control);
  await c.shot('native-menu-reopened');
  const requests=await c.evaluate('(()=>{const {actions,blocked,restore}=window.docxLocalWriting;restore();return {actions,blocked}})()');
  assert.deepEqual(requests.blocked,[]);
  d.record('native-execution',null,{name,rows,original,updated,flags,restored,requests});
  c.passed('UI-N016','UI-N030','UI-N031');
}
