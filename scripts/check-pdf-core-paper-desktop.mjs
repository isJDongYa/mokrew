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
import {execFileSync} from 'node:child_process';
import {existsSync,mkdirSync,readFileSync,renameSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';

const source='pdf-59-canal-print-range-and-paper.pdf';
export const pdfCorePaperFixtures=[source];
const button=caption=>'button[aria-label='+JSON.stringify(caption)+']';
const reader='.document-reading-controls:not([hidden])';
const stage='.pdf-stage[data-page="2"]:not([hidden])';
const canvas=stage+' canvas.pdf-page';
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');

export async function checkPdfCorePaperDesktop(ctx){
  const {openOffice,resize,project,call,hit,until,evaluate,ui,shot,savedChecklistSamples,
    valueOf,activeDocument,host,workspace,firstChat,selectChat,rail}=ctx;
  const original=readFileSync(join(project,source));
  const downloads=join(project,'paper');
  mkdirSync(downloads,{recursive:true});
  const dest=savedChecklistSamples??downloads;
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:downloads});
  await resize(1510,980);
  const chat='[data-session='+JSON.stringify(firstChat.id)+'] .tree-label';
  if(!await evaluate('Boolean('+ui(chat)+')')) await rail('sessions');
  await until(()=>evaluate('Boolean('+ui(chat)+')'),'select the owner of the local PDF');
  await selectChat(firstChat.id);
  if(!await evaluate('Boolean('+ui('.file-list')+')'))await rail('files');
  await openOffice(source,'.pdf-stage[data-page="1"] canvas.pdf-page');
  const id=await activeDocument();
  const invoke=async(name,input)=>{
    let response=await host.runtime.dispatch('tool.invoke',{name,input,workspace:workspace.id,session:firstChat.id});
    if(response.detailResource)response=JSON.parse(host.runtime.resources.bytes(response.detailResource));
    assert.equal(response.ok,true,response.text);
    return response;
  };
  const initial=JSON.parse((await invoke('document_read',{id,pdf:{scope:'text-sources',page:2}})).text).content;
  assert.ok(initial.items.some(row=>row.text?.includes('Rotate')));
  const agent=async(label,mode)=>{
    const input={id,page:2,...(mode?{imageMode:'page',dpi:144,snapshot:initial.snapshot}:{})};
    const resource=(await invoke('document_render',input)).resources[0];
    const data=host.runtime.resources.bytes(resource);
    assert.equal(data.subarray(1,4).toString(),'PNG');
    writeFileSync(join(dest,label+(mode?'-export':'-agent')+'.png'),data);
    return sha(data);
  };
  const theme=()=>evaluate('document.documentElement.dataset.theme');
  const change=async next=>{
    await hit('open local settings','#activity [data-rail-view="account"]');
    await hit('open workbench settings','.management-home '+button('设置'));
    await hit('open general settings','.settings-tabs '+button('常规'));
    await hit('select '+next,'.theme-options '+button(next==='light'?'浅色':'深色'));
    await hit('apply local theme','.management-footer .primary-button');
    await until(async()=>await theme()===next,'apply '+next);
    await hit('return to PDF','.management-header '+button('关闭管理中心'));
  };
  const print=async label=>{
    const dialog='dialog.pdf-print-preview[open]';
    const tool=text=>dialog+' .panel-toolbar '+button(text)+':enabled';
    await hit('open print preview while checking temporary layers',reader+' '+button('打印预览'));
    await until(()=>evaluate('Boolean('+ui(tool('导出打印版 PDF'))+')&&Boolean('+ui(dialog+' [data-pdf-print-page="2"] img')+'?.naturalWidth)'),'render the annotated second page');
    await hit('export print output',tool('导出打印版 PDF'));
    const temp=join(downloads,source.replace('.pdf','-print.pdf'));
    await until(()=>existsSync(temp)&&readFileSync(temp).subarray(-128).toString('latin1').trimEnd().endsWith('%%EOF'),'receive print file',30000);
    const file=join(dest,label+'-print.pdf');
    renameSync(temp,file);
    await hit('close print preview',tool('关闭'));
    const data=execFileSync('pdftoppm',['-r','96','-f','2','-l','2','-png',file]);
    assert.equal(data.subarray(1,4).toString(),'PNG');
    writeFileSync(join(dest,label+'-print.png'),data);
    return sha(data);
  };
  const overlay=stage+' .pdf-active-search > i';
  const select=async()=>{
    const find=reader+' input[type=search]';
    await evaluate(ui(find)+'.focus();'+ui(find)+'.select()');
    await call('Input.insertText',{text:'Rotate'});
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
    await until(()=>evaluate('Boolean('+ui(overlay)+') && window.getSelection().toString().toLowerCase()==="rotate"'),'select a real occurrence on page 2');
  };
  const ready=async()=>until(()=>evaluate(`(()=>{
    const c=${ui(canvas)};
    if(!c?.width || !c.height)return;
    const pixel=Array.from(c.getContext('2d').getImageData(Math.round(c.width*412/540),Math.round(c.height*(1-89/320)),1,1).data);
    return pixel[0]>248&&pixel[1]<5&&pixel[2]>248&&pixel[3]===255&&pixel;
  })()`),'real magenta square on the underlying page');
  const results=[];
  async function capture(label,selected){
    const pixel=await ready();
    const screen=await evaluate(`(()=>{
      const c=${ui(canvas)},style=getComputedStyle(c),mark=${ui(overlay)};
      const rect=c.getBoundingClientRect();
      return {data:c.toDataURL(),pixelSize:[c.width,c.height],display:[rect.width,rect.height],
        filter:style.filter,opacity:style.opacity,mark:mark&&getComputedStyle(mark).borderColor,
        selection:window.getSelection().toString(),theme:document.documentElement.dataset.theme};
    })()`);
    const bytes=Buffer.from(screen.data.split(',')[1],'base64');
    delete screen.data;
    writeFileSync(join(dest,label+'-canvas.png'),bytes);
    assert.equal(screen.filter,'none');
    assert.equal(screen.opacity,'1');
    assert.equal(Boolean(screen.mark),selected);
    if(selected)assert.equal(screen.selection.toLowerCase(),'rotate');
    await shot('pdf-k079-'+label);
    const agentImage=await agent(label,false);
    const exported=await agent(label,true);
    const printed=await print(label);
    const hashes={paper:sha(bytes),agentImage,exported,printed};
    results.push({label,screen,pixel,hashes});
    writeFileSync(join(dest,'paper.json'),JSON.stringify({source,sha:sha(original),results},null,2));
    assert.deepEqual(hashes,results[0].hashes);
  }
  // Settings may open a side panel. Compare at the same device scale
  // so a fit-width resize cannot masquerade as recolouring the PDF.
  const fixZoom=async()=>{
    await valueOf(reader+' input[data-zoom]','100');
    await until(()=>evaluate(ui('.pdf-zoom-status')+'?.textContent==="100%"'),'use the same scale in both themes');
  };
  const originalTheme=await theme();
  await fixZoom();
  await valueOf(reader+' input[type=number]','2');
  await ready();
  await capture('clean-'+originalTheme,false);
  await select();
  await capture('selected-'+originalTheme,true);
  const other=originalTheme==='light'?'dark':'light';
  await change(other);
  await fixZoom();
  await select();
  await capture('selected-'+other,true);
  assert.notEqual(results[1].screen.theme,results[2].screen.theme);
  await change(originalTheme);
  await call('Page.setDownloadBehavior',{behavior:'default'});
  assert.deepEqual(readFileSync(join(project,source)),original);
  console.log('PDF-K-079 paper, Agent rendering, exported PNG and actual print PDF verified '+JSON.stringify(results[0].hashes));
}
