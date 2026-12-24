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
import {execFileSync} from 'node:child_process';
import {existsSync,readFileSync,writeFileSync,mkdirSync,renameSync,copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {editReady,tool,stateOf,doubleClick,stage,page,reader,action} from './check-pdf-core-metrics-desktop.mjs';
const file='pdf-core-mokrew-k095-rise-lines-20261214-ff36.pdf';
export const pdfCoreLineFixtures=[file];
const visible=stage(1),input=visible+' .pdf-inline-text-input';
const detail=visible+' canvas.pdf-inline-page-preview';
const preview='dialog.pdf-print-preview[open]';

export async function checkPdfCoreLineMetricsDesktop(ctx) {
  const {evaluate,host,ui,hit,call,project,savedChecklistSamples,until,shot,activeDocument,workspace,firstChat,
    saveDocument,reopenSavedOffice}=ctx;
  const downloads=join(project,'pdf-k091-output'),dest=savedChecklistSamples??downloads;
  mkdirSync(downloads,{recursive:true});
  const original=readFileSync(join(project,file));
  const id=await editReady(ctx,file,1);
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:downloads});
  const snapshot=async doc=>(await tool(ctx,'document_read',{id:doc,pdf:{scope:'text',page:1,order:'drawing',glyphDetails:true}})).content.items;
  const history=async direction=>host.runtime.dispatch('document.command',{id,workspace:workspace.id,session:firstChat.id,direction});
  const status=()=>host.runtime.dispatch('document.status',{id});
  const key=async(key,code,modifiers=0)=>{
    for (const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode:code,modifiers});
  };
  const visibleRun=text=>evaluate(`[...document.querySelectorAll(${JSON.stringify(visible+' .pdf-text span')})].some(n=>n.textContent===${JSON.stringify(text)})`);
  async function capture(label){
    const expected=label==='boundary'?'Xink':'DD';
    await until(async()=>await visibleRun(expected)&&await evaluate('Boolean('+ui('button.document-mode[aria-label="编辑"]')+')'),'observe the reading surface for '+label);
    await until(()=>evaluate('!'+ui('dialog.pdf-print-preview[open]')),'wait for prior print session to close');
    await hit('open actual-size print',reader+' '+action('打印预览'));
    const control=caption=>preview+' .panel-toolbar '+action(caption)+':enabled';
    await until(()=>evaluate('Boolean('+ui(control('导出打印版 PDF'))+')&& Boolean('+ui(preview+' [data-pdf-print-page="1"] img')+'?.naturalWidth)'),'render actual page '+label,22000).catch(async error=>{
        await shot('pdf-k091-failure-'+label);
        console.log('Print diagnostic',await evaluate('document.body.innerText.slice(-520)'));
        throw error;
      });
    await shot('pdf-k091-'+label);
    await hit('export actual-size print',control('导出打印版 PDF'));
    const name=join(downloads,file.replace('.pdf','-print.pdf'));
    await until(()=>existsSync(name)&&readFileSync(name).subarray(-128).toString('latin1').trimEnd().endsWith('%%EOF'),'finish the PDF spool file',30000);
    renameSync(name,join(dest,label+'.pdf'));
    await hit('close print',control('关闭'));
  }
  const first=await snapshot(id),initial=await stateOf(ctx,1);
  const target=await until(()=>evaluate(`(()=>{
    const span=[...document.querySelectorAll(${JSON.stringify(visible+' [data-pdf-inline-text-target]')})].find(s=>s.textContent==='BOLD');
    const r=span?.getBoundingClientRect();
    if(!r?.width)return;
    return {x:r.left+r.width*.37,y:r.top+r.height*.5};
  })()`),'hit the large styled block');
  await doubleClick(ctx,target);
  await until(()=>evaluate(ui(input)+'?.value==="BOLDink2jBIG"'),'open all five styles in the same text input');
  await evaluate(ui(input)+'.setSelectionRange(4,4)');
  await call('Input.insertText',{text:'X'});
  assert.equal(await evaluate(ui(input)+'.value'),'BOLDXink2jBIG');
  await evaluate(ui(input)+'.setSelectionRange(4,5)');
  await key('Delete',46);
  assert.equal(await evaluate(ui(input)+'.value'),'BOLDink2jBIG');
  await evaluate(`(()=>{
    const t=${ui(input)},clipboard=new DataTransfer();
    clipboard.setData('text/plain','X');t.setSelectionRange(4,4);
    if(t.dispatchEvent(new ClipboardEvent('paste',{clipboardData:clipboard,bubbles:true,cancelable:true})) &&
       t.dispatchEvent(new InputEvent('beforeinput',{inputType:'insertFromPaste',data:'X',bubbles:true,cancelable:true}))) {
      t.setRangeText('X',4,4,'end');t.dispatchEvent(new InputEvent('input',{inputType:'insertFromPaste',data:'X',bubbles:true}));
    }
  })()`);
  await until(()=>evaluate(ui(input)+'?.value==="BOLDXink2jBIG"&&Boolean('+ui(detail)+')'),'preview actual text at style boundary');
  assert.deepEqual(await stateOf(ctx,1),initial);
  await shot('pdf-k095-script-draft');
  await key('Enter',13,process.platform==='darwin'?4:2);
  await until(()=>evaluate('!'+ui(input)),'publish styled insertion');
  const mixed=await stateOf(ctx,1),changed=await snapshot(id);
  const style=r=>[r.fontName,r.fontSize,r.style,r.y,r.transform.slice(0,4)];
  assert.deepEqual(changed.map(style),first.map(style));
  assert.deepEqual(changed.map(r=>r.text),first.map(r=>r.text==='ink'?'Xink':r.text));
  for(const [name,y] of [['2',374],['j',334],['BIG',352]])assert.equal(changed.find(r=>r.text===name).y,y);
  await history('undo');assert.deepEqual(await stateOf(ctx,1),initial);
  await history('redo');assert.deepEqual(await stateOf(ctx,1),mixed);
  await hit('read the current draft for print','button.document-mode[aria-label="只读"]');
  await capture('boundary');
  await hit('edit at the exact width','button.document-mode[aria-label="编辑"]');
  await until(async()=>(await status()).mode==='edit' && await visibleRun('Xink') &&
    await evaluate('Boolean('+ui(visible+' [data-office-pdf-text]')+')'),'editor selects the current text nodes after changing mode');
  const rows=await snapshot(id);
  const append=(key,text,runTexts)=>({operation:'setTextBlockGeometry',pageNumber:1,text,runTexts,
    target:rows.find(r=>r.text===key).editTarget});
  const edits=[append('AA B','AA BB'),append('CC ','CC DD',['CC ','DD'])];
  const revision=(await status()).revision;
  const previews=[];
  for (const edit of edits){
    const draft=(await host.runtime.dispatch('document.preview',{id,view:'inline-text-draft',page:1,edit})).content.pages[0];
    const row=draft.textItems.find(r=>r.text===edit.text.slice(-2));
    previews.push([row.text,row.x,row.y,row.width]);
  }
  assert.deepEqual(previews,[['BB',48,631,24],['DD',48,496,24]]);
  const command={id,revision,edit:{operation:'batch',edits}};
  const planned=(await tool(ctx,'document_edit',{...command,previewOnly:true,previewPage:1})).content;
  writeFileSync(join(dest,'preview.png'),Buffer.from(planned.image,'base64'));
  assert.deepEqual(await stateOf(ctx,1),mixed);
  await tool(ctx,'document_edit',command);
  const active=await stateOf(ctx,1);
  assert.deepEqual(active.slice(0,4).map(r=>r.slice(0,4)),[['AA ',48,655,36],['BB',48,631,24],['CC ',48,520,36],['DD',48,496,24]]);
  await history('undo');assert.deepEqual(await stateOf(ctx,1),mixed);
  await history('redo');assert.deepEqual(await stateOf(ctx,1),active);
  await until(()=>visibleRun('DD'),'observe the reflowed page after redo');
  await hit('print the unsaved AST','button.document-mode[aria-label="只读"]');
  await capture('active');
  assert.deepEqual(readFileSync(join(project,file)),original);
  await hit('return to the editor','button.document-mode[aria-label="编辑"]');
  await until(async()=>(await status()).mode==='edit' && await visibleRun('DD'),'return to the reflowed document');
  await saveDocument();
  copyFileSync(join(project,file),join(dest,'saved.pdf'));
  await reopenSavedOffice(file,page(1));
  const reopened=await stateOf(ctx,1);
  assert.deepEqual(reopened,active);
  if(await evaluate('Boolean('+ui('button.document-mode[aria-label="只读"]')+')'))await hit('return to reading','button.document-mode[aria-label="只读"]');
  await capture('reopened');
  const proof=JSON.parse(execFileSync('python3',['-c',`import pymupdf as m,sys,json,hashlib,io
from pathlib import Path
from PIL import Image
root=Path(sys.argv[1])
def printed(label):
 d=m.open(root/(label+'.pdf'));p=d[0]
 assert len(d)==1 and abs(p.rect.width-480)<.2 and abs(p.rect.height-720)<.2
 b=p.get_pixmap(matrix=m.Matrix(2,2),colorspace=m.csRGB)
 return Image.frombytes('RGB',(b.width,b.height),b.samples)
def inspect(im,wrap):
 im=im.convert('L').point(lambda p:255 if p<130 else 0)
 sx,sy=im.width/480,im.height/720
 def box(x0,y0,x1,y1):
  l,t,r,b=round(x0*sx),round((720-y1)*sy),round(x1*sx),round((720-y0)*sy)
  ext=im.crop((l,t,r,b)).getbbox()
  return ext and [(l+ext[0])/sx,720-(t+ext[3])/sy,(l+ext[2])/sx,720-(t+ext[1])/sy]
 rows=[]
 for y in (655,520):
  first=box(22,y-5,125,y+20)
  last=box(22,y-30,125,y-6)
  assert abs(first[0]-48)<3 and abs(first[1]-y)<2 and abs(first[2]-(72 if wrap else 96))<3,(first,y)
  if wrap: assert last and abs(last[0]-48)<3 and abs(last[1]-y+24)<2 and abs(last[2]-72)<3,last
  else: assert last is None,last
  rows.append([first,last])
 for x,y,w in ((140,374,14),(153,334,12),(166,352,72)):
  ink=box(x,y-8,x+w,y+32)
  assert ink and ink[1]<y+2 and ink[3]>y+9,ink
  rows.append(ink)
 return rows
result={}
for label in ['boundary','active','reopened','preview']:
 im=Image.open(root/'preview.png') if label=='preview' else printed(label)
 result[label]=dict(size=im.size,sha=hashlib.sha256(im.tobytes()).hexdigest(),ink=inspect(im,label!='boundary'))
assert result['active']==result['reopened']
print(json.dumps(result))`,dest],{encoding:'utf8'}));
  writeFileSync(join(dest,'print.json'),JSON.stringify({file,previews,proof,active,reopened,initial,mixed}));
  console.log('PDF-K-091/095 exact width and printed glyph positions verified on live and reopened pages');
}
