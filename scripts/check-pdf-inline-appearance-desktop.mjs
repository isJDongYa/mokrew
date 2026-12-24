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
import { execFile } from 'node:child_process';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { promisify } from 'node:util';

const fixture = 'pdf-ui-visual-native-backgrounds-20261210.pdf';
const stage = '.pdf-stage[data-page="1"]:not([hidden])';
const canvas = stage + ' canvas.pdf-page';
const preview = stage + ' canvas.pdf-inline-page-preview';
const input = stage + ' .pdf-inline-text-input';
const targets = stage + ' [data-pdf-inline-text-target]';

export const pdfInlineAppearanceFixtures = [fixture];
const caretFixture='pdf-ui-native-caret-mixed-direction-20261211.pdf';
export const pdfCaretNavigationFixtures=[caretFixture];

export async function checkPdfCaretNavigationDesktop({activeDocument,call,desktopPid,evaluate,hit,host,openOffice,project,
  reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until}) {
  const keys={Home:36,End:35,ArrowLeft:37,ArrowUp:38,ArrowRight:39,ArrowDown:40,Escape:27,Enter:13};
  const macKeys={Home:115,End:119,ArrowLeft:123,ArrowUp:126,ArrowRight:124,ArrowDown:125,Escape:53,Enter:36};
  const macHelper=process.env.MOKREW_PDF_MACOS_POINTER_HELPER;
  async function key(key,modifiers=0) {
    if (macHelper && process.platform==='darwin') {
      const {stdout}=await promisify(execFile)(macHelper,['--navigation-key',String(desktopPid),String(macKeys[key]),String(modifiers)],{timeout:8000});
      assert.match(stdout,/done navigation key/u);
      return;
    }
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,modifiers,windowsVirtualKeyCode:keys[key]});
  }
  const value=()=>evaluate(ui(input)+'.value');
  const selection=()=>evaluate(`(() => {
    const field=${ui(input)},start=field.selectionStart,end=field.selectionEnd;
    const newline=String.fromCharCode(10), lines=field.value.split(newline), before=field.value.slice(0,start).split(newline);
    const measure=document.createElement('canvas').getContext('2d'), style=getComputedStyle(field);
    measure.font=style.fontSize+' '+style.fontFamily;
    return {start,end,text:field.value.slice(start,end),line:before.length-1,column:before.at(-1).length,
      width:measure.measureText(before.at(-1)).width,lines,focused:document.activeElement===field,lineHeight:style.lineHeight};
  })()`);
  const set=(from,to=from)=>evaluate(ui(input)+'.setSelectionRange('+from+','+to+')');
  const cursor=async()=>(await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor;
  const native=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1,textHitGeometry:true})).content.pages[0];
  async function edit(needle,offset) {
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
    const point=await until(()=>evaluate(`(() => {
      const span=[...document.querySelectorAll(${JSON.stringify(targets)})].find(span=>span.textContent.includes(${JSON.stringify(needle)}));
      if (!span?.firstChild) return;
      const start=span.textContent.indexOf(${JSON.stringify(needle)})+${offset};
      const range=document.createRange();range.setStart(span.firstChild,start);range.setEnd(span.firstChild,start+1);
      const b=range.getBoundingClientRect(),x=b.left+b.width*.32,y=b.top+b.height*.5;
      if(span.contains(document.elementFromPoint(x,y))) return {x,y};
    })()`),'find the actual glyph for '+needle);
    for (const clickCount of [1,2]) {
      await call('Input.dispatchMouseEvent',{type:'mousePressed',...point,button:'left',buttons:1,clickCount});
      await call('Input.dispatchMouseEvent',{type:'mouseReleased',...point,button:'left',clickCount});
    }
    await until(()=>evaluate('document.activeElement==='+ui(input)),'focus the actual native inline editor').catch(async error=>{
      console.log('inline click',needle,point,await evaluate('[document.activeElement?.tagName,document.elementFromPoint('+point.x+','+point.y+')?.outerHTML.slice(0,180)]'));
      await shot('pdf-caret-focus-diagnostic');
      throw error;
    });
  }
  await resize(1510,930);
  await openOffice(caretFixture,canvas);
  await hit('fit the multiline native caret witness','button[aria-label="适应整页"]');
  await hit('enter the live PDF text editor','button.document-mode[aria-label="编辑"]');
  await hit('activate the content text tool','.document-ribbon [role=tab][aria-label="编辑"]');
  const first='Native first line with a stable column';
  const middle='Middle line under the same caret';
  const third='Third line is long enough to return';
  const body=[first,middle,third].join('\n');
  await edit('Native first line',3);
  assert.equal(await value(),body);
  await set(8);
  const origin=await selection();
  await key('ArrowDown');
  const down=await selection();
  assert.equal(down.line,1,JSON.stringify({origin,down}));
  assert.ok(Math.abs(down.width-origin.width)<=14,JSON.stringify({origin,down}));
  await key('ArrowDown',8);
  const selected=await selection();
  assert.ok(selected.text.includes('\n') && selected.end>first.length+middle.length+2,selected);
  await until(()=>evaluate('document.querySelectorAll(".pdf-inline-selection polygon").length===2'),
    'paint two local source-glyph quadrilaterals for the multiline extension');
  await shot('pdf-inline-multiline-native-selection-quadrilaterals');
  await key('ArrowLeft');
  assert.equal((await selection()).start,down.start);
  await key('ArrowUp');
  assert.equal((await selection()).start,origin.start);
  await key('Home');
  assert.equal((await selection()).start,0);
  await key('End');
  const end=await selection();
  assert.ok([first.length,body.length].includes(end.start),JSON.stringify(end));
  await set(first.length);
  await key('ArrowRight',8);
  assert.equal((await selection()).text,'\n');
  await key('ArrowRight');
  assert.equal((await selection()).start,first.length+1);
  await set(first.length+1+middle.length);
  await key('ArrowLeft',process.platform==='darwin'?1:2);
  assert.equal((await selection()).start,first.length+1+middle.lastIndexOf('caret'));
  await shot('pdf-inline-caret-keeps-column-and-line-affinity');
  assert.equal(await cursor(),0);
  await key('Escape');

  await edit('Accent',0);
  const composed=await value();
  const letter=composed.indexOf('Á');
  assert.ok(letter>0,composed);
  await set(letter+2);
  await key('ArrowLeft',8);
  assert.equal((await selection()).text,'Á');
  await until(()=>evaluate('document.querySelectorAll(".pdf-inline-selection polygon").length===1'),
    'paint the compound character as a single native selection quad');
  await shot('pdf-inline-caret-keeps-combining-glyph-cluster');
  await key('Escape');

  await edit('ABC',1);
  const bidi=await value();
  const hebrew=bidi.match(/[\u05d0-\u05ea]+/u);
  assert.ok(hebrew?.[0]?.length===4,bidi);
  await set(hebrew.index+2);
  const caretX=await until(()=>evaluate(`Number(${ui('.pdf-inline-caret')}?.getAttribute('x1')) || undefined`),
    'paint the caret at the current native RTL glyph boundary');
  await key('ArrowLeft',8);
  const rtl=await selection();
  assert.equal(rtl.text,hebrew[0][1]);
  assert.equal(rtl.start,hebrew.index+1);
  const selectedQuad=await until(()=>evaluate(`${ui('.pdf-inline-selection polygon')}?.getAttribute('points')
    .split(' ').map(pair=>pair.split(',').map(Number))`),
    'paint the selected RTL character in the native page coordinate system');
  const bounds=selectedQuad.map(([x])=>x);
  assert.ok(Math.min(...bounds)<caretX-1 && Math.abs(Math.max(...bounds)-caretX)<.01,{bounds,caretX});
  await shot('pdf-inline-rtl-subrange-selection');
  await call('Input.insertText',{text:'ש'});
  const changed=bidi.slice(0,rtl.start)+'ש'+bidi.slice(rtl.end);
  assert.equal(await value(),changed);
  assert.ok((await native()).textItems.some(run=>run.text===bidi));
  await key('Enter',process.platform==='darwin'?4:2);
  await until(async()=> (await native()).textItems.some(run=>run.text===changed),'write the selected RTL glyph replacement into the actual stream');
  assert.equal(await cursor(),1);
  await hit('undo the RTL edit','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async()=> (await native()).textItems.some(run=>run.text===bidi),'restore the complete original RTL run');
  await hit('redo the RTL edit','.office-quick-actions button[aria-label="重做"]:enabled');
  await until(async()=> (await native()).textItems.some(run=>run.text===changed),'repeat the exact native replacement');
  await saveDocument();
  if (savedChecklistSamples) copyFileSync(join(project,caretFixture),join(savedChecklistSamples,'pdf-native-caret-rtl-reopened.pdf'));
  await reopenSavedOffice(caretFixture,canvas);
  assert.ok((await native()).textItems.some(run=>run.text===changed));
  assert.ok((await native()).textItems.some(run=>run.text===composed));
}

export async function checkPdfMixedStyleToolbarDesktop({activeDocument,call,evaluate,hit,host,openOffice,project,
  reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until,valueOf}) {
  const summary='.pdf-text-appearance-summary';
  const format='.document-ribbon button[aria-label="所选文字格式"]';
  const form='.form-popover form';
  const color=form+' input[aria-label="字色（#RRGGBB）"]';
  const selection=()=>evaluate('getSelection().toString()');
  const retained=()=>evaluate(`Array.from(CSS.highlights.get('mokrew-pdf-retained-selection') ?? [],
    range=>range.toString()).join('')`);
  const native=async()=>{
    const {content}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1,textHitGeometry:true});
    const page=content.pages[0], bold=page.textItems.find(item=>item.text==='BOLD ');
    assert.ok(bold,'keep the fully selected middle run and its native contents');
    return page.textItems.filter(item=>Math.abs(item.y-bold.y)<.01).sort((left,right)=>left.x-right.x);
  };
  const cursor=async()=>(await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor;
  const pressed=(type,point)=>call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mouseReleased'?0:1,
    clickCount:type==='mouseMoved'?0:1});
  const history=label=>hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:enabled');
  await resize(1650,985);
  await openOffice(fixture,canvas);
  await hit('fit the page that has mixed native styles','button[aria-label="适应整页"]');
  await hit('enable native PDF editing','button.document-mode[aria-label="编辑"]');
  await hit('show native text properties','.document-ribbon [role=tab][aria-label="编辑"]');
  async function point(word,offset) {
    return until(()=>evaluate(`(() => {
      const span=[...document.querySelectorAll(${JSON.stringify(targets)})].find(item=>item.textContent===${JSON.stringify(word)});
      if(!span?.firstChild) return;
      const range=document.createRange();range.setStart(span.firstChild,${offset});range.setEnd(span.firstChild,${offset+1});
      const b=range.getBoundingClientRect(),x=b.left+b.width*.15,y=b.top+b.height/2;
      if(span===document.elementFromPoint(x,y)) return {x,y};
    })()`),'hit a real source character in '+word);
  }
  const start=await point('Plain ',2),end=await point('Italic',4);
  await pressed('mousePressed',start);
  await pressed('mouseMoved',end);
  await pressed('mouseReleased',end);
  const selected=await until(async()=>{const text=await selection();return text.includes('BOLD') && text;},'select across three genuinely different native runs');
  assert.ok(selected.startsWith('ain') && /Ital/u.test(selected),selected);
  await until(()=>evaluate(`['family','size','color','bold','italic'].every(key=>
    ${ui(summary)}?.querySelector('[data-pdf-text-style="'+key+'"][data-pdf-mixed]'))`),'show the actual mixed values for the selected PDF characters');
  const original=await native();
  const text=original.map(run=>run.text).join('');
  const first=text.indexOf(selected);
  assert.ok(first>0 && first+selected.length<text.length);
  const split=items=>items.flatMap(run=>[...run.text].map(character=>({character,color:run.editorAppearance.color,font:run.fontName,size:run.fontSize})));
  const originalCharacters=split(original);
  const selectionColor=()=>evaluate(`getComputedStyle(${ui(stage+' .pdf-text span')},'::selection').backgroundColor`);
  await evaluate(ui('.document-body.pdf-document')+'.focus({preventScroll:true})');
  assert.equal(await selection(),selected);
  const activeColor=await selectionColor();
  await shot('pdf-mixed-style-summary-for-actual-range');
  await hit('open formatting with the selected PDF range intact',format+':enabled');
  await until(()=>evaluate('Boolean('+ui(color)+')'),'open the actual text appearance form');
  await evaluate(ui(color)+'.focus()');
  assert.equal(await retained(),selected);
  assert.notEqual(await selectionColor(),activeColor);
  await shot('pdf-formatting-panel-keeps-the-unfocused-range');
  await call('Input.insertText',{text:'#1469ac'});
  assert.equal(await evaluate(ui(color)+'.value'),'#1469ac');
  for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await until(()=>evaluate('!'+ui(form)),'cancel formatting without editing a PDF object');
  assert.equal(await selection(),selected);
  assert.equal(await retained(),'');
  assert.equal(await evaluate('document.activeElement==='+ui('.document-body.pdf-document')),true);
  assert.deepEqual(split(await native()),originalCharacters);
  assert.equal(await cursor(),0);

  await hit('reopen formatting for the same selected characters',format+':enabled');
  await until(()=>evaluate('Boolean('+ui(color)+')'),'return to the same selected PDF span');
  await valueOf(color,'#1469ac');
  await hit('apply one color only to the retained selected ranges',form+' button[type="submit"]');
  const ink=[20,105,172].map(channel=>channel/255);
  const isInk=color=>color.every((channel,index)=>Math.abs(channel-ink[index])<.0001);
  const sameColor=(left,right)=>left.every((channel,index)=>Math.abs(channel-right[index])<.0001);
  const selectionLength=selected.length;
  const expected=(runs,changed)=>{
    const characters=split(runs);
    return characters.length===originalCharacters.length && characters.every((item,index)=>{
      const old=originalCharacters[index];
      const inRange=first<=index && index<first+selectionLength;
      return item.character===old.character && item.font===old.font && item.size===old.size
        && (inRange && changed ? isInk(item.color) : sameColor(item.color,old.color));
    });
  };
  await until(async()=> (await cursor())===1 && expected(await native(),true),'style exactly the selected characters in one transaction').catch(async error=>{
    throw new Error(error.message+' · '+JSON.stringify({cursor:await cursor(),notice:await evaluate(ui('#notice')+'?.innerText'),
      runs:(await native()).map(run=>[run.text,run.x,run.fontName,run.editorAppearance?.color])}),{cause:error});
  });
  await until(async()=>await selection()===selected && await evaluate(`${ui(summary+' [data-pdf-text-style="color"]')}?.textContent.includes('#1469AC')`),
    'reproject the selection and show the now-uniform color after the native revision');
  assert.equal(await retained(),'');
  await hit('clear direct formatting in three native runs','.document-ribbon button[aria-label="清除文字直接式样"]:enabled');
  await until(async()=>await cursor()===2&&expected(await native(),false),'restore the three original face, size and color combinations');
  await shot('pdf-mixed-range-cleared');
  await history('撤销');
  await until(async()=>await cursor()===1&&expected(await native(),true),'restore all three styled runs together');
  await shot('pdf-mixed-range-restored');
  await history('重做');
  await until(async()=>await cursor()===2&&expected(await native(),false),'redo the three-run clear');
  await history('撤销');
  await until(async()=>await cursor()===1&&expected(await native(),true),'retain direct formatting for the saved sample');
  await history('撤销');
  await until(async()=> expected(await native(),false),'undo the range formatting');
  await until(()=>evaluate('Boolean('+ui(summary+' [data-pdf-text-style="color"][data-pdf-mixed]')+')'),'return to the mixed contextual value');
  await history('重做');
  await until(async()=>expected(await native(),true),'redo the same native range formatting');
  await saveDocument();
  if(savedChecklistSamples) copyFileSync(join(project,fixture),join(savedChecklistSamples,'pdf-mixed-range-style-reopened.pdf'));
  await reopenSavedOffice(fixture,canvas);
  assert.ok(expected(await native(),true));
  await shot('pdf-mixed-range-style-reopened');
}

export async function checkPdfTextStyleCombosDesktop({activeDocument,call,evaluate,hit,host,openOffice,project,
  reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until}) {
  const hostBody='.document-body.pdf-document';
  const chooser=label=>'.document-ribbon button[aria-label='+JSON.stringify(label)+']';
  const menu='.pdf-text-style-menu';
  const search=menu+' input[role="combobox"]';
  const option=value=>menu+' [role="option"][aria-label='+JSON.stringify(value)+']';
  const preview=stage+' .pdf-text-format-preview';
  const bold='.document-ribbon [data-pdf-style-toggle="bold"]';
  const cursor=async()=> (await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor;
  const content=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1,textHitGeometry:true})).content.pages[0];
  const source=join(project,fixture), original=readFileSync(source);
  const selection=()=>evaluate('getSelection().toString()');
  const key=async(name,code,windowsVirtualKeyCode,modifiers=0)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:name,code,windowsVirtualKeyCode,modifiers});
  };
  async function point(text,index) {
    return until(()=>evaluate(`(() => {
      const run=[...document.querySelectorAll(${JSON.stringify(targets)})].find(node=>node.textContent===${JSON.stringify(text)});
      if(!run?.firstChild) return;
      const box=document.createRange(); box.setStart(run.firstChild,${index});box.setEnd(run.firstChild,${index+1});
      const b=box.getBoundingClientRect(),x=b.left+b.width*.2,y=b.top+b.height*.5;
      if(run===document.elementFromPoint(x,y)) return {x,y};
    })()`),'find the actual native glyph for formatting');
  }
  async function chooserPoint(selector) {
    return until(()=>evaluate(`(() => {const item=${ui(selector)}, b=item?.getBoundingClientRect();
      if(!b?.width) return;
      const x=b.left+b.width/2,y=b.top+b.height/2;
      if(item.contains(document.elementFromPoint(x,y))) return {x,y};
    })()`),'reach the fully visible combobox control');
  }
  await resize(1610,965);
  await openOffice(fixture,canvas);
  await hit('fit the original native PDF','button[aria-label="适应整页"]');
  await hit('edit the live mixed-style page','button.document-mode[aria-label="编辑"]');
  await hit('open native text editing tools','.document-ribbon [role=tab][aria-label="编辑"]');
  assert.equal(await evaluate(ui(bold)+'.disabled'),true);
  const start=await point('Plain ',2),end=await point('Italic',4);
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...start,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...end,button:'left',buttons:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...end,button:'left',clickCount:1});
  const selected=await until(async()=>{
    const phrase=await selection();return phrase.includes('BOLD') && phrase;
  },'select real characters across mixed styles on the page');
  await until(()=>evaluate(ui(bold)+'?.getAttribute("aria-pressed")==="mixed"'),'expose the mixed bold state semantically');
  const letters=async()=> (await content()).textItems.filter(item=>Math.abs(item.y-264)<.01)
    .flatMap(run=>[...run.text].map(ch=>({ch,font:run.fontName,pt:run.fontSize,color:run.editorAppearance.color})));
  const base=await letters(),offset=base.map(letter=>letter.ch).join('').indexOf(selected);
  assert.ok(offset>0 && selected.includes('BOLD') && selected.includes('Ital'));
  const sized=base.map((item,i)=>i>=offset && i<offset+selected.length?{...item,pt:8}:item);
  await hit('open the PDF font combobox with the range retained',chooser('选择字体')+':enabled');
  await until(()=>evaluate('document.activeElement==='+ui(search)),'focus the actual filter editor');
  await call('Input.insertText',{text:'Tim'});
  await until(()=>evaluate('Boolean('+ui(option('Times'))+') && document.querySelectorAll('+JSON.stringify(menu+' [role=option]')+').length===1'),
    'filter the actual available font options');
  const times=await chooserPoint(option('Times'));
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...await chooserPoint(search)});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...times});
  const projection=await until(()=>evaluate(`(${ui(preview)}?.naturalWidth>0 && 'rendered') || ${ui(menu+' .pdf-text-style-feedback')}?.textContent`),
    'preview the real candidate font on the page without writing it').catch(async error=>{
    await shot('pdf-font-hover-preview-unavailable');
    throw new Error(error.message+' '+JSON.stringify(await evaluate(`({focus:document.activeElement?.outerHTML.slice(0,350),
      option:${ui(option('Times'))}?.outerHTML,preview:${ui(preview)}?.src.slice(0,80),mode:${ui(hostBody)}?.dataset.pdfTool})`)),{cause:error});
  });
  assert.equal(projection,'rendered');
  assert.equal(await cursor(),0);
  await shot('pdf-font-combo-filter-and-native-hover-preview');
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...await chooserPoint(search)});
  await until(()=>evaluate('!'+ui(preview)),'remove the temporary appearance on leaving the option');
  await key('Escape','Escape',27);
  await until(async()=>await selection()===selected && !await evaluate('Boolean('+ui(menu)+')'),'restore the exact selected text on Escape')
    .catch(async error=>{
      await shot('pdf-format-combobox-dismissal-state');
      throw new Error(error.message+' '+JSON.stringify({selected,actual:await selection(),
        ui:await evaluate(`({focus:document.activeElement?.outerHTML.slice(0,220), held:${ui(hostBody)}?.hasAttribute('data-pdf-selection-held'),
          menu:Boolean(${ui(menu)}), values:document.querySelector('.pdf-selection-status')?.textContent})`)}),{cause:error});
    });
  assert.equal(await cursor(),0);

  await hit('open the editable native font sizes',chooser('选择字号')+':enabled');
  const list=menu+' [role=listbox]';
  const scrollPoint=await chooserPoint(list);
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...scrollPoint});
  await call('Input.dispatchMouseEvent',{type:'mouseWheel',...scrollPoint,deltaX:0,deltaY:250});
  await until(()=>evaluate(ui(list)+'.scrollTop>40'),'scroll the actual options list inside the popup');
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...await chooserPoint(search)});
  await key('ArrowDown','ArrowDown',40);
  await until(()=>evaluate(ui(search)+'?.getAttribute("aria-activedescendant")==='+ui(option('8'))+'?.id'),'move the active option with the keyboard');
  await key('ArrowDown','ArrowDown',40);
  await key('ArrowUp','ArrowUp',38);
  await key('Enter','Enter',13);
  await until(async()=> (await cursor())===1 && (await content()).textItems.some(item=>item.text.includes('BOLD') && item.fontSize===8),
    'write the one selected native font size after confirming the active option');
  await until(async()=>await selection()===selected,'restore the same text range after the font-size revision');
  await until(()=>evaluate(ui(chooser('选择字号'))+'?.getAttribute("aria-description")==="8"'),
    'refresh the font-size control to the common value of the painted selected range').catch(async error=>{
    throw new Error(error.message+' '+JSON.stringify(await evaluate(`({selection:getSelection().toString(),
      control:${ui(chooser('选择字号'))}?.getAttribute('aria-description'), summary:document.querySelector('.pdf-text-appearance-summary')?.textContent})`)),{cause:error});
  });
  assert.deepEqual(await letters(),sized);
  for(const property of ['family','color'])assert.ok(await evaluate('Boolean(document.querySelector(\'.pdf-text-appearance-summary [data-pdf-text-style="'+property+'"][data-pdf-mixed]\'))'));
  const form='.form-popover form';
  await hit('review the mixed colors without changing them',chooser('所选文字格式')+':enabled');
  await until(()=>evaluate('Boolean('+ui(form+' input[aria-label="字色（#RRGGBB）"]')+')'),'open color after setting only size');
  await key('Escape','Escape',27);
  await until(async()=>await selection()===selected && !await evaluate('Boolean('+ui(form)+')'),'cancel the color editor with the selected phrase intact');
  assert.deepEqual(await letters(),sized);
  assert.equal(await cursor(),1);
  await shot('pdf-L047-preserve-mixed-attributes');
  for(const [name,count,expected] of [['撤销',0,base],['重做',1,sized]]){
    await hit(name,'.office-quick-actions button[aria-label="'+name+'"]:enabled');
    await until(async()=>await cursor()===count && await selection()===selected && JSON.stringify(await letters())===JSON.stringify(expected),'size only '+name);
  }
  await until(()=>evaluate(ui(chooser('选择字号'))+'?.getAttribute("aria-description")==="8"'),'wait for the redone size to reach the active ribbon');
  await hit('reopen font sizes showing the current value',chooser('选择字号')+':enabled');
  await until(()=>evaluate(ui(option('8'))+'?.getAttribute("aria-selected")==="true"'),'identify the current size in the combobox');
  await key('Escape','Escape',27);
  await evaluate(ui(hostBody)+'.focus({preventScroll:true})');
  await key('b','KeyB',66,process.platform==='darwin'?4:2);
  await until(async()=> (await cursor())===2 && await evaluate(ui(bold)+'?.getAttribute("aria-pressed")==="true"'),
    'apply bold once to the retained range and synchronize the toolbar with the keyboard');
  assert.deepEqual(readFileSync(source),original);
  await hit('undo the one bold transaction','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async()=> (await cursor())===1 && await evaluate(ui(bold)+'?.getAttribute("aria-pressed")==="mixed"'),'restore the original mixed styling after undo');
  await hit('redo the one bold transaction','.office-quick-actions button[aria-label="重做"]:enabled');
  await until(async()=> (await cursor())===2,'restore the actual bold transaction');
  await saveDocument();
  if (savedChecklistSamples) copyFileSync(source,join(savedChecklistSamples,'pdf-font-choice-and-keyboard-formatting-reopened.pdf'));
  await reopenSavedOffice(fixture,canvas);
  assert.ok((await content()).textItems.some(item=>item.text.includes('BOLD') && item.fontSize===8 && item.editorAppearance.bold));
  await shot('pdf-size-and-bold-from-keyboard-reopened');
}

export async function checkPdfMixedStyleDraftDesktop(context) {
  const {activeDocument,call,evaluate,hit,host,openOffice,project,
    reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until,visualWidth}=context;
  const native=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1,textHitGeometry:true})).content.pages[0];
  const cursor=async()=>(await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor;
  const keys=(type,key,code,windowsVirtualKeyCode,modifiers=0)=>call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode,modifiers});
  const text=()=>evaluate(ui(input)+'.value');
  const history=label=>hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:enabled');
  const sameBlock=async()=>{
    const page=await native();
    const parent=page.textBlocks.find(block=>block.text.includes('Italic'));
    return page.textItems.filter(item=>item.textBlockId===parent?.id);
  };
  async function paste(value,start,end) {
    return evaluate(`(() => {
      const input=${ui(input)}, value=${JSON.stringify(value)};
      const clipboard=new DataTransfer();
      clipboard.setData('text/plain',value);
      input.setSelectionRange(${start},${end});
      if(!input.dispatchEvent(new ClipboardEvent('paste',{clipboardData:clipboard,bubbles:true,cancelable:true}))) return false;
      if(!input.dispatchEvent(new InputEvent('beforeinput',{inputType:'insertFromPaste',data:value,bubbles:true,cancelable:true}))) return false;
      input.setRangeText(value,${start},${end},'end');
      input.dispatchEvent(new InputEvent('input',{inputType:'insertFromPaste',data:value,bubbles:true}));
      return true;
    })()`);
  }
  await resize(1490,985);
  await openOffice(fixture,canvas);
  await hit('fit the styled PDF page','button[aria-label="适应整页"]');
  await hit('enable the native content editor','button.document-mode[aria-label="编辑"]');
  await hit('show native content tools','.document-ribbon [role=tab][aria-label="编辑"]');
  const bold='BOLD ';
  const original=await sameBlock();
  assert.deepEqual(original.map(run=>run.text),['Plain ',bold,'Italic']);
  const target=await until(()=>evaluate(`(() => {
    const span=[...document.querySelectorAll(${JSON.stringify(targets)})].find(node=>node.textContent===${JSON.stringify(bold)});
    const b=span?.getBoundingClientRect();
    if(!b?.width) return;
    const x=b.left+b.width/2,y=b.top+b.height/2;
    if(span.contains(document.elementFromPoint(x,y))) return {x,y};
  })()`),'hit the actual bold glyphs in the mixed line');
  for(const clickCount of [1,2]) {
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...target,button:'left',buttons:1,clickCount});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...target,button:'left',clickCount});
  }
  await until(()=>evaluate(`document.activeElement===${ui(input)}`),'open the live in-place mixed-style input');
  await evaluate(ui(input)+'.setSelectionRange(4,8)');
  for(const type of ['keyDown','keyUp']) await keys(type,'Delete','Delete',46);
  assert.equal(await text(),'PlaiLD Italic');
  await evaluate(ui(input)+'.setSelectionRange(5,5)');
  for (const text of ['z','zh']) {
    await call('Input.imeSetComposition',{text,selectionStart:text.length,selectionEnd:text.length});
    assert.equal(await evaluate(ui(input)+'.value'),'PlaiL'+text+'D Italic');
    assert.equal(await cursor(),0);
    assert.deepEqual((await sameBlock()).map(run=>run.text),original.map(run=>run.text));
  }
  await shot('pdf-mixed-style-uncommitted-composition');
  await call('Input.insertText',{text:'Z'});
  assert.equal(await text(),'PlaiLZD Italic');
  assert.equal(await paste('-X',6,7),true);
  assert.equal(await text(),'PlaiLZ-X Italic');
  await until(()=>evaluate('Boolean('+ui(preview)+')'),'paint the native draft for the continuous mixed-style change');
  assert.deepEqual((await sameBlock()).map(run=>run.text),original.map(run=>run.text));
  assert.equal(await cursor(),0);
  if(visualWidth){
    const {exposePdfRibbonCommand}=await import('./check-pdf-local-desktop.mjs');
    await exposePdfRibbonCommand(context,'清除文字直接式样');
  }
  const bounds=await evaluate(`(()=>{
    const summary=document.querySelector('.office-group-popup .pdf-text-appearance-summary,.document-ribbon .pdf-text-appearance-summary');
    const box=document.querySelector('.office-group-popup [aria-label="清除文字直接式样"],.document-ribbon [aria-label="清除文字直接式样"]').getBoundingClientRect();
    const values=[...summary.querySelectorAll('[data-pdf-text-style]')].map(entry=>{
      const range=document.createRange();range.selectNodeContents(entry);
      const b=range.getBoundingClientRect();
      return {text:entry.textContent,left:b.left,top:b.top,width:b.width,height:b.height,
        overlap:Math.max(0,Math.min(b.right,box.right)-Math.max(b.left,box.left))*Math.max(0,Math.min(b.bottom,box.bottom)-Math.max(b.top,box.top)),
        reachable:entry.contains(document.elementFromPoint(b.left+b.width/2,b.top+b.height/2))};
    });
    summary.focus({preventScroll:true});
    return {size:[innerWidth,innerHeight],values,keyboard:document.activeElement===summary};
  })()`);
  console.log('PDF-L-045',JSON.stringify(bounds));
  assert.deepEqual(bounds.size,visualWidth===416?[1280,900]:visualWidth===1460?[1460,980]:[1490,985]);
  assert.equal(bounds.values.length,5);
  assert.ok(bounds.keyboard && bounds.values.every(item=>item.reachable && !item.overlap && item.width>0 && item.height>0));
  if(visualWidth&&await evaluate('!!'+ui('.office-group-popup'))){
    await shot('pdf-mixed-appearance-expanded');
    for(const type of ['keyDown','keyUp'])await keys(type,'Escape','Escape',27);
  }
  await evaluate(ui(input)+'.focus({preventScroll:true})');
  await shot('pdf-mixed-style-cross-run-delete-and-paste');
  for(const type of ['keyDown','keyUp']) await keys(type,'Enter','Enter',13,process.platform==='darwin'?4:2);
  const committed=await until(async()=>{
    const actual=await sameBlock();
    return actual.length===3 && actual[1].text==='LZ-X ' && actual;
  },'write the native text in the appropriate three source styles');
  assert.equal(await cursor(),1);
  assert.deepEqual(committed.map(run=>run.text),['Plai','LZ-X ','Italic']);
  const appearance=run=>[run.fontName,run.fontSize,run.editorAppearance?.bold,run.editorAppearance?.italic,run.editorAppearance?.color,
    run.transform.slice(0,4),run.y];
  assert.deepEqual(committed.map(appearance),original.map(appearance));
  assert.equal(committed[2].text,original[2].text);
  await history('撤销');
  await until(async()=> (await sameBlock()).map(run=>run.text).join('')==='Plain BOLD Italic','undo the entire set of changes once');
  await history('重做');
  await until(async()=> (await sameBlock()).map(run=>run.text).join('')==='PlaiLZ-X Italic','redo the complete mixed line');
  await saveDocument();
  if(savedChecklistSamples) copyFileSync(join(project,fixture),join(savedChecklistSamples,'pdf-mixed-style-continuous-draft-saved.pdf'));
  await reopenSavedOffice(fixture,canvas);
  const reopened=await sameBlock();
  assert.deepEqual(reopened.map(appearance),original.map(appearance));
  assert.deepEqual(reopened.map(run=>run.text),committed.map(run=>run.text));
  await shot('pdf-mixed-style-continuous-draft-reopened');
  await hit('edit the saved mixed block','button.document-mode[aria-label="编辑"]');
  await hit('show the native content tools again','.document-ribbon [role=tab][aria-label="编辑"]');
  const multiline=async()=>{
    const anchor=await until(()=>evaluate('(()=>{const n=[...document.querySelectorAll('+JSON.stringify(targets)+')].find(n=>n.textContent==="LZ-X ");if(!n)return;n.scrollIntoView({block:"nearest"});const b=n.getBoundingClientRect();return {x:b.left+b.width/2,y:b.top+b.height/2}})()'),'select the saved bold run');
    for(const clickCount of [1,2]) {
      await call('Input.dispatchMouseEvent',{type:'mousePressed',...anchor,button:'left',buttons:1,clickCount});
      await call('Input.dispatchMouseEvent',{type:'mouseReleased',...anchor,button:'left',clickCount});
    }
    await until(()=>evaluate('document.activeElement==='+ui(input)),'open mixed multiline input');
    assert.equal(await paste('First\nSecond',6,7),true);
    assert.equal(await text(),'PlaiLZFirst\nSecondX Italic');
  };
  const initialCursor=await cursor();
  const spanHeight=()=>evaluate(`(()=>{
    const n=[...document.querySelectorAll(${JSON.stringify(targets)})].find(s=>s.textContent==='LZ-X ');
    const r=n?.getBoundingClientRect(),p=${ui(canvas)}?.getBoundingClientRect();
    return r?.width && p?.height ? (p.bottom-r.top)*380/p.height:undefined;
  })()`);
  const firstHeight=await until(spanHeight,'measure the actual bold span before the move');
  await multiline();
  const collision=await until(()=>evaluate(ui(stage+' .pdf-inline-text-error:not([hidden])')+'?.textContent'),'prevent the third line from hitting the image');
  assert.match(collision,/19–20.*图片/);
  assert.equal(await cursor(),initialCursor);
  assert.equal(await text(),'PlaiLZFirst\nSecondX Italic');
  await shot('pdf-mixed-image-collision');
  for(const type of ['keyDown','keyUp'])await keys(type,'Escape','Escape',27);
  await until(()=>evaluate('!'+ui(input)),'cancel the rejected draft');
  const move=stage+' .pdf-text-block-transform [data-pdf-text-block-handle="move"]';
  const mouse=(type,at,buttons)=>call('Input.dispatchMouseEvent',{type,...at,button:'left',buttons,clickCount:1,
    modifiers:context.visualWidth?1:0});
  const grip=await until(()=>evaluate(`(()=>{
    const n=${ui(move)},p=${ui(canvas)}.getBoundingClientRect(),r=n?.getBoundingClientRect();
    if(!r?.width)return;
    return {x:r.left+r.width/2,y:r.top+r.height/2,scale:p.height/380};
  })()`),'get the native block move handle');
  // The third baseline at 208.8 pt intersects the photograph (top 212).
  // On measured-width runs move beside it while retaining the original Y.
  const beside=!!context.visualWidth;
  const start={x:grip.x,y:grip.y},end=beside?{x:grip.x+224*grip.scale,y:grip.y}:{x:grip.x,y:grip.y-12*grip.scale};
  await mouse('mousePressed',start,1);
  await mouse('mouseMoved',end,1);
  await until(()=>evaluate('Boolean('+ui(stage+' .pdf-text-block-transform[data-pdf-text-block-dragging="move"]')+')'),'preview the text block clear of the image');
  await mouse('mouseReleased',end,0);
  const moved=await until(async()=>{
    const run=(await sameBlock())[0];
    return run && Math.abs(run.y-(beside?264:276))<1 && Math.abs(run.x-(beside?274:50))<1 && run;
  },'explicitly move the block into the free space next to the image').catch(async error=>{
    await shot('pdf-mixed-free-space-diagnostic');
    console.error('Mixed block location',JSON.stringify({grip,start,end,runs:(await sameBlock()).map(r=>[r.x,r.y])}));
    throw error;
  });
  const painted=async ({x,y})=>{
    const rev=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.astRevision.revision;
    const shown=await evaluate(ui(stage+' .pdf-surface')+'?.dataset.pdfRevision');
    if (String(rev)!==shown) return false;
    const css=await spanHeight();
    const first=(await sameBlock())[0];
    if(!css || !first || Math.abs(first.y-y)>.01 || Math.abs(first.x-x)>.01)return false;
    console.log('mixed frame',JSON.stringify({y,css,firstHeight,rev,shown}));
    assert.ok(Math.abs(css-firstHeight-(y-264))<.8);
    return true;
  };
  await until(()=>painted(moved),'show the shifted block before undo');
  await history('撤销');
  await until(()=>painted({x:50,y:264}),'show the original block before redo');
  await history('重做');
  await until(()=>painted(moved),'observe the actual shifted block before reopening input');
  await multiline();
  await until(()=>evaluate('Boolean('+ui(preview)+')'),'project all styled lines before committing').catch(async e=>{
    console.log('multiline preview detail',await evaluate(ui(stage+' .pdf-inline-text-error')+'?.textContent'),await cursor(),await sameBlock().then(r=>r.map(t=>[t.text,t.x,t.y])));
    await shot('pdf-mixed-failure');
    throw e;
  });
  await shot('pdf-mixed-multiline-paste-preview');
  for (const type of ['keyDown','keyUp']) await keys(type,'Enter','Enter',13,process.platform==='darwin'?4:2);
  const expected='PlaiLZFirst\nSecondX Italic';
  const checkLines=async()=>{
    const page=await native();
    const block=page.textBlocks.find(item=>item.text===expected);
    if (!block) return;
    const runs=page.textItems.filter(item=>item.textBlockId===block.id);
    assert.deepEqual(runs.map(run=>run.text),['Plai','LZFirst','SecondX ','Italic']);
    assert.deepEqual(runs.map(run=>appearance(run).slice(0,-1)),[0,1,1,2].map(i=>appearance(original[i]).slice(0,-1)));
    assert.ok(runs[0].y>runs[2].y && runs[2].y>runs[3].y && runs[0].x===runs[3].x);
    if(beside)for(const [i,baseline] of [264,264,236.4,208.8].entries())
      assert.ok(Math.abs(runs[i].y-baseline)<.01 && runs[i].x>262);
    return runs.map(run=>[run.x,run.y]);
  };
  const hasLines=async()=> (await native()).textBlocks.some(block=>block.text===expected);
  await until(hasLines,'commit the mixed multiline edit');
  const positions=await checkLines();
  await history('撤销');
  await until(async()=> (await sameBlock()).map(run=>run.text).join('')==='PlaiLZ-X Italic','undo the newlines');
  await history('重做');
  await until(hasLines,'redo the multiline change');
  assert.deepEqual(await checkLines(),positions);
  await saveDocument();
  if(savedChecklistSamples) copyFileSync(join(project,fixture),join(savedChecklistSamples,'pdf-mixed-native-newlines.pdf'));
  await reopenSavedOffice(fixture,canvas);
  assert.deepEqual(await checkLines(),positions);
  await shot('pdf-mixed-multiline-paste-reopened');
}

export async function checkPdfCoreInlineDesktop(context) {
  return checkPdfInlineAppearanceDesktop({...context,coreNative:true});
}

export async function checkPdfInlineAppearanceDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, openOffice, project, reopenSavedOffice, resize,
    savedChecklistSamples, saveDocument, shot, ui, until } = context;
  const source = join(project, fixture);
  const original = readFileSync(source);
  if (context.coreNative) copyFileSync(source,join(savedChecklistSamples,'original.pdf'));
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const native = async () => (await host.runtime.dispatch('document.preview', {
    id: await activeDocument(), page: 1, textHitGeometry: true,
  })).content.pages[0];
  const key = async (key, code, modifiers = 0) => {
    const event = { key, code, modifiers, windowsVirtualKeyCode: key === 'Escape' ? 27 : 13 };
    await call('Input.dispatchKeyEvent', { type: 'keyDown', ...event });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', ...event });
  };
  async function openInline(text, block = text) {
    const at = await evaluate(`(() => {
      const target = [...document.querySelectorAll(${JSON.stringify(targets)})]
        .find(span => span.textContent === ${JSON.stringify(text)});
      if (!target) throw new Error('Editable PDF text is missing');
      target.scrollIntoView({ block:'center', inline:'nearest' });
      const range = document.createRange();
      range.setStart(target.firstChild, 0);
      range.setEnd(target.firstChild, Math.min(2, target.textContent.length));
      const rectangle = range.getBoundingClientRect();
      return { x: rectangle.x + rectangle.width / 2, y: rectangle.y + rectangle.height / 2 };
    })()`);
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...at });
    for (const clickCount of [1, 2]) {
      await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...at, button: 'left', buttons: 1, clickCount });
      await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...at, button: 'left', clickCount });
    }
    await until(() => evaluate(`document.activeElement === ${ui(input)} && ${ui(input)}.value === ${JSON.stringify(block)}`),
      'double click opens native text in place: ' + text);
  }
  async function theme(label, value) {
    await hit('open desktop settings', '#activity [data-rail-view="account"]');
    await hit('open preferences', '.management-home button[aria-label="设置"]');
    await hit('open appearance preferences', '.settings-tabs button[aria-label="常规"]');
    await hit(label, '.theme-options button[aria-label=' + JSON.stringify(label) + ']');
    await hit('apply the theme', '.management-footer .primary-button');
    await until(() => evaluate('document.documentElement.dataset.theme === ' + JSON.stringify(value)), 'apply the saved theme');
    await hit('return to the PDF draft', '.management-header button[aria-label="关闭管理中心"]');
  }
  async function compareDraft() {
    return evaluate(`(() => {
      const original = ${ui(canvas)};
      const changed = ${ui(preview)};
      const pixel = (canvas, x, y) => Array.from(canvas.getContext('2d').getImageData(
        Math.round(x / 510 * canvas.width), Math.round((380 - y) / 380 * canvas.height), 1, 1).data);
      const samples = [[38, 317], [42, 156], [225, 166], [44, 250], [480, 44]];
      const pixels = samples.map(([x,y]) => [pixel(original,x,y),pixel(changed,x,y)]);
      const a = original.getContext('2d').getImageData(0,0,original.width,original.height).data;
      const b = changed.getContext('2d').getImageData(0,0,changed.width,changed.height).data;
      let differences = 0;
      for (let index=0;index<a.length;index+=4) {
        if (a[index]!==b[index] || a[index+1]!==b[index+1] || a[index+2]!==b[index+2] || a[index+3]!==b[index+3]) differences++;
      }
      return { pixels, differences, sameSize: a.length===b.length, inputBackground: getComputedStyle(${ui(input)}).backgroundColor };
    })()`);
  }
  const replacements = context.coreNative ? [
    ['White native text', 'White nXative text', 'dark-paper',7],
    ['Image base', 'Imagxe base', 'image-paper',4],
    ['BOLD ', 'BOLD+ ', 'mixed-style'],
    ['Turn type', 'TurnX type', 'rotated-glyph',4],
  ] : [
    ['White native text', 'Bright native text', 'dark-paper'],
    ['Image base', 'Image note', 'image-paper'],
    ['BOLD ', 'BOLD+ ', 'mixed-style'],
    ['Turn type', 'Turn angle', 'rotated-glyph'],
  ];
  await resize(1440, 940);
  await openOffice(fixture, canvas);
  await hit('switch the PDF to native editing', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate(`document.querySelectorAll(${JSON.stringify(targets)}).length === 7`), 'render all native text runs');
  const before = await native();
  for (const [from, to, tag, at] of replacements) {
    const cursor = (await status()).cursor;
    if (tag === 'mixed-style') {
      await openInline(from, 'Plain BOLD Italic');
      await evaluate(ui(input) + '.setSelectionRange(6,11)');
    } else {
      await openInline(from);
      await evaluate(ui(input) + (at===undefined ? '.select()' : '.setSelectionRange('+at+','+at+')'));
    }
    await call('Input.insertText', { text: at===undefined ? to : to[at] });
    await until(() => evaluate('Boolean(' + ui(preview) + ')'), 'paint the native text draft over its PDF background');
    const draft = await compareDraft();
    assert.ok(draft.sameSize && draft.differences > 25, 'native preview paints the changed glyphs ' + tag + ' ' + JSON.stringify(draft));
    for (const [sourcePixel, draftPixel] of draft.pixels) assert.deepEqual(sourcePixel, draftPixel);
    assert.equal(draft.inputBackground, 'rgba(0, 0, 0, 0)');
    assert.equal((await status()).cursor, cursor);
    await shot('pdf-inline-' + tag);
    if (tag === 'dark-paper') {
      await theme('浅色', 'light');
      assert.equal(await evaluate(ui(input) + '?.value'), to);
      assert.equal((await status()).cursor, cursor);
      assert.deepEqual((await compareDraft()).pixels, draft.pixels);
      await shot('pdf-inline-dark-paper-light-theme');
      if(context.coreNative) {
        await evaluate(ui(input)+'.focus()');
        await key('Escape','Escape');
        await until(()=>evaluate('!'+ui(input)+' && !'+ui(preview)),'remove the white draft after changing theme');
        assert.ok((await native()).textItems.some(r=>r.text===from && r.fontSize===20));
        assert.equal((await status()).cursor,cursor);
        await openInline(from);
        await evaluate(ui(input)+'.setSelectionRange(7,7)');
        await call('Input.insertText',{text:'X'});
        await until(()=>evaluate('Boolean('+ui(preview)+')'),'type over the restored dark background');
        assert.equal(await evaluate(ui(input)+'.value'),to);
      }
      await theme('深色', 'dark');
      await evaluate(ui(input) + '.focus()');
    }
    if(context.coreNative && tag==='rotated-glyph'){
      const caret=()=>evaluate(`(()=>{const c=document.querySelector('.pdf-inline-caret');if(!c)return;
        const b=c.getBoundingClientRect();return {x:b.left+b.width/2,y:b.top+b.height/2};})()`);
      const end=await until(caret,'tail of inserted X');
      await evaluate(ui(input)+'.setSelectionRange(4,4)');
      const start=await until(async()=>{const p=await caret();return p && end.x>p.x+3 && p},'start of inserted X');
      const angle=Math.atan2(start.y-end.y,end.x-start.x)*180/Math.PI;
      console.log('PDF-L042 baseline',angle);
      assert.ok(Math.abs(angle-31)<.25);
      for(const [type,p] of [['mousePressed',start],['mouseMoved',end],['mouseReleased',end]]) {
        await call('Input.dispatchMouseEvent',{...p,type,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:type==='mouseMoved'?0:1});
      }
      await until(()=>evaluate(`(()=>{const i=${ui(input)};return i?.value.slice(i.selectionStart,i.selectionEnd)==='X' && !!document.querySelector('.pdf-inline-selection polygon')})()`),'drag select only the new rotated glyph');
      await shot('pdf-L042-selected-rotated-X');
    }
    if(context.coreNative && tag==='image-paper'){
      assert.ok(await evaluate('!document.querySelector(".pdf-image-transform")'));
      const point=await evaluate(`(()=>{const b=${ui(canvas)}.getBoundingClientRect();return {x:b.left+b.width*224/510,y:b.top+b.height*226/380}})()`);
      for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
    } else await key('Enter', 'Enter', process.platform === 'darwin' ? 4 : 2);
    await until(async () => (await status()).cursor === cursor + 1 &&
      (await native()).textItems.some(item => item.text === to), 'commit the typed source text once');
    await until(() => evaluate(`!${ui(input)} && [...document.querySelectorAll(${JSON.stringify(targets)})]
      .some(span => span.textContent === ${JSON.stringify(to)})`), 'display the committed PDF revision before the next gesture');
    if(context.coreNative && tag==='image-paper'){
      await until(()=>evaluate('document.querySelectorAll(".pdf-image-transform-handle").length===8'),'select the underlying image only after leaving white text');
      assert.deepEqual((await native()).images[0].transform,before.images[0].transform);
      assert.equal((await status()).cursor,cursor+1);
      await shot('pdf-L041-text-to-image');
    }
    if (context.coreNative) {
      for (const [action,expected,count] of [['撤销',from,cursor],['重做',to,cursor+1]]) {
        await hit(action+tag,'.office-quick-actions button[aria-label="'+action+'"]:enabled');
        await until(async()=> (await status()).cursor===count && (await native()).textItems.some(item=>item.text===expected)
          && await evaluate(`[...document.querySelectorAll(${JSON.stringify(targets)})].some(span=>span.textContent===${JSON.stringify(expected)})`),
          'history and rendered hit targets for '+tag+' '+action);
      }
    }
  }
  await openInline('Unchanged footer');
  await evaluate(ui(input) + '.select()');
  await call('Input.insertText', { text: 'This draft is cancelled' });
  await until(() => evaluate('Boolean(' + ui(preview) + ')'), 'paint a cancellable preview');
  const cursor = (await status()).cursor;
  await key('Escape', 'Escape');
  await until(() => evaluate('!' + ui(input) + ' && !' + ui(preview)), 'remove the cancelled input and preview');
  assert.equal((await status()).cursor, cursor);
  await hit('undo the rotated text edit', '.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async () => (await native()).textItems.some(item => item.text === 'Turn type'), 'restore the original rotated text');
  await hit('redo the rotated text edit', '.office-quick-actions button[aria-label="重做"]:enabled');
  await until(async () => (await native()).textItems.some(item => item.text === replacements.at(-1)[1]), 'restore the new rotated text');
  assert.deepEqual(readFileSync(source), original, 'preview and unsaved edits leave the fixture copy intact');
  await saveDocument();
  const written = readFileSync(source);
  assert.deepEqual(written.subarray(0, original.length), original, 'native text edits produce an incremental revision');
  if (savedChecklistSamples) copyFileSync(source, join(savedChecklistSamples, 'pdf-inline-appearance-saved.pdf'));
  await reopenSavedOffice(fixture, canvas);
  const reopened = await native();
  const expected = new Map(replacements.map(([from, to]) => [from, to]));
  for (const previous of before.textItems) {
    const current = reopened.textItems.find(item => item.text === (expected.get(previous.text) ?? previous.text));
    assert.ok(current, previous.text);
    assert.equal(current.fontName, previous.fontName);
    assert.equal(current.fontSize, previous.fontSize);
    assert.deepEqual(current.transform.slice(0, 4), previous.transform.slice(0, 4), previous.text);
  }
  assert.equal(reopened.images.length, before.images.length);
  if (context.coreNative) {
    const saved = join(savedChecklistSamples, 'pdf-inline-appearance-saved.pdf');
    const {stdout}=await promisify(execFile)(process.env.MOKREW_PDF_VERIFY_PYTHON??'python3',['-c',`import sys,hashlib,pymupdf,json
def facts(doc):
 p=doc[0]
 texts=[(s['text'],s['font'],s['color'],s['size'],list(l['dir']),list(s['origin'])) for b in p.get_text('dict')['blocks'] for l in b.get('lines',[]) for s in l['spans']]
 images=[hashlib.sha256(doc.xref_stream(i[0])).hexdigest() for i in p.get_images()]
 return texts,images
a,b=[pymupdf.open(f) for f in sys.argv[1:3]]
changes=dict(json.loads(sys.argv[3]))
x,u=facts(a)
y,v=facts(b)
assert len(x)==len(y)==7 and u==v and len(v)==1
for i,j in zip(x,y):
 assert changes.get(i[0],i[0])==j[0] and i[1:5]==j[1:5],(i,j)
 if i[0]!='Italic': assert i[5]==j[5]
assert y[0][2]==y[4][2]==0xffffff and abs(y[5][4][1])>.5
assert a[0].get_drawings()==b[0].get_drawings()
assert not b[0].get_links() and not list(b[0].annots())
print(json.dumps(dict(image=v,spans=y)))`,join(savedChecklistSamples,'original.pdf'),saved,
      JSON.stringify(replacements.map(([from,to])=>[from,to]))]);
    console.log(stdout.trim());
  }
  await shot('pdf-inline-appearance-reopened');
  console.log('Reopened native PDF: verified dark background, image background, mixed style runs, rotated glyphs, cancel and history.');
}
