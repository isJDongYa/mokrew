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
import {execFile} from 'node:child_process';
import {promisify} from 'node:util';
import {writeFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {setTimeout as sleep} from 'node:timers/promises';

const headings='pdf-ua1-headings-192ac3aad5f0c1.pdf',table='pdf-archival-pdf-ua-1-ef190bce71cf2.pdf';
const figures=['pdf-ua1-illustration-b35f4efa03b713.pdf','pdf-ua1-replacement-8a3e3b60a6ded9.pdf'];
const archive='pdf-2a-table-4696c21a16eb60.pdf';
const split='pdf-ua2-link-40b3ba4ed424e2.pdf';
const ua2=process.env.MOKREW_PDF_UA2_READING==='1';
export const pdfReadingStandardFiles=ua2?[split]:[headings,...figures,table,archive];

export async function checkPdfReadingStandardDesktop(ctx) {
  const {desktopPid,call,savedChecklistSamples:dir,evaluate,hit,openOffice,project,resize,shot,toggleMax,ui,until,valueOf}=ctx;
  const helper=process.env.MOKREW_PDF_VOICEOVER_FOCUS_HELPER;
  const execute=promisify(execFile);
  const os=async(...args)=>(await execute(helper,args,{timeout:6500})).stdout.trim();
  const readerPid=()=>execute('/usr/bin/pgrep',['-x','VoiceOver']).then(({stdout})=>stdout.trim(),error=>{
    if(error.code===1)return '';
    throw error;
  });
  const voice=async source=>{
    assert.ok(proof.readerPid && await readerPid()===proof.readerPid,'The original test reader session must still be running');
    if(source!=='quit')assert.equal(await os('--frontmost'),pid);
    return (await execute('/usr/bin/osascript',['-e','tell application id "com.apple.VoiceOver"\n'+source+'\nend tell'],{timeout:8000})).stdout.trim();
  };
  const proof={desktopPid,reader:helper?'macOS VoiceOver':'Chromium',pages:[],phrases:[]};
  const record=()=>writeFileSync(join(dir,'ua-reading.json'),JSON.stringify(proof,null,2)+'\n');
  const pane='.pdf-accessible-reading[open]';
  const article=pane+' article';
  const activation='button[aria-label="辅助阅读"]';
  const pid=String(desktopPid);
  const front=helper?await os('--frontmost'):undefined;
  async function listen(selector,label,lang) {
    const current=article+' '+selector;
    const focused=await evaluate(`(() => {
      const item=${ui(current)};
      if (!item.hasAttribute('tabindex')) item.tabIndex=-1;
      item.focus();
      return document.activeElement===item;
    })()`);
    assert.ok(focused);
    if (!helper) return;
    await sleep(180);
    assert.equal(await os('--frontmost'),pid);
    const native=JSON.parse(await os('--focused-accessibility',pid));
    proof.lastFocused={selector,label,native};
    record();
    const announce=()=>voice('tell commander to perform command "move voiceover cursor to keyboard focus"\ndelay 0.3\ntell commander to perform command "describe item with keyboard focus"\ndelay 0.6\nreturn content of last phrase');
    assert.equal(await os('--frontmost'),pid);
    const first=await announce();
    const retried=!first||first==='missing value'||/已在后台开启|opened in the background/iu.test(first);
    if(retried) await sleep(850);
    const phrase=retried ? await announce() : first;
    assert.equal(await os('--frontmost'),pid);
    proof.phrases.push({label,lang,native,phrase,retried,...(retried?{interruption:first}:{})});
    record();
    if (lang) assert.equal(native.AXLanguage,lang);
  }
  try {
    if (helper) {
      assert.equal(await execute('/usr/bin/pgrep',['-fx','.*VoiceOver Quickstart.app/Contents/MacOS/VoiceOver Quickstart']).then(()=>true,()=>false),false);
      assert.equal(await readerPid(),'','Leave an existing reader session untouched');
      await execute('/usr/bin/open',['-a','/System/Library/CoreServices/VoiceOver.app']);
      proof.started=true;
      for(let i=0;i<41;i++) {
        await sleep(350);
        proof.welcome=await os('--reader-welcome');
        if(proof.welcome)break;
      }
      record();
      proof.readerPid=await until(readerPid,'launch VoiceOver',10000);
      assert.match(proof.readerPid,/^\d+$/);
      await sleep(1600);
      assert.equal(await readerPid(),proof.readerPid,'The reader session ended');
      assert.equal(await os('--activate',pid),pid);
    }
    await call('Accessibility.enable');
    await resize(1440,990);
    for (const file of pdfReadingStandardFiles) {
      const input=readFileSync(join(project,file));
      await openOffice(file,'.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page');
      await hit('open accessible PDF',activation);
      await until(()=>evaluate(`Boolean(${ui(article+' > *')} && !${ui(pane)}.hasAttribute('aria-busy'))`),'open the structured article');
      const {nodes}=await call('Accessibility.getFullAXTree');
      const roles=nodes.filter(n=>!n.ignored && ['heading','image','figure','table','cell','rowheader','columnheader','paragraph'].includes(n.role?.value))
        .map(n=>[n.role.value,n.name?.value,n.properties?.find(p=>p.name==='level')?.value?.value]);
      const data=await evaluate(`(() => {
        const a=${ui(article)};
        const blocks=[...a.querySelectorAll('h1,h2,h3,p')].map(el=>[el.localName,el.lang,el.textContent]);
        const cells=[...a.querySelectorAll('td')].map(td=>[td.textContent,td.rowSpan,td.headers.split(' ').filter(Boolean).map(id=>document.getElementById(id).textContent)]);
        return {blocks,cells,html:a.outerHTML,text:a.textContent,lang:a.lang};
      })()`);
      proof.pages.push({file,roles,...data});
      record();
      await shot('ua-reading-'+file.slice(0,-4));
      assert.equal(data.lang,file===archive?'fr-CA':'en-US');
      if (file===split) {
        const first='The quick brown fox jumps over the lazy dog. The quick brown fox jumps over the lazy dog. The';
        const rest=['quick brown fox jumps over the lazy dog','Some text','Just a bit more text','And some more text'];
        const link='[role=link]';
        const pageText=()=>evaluate(`[...${ui(article)}.querySelectorAll('p')].map(p=>p.textContent.trim())`);
        const ready=()=>evaluate(`!${ui(pane)}.hasAttribute('aria-busy')`);
        const verifyLinks=async labels=>{
          const {nodes}=await call('Accessibility.getFullAXTree');
          const links=nodes.filter(n=>!n.ignored && n.role?.value==='link').map(n=>n.name?.value?.trim());
          proof.links??=[];
          proof.links.push(links);
          record();
          assert.deepEqual(links,labels);
        };
        assert.deepEqual(await pageText(),[first]);
        await verifyLinks([first]);
        if (helper) {
          await evaluate(ui(pane+' button[aria-label="下一页"]')+'.focus()');
          await voice('tell commander to perform command "move voiceover cursor to keyboard focus"\ndelay 0.6\ntell commander to perform command "describe item with keyboard focus"\ndelay 1.1');
        }
        await listen(link,first,'en-US');
        await hit('go to the structure destination of the tagged link',article+' '+link);
        await until(async()=>await ready() && (await pageText()).length===4,'load the second page of the same structure element');
        assert.deepEqual(await pageText(),rest);
        assert.equal(await evaluate('document.activeElement.textContent.trim()'),rest[2]);
        proof.second=await evaluate(ui(article)+'.outerHTML');
        await verifyLinks(rest.slice(0,2));
        await shot('ua2-link-second-page');
        for(const [index,text] of rest.entries()) {
          const selector='p:nth-of-type('+(index+1)+')'+(index<2?' '+link:'');
          await listen(selector,text,'en-US');
        }
        await hit('return to the first page in the reader',pane+' button[aria-label="上一页"]');
        await until(async()=>await ready() && (await pageText()).length===1,'restore first page only');
        assert.deepEqual(await pageText(),[first]);
        await evaluate(ui(article+' '+link)+'.focus()');
        for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
        await until(async()=>await ready() && (await pageText()).length===4,'keyboard activation');
        assert.deepEqual(await pageText(),rest);
        assert.equal(await evaluate('document.activeElement.textContent.trim()'),rest[2]);
        proof.keyboard=true;
        record();
      } else if (file===headings) {
        if (helper) {
          await evaluate('('+ui(pane+' select')+').focus()');
          assert.equal(await os('--frontmost'),pid);
          await voice('tell commander to perform command "move voiceover cursor to keyboard focus"\ndelay 0.6\ntell commander to perform command "describe item with keyboard focus"\ndelay 1.1');
        }
        const truth=[['p','en-US','Numbered headings'],['h1','en-US','Heading level 1'],['h2','es-ES','Nivel 2'],['p','es-ES','Nivel 1'],['h3','en-US','Heading level 3'],['p','en-US','Heading 3']];
        assert.deepEqual(data.blocks,truth);
        let index=0;
        for (const [tag,lang,label] of truth) {
          let target=tag;
          if (tag!=='p') {
            const level=Number(tag[1]);
            assert.ok(roles.some(([role,text,n])=>role==='heading' && n===level && text===label));
            await valueOf(pane+' select',String(level-1));
            await until(()=>evaluate(`document.activeElement===${ui(article+' '+tag)}`),'jump to '+label);
          } else target='p:nth-of-type('+(++index)+')';
          await listen(target,label,lang);
        }
      } else if (file===table || file===archive) {
        assert.equal(data.html.includes('lang="'+(file===table?'fr-CA':'en-US')+'"'),false);
        assert.deepEqual(data.cells[0],['',2,[]]);
        assert.equal(data.cells.length,10);
        for (let i=0;i<9;i++) {
          const heads=['TH1','TH'+(2+i%3),i<6?'TH5':'TH6'];
          const text='TD'+(i+1),label=[...heads,text].join(' ');
          assert.deepEqual(data.cells[i+1],[text,1,heads]);
          assert.ok(roles.some(([role,name])=>role==='cell' && name===heads.join(' ')),label);
          if (file===table) await listen('tr:nth-child('+(3+Math.floor(i/3))+') td:nth-of-type('+(1+i%3)+')',label);
        }
      } else {
        const label='Logo of Dual lab sprl';
        assert.ok(data.text.endsWith(label+' company'));
        assert.equal(data.text.split(label).length,2);
        assert.deepEqual(roles.filter(([role])=>role==='image').map(r=>r[1]),[label]);
        await listen('figure',label);
      }
      await hit('close the accessible article',pane+' button[aria-label="关闭"]');
      await until(()=>evaluate(`!${ui(pane)} && document.activeElement===${ui(activation)}`),'restore focus to reading control');
      assert.deepEqual(readFileSync(join(project,file)),input);
      await toggleMax(false);
    }
    if(helper) {
      assert.equal(proof.phrases.length,ua2?5:17);
      for(const {label,phrase} of proof.phrases) {
        const normalized=text=>text.toLowerCase().replace(/[^a-z0-9]/gu,'');
        assert.equal(normalized(phrase).split(normalized(label)).length,2,label+' '+phrase);
        if (label.startsWith('TH1')) {
          assert.equal(phrase.split(label.slice(-3)).length,2,phrase);
          assert.doesNotMatch(phrase,/空白|blank/iu);
        }
        const heading=/^Heading level (\d)|^Nivel (2)/u.exec(label);
        if (heading) assert.match(phrase,new RegExp('(标题级别|level)\\s*'+(heading[1]??heading[2]),'iu'));
      }
    }
  } finally {
    record();
    if (proof.started) {
      if (proof.readerPid && await readerPid()===proof.readerPid) {
        await voice('quit').catch(async error=>{if (await readerPid()===proof.readerPid) throw error});
      }
      if (!await readerPid()) await os('--reader-exit');
    }
    if (proof.started && front && front!=='0' && front!==pid && await os('--frontmost')===pid) await os('--activate',front).catch(()=>undefined);
  }
}
