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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strFromU8,strToU8} from 'fflate';
import {getDocument} from 'pdfjs-dist/legacy/build/pdf.mjs';
import {readFontFixtures as files} from './check-docx-read-paper-desktop.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {collectDownloads} from './check-docx-theme-print-desktop.mjs';
export {files};
const theme='word/theme/theme1.xml';
const embedded='Echo Ink Fixture Metric';
const faces=['Hiragino Sans GB','Hiragino Mincho ProN'];
const base='Ae\u0301汉，字سلام42';
const page='.document-body .office-page[data-document-page="1"]';
const preview='.word-print-preview[open] .word-print-sheets .word-print-paper';
const selector=' p[data-paragraph]';
function glyphs(xml,parts){
  const scheme=strFromU8(parts[theme]);
  const changed=scheme.replace(/(<a:minorFont>\s*<a:latin [^>]+>\s*<a:ea typeface=")"/u,'$1'+faces[0]+'"');
  assert.notEqual(scheme,changed);
  parts[theme]=strToU8(changed);
  const paragraph=(id,body)=>'<w:p w14:paraId="2026040'+id+'"><w:pPr><w:autoSpaceDE w:val="0"/><w:autoSpaceDN w:val="0"/><w:spacing w:before="0" w:after="120" w:line="680" w:lineRule="exact"/></w:pPr>'+body+'</w:p>';
  const run=(text,style,fonts='w:ascii="Arial" w:hAnsi="Arial" w:eastAsiaTheme="minorEastAsia" w:cs="Geeza Pro"')=>
    '<w:r><w:rPr><w:rFonts '+fonts+'/>'+style+'<w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr><w:t>'+text+'</w:t></w:r>';
  const ink=run(base,'')+run('2','<w:vertAlign w:val="superscript"/>')+run('3','<w:vertAlign w:val="subscript"/>')+run('∫','');
  const variants=['','<w:b/>','<w:i/>','<w:b/><w:i/>'].map((attr,i)=>paragraph(i+2,
    run('iiii水',attr,['ascii','hAnsi','eastAsia'].map(name=>'w:'+name+'="'+embedded+'"').join(' ')))).join('');
  return xml.replace(/<w:body>[\s\S]+?<w:sectPr\b/u,'<w:body>'+paragraph(1,ink)+variants+'<w:sectPr');
}
function layout(root){
  const sheet=document.querySelector(root);
  const rows=[...sheet.querySelectorAll('p[data-paragraph]')];
  return rows.map(p=>{
    const line=p.getBoundingClientRect();
    const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
    const chars=[];
    const segmenter=new Intl.Segmenter('zh',{granularity:'grapheme'});
    for(let text;text=walker.nextNode();){
      const parent=text.parentElement;
      const style=getComputedStyle(parent);
      const ctx=document.createElement('canvas').getContext('2d');
      ctx.font=[style.fontStyle,style.fontWeight,style.fontSize,style.fontFamily].join(' ');
      for(const {index,segment} of segmenter.segment(text.data)){
        const range=document.createRange();
        range.setStart(text,index);range.setEnd(text,index+segment.length);
        const r=range.getBoundingClientRect(),m=ctx.measureText(segment);
        chars.push({text:segment,x:r.x-line.left,y:r.y-line.top,w:r.width,h:r.height,
          role:parent.closest('[data-word-font-role]')?.dataset.wordFontRole,
          font:parent.closest('[data-word-declared-font]')?.dataset.wordDeclaredFont,weight:style.fontWeight,
          slant:style.fontStyle,baseline:r.bottom-line.top-m.fontBoundingBoxDescent});
      }
    }
    return {text:p.textContent,chars,h:line.height};
  });
}
async function fonts(c,css){
  await c.call('DOM.enable',{});await c.call('CSS.enable',{});
  const {root}=await c.call('DOM.getDocument',{});
  const {nodeIds}=await c.call('DOM.querySelectorAll',{nodeId:root.nodeId,selector:css});
  return Promise.all(nodeIds.map(async nodeId=>(await c.call('CSS.getPlatformFontsForNode',{nodeId})).fonts));
}

export async function mixedFonts(c){
  const [name]=files;
  const d=localDocxDriver(c),t=probe(c,name);
  t.prepare(glyphs);
  const before=unzipSync(readFileSync(join(c.project,name)));
  await t.open();
  const click=async s=>{await d.observe(s);await c.mouseClick(s)};
  const measure=async(stage,changed,root=page)=>{
    const expected=faces[Number(changed)];
    await c.until(()=>c.evaluate('document.querySelector('+JSON.stringify(root+' [data-word-declared-font="'+expected+'"]')+')!==null'),stage+' theme font');
    await c.evaluate('document.fonts.ready.then(()=>true)');
    const rows=await c.evaluate('('+layout+')('+JSON.stringify(root)+')');
    const rendered=await fonts(c,root+selector);
    const shaped=await fonts(c,root+selector+':first-of-type [data-word-font-role]');
    const declared=await t.read({scope:'fonts',limit:100});
    const family=declared.items.find(f=>f.name===embedded);
    const slot=declared.themeFonts.minor.eastAsia;
    const text=(await t.read({scope:'paragraph',id:'word:para:20260401'})).text;
    t.report('fonts-'+stage,{rows,rendered,shaped,family,slot,text});
    await c.shot('fonts-'+stage);
    assert.equal(slot,expected);
    assert.deepEqual(shaped.map(group=>group.map(f=>f.familyName)).slice(0,4).map((v,i)=>i===1?v.includes(expected):v),
      [['Arial'],true,['Geeza Pro'],['Arial']]);
    assert.equal(family.embeddingCount,4);
    assert.equal(rows.length,5);
    assert.equal(text,base+'23∫');
    const line=rows[0];
    assert.equal(line.text,text);
    assert.ok(line.chars.slice(0,11).every(v=>Math.abs(v.baseline-line.chars[0].baseline)<=1));
    assert.ok(line.chars.some(v=>v.text==='e\u0301'));
    assert.ok(line.chars.filter(v=>'汉，字'.includes(v.text)).every(v=>v.font===expected));
    assert.ok(line.chars.every(v=>v.w>0&&v.h>0&&v.y>=0&&v.y+v.h<=line.h+1));
    assert.ok(line.chars.at(-3).baseline<line.chars[0].baseline-1);
    assert.ok(line.chars.at(-2).baseline>line.chars[0].baseline+1);
    for(const [index,item] of rows.slice(1).entries()){
      assert.equal(item.text,'iiii水');
      assert.ok(item.chars.every(v=>v.font===embedded&&v.w>0&&v.slant===(index>1?'italic':'normal')&&v.weight===(index%2?'700':'400')));
      const used=rendered[index+1];
      assert.equal(used.find(f=>f.isCustomFont)?.postScriptName,'SourceCodePro-'+['Regular','Bold','It','BoldIt'][index]);
      assert.equal(used.filter(f=>f.isCustomFont).reduce((n,f)=>n+f.glyphCount,0),4);
      assert.equal(used.filter(f=>!f.isCustomFont&&f.familyName!=='LastResort').reduce((n,f)=>n+f.glyphCount,0),1);
    }
    return {rows,rendered:rendered.map(items=>items.slice().sort((a,b)=>a.postScriptName.localeCompare(b.postScriptName)))};
  };
  const initial=await measure('original',false);
  const main=page+' p[data-paragraph="word:para:20260401"]';
  await d.clickGlyph(main,1);
  await d.select(main,main,1,3);
  assert.equal(await c.evaluate('getSelection().toString()'),'e\u0301');
  await click('.document-ribbon:not([hidden]) [role=tab][aria-label="设计"]');
  await click('.document-ribbon button[data-office-command-id="Theme fonts"]:enabled');
  const field='.form-popover [aria-label="正文东亚字体"]';
  await d.observe(field);await c.valueOf(field,faces[1]);
  await click('.form-popover button[type=submit]');
  const changed=await measure('changed',true);
  assert.deepEqual(changed.rows.slice(1),initial.rows.slice(1));
  assert.deepEqual(changed.rendered.slice(1),initial.rendered.slice(1));
  const keep=rows=>rows[0].chars.filter(item=>!'汉，字'.includes(item.text)).map(({x,...rest})=>rest);
  assert.deepEqual(keep(changed.rows),keep(initial.rows));
  await d.history('撤销');assert.deepEqual(await measure('undo',false),initial);
  await d.history('重做');assert.deepEqual(await measure('redo',true),changed);
  await t.reopen();
  const after=unzipSync(readFileSync(join(c.project,name)));
  assert.deepEqual(Object.keys(after).filter(k=>!Buffer.from(after[k]).equals(before[k])),[theme]);
  assert.deepEqual(await measure('cold',true),changed);
  await click('button.document-mode[aria-label="编辑"]');
  await c.evaluate('('+collectDownloads+')()');
  try{
    await click('.document-ribbon:not([hidden]) .office-file-menu');await click('[role=menuitem][aria-label="打印预览"]');
    await d.observe(preview);
    await click('.word-print-preview[open] [data-word-print-zoom]+button');
    await c.until(()=>c.evaluate('document.querySelector(".word-print-preview[open] [data-word-print-zoom]").value==="100%"'),'preview at actual size');
    const printed=await measure('print',true,preview);
    assert.deepEqual(printed,changed);
    await click('dialog.word-print-preview[open] [data-word-print-export-pdf]:enabled');
    const bytes=Buffer.from(await c.until(()=>c.evaluate('window.docxThemePdf'),'PDF output'),'base64');
    writeFileSync(join(c.savedChecklistSamples,'font-proof.pdf'),bytes);
    const task=getDocument({data:new Uint8Array(bytes),verbosity:0,isEvalSupported:false});
    try{
      const pdf=await task.promise;
      assert.equal(pdf.numPages,1);
      const sheet=await pdf.getPage(1);
      const {items}=await sheet.getTextContent();
      t.report('fonts-pdf',items);
      // The PDF emitter may put fallback glyphs in a later text object.
      // Compare physical positions and grouped Arabic advances in points.
      const glyph=printed.rows[0].chars;
      const at=(item,start,end)=>{
        const group=glyph.slice(start,end);
        const left=Math.min(...group.map(g=>g.x))*.75,right=Math.max(...group.map(g=>g.x+g.w))*.75;
        assert.ok(Math.abs(item.transform[4]-36-left)<.5);
        assert.ok(Math.abs(item.width-(right-left))<.5);
        assert.ok(Math.abs(item.transform[5]-(393+.75*(glyph[0].baseline-group[0].baseline)))<.75);
      };
      for(const [token,begin,end] of [['A',0,1],['é',1,2],['汉',2,3],['，',3,4],['字',4,5],['42',9,11],['2',11,12],['3',12,13],['∫',13,14]]){
        at(items.find(i=>i.str.normalize()===token),begin,end);
      }
      const arabic=items.find(i=>i.dir==='rtl');
      assert.deepEqual([...arabic.str].sort(),[...'سلام'].sort());
      at(arabic,5,9);
      const ascii=items.filter(i=>i.str==='iiii'),ideograph=items.filter(i=>i.str.normalize('NFKC')==='水');
      assert.equal(ascii.length,4);assert.equal(ideograph.length,4);
      assert.equal(new Set(ascii.map(i=>i.fontName)).size,4);
      assert.equal(new Set(ideograph.map(i=>i.fontName)).size,2);
      for(const [i,latin] of ascii.entries()){
        const east=ideograph[i],expected=printed.rows[i+1].chars.at(-1);
        assert.ok(Math.abs(latin.width-expected.x*.75)<.5);
        assert.ok(Math.abs(east.width-expected.w*.75)<.5);
        assert.ok(Math.abs(east.transform[4]-latin.transform[4]-latin.width)<.1);
        assert.equal(east.transform[5],latin.transform[5]);
      }
      sheet.cleanup();
    }finally{await task.destroy()}
  }finally{await c.evaluate('window.docxFinishTheme()');}
  c.passed('LY-04','FL-01','FL-02');
}
