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
import { createHash } from 'node:crypto';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import { readFileSync, writeFileSync } from 'node:fs';
import { strFromU8, strToU8 } from 'fflate';
import { probe } from './check-docx-page-geometry-desktop.mjs';

export const typeFixtures=['docx-04-multilingual-formatting.docx','docx-15-paragraph-pagination.docx'];
export const spacingFixtures=['docx-15-paragraph-pagination.docx'];
export const bidiFixtures=['docx-66-cedar-well-trilingual-wrapping.docx'];
const page='.document-body .office-page[data-document-page]';
const paragraphs=page+' p[data-paragraph]';
const para=(text,pr='',rPr='')=>'<w:p><w:pPr>'+pr+'</w:pPr><w:r><w:rPr>'+rPr+'</w:rPr><w:t>'+text+'</w:t></w:r></w:p>';
function replace(xml,blocks) {
  const section=xml.match(/<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr>/u)[0];
  return xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+blocks+section+'</w:body>');
}
const text='MMMMiiii中文，测试';
function metricFixture(xml,parts) {
  const part='word/styles.xml';
  const styles='<w:style w:type="paragraph" w:styleId="Measures"><w:basedOn w:val="Normal"/>'+
    '<w:pPr><w:ind w:left="200" w:right="300"/></w:pPr><w:rPr><w:color w:val="990099"/><w:sz w:val="28"/></w:rPr></w:style>'+
    '<w:style w:type="character" w:styleId="Ink"><w:rPr><w:color w:val="991100"/><w:sz w:val="32"/></w:rPr></w:style>';
  parts[part]=strToU8(strFromU8(parts[part]).replace('</w:styles>',styles+'</w:styles>'));
  const format='<w:pStyle w:val="Measures"/><w:ind w:left="480"/>';
  const run='<w:rStyle w:val="Ink"/><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="PingFang SC"/><w:color w:val="117733"/>';
  return replace(xml,para(text,format,run)+para('WWWWWWWWWWWWWWWWWWWWWWWWWWWWWWWWWWWWW','','<w:rFonts w:ascii="MokrewMetricProbe"/>')+
    para('𠮷∫α👩‍💻，العربية','','<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="PingFang SC" w:cs="Arial"/>')+
    (process.platform==='darwin'?para('\uf041','','<w:rFonts w:ascii="MokrewSymbolProbe" w:hAnsi="MokrewSymbolProbe" w:eastAsia="MokrewSymbolProbe"/><w:sz w:val="64"/>'):''));
}

function inspectTypography(selector) {
  return Array.from(document.querySelectorAll(selector),p=>{
    const style=getComputedStyle(p),box=p.getBoundingClientRect();
    const glyphs=[],walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
    const range=document.createRange();
    for(let node;node=walker.nextNode();){
      const elem=node.parentElement,font=getComputedStyle(elem);
      for(const {index,segment} of new Intl.Segmenter('zh',{granularity:'grapheme'}).segment(node.data)){
        range.setStart(node,index);
        range.setEnd(node,index+segment.length);
        const r=range.getBoundingClientRect();
        glyphs.push({value:segment,x:r.x-box.x,y:r.y-box.y,w:r.width,h:r.height,role:elem.dataset.wordFontRole,
          declared:elem.dataset.wordDeclaredFont,font:font.fontFamily,weight:font.fontWeight,size:parseFloat(font.fontSize),
          color:font.color,language:elem.closest('[lang]')?.lang});
      }
    }
    return {id:p.dataset.paragraph,indent:parseFloat(style.marginLeft),right:parseFloat(style.marginRight),
      before:parseFloat(style.marginTop),after:parseFloat(style.marginBottom),align:style.textAlign,
      last:style.textAlignLast,line:style.lineHeight,top:box.y-p.closest('.office-page,.word-print-paper').getBoundingClientRect().y,
      width:box.width,height:box.height,glyphs};
  });
}
const measure=(context,selector=paragraphs)=>context.evaluate('('+inspectTypography.toString()+')('+JSON.stringify(selector)+')');

async function platformFonts(context) {
  const {call}=context;
  await call('DOM.enable',{});
  await call('CSS.enable',{});
  const {root}=await call('DOM.getDocument',{});
  const {nodeIds}=await call('DOM.querySelectorAll',{nodeId:root.nodeId,selector:paragraphs+' .word-run'});
  const result=[];
  for(const nodeId of nodeIds)result.push((await call('CSS.getPlatformFontsForNode',{nodeId})).fonts);
  return result;
}
async function preview(context) {
  await context.mouseClick('.document-ribbon:not([hidden]) button[aria-label="导出 PDF"]');
  const selector='.word-print-sheets .word-print-paper p';
  await context.until(()=>context.evaluate('document.querySelectorAll('+JSON.stringify(selector)+').length>0'),'print paragraphs');
  const rows=await measure(context,selector);
  await context.evaluate("document.querySelector('dialog.word-print-preview[open]').close()");
  return rows;
}
// A private-use character with a real glyph in Wingdings and no mapping in
// the ordinary document fonts on macOS. Check the OS text shaper's missing
// glyph in the painted page, and then restore only the requested font.
async function checkNativeGlyph(context,test,before,initial) {
  const {evaluate,call,shot,until,savedChecklistSamples:out}=context;
  const id=before.at(-1).id;
  const source=await test.read({scope:'paragraph',id});
  assert.equal(source.text,'\uf041');
  const crop=async label=>{
    const metrics=(await measure(context)).at(-1);
    const [font]=(await platformFonts(context)).at(-1);
    const glyph=metrics.glyphs[0];
    const clip=await evaluate(`(()=>{
      const p=Array.from(document.querySelectorAll('${paragraphs}')).at(-1);
      const range=document.createRange();
      range.selectNodeContents(p.querySelector('.word-run'));
      const r=range.getBoundingClientRect();
      return {x:Math.floor(r.left),y:Math.floor(r.top),width:Math.ceil(r.width),height:Math.ceil(r.height),scale:1};
    })()`);
    const {data}=await call('Page.captureScreenshot',{format:'png',clip});
    const png=Buffer.from(data,'base64');
    if(out)writeFileSync(join(out,label+'.png'),png);
    const ink=await evaluate(`(async()=>{
      const img=new Image();img.src='data:image/png;base64,${data}';await img.decode();
      const c=document.createElement('canvas');c.width=img.width;c.height=img.height;
      const ctx=c.getContext('2d');ctx.drawImage(img,0,0);
      const pixels=ctx.getImageData(0,0,c.width,c.height).data;
      let count=0;for(let i=0;i<pixels.length;i+=4)if(pixels[i+3] && pixels[i]+pixels[i+1]+pixels[i+2]<360)count++;
      return count;
    })()`);
    const record={glyph,font,clip,ink,sha256:createHash('sha256').update(png).digest('hex')};
    test.report(label,record);
    assert.equal(glyph.declared,'MokrewSymbolProbe');
    assert.ok(ink>8 && glyph.w>0,JSON.stringify(record));
    assert.deepEqual(await test.read({scope:'paragraph',id}),source);
    await shot(label);
    return record;
  };
  const fallback=await crop('glyph-fallback');
  assert.deepEqual(fallback.font,initial.at(-1)[0]);
  try {
    await evaluate(`(async()=>{window.glyphFace=await new FontFace('MokrewSymbolProbe','local("Wingdings-Regular")').load();document.fonts.add(glyphFace);window.dispatchEvent(new Event('focus'));await document.fonts.ready;return true})()`);
    await until(async()=>/Wingdings/i.test((await platformFonts(context)).at(-1)[0]?.postScriptName),'private-use glyph restored');
    const recovered=await crop('glyph-active');
    assert.notEqual(recovered.sha256,fallback.sha256);
    if(out){
      const script=join(out,'coverage.swift');
      writeFileSync(script,`import Foundation
import CoreText
for name in CommandLine.arguments.dropFirst() {
    let f=CTFontCreateWithName(name as CFString,32,nil)
    var u: UniChar = 0xf041, glyph: CGGlyph = 0
    _ = CTFontGetGlyphsForCharacters(f,&u,&glyph,1)
    print(CTFontCopyPostScriptName(f), glyph)
}`);
      const names=[fallback.font.postScriptName,recovered.font.postScriptName];
      const data=execFileSync('swift',['-module-cache-path',join(out,'module-cache'),script,...names],{encoding:'utf8'});
      const coverage=data.trim().split('\n').map(line=>line.split(' '));
      test.report('coverage',coverage);
      assert.deepEqual(coverage.map(x=>x[0]),names);
      assert.ok(coverage[0][1]==='0'||names[0]==='LastResort',JSON.stringify(coverage));
      assert.ok(Number(coverage[1][1])>0);
    }
  } finally {
    await evaluate("document.fonts.delete(glyphFace);window.dispatchEvent(new Event('focus'));true");
  }
  await until(async()=>(await platformFonts(context)).at(-1)[0]?.postScriptName===fallback.font.postScriptName,'native fallback restored');
  assert.deepEqual(await crop('glyph-restored'),fallback);
}

export async function checkTypeMetrics(context) {
  const {evaluate,until,call,shot,passed}=context;
  const test=probe(context,typeFixtures[0]);
  test.prepare(metricFixture);
  await test.open();
  const before=await measure(context);
  const id=before[0].id;
  const ast=await test.read({scope:'paragraph',id});
  const initial=await platformFonts(context);
  const files={};
  if(process.platform==='darwin' && context.savedChecklistSamples) {
    const output=context.savedChecklistSamples;
    const script=join(output,'fonts.swift');
    writeFileSync(script,"import Foundation\nimport CoreText\nfor name in CommandLine.arguments.dropFirst() {\n    let font=CTFontCreateWithName(name as CFString,12,nil)\n    if CTFontCopyPostScriptName(font) as String == name, let path=CTFontCopyAttribute(font,kCTFontURLAttribute) as? URL {\n        print(name+\"\\t\"+path.path)\n    }\n}");
    const names=Array.from(new Set(initial.flat().map(font=>font.postScriptName)));
    const lines=execFileSync('swift',['-module-cache-path',join(output,'module-cache'),script,...names],{encoding:'utf8'});
    for(const line of lines.trim().split('\n')){
      const [name,path]=line.split('\t');
      files[name]=createHash('sha256').update(readFileSync(path)).digest('hex');
    }
    assert.ok(names.every(name=>files[name]));
  }
  test.report('typography',{ast,before,initial,files,engine:await call('Browser.getVersion',{}),locale:await evaluate('navigator.language')});
  assert.equal(ast.text,text);
  assert.equal(ast.formatSources.leftIndent,'direct');
  assert.equal(ast.formatSources.rightIndent,'paragraphStyle');
  assert.equal(ast.runs[0].formatSources.color,'direct');
  assert.equal(ast.runs[0].formatSources.fontSize,'characterStyle');
  assert.equal(before[0].indent,ast.paragraphFormat.leftIndent*4/3);
  assert.equal(before[0].right,ast.paragraphFormat.rightIndent*4/3);
  const first=before[0].glyphs[0];
  assert.ok(Math.abs(first.size-ast.runs[0].fontSize*4/3)<.01 && first.color==='rgb(17, 119, 51)');
  assert.equal(first.declared,ast.runs[0].asciiFont);
  assert.equal(before[0].glyphs.at(-1).declared,ast.runs[0].eastAsiaFont);
  assert.ok(initial.flat().some(font=>/emoji/iu.test(font.familyName)));
  const print=await preview(context);
  test.report('typography-print',print);
  const printed=print.find(row=>row.glyphs.map(g=>g.value).join('')===text);
  assert.ok(printed);
  for(const key of ['indent','right'])assert.equal(printed[key],before[0][key]);
  for(const key of ['size','color','weight','font'])assert.equal(printed.glyphs[0][key],first[key]);
  const setFont=async present=>{
    if(present)await evaluate("(async()=>{window.metricFace=await new FontFace('MokrewMetricProbe','local(\"Courier New\")').load();document.fonts.add(metricFace);window.dispatchEvent(new Event('focus'));return true})()");
    else await evaluate("document.fonts.delete(metricFace);window.dispatchEvent(new Event('focus'));true");
    const result=await until(async()=>{
      const m=await measure(context);
      if((m[1].glyphs[0].w!==before[1].glyphs[0].w)===present)return m;
    },'font activation '+present);
    const platform=await platformFonts(context);
    test.report(present?'font-loaded':'font-restored',{result,platform});
    assert.deepEqual(await test.read({scope:'paragraph',id}),ast);
    return result;
  };
  if(process.platform==='darwin')await checkNativeGlyph(context,test,before,initial);
  const installed=await setFont(true);
  const affected=installed.flatMap((row,i)=>JSON.stringify(row)===JSON.stringify(before[i])?[]:[row.id]);
  assert.ok(affected.includes(before[1].id) && !affected.includes(before[0].id));
  if(process.platform==='darwin'){
    // Load two local font files as distinct faces under one family without
    // installing either one in the OS. Only send sizes and hashes to the report.
    const compare=async filename=>{
      const bytes=readFileSync(join('/System/Library/Fonts/Supplemental',filename));
      const sha=createHash('sha256').update(bytes).digest('hex');
      const response=await evaluate('(async()=>{const data=Uint8Array.from(atob('+JSON.stringify(bytes.toString('base64'))+'),s=>s.charCodeAt(0));'+
        'const face=await new FontFace("MokrewMetricProbe",data).load();document.fonts.delete(window.metricFace);'+
        'document.fonts.add(face);window.metricFace=face;window.dispatchEvent(new Event("focus"));'+
        'await document.fonts.ready;return new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))})()');
      assert.ok(response);
      const rendered=await measure(context);
      assert.deepEqual(rendered[0],before[0]);
      assert.deepEqual(await test.read({scope:'paragraph',id}),ast);
      return {sha,row:rendered[1]};
    };
    const a=await compare('Courier New.ttf'),b=await compare('Verdana.ttf'),again=await compare('Courier New.ttf');
    test.report('same-name-font-files',{a,b,again});
    assert.notEqual(a.sha,b.sha);assert.notEqual(a.row.glyphs[0].w,b.row.glyphs[0].w);
    assert.deepEqual(a,again);
  }
  const restored=await setFont(false);
  assert.deepEqual(restored,before);
  await context.reopenSavedOffice(typeFixtures[0],page);
  const cold=await measure(context);
  const fonts=await platformFonts(context);
  test.report('font-cold',{cold,fonts,affected});
  assert.deepEqual(cold,before);
  assert.deepEqual(fonts,initial);
  await context.mouseClick('button.document-mode[aria-label="编辑"]');
  const isEquivalent=(a,b)=>JSON.stringify(a)===JSON.stringify(b);
  const changedLocale={kind:'word.setRunFormat',paragraphId:id,startOffset:0,endOffset:1,format:{language:'de-DE',bold:true}};
  await test.edit(changedLocale);
  const hot=await until(async()=>{
    const rows=await measure(context),g=rows[0]?.glyphs[0];
    if(g?.language==='de-DE' && Number(g.weight)>=600)return rows;
  },'new run language and weight');
  await test.history('撤销');
  await until(async()=>isEquivalent(await measure(context),before),'restored language and weight');
  await test.history('重做');
  await until(async()=>isEquivalent(await measure(context),hot),'redo language and weight');
  await test.reopen();
  assert.deepEqual(await measure(context),hot);
  test.report('warm-and-cold-locale',hot);
  await context.mouseClick('button.document-mode[aria-label="编辑"]');
  const widths=(rows,role)=>rows[0].glyphs.filter(g=>g.role===role).map(g=>g.w);
  const western=async changed=>{
    const result=await until(async()=>{
      const rows=await measure(context);
      if(rows[0].glyphs[0].declared===(changed?'Courier New':'Arial'))return rows;
    },'western font '+changed);
    assert.deepEqual(widths(result,'eastAsia'),widths(before,'eastAsia'));
    if(changed)assert.notDeepEqual(widths(result,'ascii'),widths(before,'ascii'));
    return result;
  };
  await test.edit({kind:'word.setRunFormat',paragraphId:id,startOffset:0,endOffset:text.length,format:{asciiFont:'Courier New'}});
  const changed=await western(true);
  await test.history('撤销');
  await western(false);
  await test.history('重做');
  await western(true);
  await test.reopen();
  assert.deepEqual(await western(true),changed);
  test.report('font-reopened',changed);
  await shot('docx-k109-western');
  passed('DOCX-K-084','DOCX-K-109');
  if(Object.keys(files).length)passed('DOCX-K-108','DOCX-K-110');

  // Load a new face under the affected document's family while the other
  // document is mounted. Rebuilding an identical paper still fails this check.
  await context.toggleMax(false);
  const other=probe(context,typeFixtures[1]);
  await other.open();
  const control=await evaluate('('+async function unrelated(){
    const tick=()=>new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)));
    await document.fonts.ready;
    await tick();
    const selector='.document-body .office-page[data-document-page]';
    const sheets=[...document.querySelectorAll(selector)];
    const lines=sheets.map(sheet=>sheet.querySelector('p[data-paragraph]'));
    const boxes=()=>lines.map(p=>p?[p.offsetWidth,p.offsetHeight,p.offsetTop]:null);
    const original=boxes();
    const face=await new FontFace('MokrewMetricProbe','local("Courier New")').load();
    try {
      document.fonts.add(face);
      window.dispatchEvent(new Event('focus'));
      await document.fonts.ready;
      await tick();
      const after=[...document.querySelectorAll(selector)];
      return {pages:sheets.length,samePaper:after.length===sheets.length&&after.every((sheet,i)=>sheet===sheets[i]),
        sameParagraphs:lines.every(p=>!p||p.isConnected),original,after:boxes()};
    }finally{document.fonts.delete(face)}
  }.toString()+')()');
  other.report('unrelated-document',control);
  assert.ok(control.pages>0 && control.samePaper && control.sameParagraphs);
  assert.deepEqual(control.after,control.original);
  passed('DOCX-K-117');
}

export async function checkSpacing(context) {
  const {shot,passed,until,evaluate}=context;
  const test=probe(context,spacingFixtures[0]);
  const exact='<w:snapToGrid w:val="0"/><w:spacing w:line="480" w:lineRule="exact" w:before="0" w:after="0"/>';
  const adjacent='<w:contextualSpacing/>'+exact.replace('w:before="0" w:after="0"','w:before="280" w:after="280"');
  const phrase='甲乙丙丁戊己庚辛';
  const short=(jc,br)=>para(phrase+(br?'</w:t><w:br/><w:t>末行':''),'<w:jc w:val="'+jc+'"/>'+exact);
  const auto='<w:spacing w:beforeAutospacing="1" w:afterAutospacing="1" w:line="240" w:lineRule="auto"/>';
  test.prepare(xml=>replace(xml,para('Header',adjacent)+para('Subheading',adjacent)+para('',exact)+
    para('Large',exact.replace('exact','atLeast'),'<w:sz w:val="80"/>')+
    para('Double',exact.replace('exact','auto'))+para('Single',auto)+
    short('both',false)+short('distribute',false)+short('both',true)+short('distribute',true)+
    para('Start','<w:pageBreakBefore/>'+exact.replace('before="0"','before="360"'))+
    '<w:tbl><w:tblGrid><w:gridCol w:w="1800"/></w:tblGrid><w:tr><w:tc>'+para('Cell',auto)+'</w:tc></w:tr></w:tbl>'));
  await test.open();
  const m=await measure(context);
  test.report('spacing-before',m);
  console.log('spacing',m.map(p=>[p.glyphs[0]?.value,p.top,p.height,p.before,p.after,p.align,p.last,p.glyphs.at(-1)?.x]));
  assert.equal(m[1].top-m[0].top,32);
  assert.equal(m[1].before+m[0].after,0);
  assert.equal(m[2].height,32);
  assert.ok(m[3].height>m[2].height);
  assert.ok(m[4].height>m[5].height);
  assert.equal(m[11].before+m[11].after,0);
  const last=i=>m[i].glyphs[7].x;
  assert.ok(last(7)>last(6)*1.5 && last(9)>last(8)*1.5);
  assert.ok(Math.abs(last(7)-last(9))<.2);
  const hits=[];
  for(const index of [6,7,8,9]){
    await clickLetter(context,m[index].id,7,.93);
    hits.push(await caret(context));
    test.report('alignment-hit',hits);
    assert.equal(hits.at(-1).id,m[index].id);
    assert.equal(hits.at(-1).offset,8);
  }
  assert.ok(m[10].before===24);
  const pages=await test.pages('before');
  assert.ok(Math.abs(m[10].top-pages[1].metrics.top-24)<.1);
  await shot('docx-k124-spacing');
  const change=before=>test.edit({kind:'word.setParagraphFormat',paragraphId:m[10].id,paragraphFormat:{spaceBefore:before}});
  const verify=async top=>{
    const result=await until(async()=>{
      const current=await measure(context);
      if(current[10]?.before===top)return current;
    },'before at page start '+top);
    assert.ok(Math.abs(result[10].top-pages[1].metrics.top-top)<.1);
    return result;
  };
  await change(9);
  await verify(12);
  for(const [action,top] of [['撤销',24],['重做',12]]){
    await test.history(action);
    await verify(top);
  }
  await test.reopen();
  test.report('spacing-reopened',await verify(12));
  passed('DOCX-K-123','DOCX-K-124');
}

async function clickLetter(context,id,offset,side=.1) {
  const point=await context.evaluate("("+function(id,offset,side){
    const p=document.querySelector('.document-body p[data-paragraph="'+id+'"]');
    p.scrollIntoView({block:'center'});
    const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
    for(let n;n=walker.nextNode();){
      if(offset>=n.length){offset-=n.length;continue}
      const range=document.createRange();
      range.setStart(n,offset);
      range.setEnd(n,offset+1);
      const r=range.getBoundingClientRect();
      return {x:r.left+r.width*side,y:r.y+r.height/2};
    }
  }.toString()+")("+JSON.stringify(id)+","+offset+","+side+")");
  for(const type of ['mousePressed','mouseReleased'])
    await context.call('Input.dispatchMouseEvent',{type,...point,button:'left',clickCount:1});
}
const caret=context=>context.evaluate("("+function(){
  const sel=getSelection(),node=sel.focusNode;
  const p=(node.nodeType===3?node.parentElement:node).closest('p[data-paragraph]');
  if(!p)return {};
  const range=document.createRange();
  range.selectNodeContents(p);
  range.setEnd(node,sel.focusOffset);
  const position=range.toString().length;
  range.collapse(false);
  const r=range.getBoundingClientRect();
  return {id:p.dataset.paragraph,offset:position,x:r.x,y:r.y,text:sel.toString()};
}.toString()+")()");
const arrow=async(context,right,extend=false)=>{
  const key=right?'ArrowRight':'ArrowLeft';
  for(const type of ['keyDown','keyUp'])await context.call('Input.dispatchKeyEvent',
    {type,key,code:key,windowsVirtualKeyCode:right?39:37,modifiers:extend?8:0});
};
export async function checkBidi(context) {
  const {evaluate,shot,passed,until}=context;
  const test=probe(context,bidiFixtures[0]);
  await test.open();
  const m=await measure(context);
  const id=m[1].id;
  const original=await test.read({scope:'paragraph',id});
  assert.equal(original.text,m[1].glyphs.map(g=>g.value).join(''));
  const arabic=original.text.indexOf('فحص');
  assert.ok(arabic>0);
  assert.ok(m[1].glyphs[arabic+1].x<m[1].glyphs[arabic].x);
  assert.equal((await test.read({scope:'paragraph',id:m[2].id})).paragraphFormat.bidi,true);
  await clickLetter(context,id,arabic-2);
  const path=[await caret(context)];
  for(let i=0;i<16;i++){
    await arrow(context,true);
    path.push(await caret(context));
  }
  test.report('bidi-path',path);
  assert.ok(path.every(p=>p.id===id));
  assert.ok(path.some((p,i)=>i>0 && p.offset===path[i-1].offset-1));
  const inside=path.filter(p=>p.offset>arabic && p.offset<arabic+14);
  assert.ok(inside.length>5 && inside.slice(1).every((p,i)=>p.x>=inside[i].x-.1));
  await clickLetter(context,id,arabic-2);
  for(let i=0;i<18;i++)await arrow(context,true,true);
  const selected=await caret(context);
  const copy=await evaluate("(()=>{const data=new DataTransfer();document.dispatchEvent(new ClipboardEvent('copy',{clipboardData:data,bubbles:true,cancelable:true}));return data.getData('text/plain')})()");
  assert.ok(copy.includes('فحص') && original.text.includes(copy),JSON.stringify({selected,copy}));
  assert.equal(copy,selected.text);
  test.report('bidi-copy',{selected,copy});
  await shot('docx-k112-bidi');
  await arrow(context,false);
  await clickLetter(context,id,1);
  const end=m[1].glyphs.findIndex(g=>g.y>m[1].glyphs[0].y+10)-1;
  if(end>0){
    await clickLetter(context,id,end,.92);
    assert.equal((await caret(context)).id,id);
  }
  const start=original.text.indexOf(copy);
  await test.edit({kind:'word.editTextSelection',paragraphId:id,startOffset:start,endOffset:start+copy.length,text:copy+'①'});
  const expected=original.text.slice(0,start)+copy+'①'+original.text.slice(start+copy.length);
  const verify=value=>until(async()=>await evaluate("document.querySelector("+JSON.stringify('p[data-paragraph="'+id+'"]')+").textContent==="+JSON.stringify(value)) &&
    (await test.read({scope:'paragraph',id})).text===value,'logical paragraph');
  await verify(expected);
  await test.history('撤销');
  await verify(original.text);
  await test.history('重做');
  await verify(expected);
  await test.reopen();
  await verify(expected);
  passed('DOCX-K-112');
}

export const widthFixtures=['docx-71-spillway-textbox-dispatch.docx','docx-19-operating-procedures-numbering.docx'];
export async function checkWidths(context) {
  const {unzipSync}=await import('fflate');
  const test=probe(context,widthFixtures[0]);
  const words='工区记录甲乙丙丁';
  const indent='<w:ind w:left="240" w:right="120" w:firstLine="60"/>';
  test.prepare((xml,parts)=>{
    const donor=unzipSync(readFileSync(join(context.project,widthFixtures[1])));
    const rels='word/_rels/document.xml.rels';
    parts['word/numbering.xml']=donor['word/numbering.xml'];
    parts[rels]=strToU8(strFromU8(parts[rels]).replace('</Relationships>',
      '<Relationship Id="rIdList" Target="numbering.xml" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering"/></Relationships>'));
    parts['[Content_Types].xml']=strToU8(strFromU8(parts['[Content_Types].xml']).replace('</Types>',
      '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>'));
    const list='<w:numPr><w:ilvl w:val="0"/><w:numId w:val="201"/></w:numPr>';
    const row='<w:tbl><w:tblPr><w:tblW w:w="2000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>'+
      '<w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>'+para(words,indent)+'</w:tc></w:tr></w:tbl>';
    return xml.replace('vert="vert270"','vert="horz"').replace('<w:body>','<w:body>'+para(words,indent)+para(words,list+indent)+row+
      para('窄','<w:ind w:left="9850" w:right="220"/>')).replace('<w:p><w:r><w:t>Watcher</w:t></w:r></w:p>',para(words,indent));
  });
  await test.open();
  const selector=paragraphs+':not(:has(.word-text-box-story)),'+page+' .word-text-box-paragraph';
  const rows=(await measure(context,selector)).filter(m=>m.glyphs.map(g=>g.value).join('').includes(words));
  test.report('widths',rows);
  console.log('indent cases',rows.map(p=>[p.id,p.width,p.indent,p.right,p.glyphs[0].x,p.glyphs.at(-1).x]));
  assert.equal(rows.length,4);
  for(const item of rows){
    assert.equal(item.indent,16);
    assert.equal(item.right,8);
    assert.ok(item.glyphs.every(g=>g.x>=-.05 && g.x+g.w<item.width+.1));
  }
  assert.ok(rows[1].glyphs.find(g=>g.value==='工').x>rows[0].glyphs[0].x);
  assert.ok(rows[2].width<rows[0].width && rows[2].height>rows[0].height);
  const pages=await test.pages('widths-pages');
  const narrow=pages.flatMap(p=>p.metrics.decisions).find(d=>d.reason==='insufficient-line-width');
  assert.ok(narrow && narrow.available<narrow.required);
  await context.shot('docx-k122-width');
  const id=rows[2].id,events=[];
  const verify=async(stage,left)=>{
    const model=await test.read({scope:'paragraph',id});
    assert.equal(model.paragraphFormat.leftIndent,left);
    const current=await context.until(async()=>{
      const row=(await measure(context,selector)).find(p=>p.id===id);
      return row?.indent===left*4/3&&row;
    },stage+' cell indent '+left);
    assert.ok(Math.abs(current.width+current.indent-rows[2].width-rows[2].indent)<.25);
    assert.ok(current.glyphs.every(g=>g.x>=-.05&&g.x+g.w<current.width+.1));
    events.push({stage,left,current});
  };
  await test.edit({kind:'word.setParagraphFormat',paragraphId:id,paragraphFormat:{leftIndent:18}});
  await verify('edit',18);
  await test.history('撤销');await verify('undo',12);
  await test.history('重做');await verify('redo',18);
  await test.reopen();await verify('reopened',18);
  test.report('widths-history',events);
  await context.shot('docx-k122-width-reopened');
  context.passed('DOCX-K-122');
}

export const cjkFixtures=['docx-53-cedar-well-east-asian-typography.docx'];
// Independent hand-composed full-width references. Each row has room for
// 4, 5 or 6 ideographs. No dangling opener and no closing mark on a new line.
const reference=[
  ['甲乙丙','丁。戊己','庚辛'],['甲乙丙丁。','戊己庚辛'],['甲乙丙丁。戊','己庚辛'],
  ['甲乙丙','（丁）戊','己庚'],['甲乙丙','（丁）戊己','庚'],['甲乙丙（丁）','戊己庚'],
  ['甲乙丙','「丁戊」','己庚'],['甲乙丙「丁','戊」己庚'],['甲乙丙「丁','戊」己庚'],
];
export async function checkPunctuation(context) {
  const test=probe(context,cjkFixtures[0]);
  test.prepare(xml=>{
    const blocks=reference.map((lines,i)=>{
      const width=4+i%3;
      return para(lines.join(''),'<w:kinsoku/><w:overflowPunct w:val="0"/><w:snapToGrid w:val="0"/>'+
        '<w:ind w:right="'+(7200-width*240-60)+'"/>',
        '<w:rFonts w:ascii="PingFang SC" w:eastAsia="PingFang SC" w:hAnsi="PingFang SC"/><w:sz w:val="24"/><w:lang w:val="zh-CN" w:eastAsia="zh-CN"/>');
    }).join('');
    const section='<w:sectPr><w:pgSz w:w="8640" w:h="16000"/><w:pgMar w:top="600" w:bottom="600" w:left="720" w:right="720"/></w:sectPr>';
    return xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+blocks+section+'</w:body>');
  });
  await test.open();
  const run=async()=>{
    const m=await measure(context);
    const result=m.map(p=>{
      const lines=[];
      let y=-Infinity;
      for(const g of p.glyphs){
        if(g.y>y+2){lines.push('');y=g.y}
        lines[lines.length-1]+=g.value;
      }
      return lines;
    });
    test.report('cjk-lines',{reference,result,ends:result.map(lines=>lines.map(l=>l.slice(-3))),metrics:m});
    console.log('lines',JSON.stringify(result));
    assert.deepEqual(result,reference);
  };
  await run();
  await context.resize(947,807);
  await run();
  await context.shot('docx-k120-boundaries');
  context.passed('DOCX-K-120');
}
