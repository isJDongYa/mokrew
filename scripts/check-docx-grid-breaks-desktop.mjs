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
import {strFromU8} from 'fflate';
import {kinsokuFiles} from './check-docx-text-breaks-desktop.mjs';
import {open,q} from './check-docx-story-paper-desktop.mjs';

export {kinsokuFiles};
const period='甲乙丙丁戊己庚辛。壬癸',bracket='甲乙丙丁戊己庚（辛）壬癸';
const width='中A文Ａ字7列７',token='Air\u00a0Sea',words='甲乙丙丁'+token+'戊己庚辛';
const texts=[period,bracket,width,words,period,bracket,'甲乙丙丁戊己庚辛壬癸',words];
const id=i=>'word:para:1A05000'+i;

// 125 pt columns leave room for font metrics at eight 15 pt cells or ten
// ordinary 12 pt glyphs. Disable right-indent snapping to isolate line breaks.
// 117 pt horizontal body admits four 24 pt rows. The vertical body is
// 125 pt long and its first band can accommodate five such lines.
function section(vertical,unequal){
  const columns=unequal?
    '<w:cols w:equalWidth="0" w:num="2"><w:col w:w="2080" w:space="360"/><w:col w:w="2920"/></w:cols>':
    '<w:cols w:num="2" w:space="360"/>';
  const portrait=unequal&&vertical,edge=portrait?2550:720;
  return '<w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="6800" w:h="'+(portrait?7600:vertical?3940:3780)+'" w:orient="'+(portrait?'portrait':'landscape')+'"/>'+
    '<w:pgMar w:top="'+edge+'" w:bottom="'+edge+'" w:left="720" w:right="720" w:header="200" w:footer="200" w:gutter="0"/>'+
    columns+'<w:textDirection w:val="'+(vertical?'tbRl':'lrTb')+'"/>'+
    '<w:docGrid w:type="linesAndChars" w:linePitch="480" w:charSpace="12288"/></w:sectPr>';
}
function prepare(xml,unequal=false){
  const body=(unequal?layoutText:texts).map((text,i)=>{
    const auto=!unequal&&i===2?'':' w:val="0"';
    const latin=!unequal&&(i===3||i===7)?'Courier New':'PingFang SC';
    return '<w:p w14:paraId="'+id(i).slice(-8)+'"><w:pPr><w:keepLines/><w:suppressAutoHyphens/>'+
      '<w:kinsoku/><w:wordWrap/><w:overflowPunct w:val="0"/><w:topLinePunct w:val="0"/>'+
      '<w:adjustRightInd w:val="0"/><w:autoSpaceDE'+auto+'/><w:autoSpaceDN'+auto+'/><w:snapToGrid/>'+
      '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>'+
      (i===3?section(false,unequal):'')+'</w:pPr><w:r><w:rPr>'+
      '<w:rFonts w:ascii="'+latin+'" w:hAnsi="'+latin+'" w:eastAsia="PingFang SC"/>'+
      '<w:snapToGrid'+(!unequal&&i===2?' w:val="0"':'')+'/><w:sz w:val="24"/><w:lang w:val="zh-CN" w:eastAsia="zh-CN"/>'+
      '</w:rPr><w:t>'+text+'</w:t></w:r></w:p>';
  }).join('');
  return xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+body+section(true,unequal)+'</w:body>');
}

function sequence(word){
  const paragraph=(i,paragraphFormat)=>({kind:'word.setParagraphFormat',paragraphId:id(i),paragraphFormat});
  const free=i=>({kind:'word.setRunFormat',paragraphId:id(i),startOffset:0,endOffset:texts[i].length,format:{snapToGrid:false}});
  return [
    ['no-line',paragraph(0,{snapToGrid:false})],
    ['no-letter',free(0)],
    ['auto-off',paragraph(2,{autoSpaceEastAsianLatin:false,autoSpaceEastAsianNumber:false})],
    ['vertical-tight',{kind:'word.setSectionLayout',sectionId:word.sections[1].id,grid:{type:'linesAndChars',linePitch:18,characterSpace:12288}}],
    ['vertical-free',free(4)],
  ];
}

function checkModel(word,n){
  const layout=word.sections.map(s=>s.pageLayout);
  assert.deepEqual(layout.map(l=>l.textDirection),['lrTb','tbRl']);
  assert.deepEqual(layout.map(l=>l.grid.linePitch),[24,n<4?24:18]);
  for(const l of layout){
    assert.equal(l.columns.count,2);assert.equal(l.columns.spacing,18);
    assert.equal(l.grid.type,'linesAndChars');assert.equal(l.grid.characterSpace,12288);
  }
  const paras=texts.map((text,i)=>{
    const p=word.blocks.find(b=>b.id===id(i)),f=p.paragraphFormat;
    assert.equal(p.text,text);
    assert.equal(f.kinsoku,true);assert.equal(f.overflowPunctuation,false);
    assert.equal(f.wordWrap,false);assert.equal(f.adjustRightIndent,false);
    assert.equal(f.autoSpaceEastAsianLatin,i===2&&n<3);
    assert.equal(f.autoSpaceEastAsianNumber,i===2&&n<3);
    assert.equal(f.snapToGrid,i!==0||n===0);
    assert.equal(p.runs[0].snapToGrid,i!==2&&(i!==0||n<2)&&(i!==4||n<5));
    return {id:p.id,text,paragraphGrid:f.snapToGrid,runGrid:p.runs[0].snapToGrid,
      latin:f.autoSpaceEastAsianLatin,numbers:f.autoSpaceEastAsianNumber};
  });
  return {layout,paras};
}

function measure(ids){
  // Measure the same font in a separate inline formatting context. The
  // baseline is along x in vertical writing and along y in horizontal text.
  const sample=document.createElement('div'),glyph=document.createTextNode('水'),mark=document.createElement('span');
  sample.style.cssText='position:fixed;visibility:hidden;left:0;top:0;white-space:pre;pointer-events:none';
  mark.style.cssText='display:inline-block;width:0;height:0;vertical-align:baseline';
  sample.append(glyph,mark);document.body.append(sample);
  const ascent=(node,vertical)=>{
    const s=getComputedStyle(node.parentElement),range=new Range();
    sample.style.font=[s.fontStyle,s.fontWeight,s.fontSize,s.fontFamily].join(' ');
    sample.style.writingMode=s.writingMode;
    range.selectNodeContents(glyph);
    const box=range.getBoundingClientRect(),point=mark.getBoundingClientRect();
    return vertical?point.left-box.left:point.top-box.top;
  };
  try{
  const pages=[...document.querySelectorAll('.document-body .office-page[data-document-page]')];
  const paragraphs=ids.map(id=>{
    const nodes=document.querySelectorAll('.document-body .office-page p[data-paragraph="'+id+'"]');
    const p=nodes[0],frame=p?.closest('.office-page'),column=p?.closest('.word-column');
    if(!column||!frame)return null;
    const scale=frame.getBoundingClientRect().width/parseFloat(frame.style.inlineSize);
    const pt=x=>Math.round(x*.75/scale*100)/100;
    const page=frame.getBoundingClientRect();
    const style=getComputedStyle(p),vertical=style.writingMode!=='horizontal-tb';
    const bounds=p.getBoundingClientRect(),range=new Range(),lines=[];
    const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
    let offset=0;
    for(let t=walker.nextNode();t;t=walker.nextNode()){
      for(let i=0;i<t.length;i++){
        range.setStart(t,i);range.setEnd(t,i+1);
        const r=range.getBoundingClientRect();
        const cross=pt(vertical?bounds.right-r.right:r.top-bounds.top);
        const start=pt(vertical?r.top-bounds.top:r.left-bounds.left);
        const end=pt(vertical?r.bottom-bounds.top:r.right-bounds.left);
        if(!lines.length||Math.abs(cross-lines.at(-1).cross)>4)lines.push({cross,text:'',starts:[],finish:0});
        const line=lines.at(-1);
        // Compare baselines with the same font. The leading Latin letters
        // use a different ascent from the Han glyphs on the same line.
        if (/\p{Script=Han}/u.test(t.data[i])&&line.han===undefined){
          line.han=cross;
          const at=vertical?r.left-page.left:r.top-page.top;
          line.baseline=pt(at+scale*ascent(t,vertical));
        }
        line.start??=offset;line.end=++offset;
        line.text+=t.data[i];line.starts.push(start);line.finish=end;
      }
    }
    return {id,fragments:nodes.length,page:pages.indexOf(frame)+1,column:[...frame.querySelectorAll('.word-column')].indexOf(column),
      width:pt(column.getBoundingClientRect().width),mode:style.writingMode,
      spacing:(parseFloat(getComputedStyle(p.querySelector('.word-run')).letterSpacing)||0)*.75,
      pitch:Number(p.dataset.wordGridPitch||0),lineBreak:style.lineBreak,breakWords:style.wordBreak,
      autospace:style.getPropertyValue('text-autospace'),boundarySpans:p.querySelectorAll('[data-word-autospace]').length,
      lines};
  });
  return {count:pages.length,paragraphs};
  }finally{sample.remove()}
}

function verify(view,n,base){
  const {paragraphs:rows}=view;
  assert.equal(view.count,2);
  assert.deepEqual(rows.map(p=>p.page),[1,1,1,1,2,2,2,2]);
  assert.deepEqual(rows.map(p=>p.column),[0,0,n===0?1:0,1,0,0,n<4?1:0,1]);
  for(const [i,p] of rows.entries()){
    assert.equal(p.fragments,1);
    assert.ok(Math.abs(p.width-125)<.2);
    assert.equal(p.mode,i<4?'horizontal-tb':'vertical-rl');
    assert.equal(p.lineBreak,'strict');
    assert.equal(p.breakWords,'normal');
    const lines=p.lines.map(l=>l.text);
    assert.equal(lines.join(''),texts[i]);
    for(const line of p.lines){
      assert.doesNotMatch(line.text,/^[）。]|（$/u);
      assert.ok(line.finish>0&&line.finish<125.5,p.id+' end '+line.finish);
    }
    for(const [j,line] of p.lines.slice(1).entries()){
      const step=line.han-p.lines[j].han;
      assert.ok(p.pitch?Math.abs(step-p.pitch)<.25:step>0&&step<22,p.id+' line step '+step);
    }
    if(i===0||i===4){
      const split=p.spacing?7:10;
      assert.deepEqual(lines,[period.slice(0,split),period.slice(split)]);
    }else if(i===1||i===5){
      assert.deepEqual(lines,[bracket.slice(0,7),bracket.slice(7)]);
    }else if(i===3||i===7){
      assert.ok(lines.some(line=>line.includes(token)),JSON.stringify(lines));
    }else if(i===6){
      assert.deepEqual(lines,[texts[i].slice(0,8),texts[i].slice(8)]);
    }else assert.deepEqual(lines,[width]);
  }
  if(n>=3){
    const before=base.paragraphs[2].lines[0].starts;
    const {starts,finish}=rows[2].lines[0];
    // Compare a complete CJK–Latin or CJK–number pair to include both gaps.
    for(const i of [0,4])assert.ok(before[i+2]-before[i]>starts[i+2]-starts[i]+1);
    assert.ok(starts[4]-starts[3]>starts[2]-starts[1]+1);
    assert.ok(finish-starts[7]>starts[6]-starts[5]+1);
  }
}

export async function gridBreaks(c){
  const t=await open(c,kinsokuFiles[0],'grid-breaks',xml=>prepare(xml));
  const states=[],steps=sequence(t.word);
  const inspect=async(label,n,compare=false)=>{
    const data=checkModel(await t.d.word(),n);
    let view;
    try{
      await c.until(async()=>{
        view=await c.evaluate('('+measure+')('+q(data.paras.map(p=>p.id))+')');
        return view.paragraphs.every((p,i)=>p && p.pitch===(data.paras[i].paragraphGrid?data.layout[i<4?0:1].grid.linePitch:0)
          && p.spacing===(data.paras[i].runGrid?3:0)
          && (i!==2 || (p.autospace!=='no-autospace'||p.boundarySpans>0)===data.paras[i].latin));
      },label+' published grid and spacing');
    }finally{t.log(label,{...data,view})}
    verify(view,n,states[0]);
    if(compare)assert.deepEqual(view,states[n],label);
    else states[n]=view;
  };
  await inspect('initial',0);await c.shot('grid-breaks-initial');
  for(const [i,[label,command]] of steps.entries()){
    await t.edit(()=>t.test.edit(command));await inspect(label,i+1);
    await c.shot('grid-breaks-'+label);
    await t.round((action,n)=>inspect(label+'-'+action,n,true),i+1);
  }
  const {b,changed}=await t.save();
  assert.deepEqual(changed,['word/document.xml']);
  const xml=strFromU8(b['word/document.xml']);
  assert.equal(xml.match(/<w:cols w:num="2" w:space="360"\/>/gu)?.length,2);
  assert.match(xml,/<w:textDirection w:val="tbRl"\/>/u);
  assert.match(xml,/<w:docGrid\b[^>]*w:linePitch="360"/u);
  await inspect('reopened',steps.length,true);await c.shot('grid-breaks-reopened');
  c.passed('LY-05');
}

// Companion to the equal-width case. Use short all-Han runs to separate
// the file's column geometry from font-dependent punctuation behavior.
const layoutText=Array.from('甲乙丙丁戊己庚辛',n=>n+'一二三四五六七八九十');
export async function layoutEditions(c){
  const t=await open(c,kinsokuFiles[0],'layout-editions',xml=>prepare(xml,true));
  const beforeAfter=[];
  const inspect=async(label,n,replay=false)=>{
    const word=await t.d.word(),layouts=word.sections.map(s=>s.pageLayout);
    assert.deepEqual(layouts.map(l=>[l.textDirection,l.orientation,l.width,l.height,l.margins.top,l.margins.bottom]),
      [['lrTb','landscape',340,189,36,36],['tbRl','portrait',340,380,127.5,127.5]]);
    for(const l of layouts){
      assert.deepEqual([l.margins.left,l.margins.right,l.columns.count,l.columns.equalWidth],[36,36,2,false]);
      assert.deepEqual(l.columns.items.map(v=>v.width),[104,146]);assert.equal(l.columns.items[0].spacing,18);
      assert.deepEqual([l.grid.type,l.grid.linePitch,l.grid.characterSpace],['linesAndChars',24,12288]);
    }
    const ids=layoutText.map((text,i)=>{
      const p=word.blocks.find(b=>b.id===id(i));assert.equal(p.text,text);
      assert.equal(p.paragraphFormat.snapToGrid,true);
      assert.equal(p.runs[0].snapToGrid,!n||i%4!==0);
      return p.id;
    });
    let view;
    try{
      await c.until(async()=>{
        view=await c.evaluate('('+measure+')('+q(ids)+')');
        return view.paragraphs.every((p,i)=>p&&p.pitch===24&&p.spacing===(n&&i%4===0?0:3));
      },label+' unequal columns and two grid levels');
    }finally{t.log(label,{layouts,view})}
    assert.equal(view.count,2);
    for(const [i,p] of view.paragraphs.entries()){
      const v=i>=4,col=i%4<2?0:1,width=col?146:104;
      assert.deepEqual([p.fragments,p.page,p.column,p.mode],[1,v?2:1,col,v?'vertical-rl':'horizontal-tb']);
      assert.ok(Math.abs(p.width-width)<.25);
      assert.equal(p.lines.length,2);
      const [a,b]=p.lines;
      assert.ok(Math.abs((v?a.baseline-b.baseline:b.baseline-a.baseline)-24)<.25);
      assert.equal(a.start,0);assert.equal(a.end,b.start);assert.equal(b.end,layoutText[i].length);
      assert.equal(a.text+b.text,layoutText[i]);
      assert.equal(a.end,v?(p.spacing?8:10):col?9:p.spacing?6:8);
      for(const line of p.lines)assert.ok(line.finish>0&&line.finish<=(v?125:width)+.25);
    }
    if(replay)assert.deepEqual(view,beforeAfter[n]);
    else beforeAfter[n]=view;
  };
  await inspect('before',0);await c.shot('unequal-grid-both-pages');
  await t.edit(()=>t.test.edit({kind:'document.batch',commands:[0,4].map(i=>({kind:'word.setRunFormat',paragraphId:id(i),
    startOffset:0,endOffset:layoutText[i].length,format:{snapToGrid:false}}))}));
  await inspect('changed',1);await c.shot('unequal-grid-character-off');
  await t.round((label,n)=>inspect(label,n,true));
  const {b,changed}=await t.save();
  assert.deepEqual(changed,['word/document.xml']);
  const xml=strFromU8(b['word/document.xml']);
  assert.equal(xml.match(/<w:col w:w="2080" w:space="360"\/><w:col w:w="2920"\/>/gu)?.length,2);
  await inspect('reopened',1,true);await c.shot('unequal-grid-reopened');
  c.passed('IS-02');
}
