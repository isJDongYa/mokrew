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
// Independent native controls for the typography and inline-object handoffs.
// Rendered strings cannot stand in for fields, embedded math, or linked runs.
import assert from 'node:assert/strict';

export const textCases={
  P048:'pptx-03-text-anchors-and-scripts.pptx',
  P058:'pptx-12-native-text-search.pptx',
  P059:'pptx-13-native-text-replacement.pptx',
  P067:'pptx-20261210-mokrew-native-outline-levels.pptx',
  P068:'pptx-21-text-ranges-symbols-and-fields.pptx',
  P069:'pptx-22-paragraph-properties-and-lists.pptx',
  P092:'pptx-45-native-text-flow-and-fit.pptx',
  P093:'pptx-46-embedded-font-metrics-and-fallback.pptx',
  P097:'pptx-50-mtx-compressed-embedded-font.pptx',
  P119:'pptx-74-native-text-warp-and-wordart.pptx',
  P121:'pptx-76-native-character-paint.pptx',
  P122:'pptx-77-native-character-effects-and-3d.pptx',
  P128:'pptx-83-licensed-presentation-dependencies.pptx',
  P132:'pptx-mokrew-113-adjacent-inline-equation.pptx',
  P133:'pptx-mokrew-113-protected-inline-table-cell.pptx',
};
export const target={
  P048:[[257,5],[256,5]],P058:[[271,5],[273,4,1,1]],P059:[[256,3]],P067:[[256,2]],
  P068:[[256,6]],P069:[[256,6]],P092:[[257,5]],P093:[[256,4]],P097:[[256,2],[256,4]],
  P119:[[256,741]],P121:[[256,761]],P122:[[256,771],[259,774]],P128:[[256,8],[257,2]],
  P132:[[256,2]],P133:[[256,2,0,0]],
};
function search(elements,id){
  for(const item of elements){
    if(item.id===String(id))return item;
    const child=search(item.children??[],id);
    if(child)return child;
  }
}
const shape=(deck,[page,id])=>search(deck.slides.find(s=>s.id===String(page)).elements,id);
const text=(deck,where)=>where.length>2?shape(deck,where).rows[where[2]].cells[where[3]]:shape(deck,where);
const paragraphs=(deck,where)=>text(deck,where).textBody.paragraphs;
const run=(deck,where,index,offset)=>paragraphs(deck,where)[index].runs[offset];
const range=(start,end)=>({start,end});
const batch=(...commands)=>({kind:'document.batch',commands});
const shadow={radius:.5,distance:19,direction:8,color:'#932F78',opacity:100};
const point=(deck,where,paragraph)=>paragraphs(deck,where).slice(0,paragraph).reduce((a,p)=>a+p.text.length+1,0);
const expected=(n,prior,next)=>n?next:prior;

export function observeText(code,deck){
  return target[code].map(where=>{
    const item=shape(deck,where),body=text(deck,where).textBody;
    const data={id:item.id,bounds:item.bounds,body:body.text,properties:body.properties};
    data.paragraphs=body.paragraphs.map(p=>({
      level:p.level,alignment:p.alignment,marginLeft:p.marginLeft,indent:p.indent,bullet:p.bullet,lineSpacing:p.lineSpacing,
      runs:p.runs.map(r=>({text:r.text,click:r.clickAction,field:r.fieldType,fieldId:r.fieldId,math:r.math?.text,
        size:r.fontSize,font:r.fontFamily,spacing:r.spacing,bold:r.bold,paint:r.textPaint,line:r.textOutline,effects:r.textEffects})),
    }));
    if(item.rows)data.grid=item.rows.map(row=>row.cells.map(c=>[c.id,c.text]));
    return data;
  });
}
export function registerTextControls({scenario,at,address}){
  for(const [code,fixture] of Object.entries(textCases))scenario(code,fixture,first=>{
    const [a,b=a]=target[code],original=text(first,a),other=text(first,b);
    const cmd=(where,kind,fields)=>at(address(...where),kind,fields);
    const current=(deck,where)=>text(deck,where).text;
    const chars=(where,create)=>deck=>{
      const cell=where.length>2;
      const replacements=create(deck).map(([paragraphIndex,runIndex,value])=>{
        const expected=run(deck,where,paragraphIndex,runIndex).text;
        // The public character command indexes the DrawingML tokens only.
        const nativeIndex=paragraphs(deck,where)[paragraphIndex].runs.slice(0,runIndex).filter(r=>!r.math).length;
        return {paragraphIndex,runIndex:nativeIndex,expected,text:typeof value==='string'?value:value(expected)};
      });
      return cmd(where,cell?'setTableCellCharacters':'setShapeTextCharacters',
        {...(cell?{cellId:text(deck,where).id}:{}),replacements});
    };
    const fix=(where,p,i,change)=>chars(where,()=>[[p,i,change]]);
    const suffix=(where,value,p=0,i=0)=>fix(where,p,i,s=>s+value);
    const move=(where,key,by)=>deck=>{
      const box=shape(deck,where).bounds;
      return cmd(where,'setShapeTransform',{bounds:{...box,[key]:box[key]+by}});
    };
    const properties=(where,properties)=>()=>cmd(where,'setTextBoxProperties',{properties});
    const style=(where,start,end,style)=>()=>cmd(where,'formatTextRange',{range:range(start,end),style});
    const para=(index,properties)=>deck=>{
      const start=point(deck,a,index);
      return cmd(a,'setParagraphProperties',{range:range(start,start+1),properties});
    };
    const token=(kind,start,text)=>cmd(a,'insertTextToken',{range:range(start,start),token:{kind,text}});
    const match=(offset,search,replacement)=>()=>cmd(a,'replaceTextMatch',{paragraph:0,offset,search,length:search.length,replacement});
    const single=original.text.length;
    const actions={
      P048:[fix(a,0,0,s=>s.replace('日本語','港日本語')),properties(b,{anchor:'middle'}),suffix(a,' · 048C')],
      P058:[fix(a,0,3,s=>s.replace('Calibration','M-058-A')),fix(b,0,0,s=>s.replace('CALIBRATION','M-058-B')),suffix(a,' / 058C',0,3)],
      P059:[match(7,'Calibration','Verification'),match(19,' / ',' M-059-B / '),suffix(a,' M-059-C',0,1)],
      P067:[para(0,{level:1}),para(1,{level:0}),suffix(a,' M-067-C')],
      P068:[()=>batch(token('slideNumber',single),token('symbol',single,'★')),move(a,'x',127000),()=>token('symbol',0,'▲')],
      P069:[para(1,{marginLeft:36}),para(2,{lineSpacing:{kind:'percent',value:150}}),para(1,{indent:-18})],
      P092:[()=>{
        const rows=paragraphs(first,a),source=rows.at(-1),text='M-092-A Inspect both release valves';
        return cmd(a,'setShapeText',{paragraphs:[...rows,{...source,text,runs:[{...source.runs.at(-1),text}]}]});
      },move(a,'width',-381000),()=>cmd(a,'setShapeText',{paragraphs:paragraphs(first,a)})],
      P093:[suffix(a,' gauge',1),style(a,17,22,{spacing:1.5}),suffix(a,' 93C')],
      P097:[suffix(a,' M-097-A'),move(b,'x',127000),fix(a,0,0,s=>'097C '+s)],
      P119:[suffix(a,' M-119-A'),properties(a,{textWarp:{preset:'textArchUp',adjustments:[{name:'adj',value:7800000}]}}),fix(a,0,0,s=>'119C '+s)],
      P121:[style(a,0,2,{color:'#A81354'}),style(a,2,3,{textOutline:{kind:'solid',color:'#7D1928',width:3.5}}),style(a,0,2,{bold:false})],
      P122:[style(a,0,single,{textEffect:{kind:'outerShdw',settings:shadow}}),
        properties(b,{textRotation3d:{camera:'orthographicFront',x:22,y:41,z:0}}),
        style(a,0,single,{textEffect:{kind:'outerShdw',settings:{...shadow,distance:16}}})],
      P128:[move(a,'x',127000),suffix(b,' M-128-B'),move(a,'y',63500)],
      P132:[suffix(a,'交接',0,0),fix(a,0,2,s=>'132'+s),fix(a,0,0,s=>'132C '+s)],
      P133:[suffix(a,'M-133-A '),move(a,'x',127000),suffix(a,' M-133-C',0,2)],
    }[code];
    return {actions,observe(deck,n,read){
      const v=observeText(code,deck),aText=current(deck,a),bText=current(deck,b);
      const [firstValue,secondValue=firstValue]=v, box=firstValue.bounds;
      const before=shape(first,a).bounds;
      const [p,q,r]=firstValue.paragraphs;
      const late=n>=2,last=n===3;
      const item=read({scope:'shape',shapeId:String(a[1]),slideId:String(a[0])}).shape;
      assert.deepEqual(item.bounds,box);
      switch(code){
        case 'P048':
          assert.equal(aText,expected(n,original.text,original.text.replace('日本語','港日本語'))+(last?' · 048C':''));
          assert.equal(secondValue.properties.anchor,late?'middle':'top');
          assert.equal(bText,other.text);
          break;
        case 'P058':
          assert.equal(aText,expected(n,original.text,original.text.replace(' / Calibration',' / M-058-A'))+(last?' / 058C':''));
          assert.equal(bText,late?other.text.replace('CALIBRATION','M-058-B'):other.text);
          assert.equal(shape(deck,b).rows[0].cells[0].text,'Sample');
          break;
        case 'P059':
          assert.equal(aText,n?original.text.replace('Calibration /','Verification'+(last?' M-059-C':'')+(late?' M-059-B /':' /')):original.text);
          assert.deepEqual(p.runs[2].click,run(first,a,0,2).clickAction);
          assert.ok(p.runs[2].click);
          if(late)assert.equal(p.runs[2].text,' M-059-B / ');
          assert.deepEqual([p.runs[5].field,p.runs[5].fieldId],[run(first,a,0,5).fieldType,run(first,a,0,5).fieldId]);
          break;
        case 'P067':
          assert.deepEqual([p.level,q.level,r.level],[n?1:0,late?0:1,2]);
          assert.equal(aText,original.text.replace('record\n','record'+(last?' M-067-C':'')+'\n'));
          break;
        case 'P068':
          assert.equal(aText,(last?'▲':'')+original.text+(n?'★1':''));
          assert.equal(box.x,before.x+(late?127000:0));
          assert.equal(p.runs.filter(r=>r.field==='slidenum').length,n?1:0);
          break;
        case 'P069':
          assert.equal(q.marginLeft,n?36:30);
          assert.equal(q.indent,last?-18:-22);
          assert.deepEqual(r.lineSpacing,late?{kind:'percent',value:150}:undefined);
          assert.equal(aText,original.text);
          assert.deepEqual([p.bullet,q.bullet,r.bullet],paragraphs(first,a).map(p=>p.bullet));
          break;
        case 'P092':{
          assert.equal(firstValue.properties.overflow,'text-autofit');
          assert.equal(aText,original.text+(n&&!last?'\nM-092-A Inspect both release valves':''));
          assert.equal(box.width,before.width-(late?381000:0));
          const layout=read({scope:'layout',page:2,shapeId:'5',width:960}).boxes.items[0];
          assert.ok(layout.scale<1&&layout.lines.length>=(n&&!last?6:5));
          firstValue.layout={scale:layout.scale,lines:layout.lines.length};
          break;
        }
        case 'P093':
          assert.equal(aText,original.text.replace('regular\n','regular'+(last?' 93C':'')+'\n')+(n?' gauge':''));
          assert.equal(q.runs[0].font,'Echo Ink Fixture Metric');
          assert.equal(q.runs[0].spacing,late?1.5:undefined);
          break;
        case 'P097':
          assert.equal(aText,(last?'097C ':'')+original.text+(n?' M-097-A':''));
          assert.equal(secondValue.bounds.x,shape(first,b).bounds.x+(late?127000:0));
          assert.equal(bText,other.text);
          assert.equal(secondValue.paragraphs[1].runs[0].font,'FontAwesome');
          break;
        case 'P119':{
          assert.equal(aText,(last?'119C ':'')+original.text+(n?' M-119-A':''));
          const warp=firstValue.properties.textWarp;
          assert.equal(warp.preset,'textArchUp');
          assert.equal(warp.adjustments[0].formula,late?'val 7800000':'val 9300000');
          assert.deepEqual(p.runs[0].paint,run(first,a,0,0).textPaint);
          break;
        }
        case 'P121':
          assert.equal(aText,original.text);
          assert.equal(p.runs[0].paint.color,n?'#A81354':'#293B57');
          assert.equal(p.runs[0].bold,!last);
          if(n)assert.equal(p.runs[0].text,'TE');
          if(late)assert.deepEqual([p.runs[1].text,p.runs[1].line.color,p.runs[1].line.width],['R','#7D1928',3.5]);
          assert.deepEqual(p.runs.at(-1).paint,run(first,a,0,1).textPaint);
          break;
        case 'P122':
          assert.equal(aText,original.text);
          if(n)assert.deepEqual(p.runs[0].effects.find(e=>e.type==='outerShdw'),{type:'outerShdw',radius:.5,direction:8,color:'#932F78',transparency:0,distance:last?16:19});
          assert.equal(secondValue.properties.textRotation3d.y,late?41:36);
          assert.equal(bText,other.text);
          break;
        case 'P128':
          assert.equal(box.x,before.x+(n?127000:0));
          assert.equal(box.y,before.y+(last?63500:0));
          assert.equal(aText,original.text);
          assert.equal(p.runs[0].font,'Document-only fixture');
          assert.equal(bText,other.text+(late?' M-128-B':''));
          break;
        case 'P132':
          assert.equal(aText,(last?'132C ':'')+'Expression: '+(n?'交接':'')+'x^2'+(late?'132':'')+' remains editable.');
          assert.deepEqual(run(deck,a,0,1).math,run(first,a,0,1).math);
          break;
        case 'P133':
          assert.equal(aText,original.text.replace('Check ','Check '+(n?'M-133-A ':'')).replace('gate.','gate.'+(last?' M-133-C':'')));
          assert.equal(box.x,before.x+(late?127000:0));
          for(const i of [1,4,6])assert.deepEqual(run(deck,a,0,i),run(first,a,0,i));
          assert.equal(firstValue.grid[0][1][1],'Unaffected table cell');
          break;
      }
      return v;
    },extra({parts}){
      assert.equal(parts.length,1);
      assert.match(parts[0],/^ppt\/slides\/slide[0-9]+\.xml$/u);
    }};
  });
}
