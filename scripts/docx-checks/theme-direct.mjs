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
import {select,open,clean,missing,xmlPart} from '../docx-session-command.mjs';
import {mappedThemeCopy} from '../docx-theme-preset-input.mjs';

const theme='word/theme/theme1.xml';
const expected=['fillStyleLst','lnStyleLst','effectStyleLst','bgFillStyleLst'];
const drawing=b=>[b.drawingId,b.stroke,b.fill,b.themeEffectIndex??null];
const colors=p=>p.runs.map(r=>[r.text,r.color??null,r.themeColor??null]);
const state=(w,index)=>({
  text:colors(w.blocks[index]),shapes:w.blocks.filter(b=>b.type==='drawing').map(drawing),
  adjacent:index?[0,5,6].map(i=>colors(w.blocks[i])):[colors(w.blocks[1])],
});
for(const [doc,label,order,stroke] of [
  ['D051','incomplete'],['D114','exchange',[],'#C0504D'],
  ['D114','light-dark',['tint','shade'],'#705453'],
  ['D114','dark-light',['shade','tint'],'#B09493'],
]){
  const mapped=doc==='D114',index=mapped?1:0;
  select('theme-direct',doc,label,(_s,w)=>{
    const p=w.blocks[index];
    const command={kind:'word.setRunFormat',paragraphId:p.id,startOffset:0,endOffset:p.text.length,format:{color:'#0070C0'}};
    return {archive:true,command,invalid:[{...command,paragraphId:missing},{...command,endOffset:p.text.length+1}],
      async read({w,ui,query,overview}){
        const observed=state(w,index);
        assert.deepEqual(state(ui,index),observed);
        const paragraph=await query('paragraph',{id:p.id});
        assert.deepEqual(colors(paragraph),observed.text);
        if(mapped){
          assert.deepEqual([overview.themePalette.palette.accent1,overview.themePalette.palette.accent2],['376698','C0504D']);
          assert.deepEqual([overview.themePalette.mappings.accent1,overview.themePalette.mappings.accent2],['accent2','accent1']);
          assert.deepEqual(observed.adjacent.map(v=>v[0][1]),['#C0504D','#DFA7A6','#2B6938']);
          assert.deepEqual(observed.shapes,[['88',stroke,'#376698',1],['89','#521220','#98432B',null]]);
          const ids=(await query('drawings',{limit:10})).items;
          const actual=await Promise.all(ids.map(async({id})=>drawing((await query('drawings',{id})).item)));
          assert.deepEqual(actual,observed.shapes);
        }
        return {...observed,fonts:clean(w.themeFonts)};
      },
      verify(a,b){
        assert.deepEqual(a.value.text,[[p.text,mapped?'#C0504D':null,mapped?'accent1':null]]);
        assert.deepEqual(b.value.text,[[p.text,'#0070C0',null]]);
        assert.deepEqual({...a.value,text:b.value.text},b.value);
        return b.value;
      },
      async inspect(saved,before){
        const result={};
        for(const [key,docx] of [['original',before],['saved',saved]]){
          const cold=open(label+'.docx',docx);
          try{
            const check=await cold.validateSchema(undefined,theme);
            assert.equal(check.checkedParts,1);
            result[key]=check.issues.map(e=>[e.part,e.category,e.xpath]);
            assert.deepEqual(result[key],mapped?[]:expected.map(n=>[theme,'structure','/a:theme/a:themeElements/a:fmtScheme/a:'+n]));
          }finally{cold.close()}
        }
        const xml=xmlPart(saved,'word/document.xml');
        assert.equal(xml.match(/<w:color w:val="0070C0"\s*\/>/gu)?.length,1);
        if(mapped){
          const references=b=>xmlPart(b,'word/document.xml').match(/<w:(?:background|color)\b[^>]*w:themeColor="accent1"[^>]*>/gu);
          const original=references(before);
          assert.equal(original.length,4);
          assert.deepEqual(references(saved),[original[0],original[1],original[3]]);
          const drawingParts=b=>xmlPart(b,'word/document.xml').match(/<w:drawing>.*?<\/w:drawing>/gsu);
          assert.deepEqual(drawingParts(saved),drawingParts(before));
        }
        return result;
      },
    };
  },bytes=>mapped?mappedThemeCopy(bytes,order):bytes);
}
