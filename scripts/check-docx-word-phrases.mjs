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
import { installed } from './document-check.mjs';
// Compare joined text to the configured dictionaries, then check formatting
// and range endpoints through both running document interfaces.
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {Converter,Locale} from 'opencc-js';
import {strToU8,strFromU8,unzipSync,zipSync} from 'fflate';
import {select,setup} from './docx-session-command.mjs';
const { wordPhraseConverter } = await installed('growth.document.docx/dist/engine/docxRuntime/editor/native/wordPhrases.js');

for(const [from,to] of [['cn','twp'],['twp','cn']]){
  test('term boundary and scalar parity '+from+' to '+to,()=>{
    const groups=[Locale.from[from],Locale.to[to]];
    const ordinary=Converter({from,to}),styled=wordPhraseConverter(...groups);
    const terms=new Set(['A😀é𠀀','互联网和头发','網際網路和頭髮']);
    for(const dict of groups.flat()){
      for(const row of typeof dict==='string'?dict.split('|'):dict){
        const term=typeof row==='string'?row.split(' ')[0]:row[0];
        if(term)terms.add(term);
      }
    }
    for(const term of terms){
      const input=['',...term,'',' Test 𠀀'];
      const actual=styled(input);
      assert.equal(actual.length,input.length);
      assert.ok(actual.every(value=>value.isWellFormed()));
      assert.equal(actual.join(''),ordinary(input.join('')),term);
    }
    console.log('verified terms',from,to,terms.size);
  });
}

const fragments={simple:['头发与发','展 Internet 互','联网，皇后以后'],traditional:['頭髮與發','展 Internet 網','際網路，皇后以後']};
const prefix='A😀 ',suffix=' / 23';
function seed(parts){
  return file=>{
    const z=unzipSync(file),name='word/document.xml';
    z[name]=strToU8(strFromU8(z[name]).replace('普通文字 Normal  ',prefix+parts[0])
      .replace('加粗 Bold  ',parts[1]).replace('斜体 Italic  ',parts[2]).replace('下划线 Underline',suffix));
    return zipSync(z);
  };
}
const facts=w=>({
  text:w.blocks[3].text,
  runs:w.blocks[3].runs.filter(r=>r.text).map(r=>[r.text,!!r.bold,!!r.italic,r.underlineStyle,r.fontFamily]),
  comments:w.comments.map(r=>[r.id,r.startParagraphId,r.startOffset,r.endParagraphId,r.endOffset,r.text]),
});
for(const [action,source,target] of [
  ['traditional',fragments.simple,fragments.traditional],['simplified',fragments.traditional,fragments.simple],
]){
  select('terms','D011',action,(s,w)=>{
    const p=w.blocks[3],startOffset=prefix.length,endOffset=startOffset+source.join('').length;
    assert.equal(p.text,prefix+source.join('')+suffix);
    setup(s,{kind:'word.addComment',startParagraphId:p.id,endParagraphId:p.id,startOffset,endOffset,text:'review',author:'A',date:'2026-12-18T02:20:00Z'});
    const command={kind:'word.transformText',paragraphId:p.id,expected:p.text,action,unit:'word',startOffset,endOffset};
    let reference;
    return {
      command,archive:true,invalid:[{...command,expected:'old'}],
      async read({w,ui,query}){
        const snapshot=facts(w);
        assert.deepEqual(facts(ui),snapshot);
        assert.equal((await query('paragraph',{id:p.id})).text,snapshot.text);
        assert.deepEqual((await query('comments')).items.map(c=>[c.startOffset,c.endOffset]),w.comments.map(c=>[c.startOffset,c.endOffset]));
        return snapshot;
      },
      verify(a,b){
        const expected=structuredClone(a.value);
        assert.deepEqual(expected.runs.map(r=>r[0]),[prefix,...source,suffix]);
        expected.text=prefix+target.join('')+suffix;
        for(let i=0;i<target.length;i++)expected.runs[i+1][0]=target[i];
        expected.comments[0][4]=prefix.length+target.join('').length;
        assert.deepEqual(b.value,expected);
        reference=expected;
        return expected;
      },
      full(ast){assert.deepEqual(facts(ast.word),reference)},
    };
  },seed(source));
}
