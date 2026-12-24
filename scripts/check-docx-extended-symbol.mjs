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
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,strToU8,zipSync,unzipSync} from 'fflate';
import {select,xmlPart,open,source as fixtures} from './docx-session-command.mjs';
const { docxClipboardFragment } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/clipboardFragment.js');
import {source,destination,fixture,legacy,summary,validate,main,glyph,replacement,font} from './docx-extended-symbol.mjs';
const read=async({w,ui,query})=>{
  const result=[];
  for (const id of [source,destination]){
    const native=summary(w.blocks.find(b=>b.id===id)),view=summary(ui.blocks.find(b=>b.id===id));
    const agent=summary(await query('paragraph',{id}));
    assert.deepEqual(native,view);assert.deepEqual(native,agent);
    result.push(native);
  }
  return result;
};
const full=(ast,expected)=>assert.deepEqual(ast.word.blocks.slice(0,2).map(summary),expected);
for(const choice of [true,false])for(const paste of [true,false]){
  const label=(choice?'choice':'direct')+(paste?'-paste':'-update');
  select('extended','D011',label,s=>{
    const update={kind:'word.updateSymbol',paragraphId:source,offset:1,codePoint:replacement.codePointAt(0),fontFamily:font};
    const range={start:{paragraphId:source,offset:0},end:{paragraphId:source,offset:4}};
    const fragment=docxClipboardFragment(s.ast(),range,()=>assert.fail('Unexpected image'));
    assert.equal(fragment.paragraphs[0].runs[1].symbol.codePoint,glyph.codePointAt(0));
    const insert={kind:'word.pasteParagraphs',paragraphId:destination,startOffset:0,endOffset:4,fragment};
    const forged=structuredClone(insert);forged.fragment.paragraphs[0].runs[1].symbol.codePoint=0xd800;
    return {archive:true,command:paste?insert:update,invalid:[forged,{...update,offset:2},{...update,codePoint:0x110000}],
      read,full,
      verify(a,b){
        validate(a.value[0]);validate(b.value[0],paste?glyph:replacement);
        assert.equal(a.value[1].text,'Next');
        if(paste)validate(b.value[1]);else assert.deepEqual(b.value[1],a.value[1]);
        return {before:a.value,after:b.value};
      },
      inspect(bytes,input){
        const before=legacy(input),after=legacy(bytes);
        assert.deepEqual(before,[choice?'AWaveB':'AB','Next']);
        assert.deepEqual(after,[choice?paste?'AWaveB':'A'+replacement+'B':'AB',paste?'A'+glyph+'B':'Next']);
        const xml=xmlPart(bytes,main);
        assert.ok(xml.includes(paste?'0001F30A':'0001F30E'));
        return {before,after};
      }};
  },bytes=>fixture(bytes,choice));
}

test('D011 symbol choices with extension metadata retain the original and reject replacement',()=>{
  const name='docx-04-multilingual-formatting.docx';
  const base=fixture(readFileSync(join(fixtures,name)),true);
  for(const [from,to] of [
    ['<w:t>Wave','<w:t xml:lang="en">Wave'],
    ['<ext:symEx ','<ext:symEx xmlns:extra="urn:vendor" extra:ref="preserve" '],
  ]){
    const parts=unzipSync(base);
    const xml=strFromU8(parts[main]);
    assert.ok(xml.includes(from));
    parts[main]=strToU8(xml.replace(from,to));
    const input=zipSync(parts),s=open(name,input);
    try{
      const before=s.ast();
      assert.throws(()=>s.apply({kind:'word.updateSymbol',paragraphId:source,offset:1,
        codePoint:replacement.codePointAt(0),fontFamily:font}),{code:'docx-text-extension-loss',part:main});
      assert.equal(s.ast(),before);
      assert.deepEqual(Buffer.from(s.serialize()),Buffer.from(input));
    }finally{s.close()}
  }
});
