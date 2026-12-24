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
// Exercise a linked story through both live command paths. A color edit
// leaves the width, spacing, border style, extension and other edges alone.
import assert from 'node:assert/strict';
import {select,xmlPart} from './docx-session-command.mjs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
const part='word/header3.xml';
const seed=input=>{
  const z=unzipSync(input);
  const border='<w:bottom xmlns:x="urn:local:edge" w:val="double" w:sz="17" w:space="5" w:color="284430" w:shadow="1" w:themeColor="accent4" w:themeTint="C0" x:themeTint="36"/>';
  const add=(path,line)=>z[path]=strToU8(strFromU8(z[path]).replace('<w:p>','<w:p><w:pPr><w:pBdr><w:top w:val="dotted" w:sz="4" w:color="653327"/>'+line+'</w:pBdr></w:pPr>'));
  add(part,border);add('word/header2.xml',border+border);
  return zipSync(z);
};
const header=s=>s.headers.find(h=>h.type==='default');
const state=w=>({
  sections:w.sections.map(s=>[s.id,header(s).partPath,!!header(s).inherited,header(s).blocks[0].paragraphFormat.borders]),
  variants:w.sections[0].headers.map(h=>[h.type,h.blocks.map(p=>p.text)]),
  titles:w.blocks.map(p=>p.text),
});
select('rule','D108','linked',(s,w)=>{
  const command={kind:'word.editPageStory',sectionId:w.sections[1].id,story:'header',type:'default',action:'decorate',paragraph:0,ruleColor:'#B14422'};
  return {archive:true,command,parts:[part],invalid:[{...command,ruleColor:'#abc'},{...command,paragraph:1},{...command,type:'first'},{...command,type:'even'}],
    async read({w,ui,query}){
      const summary=state(w);assert.deepEqual(state(ui),summary);
      const storyId='word:story:header:'+part,story=await query('stories',{id:storyId});
      assert.deepEqual(story.story.references.map(r=>r.inherited),[false,true]);
      const p=header(w.sections[1]).blocks[0];
      const row=await query('paragraph',{id:p.id,storyId});
      assert.equal(row.text,p.text);assert.deepEqual(row.paragraphFormat.borders,p.paragraphFormat.borders);
      return summary;
    },
    verify(a,b){
      const expected=structuredClone(a.value);
      for(const [i,row] of expected.sections.entries()){
        const [id,path,linked,borders]=row;
        assert.equal(id,'word:section:'+i);assert.equal(path,part);assert.equal(linked,Boolean(i));
        assert.equal(borders.bottom.style,'double');assert.equal(borders.bottom.space,5);
        delete borders.bottom.themeColor;delete borders.bottom.themeTint;
        borders.bottom.color=command.ruleColor;
      }
      assert.deepEqual(b.value,expected);return {sections:b.value.sections};
    },
    full(ast,expected){assert.deepEqual(state(ast.word),expected)},
    inspect(saved){
      const xml=xmlPart(saved,part);
      for(const attr of ['w:sz="17"','w:space="5"','w:color="B14422"','w:shadow="1"','x:themeTint="36"'])assert.ok(xml.includes(attr),attr);
      assert.doesNotMatch(xml,/w:theme(?:Color|Tint|Shade)=/u);
      return {part,edge:xml.match(/<w:bottom [^>]+>/u)[0]};
    }};
},seed);
