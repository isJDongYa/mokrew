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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {test} from 'node:test';
import {select,clean,open,source} from '../docx-session-command.mjs';
import {book,themePart,themeNamespace,family,obsoleteId,themeCopy,themeState,checkTheme} from '../docx-theme-identity.mjs';

for(const label of ['original','override','remove']){
  const remove=label==='remove',derived=label!=='original';
  select('theme-identity','D140',label,()=>{
    const kind='word.setDocumentTheme';
    const command=remove?{kind,removeObsoleteId:obsoleteId}:{kind,colors:{accent1:'28427C'},colorName:'Ink blue'};
    return {
      command,archive:true,parts:[themePart],invalid:[
        {kind,removeObsoleteId:family.id},{kind,removeObsoleteId:null},{kind,removeObsoleteId:1},
        {kind,removeObsoleteId:obsoleteId,effects:'soft'},
        ...(!derived?[{kind,removeObsoleteId:obsoleteId}]:[]),
      ],
      async read({w,ui,overview}){
        const current=themeState(w);
        assert.deepEqual(current.family,family);
        assert.deepEqual(clean(themeState(ui)),clean(current));
        const {family:series,obsoleteId:old,colorName,fontName,palette}=overview.themePalette;
        assert.deepEqual({series,old,colorName,fontName,accent:palette.accent1},{
          series:family,old:current.obsoleteId,colorName:current.colorName,fontName:current.fontName,accent:current.accent,
        });
        return clean(current);
      },
      verify({value:a},{value:b}){
        assert.equal(a.obsoleteId,derived?obsoleteId:undefined);
        assert.equal(a.colorName,'Office');assert.equal(a.accent,'156082');
        if(derived)assert.deepEqual(a.runs,['#7A283D','#156082']);
        assert.deepEqual(b,clean(remove?{...a,obsoleteId:undefined}:{
          ...a,colorName:'Ink blue',accent:'28427C',runs:derived?['#7A283D','#28427C']:a.runs,
        }));
        return {before:a,after:b};
      },
      inspect(bytes,input){return checkTheme(bytes,input,{remove,derived})},
    };
  },derived?themeCopy:undefined);
}

test('OX-013/014 keep the family, variant and qualified theme id independent',()=>{
  const input=readFileSync(join(source,book[0]));
  const probes=[
    [s=>s.replace(family.variantId,obsoleteId),{...family,variantId:obsoleteId},obsoleteId],
    [s=>s.replace(family.variantId,'broken'),undefined,obsoleteId],
    [s=>s.replace(' id="'+family.id+'"',' family:id="'+family.id+'"'),undefined,obsoleteId],
    [s=>s.replace(' family:id="'+obsoleteId+'"',' family:id="bad"'),family,undefined],
    [s=>s.replace('<a:ext uri="'+themeNamespace+'">','<a:ext uri="urn:unrelated-theme-slot">'),undefined,obsoleteId],
    [s=>s.replaceAll('family:themeFamily','a:themeFamily'),undefined,obsoleteId],
    [s=>s.replace(/<a:ext uri="http:[^>]+><family:themeFamily.*?<\/family:themeFamily><\/a:ext>/u,'$&$&'),undefined,obsoleteId],
  ];
  for(const [change,expected,id] of probes){
    const session=open(book[0],themeCopy(input,change));
    try{
      const ast=session.ast(),state=themeState(ast.word);
      assert.deepEqual(state.family,expected);assert.equal(state.obsoleteId,id);
      assert.equal(session.state().format,'docx');
      if(!id){
        assert.throws(()=>session.apply({kind:'word.setDocumentTheme',removeObsoleteId:'bad'}));
        assert.equal(session.ast(),ast);
      }
    }finally{session.close()}
  }
});
