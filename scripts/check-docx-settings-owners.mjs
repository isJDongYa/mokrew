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
// Per-owner setting roots, typed defaults and the glossary relationship scope.
import assert from 'node:assert/strict';
import {strFromU8,unzipSync} from 'fflate';
import {select} from './docx-session-command.mjs';
import {main,settings,web,library,options,online,guid,settingSeed} from './docx-setting-fixtures.mjs';
const clean=v=>JSON.parse(JSON.stringify(v));
function profile(w){
  const local=w.glossaryDefinitions;
  const settings=s=>s&&({
    flags:s.flags,view:s.view,diagnostics:s.diagnostics,proof:s.proofState,revision:s.revisionView,
    breaks:s.lineBreaking,template:s.template?.target,write:s.writeProtection,legacy:s.legacyCompatibility,
    version:s.compatibilityMode,
  });
  const browser=s=>[s.encoding,s.browserTarget,s.flags,s.values];
  const entry=w.glossary[2],line=entry.blocks[0];
  return clean({body:w.blocks.map(b=>b.text),track:w.trackChanges,display:settings(w.settings),
    browser:browser(w.webSettings),other:settings(local.settings),web:browser(local.webSettings),
    parts:w.glossary.map(e=>({id:e.id,name:e.name,style:e.styleId,category:e.category,gallery:e.gallery,
      behaviors:e.behaviors,types:e.types,guid:e.guid,decorated:e.decorated,allTypes:e.allTypes})),
    passage:[line.styleId,line.listMarker?.text,line.runs[0].color,line.text],
    attachments:w.glossary[0].blocks.flatMap(b=>b.runs?.filter(r=>r.image).map(r=>r.image.resourceId)??[]),
    comments:local.comments.map(c=>[c.id,c.text,c.startOffset,c.endOffset]),
    issues:w.partDiagnostics?.map(d=>[d.code,d.part]),
  });
}
function check(w,variant){
  const {parts,display,browser,other,web:ownBrowser,passage,attachments,comments,issues}=profile(w);
  assert.equal(w.glossaryDefinitions.partPath,library);
  assert.equal(parts.length,3);assert.equal(new Set(parts.map(e=>e.id)).size,3);
  assert.deepEqual(parts[2],{id:'word:glossary:2',name:'Briefing paragraph',style:'Heading1',category:'Intake report layouts',
    gallery:'autoTxt',behaviors:['pg'],types:['autoExp'],guid,decorated:false,allTypes:false});
  assert.deepEqual(passage,['Heading1','G8.','#563C2A','Repeat the observations in the next shift log.']);
  assert.deepEqual(attachments,['word/glossary/media/cover-mark.png']);
  assert.deepEqual(comments,[['8','Gallery only',0,46]]);assert.equal(w.comments.length,0);
  assert.equal(browser[0],'UTF-8');assert.equal(browser[1],'W3C HTML5');
  assert.equal(browser[2].allowPng,false);assert.equal(browser[2].relyOnVml,variant==='strict'?undefined:true);
  assert.deepEqual(browser[3],{pixelsPerInch:96,targetScreenSize:'1024x768'});
  assert.equal(ownBrowser[0],'GB18030');assert.equal(ownBrowser[2].allowPng,true);
  if(variant==='absent')assert.equal(display,undefined);
  else if(variant==='missing'){
    assert.equal(display.view.zoomPercent,undefined);
    assert.equal(display.diagnostics[0].code,'missing-zoom-percent');
    assert.equal(display.flags.embedTrueTypeFonts,undefined);
  }else{
    assert.deepEqual(display.view,{mode:'outline',zoomType:'fullPage',zoomPercent:125});
    assert.deepEqual(display.proof,{spelling:'dirty',grammar:'clean'});
    assert.deepEqual(display.revision,{comments:true,insDel:false});
    assert.ok(display.flags.evenAndOddHeaders&&display.flags.embedSystemFonts&&display.flags.strictFirstAndLastChars);
    assert.equal(display.flags.embedTrueTypeFonts,false);assert.equal(display.flags.saveSubsetFonts,false);
    assert.equal(display.legacy.noLeading,variant==='strict'?undefined:true);
    assert.equal(display.legacy.usePrinterMetrics,undefined);
    assert.equal(display.legacy.applyBreakingRules,false);assert.equal(display.version,'15');
    assert.equal(display.breaks.noLineBreaksBefore.characters,'！）');
    assert.deepEqual(display.breaks.noLineBreaksAfter,{language:'zh-CN',characters:'（'});
    assert.equal(w.settings.documentProtection,undefined);
    if(variant!=='strict'){
      assert.ok(display.write.recommended);assert.match(display.template,/main\.dotx$/u);
    }
  }
  if(variant==='ambiguous'||variant==='wrong-root'){
    assert.equal(other,undefined);
    if(variant==='ambiguous')assert.deepEqual(issues,[
      ['multiple-glossary-parts',main],['ambiguous-definition',library],['duplicate-glossary-guid',library]]);
    else assert.deepEqual(issues,[['definition-root',library]]);
  }else{
    assert.deepEqual(other.view,{mode:'web',zoomPercent:93});
    assert.ok(other.flags.trackChanges&&!other.flags.evenAndOddHeaders);
    assert.match(other.template,/library\.dotx$/u);
  }
}
for(const variant of ['normal','absent','missing','ambiguous','wrong-root','strict']){
  select('definitions','D128',variant,(s,w)=>{
    check(w,variant);
    const title=w.blocks[0],edit=variant==='normal';
    const command=edit?{kind:'word.setTrackChanges',enabled:true}:
      {kind:'word.setParagraph',paragraphId:title.id,runs:[{text:'Current '+title.text}]};
    return {
      archive:true,command,parts:[edit?settings:main],invalid:[{kind:'word.setParagraph',paragraphId:'word:para:DEADBEEF',runs:[{text:'forbidden'}]}],
      async read({w,ui,query}){
        check(w,variant);const data=profile(w);assert.deepEqual(profile(ui),data);
        const read=async(id,offset=0)=>(await query('package',{id,offset,limit:1})).part;
        for(const [model,path,owner] of [[w.settings,settings,'document'],[w.glossaryDefinitions.settings,options,'glossary']]){
          if(!model)continue;
          const result=(await read(path)).settings;
          assert.equal(result.owner,owner);assert.deepEqual(result.flags,model.flags);
          assert.deepEqual(result.view,model.view);assert.deepEqual(result.diagnostics,model.diagnostics);
          assert.equal(result.template?.target,undefined);
        }
        assert.equal((await read(web)).webSettings.encoding,'UTF-8');
        assert.equal((await read(online)).webSettings.encoding,'GB18030');
        const one=(await read(library)).glossary;assert.equal(one.nextOffset,1);assert.equal(one.total,3);
        const last=(await read(library,2)).glossary;
        assert.equal(last.nextOffset,undefined);assert.equal(last.items[0].guid,guid);
        assert.equal(last.items[0].blockCount,1);assert.equal(last.items[0].styleId,'Heading1');
        return data;
      },
      verify(a,b){
        const expected=structuredClone(a.value);
        if(edit){
          assert.equal(expected.display.flags.trackChanges,false);
          expected.display.flags.trackChanges=true;expected.track=true;
        }else expected.body[0]=command.runs[0].text;
        assert.deepEqual(b.value,expected);return expected;
      },
      full(ast,expected){check(ast.word,variant);assert.deepEqual(profile(ast.word),expected)},
      inspect(file,original,mode){
        const parts=unzipSync(file),source=unzipSync(original);
        const owned=Object.keys(source).filter(p=>p.startsWith('word/glossary/')||
          p==='word/_rels/settings.xml.rels'||p===web||p===(edit?main:settings));
        if(mode!=='full')for(const p of owned)assert.deepEqual(parts[p],source[p],p);
        assert.match(strFromU8(parts[web]),/x:retained x:val="opaque"/u);
        if(edit){
          const content=strFromU8(parts[settings]);
          assert.match(content,/<x:zoom w:percent="666"\/>/u);
          assert.match(content,/x:percent="3"/u);
          assert.match(content,/<x:trackRevisions\/>/u);
          assert.match(content,/r:id="rTemplate"/u);
        }
        return owned;
      },
    };
  },settingSeed(variant));
}
