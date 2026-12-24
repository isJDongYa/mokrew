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
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { installed } from '../document-check.mjs';
import { decks, session } from './support/deck.mjs';

const { read, output, build } = decks('page-changes');
const { createPptxDocumentSession: open } = await session();
const { planPptxEdit } = await installed('growth.document.pptx/dist/engine/pptxRuntime/editor/changePlan.js');
const { freezePptxSnapshot } = await installed('growth.document.pptx/dist/engine/pptxRuntime/ast/immutable.js');
const bytes = read('pptx-02-shapes-groups-and-layering.pptx');
const report = { build, source:createHash('sha256').update(bytes).digest('hex'), affected:{} };

function run(collect) {
  const session=open('source.pptx',bytes);
  try {
    const initial=session.ast(),pages=initial.presentation.slides;
    assert.equal(pages.length,3);
    const [first,second,last]=pages;
    const command={kind:'presentation.setSlideHidden',slideId:first.id,hidden:!first.hidden};
    const change={changedNodeIds:['pptx:slide:'+first.id],structuralChanges:[{kind:'property',property:'hidden'}]};
    const withPages=slides=>Object.freeze({...initial,presentation:Object.freeze({...initial.presentation,slides})});
    const effects={};
    const check=(name,before,after,expected)=>{
      const invoke=()=>planPptxEdit(withPages(before),withPages(after),command,change,collect);
      if(expected){
        assert.throws(invoke,expected);
        effects[name]='rejected';return;
      }
      const result=invoke();
      if(collect){
        if(name==='initial')assert.deepEqual(result.affectedSlideIds,[first.id]);
        else assert.equal(result.affectedSlideIds,undefined,name);
        report.affected[name]=result.affectedSlideIds??'fallback';
      }
      effects[name]={parts:result.changedParts,resources:result.ast.resourcePaths};
    };
    const freeze=items=>Object.freeze(items.map(item=>Object.freeze(item)));
    const edit={...first,hidden:command.hidden};
    const current=freeze([edit,second,last]);
    check('initial',pages,current);
    if(collect){
      const original=withPages(pages);
      const cases=[['sealed-unchanged',pages,[]],['sealed-both',freeze([edit,{...second,hidden:true},last]),[first.id,second.id]]];
      for(const [name,list,expect]of cases){
        const result=planPptxEdit(original,withPages(list),command,change,true);
        assert.deepEqual(result.affectedSlideIds,expect);
        report.affected[name]=result.affectedSlideIds;
      }
    }
    check('unchanged',current,current);
    check('existing',current,pages);
    check('rename-part',pages,freeze([{...edit,partPath:'ppt/slides/changed.xml'},second,last]));
    check('reordered',current,freeze([last,second,edit]));
    check('remove',pages,freeze([second,last]));
    check('insert',freeze([second,last]),pages);
    check('replace',current,freeze([edit,second,{...last,id:'12345678'}]));
    const duplicate=/Duplicate PPTX slide identity or path/;
    for(const [key,value] of [['id',first.id],['partPath',first.partPath],['id','']]){
      const conflict=freeze([edit,second,{...last,[key]:value}]);
      check('duplicate-'+key+'-'+!!value,current,conflict,duplicate);
      check('existing-duplicate-'+key+'-'+!!value,conflict,conflict,duplicate);
      const sealed=freezePptxSnapshot(conflict);
      check('sealed-duplicate-'+key+'-'+!!value,sealed,sealed,duplicate);
    }
    const mutable=pages.map(page=>({...page}));
    check('mutable-copy',pages,mutable);
    const before=freeze(pages.slice());
    mutable[2].partPath=first.partPath;
    check('altered-after-query',before,mutable,duplicate);
    const shallow=Object.freeze([edit,second,{...last}]);
    check('shallow',pages,shallow);
    shallow[2].id=first.id;
    check('shallow-altered',pages,shallow,duplicate);
    assert.strictEqual(initial,session.ast());assert(!session.state().canUndo);
    return effects;
  } finally { session.close() }
};
const plain=run(false);
report.checks=run(true);
assert.deepEqual(report.checks,plain);
writeFileSync(join(output,'plan.json'),JSON.stringify(report,null,2)+'\n');
console.log(Object.keys(report.checks).length,'planner comparisons');
