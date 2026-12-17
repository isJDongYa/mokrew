// Compare the logical write set with the prior full mapping implementation.
// The synthetic edits only exercise the planner. Native commits, undo/redo and
// saved copies are tested separately by check-pptx-transaction-identity.mjs.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createHash} from 'node:crypto';

const [oldTree,newTree,input,output]=process.argv.slice(2);
const load=(tree,mod)=>import(pathToFileURL(resolve(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/',mod+'.js')));
const [a,b]=await Promise.all([oldTree,newTree].map(async tree=>({
  ...await load(tree,'editor/changePlan'),...await load(tree,'session'),...await load(tree,'ast/immutable'),
})));
const bytes=readFileSync(input);
const report={builds:[oldTree,newTree].map(tree=>readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim()),
  source:createHash('sha256').update(bytes).digest('hex'),checks:{}};
const affected=process.argv.includes('--affected');
if(affected)report.affected={};
const run=api=>{
  const session=api.createPptxDocumentSession('source.pptx',bytes);
  try {
    const initial=session.ast(),pages=initial.presentation.slides;
    assert.equal(pages.length,3);
    const [first,second,last]=pages;
    const command={kind:'presentation.setSlideHidden',slideId:first.id,hidden:!first.hidden};
    const change={changedNodeIds:['pptx:slide:'+first.id],structuralChanges:[{kind:'property',property:'hidden'}]};
    const withPages=slides=>Object.freeze({...initial,presentation:Object.freeze({...initial.presentation,slides})});
    const effects={};
    const check=(name,before,after,expected)=>{
      const collect=affected&&api===b;
      const invoke=()=>api.planPptxEdit(withPages(before),withPages(after),command,change,collect);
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
    if(affected&&api===b){
      const original=withPages(pages);
      const cases=[['sealed-unchanged',pages,[]],['sealed-both',freeze([edit,{...second,hidden:true},last]),[first.id,second.id]]];
      for(const [name,list,expect]of cases){
        const result=api.planPptxEdit(original,withPages(list),command,change,true);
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
      const sealed=api.freezePptxSnapshot(conflict);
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
const oracle=run(a);
report.checks=run(b);assert.deepEqual(report.checks,oracle);
writeFileSync(output,JSON.stringify(report,null,2)+'\n');
console.log(Object.keys(report.checks).length,'planner comparisons');
