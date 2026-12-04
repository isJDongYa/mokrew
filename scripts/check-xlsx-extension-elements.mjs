import { strict as assert } from 'node:assert';
import { copyFileSync, mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE ?? process.argv[2] ?? 'dist/tree');
const fixtures=resolve(process.argv[3] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const {RunningTree}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')).href);
const {readOoxmlArchive}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/document/dist/opc/opc/package.js')).href);
const x14='http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const thread='http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments';
const mce='http://schemas.openxmlformats.org/markup-compatibility/2006';
const checks=[
  {filename:'xlsx-93-native-range-rules.xlsx',queries:[['xl/worksheets/sheet1.xml',x14,['dataValidation','conditionalFormatting','dataBar']]]},
  {filename:'xlsx-56-notes-and-threaded-review.xlsx',queries:[['xl/persons/person1.xml',thread,['personList','person']],
    ['xl/threadedComments/threadedComment1.xml',thread,['ThreadedComments','threadedComment']]]},
  {filename:'xlsx-112-native-relative-owners.xlsx',queries:[['xl/worksheets/sheet3.xml',x14,['sparkline','sparklineGroups']]]},
  {filename:'xlsx-110-transitional-element-catalog.xlsx',queries:[['xl/worksheets/sheet1.xml',mce,['AlternateContent','Choice','Fallback']]]},
];
const root=mkdtempSync(join(tmpdir(),'mokrew-xlsx-v003-evidence-'));
process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'home');
const runtime=new RunningTree(join(root,'state'));
try {
  const workspace=await runtime.dispatch('workspace.add',{path:root,name:'Normative source checks'});
  const dispatch=(action,args)=>runtime.dispatch(action,{workspace:workspace.id,homeWorkspace:workspace.id,...args});
  for(const {filename,queries} of checks) {
    const path=join(root,filename);
    copyFileSync(join(fixtures,filename),path);
    const open=async()=>(await dispatch('document.open',{path})).id;
    const id=await open();
    const source=async(id,part,namespace,name)=>{
      const result=await dispatch('document.preview',{id,view:'workbook-compatibility',mode:'nodes',part,query:`name={${namespace}}${name}`});
      assert.ok(result.content.total>0,filename+' has '+name);
      for(const item of result.content.rows){
        assert.equal(item.qualifiedName,`{${namespace}}${name}`);
        assert.equal(item.source.id,`xlsx:xml:${part}#${item.source.start}-${item.source.end}`);
        assert.ok(item.element.path && item.source.start>=0 && item.source.end>item.source.start);
      }
      return result.content.rows.map(({value,element})=>[value,element.path]);
    };
    const original=readOoxmlArchive(readFileSync(path));
    const authored=[];
    for(const [part,namespace,names] of queries) for(const name of names) authored.push([part,namespace,name,await source(id,part,namespace,name)]);
    await dispatch('document.mode',{id,edit:true});
    await dispatch('document.command',{id,command:{kind:'sheet.setCell',sheet:'workbook:sheet:1',cell:'M20',value:'Source inspection revision'}});
    await dispatch('document.save',{id});
    await dispatch('document.discard',{id});
    const archived=readOoxmlArchive(readFileSync(path));
    const reopened=await open();
    for(const [part,namespace,name,previous] of authored){
      assert.deepEqual(await source(reopened,part,namespace,name),previous);
      if(part!=='xl/worksheets/sheet1.xml') assert.deepEqual(archived.get(part),original.get(part));
      console.log(`${filename}: ${part} {${namespace}}${name} ${previous.length} source occurrences restored`);
    }
    await dispatch('document.discard',{id:reopened});
  }
} finally {
  await runtime.close();
  rmSync(root,{recursive:true,force:true});
}
