import assert from 'node:assert/strict';
import { copyFileSync,mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join,resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output=resolve(process.argv[3]??'dist/test-results/xlsx-source-elements');
const importURL=part=>pathToFileURL(join(tree,'node_modules/@mokrew',part)).href;
const {RunningTree}=await import(importURL('tree/dist/startup.js'));
const {createXlsxDocumentSession}=await import(importURL('growth.document.xlsx/dist/engine/xlsxRuntime/session.js'));
const worksheet='xl/worksheets/sheet1.xml';
const sheet='workbook:sheet:1';
const rootPath='/x:worksheet[1]';
const dataPath=rootPath+'/x:sheetData[1]/x:row[1]';
const fallbackPath=dataPath+'/mc:AlternateContent[1]/mc:Fallback[1]/x:c[1]';
const longPath=rootPath+'/x:extLst[1]/x:ext[1]/survey:extension[1]/survey:observation[2]';
const elementQuery={view:'workbook-compatibility',mode:'nodes',part:worksheet};
const markup='http://schemas.openxmlformats.org/markup-compatibility/2006';
const survey='urn:echoink:worksheet:catalog-evidence';
const types=Object.freeze({
  transitional:{namespace:'http://schemas.openxmlformats.org/spreadsheetml/2006/main', title:'OXBOW SCHEMA ELEMENT REGISTER', count:4},
  strict:{namespace:'http://purl.oclc.org/ooxml/spreadsheetml/main',title:'STRICT SCHEMA ELEMENT REGISTER',count:1},
});

function checkCell(view,profile,scope,text,query) {
  assert.equal(view.part,worksheet);
  assert.equal(view.total,1,query);
  const [item]=view.rows;
  assert.equal(item.qualifiedName,'{'+types[profile].namespace+'}c');
  assert.equal(item.element.path,scope);
  assert.ok(item.value.includes(text));
  assert.equal(item.source.id,'xlsx:xml:'+worksheet+'#'+item.source.start+'-'+item.source.end);
  assert.ok(item.source.line>0&&item.source.column>0);
  return item;
}

for(const [profile,{namespace,title,count}] of Object.entries(types)){
  const workbook='xlsx-110-'+profile+'-element-catalog.xlsx';
  const original=readFileSync(join(fixtures,workbook));
  const edited=title+' VERIFIED';
  const standardPath=profile==='strict'?dataPath+'/x:c[1]':dataPath+'/mc:AlternateContent[1]/mc:Choice[2]/x:c[1]';
  const shape='name={'+namespace+'}c path='+standardPath;
  test('XLSX V003 '+profile+' indexed elements, authored context and native save/reopen',async()=>{
    const root=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-xlsx110-')));
    const prior=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'home');
    const runtime=new RunningTree(join(root,'state'));
    const path=join(root,workbook);
    copyFileSync(join(fixtures,workbook),path);
    try{
      const workspace=await runtime.dispatch('workspace.add',{path:root,name:'Official ECMA source sample'});
      const dispatch=(name,args)=>runtime.dispatch(name,{workspace:workspace.id,homeWorkspace:workspace.id,...args});
      const open=async()=>(await dispatch('document.open',{path})).id;
      const read=async(id,fields)=>(await dispatch('document.preview',{id,...elementQuery,...fields})).content;
      const id=await open();
      const grid={view:'grid',sheet,rowStart:1,rowCount:5,columnStart:1,columnCount:5};
      assert.equal((await read(id,grid)).rows[0].cells[0].value,title);
      assert.equal((await read(id,{query:'A1'})).total,count);
      checkCell(await read(id,{query:shape}),profile,standardPath,title,shape);
      const sameTypeInWrongProfile='name={'+types[profile==='strict'?'transitional':'strict'].namespace+'}c path='+standardPath;
      assert.equal((await read(id,{query:sameTypeInWrongProfile})).total,0);
      let previousFallback,expected;
      const before=unzipSync(original);
      if(profile==='transitional'){
        const fallback=checkCell(await read(id,{query:'path='+fallbackPath}),profile,fallbackPath,'RETAINS INACTIVE FALLBACK');
        assert.equal(fallback.element.parent,'{'+markup+'}Fallback');
        previousFallback=fallback.value;
        const long=await read(id,{query:'name={'+survey+'}observation path='+longPath});
        assert.equal(long.total,1);
        const [row]=long.rows;
        assert.equal(row.element.parent,'{'+survey+'}extension');
        assert.equal(row.element.occurrence,2);
        assert.equal(row.value.length,640);
        expected=Buffer.from(before[worksheet]).toString().slice(row.source.start,row.source.end);
        const request={elementPosition:row.source.start,revision:long.revision};
        let visible='';
        for(let offset=0;offset<row.element.length;){
          const {valueChunk}=await read(id,{...request,offset});
          assert.equal(valueChunk.offset,offset);
          assert.equal(valueChunk.length,expected.length);
          visible+=valueChunk.value;
          offset+=valueChunk.value.length;
          if(valueChunk.offset===0)assert.equal(offset,4095);
        }
        assert.equal(visible,expected);
        assert.ok(visible.includes('🌊 &amp; 潮'));
        await assert.rejects(read(id,{...request,offset:4096}),/Invalid workbook XML source value position/u);
        await assert.rejects(read(id,{...request,revision:'obsolete'}),/source part changed/u);
      }
      await dispatch('document.mode',{id,edit:true});
      await dispatch('document.command',{id,command:{kind:'sheet.setCell',sheet,cell:'A1',value:edited}});
      await dispatch('document.save',{id});
      const bytes=readFileSync(path);
      const after=unzipSync(bytes);
      for(const part of ['xl/styles.xml','xl/worksheets/sheet2.xml']) assert.deepEqual(before[part],after[part],part);
      if(profile==='strict') for(const key of Object.keys(before).filter(name=>name.includes('pivot')))
        assert.deepEqual(before[key],after[key],key);
      else assert.ok(Buffer.from(after[worksheet]).toString().includes(expected));
      await dispatch('document.discard',{id});
      const reopened=await open();
      assert.equal((await read(reopened,grid)).rows[0].cells[0].value,edited);
      assert.equal((await read(reopened,{query:'A1'})).total,count);
      checkCell(await read(reopened,{query:shape}),profile,standardPath,edited,shape);
      if(previousFallback) assert.equal((await read(reopened,{query:'path='+fallbackPath})).rows[0].value,previousFallback);
      const validation=createXlsxDocumentSession(workbook,bytes);
      try {
        const schema=await validation.validateSchema({part:worksheet});
        assert.equal(schema.invalidParts,0,JSON.stringify(schema));
      } finally {validation.close()}
      mkdirSync(output,{recursive:true});
      copyFileSync(path,join(output,'xlsx-110-native-'+profile+'-reopened.xlsx'));
    } finally {
      await runtime.close();
      if(prior===undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
      else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=prior;
      rmSync(root,{recursive:true,force:true});
    }
  });
}
