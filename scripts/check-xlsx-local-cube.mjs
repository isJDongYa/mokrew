import assert from 'node:assert/strict';
import {copyFileSync,mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';
import {unzipSync} from 'fflate';

export const xlsxLocalCubeFixtures=['xlsx-125-harbor-in-workbook-cube.xlsx','xlsx-125-harbor-detached-cube.xlsx'];
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output=resolve(process.argv[3]??'dist/test-results/xlsx-125-local-cube');
const url=relative=>pathToFileURL(join(tree,'node_modules/@mokrew',relative)).href;
const runtimeRoot='growth.document.xlsx/dist/engine/xlsxRuntime/';
const {RunningTree}=await import(url('tree/dist/startup.js'));
const {calculateXlsxWorkbook}=await import(url(runtimeRoot+'spreadsheet/formulaCalculation.js'));
const {createXlsxDocumentSession}=await import(url(runtimeRoot+'session.js'));
const {readOoxmlArchive}=await import(url('document/dist/opc/opc/package.js'));
const {recalculateXlsxWorkbook}=await import(url(runtimeRoot+'spreadsheet/calculationEditor.js'));
const {childOoxmlElements,firstOoxmlElement,getOoxmlAttribute,parseOoxmlXml}=await import(url('document/dist/opc/ooxml/xmlAst.js'));
const {parseXlsxFormula,serializeXlsxFormula}=await import(url('document/dist/xlsx/formula-language.js'));
const namespace='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const bookSheet=index=>'workbook:sheet:'+index;
const byteParts=['xl/cube/local-model-1.xml','xl/cube/local-model-2.xml','xl/cube-connections.xml','[Content_Types].xml'];
const excelCases=[
  {F2:'MySalesKPI',F3:'Sales KPI Goal',F4:461,F5:450,F6:'Fiscal 2004',F7:'Fiscal 2004',F8:'SalesFor2004',
    F9:'Fiscal 2004',F10:'Calendar year',F11:12500,F12:80,F13:'Fiscal 2004',F14:'Fiscal 2004',F15:'#N/A'},
  {F2:'Top Month',F3:'#VALUE!',F4:'Top Month',F5:80,F6:216,F7:'Products',F8:'Products',F9:'Equipment',F10:'Food',
    F11:3,F12:3,F13:47,F14:47,F15:47,F16:366,F17:'#VALUE!',F18:'#N/A',F19:'#N/A',F20:141,F21:215},
];
const officialCases=[
  {F2:'CUBEKPIMEMBER("Sales","MySalesKPI",1)',F3:'CUBEKPIMEMBER("Sales","MySalesKPI",2,"Sales KPI Goal")',
    F6:'CUBEMEMBER("Sales","[Time].[Fiscal].[2004]")',F7:'CUBEMEMBER($A$1,D$12)',
    F8:'CUBEMEMBER("Sales",(B4,C6,D5),"SalesFor2004")',F9:'CUBEMEMBER($A$1,C$12:D$12)',
    F10:'CUBEMEMBERPROPERTY("Sales","[Time].[Fiscal].[2004]",$A$3)',
    F11:'CUBEMEMBERPROPERTY("Sales","[Store].[MyFavoriteStore]","[Store].[Store Name].[Store Sqft]")',
    F13:'CUBEMEMBER("Sales",{[Products].[Food];[Time].[Fiscal].[2004]})'},
  {F2:'CUBERANKEDMEMBER("Sales",$D$4,1,"Top Month")',
    F3:'CUBERANKEDMEMBER("Sales",CUBESET("Sales","Summer","[2004].[June]","[2004].[July]","[2004].[August]"),3,"Top Month")',
    F7:'CUBESET("Finance","Order([Product].[Product].[Product Category].Members,[Measures].[Unit Sales],ASC)","Products")',
    F8:'CUBESET("Sales","[Product].[All Products].Children","Products",1,"[Measures].[Sales Amount]")',
    F11:'CUBESETCOUNT(A3)',F12:'CUBESETCOUNT(CUBESET("Sales","[Product].[All Products].Children","Products",1,"[Measures].[Sales Amount]"))',
    F13:'CUBEVALUE("Sales","[Measures].[Profit]","[Time].[2004]","[All Product].[Beverages]")',
    F14:'CUBEVALUE($A$1,"[Measures].[Profit]",D$12,$A23)',F15:'CUBEVALUE("Sales",$B$7,D$12,$A23)'},
];
const nativeValues=(xml)=>{
  const root=parseOoxmlXml(new TextDecoder().decode(xml)).children.find(item=>item.kind==='element');
  const text=node=>node?.children.map(child=>child.value??'').join('');
  return new Map(childOoxmlElements(firstOoxmlElement(root,namespace,'sheetData'),namespace,'row')
    .flatMap(row=>childOoxmlElements(row,namespace,'c')).map(cell=>[getOoxmlAttribute(cell,undefined,'r'),{
      formula:text(firstOoxmlElement(cell,namespace,'f')),value:text(firstOoxmlElement(cell,namespace,'v')),
      type:getOoxmlAttribute(cell,undefined,'t'),
    }]));
};
const info=(index)=>({view:'grid',sheet:bookSheet(index),rowStart:2,rowCount:23,columnStart:6,columnCount:1});
const inspect={view:'workbook-package',section:'data-sources'};
const asCells=projection=>new Map(projection.rows.flatMap(row=>row.cells).map(cell=>[cell.ref,cell]));
const scalar=result=>result.value??result.code;
const offlineWhen=(cells,ref,value,source)=>{
  assert.equal(cells.get(ref)?.value,value);
  assert.deepEqual(cells.get(ref)?.offlineFormula,{state:value?'cached':'pending',sources:[source]});
};

for (const [caseIndex,name] of xlsxLocalCubeFixtures.entries()) test('Native active or detached CUBE save/reopen '+name, async()=>{
  const detached=caseIndex===1;
  const fixture=join(fixtures,name);
  const bytes=readFileSync(fixture);
  const original=unzipSync(bytes);
  for (const [i,cases] of officialCases.entries()) {
    const parsed=nativeValues(original[`xl/worksheets/sheet${i+1}.xml`]);
    for (const [ref,lexical] of Object.entries(cases)) assert.equal(parsed.get(ref)?.formula,lexical,ref);
  }
  assert.equal(serializeXlsxFormula(parseXlsxFormula(officialCases[0].F13)),officialCases[0].F13);
  assert.throws(()=>parseXlsxFormula('SUM({[Products].[Food]})'));
  const computed=calculateXlsxWorkbook(bytes);
  if (!detached) {
    for (const [i,values] of excelCases.entries()) for (const [ref,expected] of Object.entries(values)) {
      assert.equal(scalar(computed.value(bookSheet(i+1),ref)),expected,ref);
    }
  } else {
    for (const [idx,ref] of [[1,'F2'],[1,'F7'],[1,'F17'],[2,'F3'],[2,'F11'],[2,'F13']]) {
      assert.equal(computed.value(bookSheet(idx),ref).code,'#BLOCKED!',ref);
    }
    assert.equal(scalar(computed.value(bookSheet(2),'F9')),'Equipment');
  }
  const lowLevel=readOoxmlArchive(bytes);
  recalculateXlsxWorkbook(lowLevel);
  for (const [i,refs] of [[1,[...(detached ? ['F13'] : []),'F16','F17','F18']],[2,['F22','F23','F24']]]) {
    const part=`xl/worksheets/sheet${i}.xml`;
    for (const ref of refs) assert.deepEqual(nativeValues(lowLevel.get(part)).get(ref),nativeValues(original[part]).get(ref),ref);
  }
  const direct=createXlsxDocumentSession(fixture,bytes);
  try {
    const known=direct.inspectPackage(inspect).rows.filter(row=>row.kind==='local-cube');
    assert.deepEqual(known.map(item=>[item.title,item.sheet,item.reference]),(detached?['Finance']:['Sales','Finance'])
      .map(title=>[title,'Harbor Facts','A1:G7']));
    const initial=asCells(direct.readWorkbookView(info(2)));
    if (detached) offlineWhen(initial,'F13','47','CUBEVALUE');
    else assert.equal(initial.get('F13').value,'Needs recalculation');
  } finally {direct.close()}

  const root=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-xlsx125-')));
  const previous=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'home');
  const runtime=new RunningTree(join(root,'state'));
  const path=join(root,name);
  copyFileSync(fixture,path);
  try {
    const workspace=await runtime.dispatch('workspace.add',{path:root,name:'Harbor multidimensional calculation witness'});
    const call=(action,args)=>runtime.dispatch(action,{workspace:workspace.id,homeWorkspace:workspace.id,...args});
    const open=async()=>(await call('document.open',{path})).id;
    const preview=async(id,index)=>asCells((await call('document.preview',{id,...info(index)})).content);
    const id=await open();
    await call('document.mode',{id,edit:true});
    const command=command=>call('document.command',{id,command});
    await command({kind:'workbook.recalculate'});
    if (!detached) {
      const members=await preview(id,1);
      const sets=await preview(id,2);
      for (const [idx,values] of excelCases.entries()) for (const [ref,expected] of Object.entries(values)) {
        assert.equal((idx?sets:members).get(ref).value,String(expected),ref);
      }
    }
    // Change a matching fact and a selected member's sort measure. No CUBE formula
    // is edited. The linked results must recalculate through this real source.
    await command({kind:'sheet.setCell',sheet:bookSheet(3),cell:'F3',value:37});
    await command({kind:'sheet.setCell',sheet:bookSheet(3),cell:'D5',value:40});
    const next=await preview(id,2);
    assert.equal(next.get('F9').value,'Food');
    if (!detached) {
      for (const ref of ['F13','F14','F15']) assert.equal(next.get(ref).value,'53',ref);
      assert.equal(next.get('F20').value,'159');
    } else offlineWhen(next,'F13','47','CUBEVALUE');
    await call('document.save',{id});
    const saved=unzipSync(readFileSync(path));
    for (const part of byteParts) assert.deepEqual(saved[part],original[part],part);
    for (const [index,cases] of officialCases.entries()) {
      const part=`xl/worksheets/sheet${index+1}.xml`;
      const native=nativeValues(saved[part]);
      for (const [ref,expected] of Object.entries(cases)) assert.equal(native.get(ref)?.formula,expected,ref);
    }
    const nativeMember=nativeValues(saved['xl/worksheets/sheet1.xml']);
    const savedSet=nativeValues(saved['xl/worksheets/sheet2.xml']);
    assert.equal(nativeMember.get('F13').value,detached?'Original ECMA lexical cache':'Fiscal 2004');
    assert.equal(nativeMember.get('F13').formula,officialCases[0].F13);
    assert.equal(savedSet.get('F13').type,undefined);
    assert.equal(savedSet.get('F13').value,detached?'47':'53');
    assert.equal(savedSet.get('F9').value,'Food');
    await call('document.discard',{id});
    const reopened=await open();
    const members=await preview(reopened,1);
    const values=await preview(reopened,2);
    assert.equal(members.get('F11').value,'12500');
    assert.equal(values.get('F9').value,'Food');
    assert.equal(values.get('F13').value,detached?'47':'53');
    assert.equal(values.get('F20').value,detached?'141':'159');
    offlineWhen(members,'F16','924','CUBEVALUE');
    offlineWhen(members,'F17','4','CUBESETCOUNT');
    offlineWhen(values,'F22','Retained remote caption','CUBEMEMBER');
    offlineWhen(values,'F23','','CUBEVALUE');
    offlineWhen(values,'F24','321','CUBEVALUE');
    const schema = (await call('document.preview',{id:reopened,view:'workbook-schema-validation'})).content;
    assert.equal(schema.invalidParts,0,JSON.stringify(schema.issues));
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,name.replace('.xlsx','-native-reopened.xlsx')));
  } finally {
    await runtime.close();
    if(previous===undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=previous;
    rmSync(root,{recursive:true,force:true});
  }
});
