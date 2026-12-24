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
// ECMA-376 P1 §§18.2, 18.3 and 18.18. The same name on a chart sheet,
// worksheet and dialog sheet can bind three different content models.
import assert from 'node:assert/strict';
import {after,test} from 'node:test';
import {readFileSync,writeFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {spawnSync} from 'node:child_process';
import {resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {strToU8 as data,strFromU8 as text,unzipSync,zipSync} from 'fflate';

const [fx=process.env.MOKREW_XLSX_FIXTURES,output]=process.argv.slice(2);
const ecma=process.env.MOKREW_XLSX_SCHEMA_ROOT,iso=process.env.MOKREW_XLSX_2026_SCHEMA_ROOT;
const root=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew');
const load=file=>import(pathToFileURL(resolve(root,file+'.js')));
const {createXlsxDocumentSession:open}=await load('growth.document.xlsx/dist/engine/xlsxRuntime/session');
const schemaTools=await load('document/dist/opc/ooxml/schemaXml');
const {validateOoxmlSchema,ooxmlSchemaProfile}=await load('document/dist/opc/ooxml/schemaValidation');
const {parseOoxmlXml,serializeOoxmlXml}=await load('document/dist/opc/ooxml/xmlAst');
const {serializeXlsxXmlText}=await load('growth.document.xlsx/dist/engine/xlsxRuntime/opc/xmlPartBytes');
function semantic(b,p){
  const key=n=>[n.name.namespaceUri,n.name.localName];
  const walk=n=>n.kind==='element'?[key(n),n.attributes.map(a=>[key(a),a.value]).sort(),n.children.map(walk)]:n.value;
  return walk(parseOoxmlXml(text(b),p).children.find(n=>n.kind==='element'));
}
const hash=b=>createHash('sha256').update(b).digest('hex');
const filename='xlsx-44-retention-workbook-structure.xlsx';
const bytes=readFileSync(resolve(fx,filename));
const raw=unzipSync(bytes);
const workbook='xl/workbook.xml',sheet='xl/worksheets/sheet1.xml';
const chart='xl/chartsheets/sheet1.xml',dialog='xl/dialogsheets/sheet1.xml';
const all=[workbook,sheet,chart,dialog],sheetId='workbook:sheet:1';
const guid='{B427394A-9513-4C78-BFCE-2652DE0354A2}';
const prop='xl/customProperty/readings.bin';
const stats={file:filename,sha256:hash(bytes),original:[],profiles:{},rejected:[]};
const pack=z=>Buffer.from(zipSync(z,{level:1}));
const read=z=>open(filename,z instanceof Uint8Array?z:pack(z),{preview:false});
function edit(z,p,from,to){
  const xml=text(z[p]),next=xml.replace(from,to);
  assert.notEqual(next,xml,String(from));
  return {...z,[p]:data(next)};
}
function validate(profile,path,xml,valid=true){
  const result=validateOoxmlSchema(new Map([[path,data(xml)]]),[{path,contentType:'application/xml'}],profile);
  assert.equal(result.checkedParts,1,path);
  assert.equal(result.invalidParts,valid?0:1,path+' '+JSON.stringify(result.issues));
  if(!valid)assert.equal(result.issues[0].part,path);
  return result.issues;
}
const source=read(bytes);
assert.deepEqual(source.serialize(),bytes);
assert.equal(source.ast().workbook.customWorkbookViews[0].width,undefined);
source.apply({kind:'workbook.upsertCustomView',guid,name:'Tidal inspection',activeSheet:0});
const repaired=unzipSync(source.compile({mode:'incremental'}).bytes);
source.close();
const margins='<x:pageMargins left="0.5" right="0.5" top="0.6" bottom="0.7" header="0.3" footer="0.3"/>';
const setup='<x:pageSetup paperSize="9" orientation="landscape" copies="3"/>';
const header='<x:headerFooter differentFirst="1"><x:oddHeader>&amp;LData</x:oddHeader><x:firstFooter>&amp;P</x:firstFooter></x:headerFooter>';
const options='<x:printOptions verticalCentered="1" gridLines="1"/>';
const custom='<x:customSheetViews><x:customSheetView guid="'+guid+'" scale="125" state="hidden"';
const breaks='<x:rowBreaks count="1" manualBreakCount="1"><x:brk id="8" max="16383" man="1"/></x:rowBreaks>'+
  '<x:colBreaks count="1"><x:brk id="2" max="1048575" pt="1"/></x:colBreaks>';
const automatic=' zoomScaleNormal="0" zoomScalePageLayoutView="0" zoomScaleSheetLayoutView="0"';
function sample(strict){
  let z=edit(repaired,workbook,'<x:bookViews>', '<x:workbookPr showObjects="placeholders" updateLinks="never" backupFile="1"/><x:bookViews>');
  z=edit(z,workbook,'<x:customWorkbookViews>','<x:oleSize ref="$A$1:$K$15"/><x:customWorkbookViews>');
  z=edit(z,workbook,'<x:customWorkbookView ','<x:customWorkbookView showComments="commNone" xWindow="-2" showObjects="none" ');
  z=edit(z,sheet,'<x:sheetPr>', '<x:sheetPr syncRef="$B$4" syncHorizontal="1">');
  z=edit(z,sheet,'</x:sheetPr>','<x:outlinePr summaryBelow="0" showOutlineSymbols="0" applyStyles="1"/><x:pageSetUpPr fitToPage="1"/></x:sheetPr>');
  z=edit(z,sheet,' topLeftCell="B2"',automatic+' zoomScale="110" topLeftCell="B2"');
  z=edit(z,sheet,'<x:row r="1"','<x:row r="1" spans="1:11"');
  z=edit(z,sheet,'</x:sheetData>','</x:sheetData><x:sheetCalcPr fullCalcOnLoad="1"/><x:sheetProtection sheet="0" objects="1"/>');
  z=edit(z,sheet,'</x:customSheetView>',breaks+margins+options+setup+header+'</x:customSheetView>');
  z=edit(z,sheet,/<x:pageMargins[^>]*\/>/gu,match=>match.includes('0.75')?options+margins+setup+header+breaks:match);
  z=edit(z,chart,'<x:drawing ','<x:sheetProtection content="1"/>'+custom+' zoomToFit="1">'+margins+setup+header+
    '</x:customSheetView></x:customSheetViews>'+margins+setup+header+'<x:drawing ');
  z=edit(z,dialog,'<x:sheetViews>', '<x:sheetPr published="0"><x:outlinePr summaryRight="0"/></x:sheetPr><x:sheetViews>');
  z=edit(z,dialog,'<x:sheetView workbookViewId="0" />','<x:sheetView workbookViewId="0" showGridLines="0">'+
    '<x:pane state="frozen" ySplit="1" activePane="bottomLeft"/><x:selection pane="bottomLeft" activeCell="B2" sqref="B2"/></x:sheetView>');
  z=edit(z,dialog,'</x:dialogsheet>','<x:sheetFormatPr defaultRowHeight="14"/><x:sheetProtection objects="1"/>'+
    custom+' zeroValues="0">'+margins+options+setup+header+
    '</x:customSheetView></x:customSheetViews>'+options+margins+setup+header+'</x:dialogsheet>');
  if(strict)for(const [path,b] of Object.entries(z)){
    if(!/\.(?:xml|rels)$/u.test(path))continue;
    z[path]=data(text(b).replaceAll('http://schemas.openxmlformats.org/spreadsheetml/2006/main','http://purl.oclc.org/ooxml/spreadsheetml/main')
      .replaceAll('http://schemas.openxmlformats.org/officeDocument/2006/relationships','http://purl.oclc.org/ooxml/officeDocument/relationships')
      .replaceAll('http://schemas.openxmlformats.org/drawingml/2006/','http://purl.oclc.org/ooxml/drawingml/'));
  }
  return z;
}
const grid=s=>s.ast().worksheets.get(sheetId);
const profiles=['strict','transitional'].map(profile=>({profile,z:sample(profile==='strict'),samples:[]}));

test('XLSX escapes text CR through both XML readers without changing the default document writer',()=>{
  const src='<n a="&#xD;&#xA;&#x9;"><u>A&#xD;B&#xD;\nC\nD &amp; &lt;E&gt;</u><!--ok--><![CDATA[b]]></n>';
  const tree=parseOoxmlXml(src,'whitespace.xml');
  const expected='<n a="&#xD;&#xA;&#x9;"><u>A\rB\r\nC\nD &amp; &lt;E&gt;</u><!--ok--><![CDATA[b]]></n>';
  assert.equal(serializeOoxmlXml(tree),expected);
  const escaped=serializeXlsxXmlText(tree);
  assert.equal(escaped,src);
  assert.deepEqual(semantic(data(escaped),'whitespace.xml'),semantic(data(src),'whitespace.xml'));
  assert.equal(serializeOoxmlXml(tree),expected);
});
test('Original 44 is preserved with its missing window sizes. An explicit AST write supplies both sizes.',()=>{
  const doc=read(bytes);
  try {
    for(const p of all){
      const issues=validate('transitional',p,text(raw[p]),p!==workbook);
      if(p===workbook){
        for(const name of ['windowWidth','windowHeight'])assert.ok(issues.some(item=>item.detail.includes(name)));
      }
      stats.original.push({part:p,sha256:hash(raw[p]),issues:issues.map(i=>i.detail)});
    }
    assert.equal(grid(doc).customProperties[0].sha256,hash(raw[prop]));
    for(const idx of [1,2]){
      const special=doc.ast().workbook.sheets[idx];
      assert.equal(doc.ast().worksheets.has(special.id),false);
      assert.throws(()=>doc.apply({kind:'sheet.setCell',sheet:special.id,cell:'A1',value:5}));
    }
    assert.equal(doc.ast().workbook.sheets[1].specialSheet.properties.tabColor.index,5);
    for(const mode of ['incremental','full']){
      const file=unzipSync(doc.compile({mode}).bytes);
      assert.equal(hash(file[prop]),hash(raw[prop]));
      for(const p of all){
        assert.deepEqual(semantic(file[p],p),semantic(raw[p],p));
        validate('transitional',p,text(file[p]),p!==workbook);
      }
    }
    const again=read(repaired);
    try{
      const view=again.ast().workbook.customWorkbookViews[0];
      assert.deepEqual([view.activeSheet,view.width,view.height,view.showComments,view.showObjects],[0,0,0,'commIndicator','all']);
      assert.match(text(repaired[workbook]),/activeSheetId="1"/u);
      validate('transitional',workbook,text(repaired[workbook]));
    }finally{again.close()}
  }finally{doc.close()}
});

function verify(doc,profile,stage){
  const book=doc.ast().workbook,chartModel=book.sheets[1].specialSheet,dialogModel=book.sheets[2].specialSheet;
  const ws=grid(doc),view=ws.views[0],changed=stage!=='source',deleted=stage==='deleted';
  assert.equal(book.conformance,profile);
  assert.equal(book.oleSize,'A1:K15');
  assert.deepEqual([book.properties.showObjects,book.properties.updateLinks,book.properties.backupFile],['placeholders','never',true]);
  assert.equal(book.views[0].showSheetTabs,!changed);
  assert.equal(book.properties.codeName,changed?'Tides':undefined);
  assert.deepEqual([book.sheets[3].state,book.sheets[4].state],['hidden','veryHidden']);
  assert.equal(chartModel.properties.tabColor.tint,0.15);
  assert.equal(chartModel.printSettings.pageSetup.copies,3);
  assert.equal(chartModel.protection.content,true);
  assert.equal(dialogModel.protection.objects,true);
  assert.equal(dialogModel.properties.summaryRight,false);
  assert.equal(dialogModel.format.defaultRowHeight,14);
  assert.equal(dialogModel.views[0].showGridLines,false);
  assert.equal(dialogModel.views[0].pane.state,'frozen');
  assert.equal(dialogModel.views[0].selections[0].activeCell,'B2');
  assert.equal(ws.properties.syncReference,'B4');
  for(const list of [book.customWorkbookViews,ws.customViews,chartModel.customViews,dialogModel.customViews]){
    assert.equal(list.length,Number(!deleted));
    if(!deleted)assert.equal(list[0].guid,guid);
  }
  if(!deleted){
    const saved=book.customWorkbookViews[0],a=chartModel.customViews[0],b=dialogModel.customViews[0];
    assert.deepEqual([saved.showComments,saved.showObjects,saved.x],['commNone','none',-2]);
    assert.equal(saved.name,changed?'Readings':'Tidal inspection');
    assert.deepEqual([a.state,a.scale,a.zoomToFit],['hidden',125,true]);
    assert.equal(a.pageSetup.scale,undefined);
    assert.equal(a.pageMargins.left,0.5);
    assert.equal(a.headerFooter.oddHeader.raw,'&LData');
    assert.equal(b.showZeros,false);
    assert.equal(b.pageSetup.scale,100);
    assert.equal(ws.customViews[0].columnBreaks.breaks[0].max,1048575);
  }
  assert.equal(ws.fullCalcOnLoad,true);
  assert.deepEqual([ws.properties.applyStyles,ws.properties.summaryBelow,ws.properties.showOutlineSymbols],[true,false,false]);
  assert.deepEqual(ws.rows[0].spans,[{min:1,max:11}]);
  assert.equal(ws.format.defaultRowHeight,changed?18:15);
  assert.equal(ws.rows[2].outlineLevel,changed?1:0);
  assert.deepEqual(ws.mergedRanges.map(r=>r.reference),changed?['A1:C1','J17:K17']:['A1:C1']);
  assert.equal(ws.pageSetup.paperSize,changed?1:9);
  assert.equal(ws.pageMargins.right,changed?0.8:0.5);
  assert.equal(ws.printOptions.horizontalCentered,changed);
  assert.equal(ws.headerFooter.oddHeader.raw,changed?'&RLevels':'&LData');
  assert.equal(ws.columnBreaks.breaks[0].position,changed?4:2);
  assert.equal(ws.rowBreaks.breaks[0].position,changed?12:8);
  assert.equal(view.zoomScale,changed?400:110);
  assert.deepEqual([view.zoomScaleNormal,view.zoomScalePageLayoutView,view.zoomScaleSheetLayoutView],[0,0,0]);
  assert.equal(view.pane.state,changed?'frozenSplit':'split');
  assert.equal(view.selections[0].activeCell,changed?'G10':'F8');
  assert.equal(ws.customProperties[0].sha256,hash(changed?data('abc'):raw[prop]));
}
const setView=arg=>({kind:'sheet.setViewState',sheetId,workbookViewId:0,...arg});
const commands=[
  {kind:'workbook.setProperties',codeName:'Tides'},
  {kind:'workbook.setView',viewId:'workbook:view:0',showSheetTabs:false},
  {kind:'workbook.upsertCustomView',name:'Readings',guid,activeSheet:0},
  {kind:'sheet.setFormatProperties',sheetId,defaultRowHeight:18,customHeight:true},
  {kind:'sheet.setRowProperties',sheetId,row:3,outlineLevel:1},
  {kind:'sheet.mergeCells',sheetId,range:'J17:K17'},
  {kind:'sheet.setPrintSettings',sheetId,pageSetup:{paperSize:1,orientation:'portrait'},
    pageMargins:{left:0.7,right:0.8,top:0.6,bottom:0.6,header:0.2,footer:0.2},
    printOptions:{horizontalCentered:true},headerFooter:{oddHeader:'&RLevels'},
    rowBreaks:[{id:12,max:16383,manual:true}],columnBreaks:[{id:4,max:1048575,manual:true}]},
  setView({zoomScale:10,zoomScaleNormal:10,zoomScalePageLayoutView:400,zoomScaleSheetLayoutView:20}),
  setView({zoomScale:400,zoomScaleNormal:0,zoomScalePageLayoutView:0,zoomScaleSheetLayoutView:0,
    pane:{state:'frozenSplit',activePane:'bottomRight',xSplit:2,ySplit:3,topLeftCell:'C4'},
    selections:[{pane:'bottomRight',ranges:['F8','G9:I11'],activeCell:'G10',activeCellId:1}]}),
  {kind:'sheet.setCustomProperties',sheetId,properties:[{name:'Region',contentType:'application/octet-stream',dataBase64:'YWJj'}]},
];
for(const item of profiles){
  const {profile,z,samples}=item;
  const entry=stats.profiles[profile]={commands:commands.map(c=>c.kind),compiled:[]};
  const capture=(label,parts)=>{
    for(const p of all){
      const xml=text(parts[p]);
      validate(profile,p,xml);
      samples.push([label,p,xml]);
    }
  };
  capture('walk',z);
  test(profile+' / header and footer whitespace in normal and custom views, including special-sheet Agent reads',()=>{
    const names=['oddHeader','oddFooter','evenHeader','evenFooter','firstHeader','firstFooter'];
    const spaces=['preserve','default',undefined];
    const raw=(owner,key)=>'  &L'+owner+' '+key+['\n','\r','\r\n'][names.indexOf(key)%3]+'中文 && _x000D_ &P  ';
    const body=owner=>'<x:headerFooter differentFirst="1" differentOddEven="1">'+names.map((name,i)=>{
      const space=spaces[i%3],attr=space?' xml:space="'+space+'"':'';
      return '<x:'+name+attr+'>'+raw(owner,name).replaceAll('&','&amp;').replaceAll('\r','&#13;')+'</x:'+name+'>';
    }).join('')+'</x:headerFooter>';
    let files=z;
    for(const [i,path]of [sheet,chart,dialog].entries()){
      let count=0;
      files=edit(files,path,/<x:headerFooter\b[\s\S]*?<\/x:headerFooter>/gu,()=>body(i*2+count++));
      assert.equal(count,2);
    }
    const changed='  &R中文 && 中段\n&P+2  ';
    const verify=(doc,edited)=>{
      const check=(owner,bands)=>{
        assert.ok(bands.differentFirst&&bands.differentOddEven);
        for(const [j,name]of names.entries()){
          assert.equal(bands[name].xmlSpace,spaces[j%3],owner+' '+name);
          assert.equal(bands[name].raw,edited&&owner===1&&name==='oddHeader'?changed:raw(owner,name));
        }
      };
      check(0,grid(doc).customViews[0].headerFooter);check(1,grid(doc).headerFooter);
      for(const index of [1,2]){
        const item=doc.ast().workbook.sheets[index];
        const projected=doc.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'sheet',sheetId:item.id}}).xlsx;
        for(const view of [item.specialSheet,projected]){
          check(index*2,view.customViews[0].headerFooter);
          check(index*2+1,view.printSettings.headerFooter);
        }
      }
    };
    const source=pack(files),doc=read(source);
    const save=(label,bytes)=>{
      const folder=process.env.MOKREW_CHECKLIST_SAVED;
      if(folder)writeFileSync(resolve(folder,'header-'+profile+'-'+label+'.xlsx'),bytes);
    };
    save('source',source);
    try{
      verify(doc,false);
      doc.apply({kind:'sheet.setPrintSettings',sheetId,headerFooter:{oddHeader:changed}});
      verify(doc,true);
      assert.ok(doc.undo());verify(doc,false);
      assert.ok(doc.redo());verify(doc,true);
      entry.whitespace=[];
      for(const mode of ['incremental','full']){
        const bytes=doc.compile({mode}).bytes,parts=unzipSync(bytes);
        const copy=read(bytes);
        try{
          verify(copy,true);
          for(const path of [sheet,chart,dialog]){
            const xml=text(parts[path]);
            for(const kind of ['preserve','default'])
              assert.equal(xml.match(new RegExp('xml:space="'+kind+'"','gu')).length,4);
            if(path!==sheet)assert.deepEqual(semantic(parts[path],path),semantic(files[path],path));
          }
          save(mode,bytes);
          entry.whitespace.push({mode,source:hash(source),saved:hash(bytes),hosts:6,fields:36,agentHosts:4});
        }finally{copy.close()}
      }
    }finally{doc.close()}
  });
  test(profile+' / worksheet, workbook, custom chart and dialog host edits, linked removal and two compilers',()=>{
    const doc=read(z);
    try{
      const check=stage=>{
        verify(doc,profile,stage);
        for(const mode of ['incremental','full']){
          const bytes=doc.compile({mode}).bytes;
          const parts=unzipSync(bytes),again=read(bytes);
          try{
            verify(again,profile,stage);
            capture(stage+'-'+mode,parts);
            for(const p of stage==='source'?all:stage==='edited'?[chart,dialog]:[]){
              assert.deepEqual(semantic(parts[p],p),semantic(z[p],p));
            }
            if(stage==='deleted')for(const p of all)assert.doesNotMatch(text(parts[p]),/custom(?:Workbook|Sheet)Views/u);
            entry.compiled.push({stage,mode,sha256:Object.fromEntries(all.map(p=>[p,hash(parts[p])]))});
          }finally{again.close()}
        }
      };
      check('source');
      for(const command of commands)assert.equal(doc.apply(command).changed,true,command.kind);
      check('edited');
      doc.apply({kind:'workbook.deleteCustomView',guid});
      check('deleted');
    }finally{doc.close()}
  });
}

test('Legacy 44 XLSM local and international parts stay inert outside the SML grid',()=>{
  const name='xlsx-44-legacy-macrosheet-identities.xlsm';
  const input=readFileSync(resolve(fx,name)),file=unzipSync(input);
  const openMacro=b=>open(name,b,{preview:false});
  const doc=openMacro(input);
  const macros=s=>s.ast().workbook.sheets.filter(x=>x.kind==='macroSheet');
  try{
    assert.deepEqual(macros(doc).map(s=>s.macroLocale),['local','international']);
    stats.macros={file:name,sha256:hash(input),parts:[],compiled:[]};
    for(const {id,partPath,macroLocale} of macros(doc)){
      assert.equal(doc.ast().worksheets.has(id),false);
      assert.throws(()=>doc.apply({kind:'sheet.setCell',sheet:id,cell:'A1',value:1}));
      const xml=text(file[partPath]);
      assert.ok(xml.includes('http://schemas.microsoft.com/office/excel/2006/main'));
      assert.throws(()=>openMacro(pack(edit(file,partPath,'<macrosheet ','<worksheet '))),/macrosheet/iu);
      stats.macros.parts.push({partPath,macroLocale,sha256:hash(file[partPath])});
    }
    for(const stage of ['source','edited']){
      if(stage==='edited')doc.apply({kind:'sheet.setCell',sheet:sheetId,cell:'N9',value:7});
      for(const mode of ['incremental','full']){
        const output=doc.compile({mode}).bytes,parts=unzipSync(output),again=openMacro(output);
        try{
          assert.deepEqual(macros(again).map(s=>s.macroLocale),['local','international']);
          stats.macros.compiled.push({stage,mode,unchanged:macros(again).map(({partPath})=>partPath)});
          for(const {partPath} of macros(again))assert.equal(hash(parts[partPath]),hash(file[partPath]));
        }finally{again.close()}
      }
    }
  }finally{doc.close()}
});

// The XML Schema type of spans is an unrestricted list of strings.
// Grid limits, pane/selection consistency and GUID binding are additional checks.
for(const {profile,z,samples} of profiles){
  test(profile+' / semantic and structural faults and controlled view boundaries',()=>{
    function reject(path,from,to,pattern){
      const changed=edit(z,path,from,to);
      let reason;
      try{
        const doc=read(changed);
        try{
          reason=doc.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'diagnostics'}}).xlsx.items
            .filter(i=>i.partPath===path).map(i=>i.message).join('; ');
        }finally{doc.close()}
      }catch(e){reason=e.message}
      assert.match(reason,pattern,path+' '+String(from)+' '+reason);
      stats.rejected.push({profile,path,from:String(from),to,reason});
    }
    for(const path of [sheet,chart,dialog]){
      reject(path,'<x:oddHeader>','<x:oddHeader xml:space="trim">',/xml:space/iu);
      reject(path,'<x:firstFooter>','<x:firstFooter xml:space="unexpected">',/xml:space/iu);
    }
    function check(path,from,to,fn){
      const changed=edit(z,path,from,to);
      const doc=read(changed);
      try{
        fn(doc);
        const bytes=doc.compile({mode:'full'}).bytes;
        const xml=text(unzipSync(bytes)[path]);
        validate(profile,path,xml);
        samples.push(['boundary',path,xml]);
        const again=read(bytes);
        try{fn(again)}finally{again.close()}
      }finally{doc.close()}
    }
    for(const key of ['zoomScaleNormal','zoomScalePageLayoutView','zoomScaleSheetLayoutView']){
      for(const value of [9,401])reject(sheet,key+'="0"',key+'="'+value+'"',/zoom scale/iu);
      for(const value of [10,400])check(sheet,key+'="0"',key+'="'+value+'"',doc=>assert.equal(grid(doc).views[0][key],value));
    }
    for(const value of [0,9,401]){
      reject(sheet,'zoomScale="110"','zoomScale="'+value+'"',/zoom scale/iu);
      reject(chart,'scale="125"','scale="'+value+'"',/scale/iu);
    }
    for(const value of [10,400])check(chart,'scale="125"','scale="'+value+'"',
      doc=>assert.equal(doc.ast().workbook.sheets[1].specialSheet.customViews[0].scale,value));
    check(chart,/<x:customSheetView .*?<\/x:customSheetView>/u,'',
      doc=>assert.equal(doc.ast().workbook.sheets[1].specialSheet.customViews.length,0));
    check(chart,' scale="125" state="hidden" zoomToFit="1"','',doc=>{
      const {state,scale,zoomToFit}=doc.ast().workbook.sheets[1].specialSheet.customViews[0];
      assert.deepEqual([state,scale,zoomToFit],['visible',100,false]);
    });
    check(sheet,'fullCalcOnLoad="1"','',doc=>assert.equal(grid(doc).fullCalcOnLoad,false));
    check(sheet,'spans="1:11"','spans="1:16384"',doc=>assert.deepEqual(grid(doc).rows[0].spans,[{min:1,max:16384}]));
    check(sheet,'spans="1:11"','spans="1:6  11:11"',doc=>assert.deepEqual(grid(doc).rows[0].spans,[{min:1,max:6},{min:11,max:11}]));
    for(const bad of ['1','2:1','0:2','1:16385','1:2 2:a'])reject(sheet,'1:11',bad,/column span/iu);
    reject(sheet,'<x:rowBreaks count="1"','<x:rowBreaks count="2"',/count/iu);
    reject(sheet,'manualBreakCount="1"','manualBreakCount="0"',/manualBreakCount/iu);
    reject(sheet,'rIdCalibration','rMissing',/relationship/iu);
    reject(sheet,'activeCell="F8"','activeCell="G9"',/selection/iu);
    reject(sheet,'ref="A1:C1"','ref="A1:XFE1"',/cell|column|reference/iu);
    reject(dialog,'activeCell="B2"','activeCell="A2"',/selection/iu);
    reject(sheet,'workbookViewId="0"','workbookViewId="15"',/workbookViewId/iu);
    reject(sheet,'fullCalcOnLoad="1"','fullCalcOnLoad="oops"',/fullCalcOnLoad/iu);
    reject(sheet,'applyStyles="1"','applyStyles="invalid"',/applyStyles/iu);
    reject(workbook,'showComments="commNone"','showComments="false"',/showComments/u);
    reject(workbook,'showObjects="placeholders"','showObjects="yes"',/showObjects/u);
    reject(workbook,'updateLinks="never"','updateLinks="manual"',/updateLinks/u);
    reject(workbook,/<x:customWorkbookView [^>]*\/>/u,'$&$&',/duplicate.*GUID/iu);
    reject(chart,/<x:sheetView [^>]*\/>/u,'$&$&',/workbookViewId/iu);
    reject(sheet,'<x:mergeCells>','<x:mergeCells count="2">',/mergeCells count/iu);
    reject(sheet,'</x:mergeCells>','<x:mergeCell ref="B1:D1"/></x:mergeCells>',/overlap/iu);
    reject(workbook,'activeSheetId="1"','activeSheetId="76"',/activeSheetId/u);
    reject(workbook,'ref="$A$1:$K$15"','ref="$A$1:$XFE$1"',/reference|column/iu);
    for(const p of [sheet,chart,dialog]){
      reject(p,guid,guid.replace('9513','9214'),/corresponding custom workbook view/iu);
      reject(p,/<x:customSheetView .*?<\/x:customSheetView>/u,'$&$&',/duplicate.*GUID/iu);
    }
    reject(chart,'zoomToFit="1"','zoomToFit="bad"',/zoomToFit/iu);
    reject(chart,'state="hidden"','state="invalid"',/state/iu);
    reject(chart,'</x:customSheetView>','<x:selection/></x:customSheetView>',/customSheetView/iu);
    const doc=read(z);
    try{
      for(const key of ['zoomScale','zoomScaleNormal','zoomScalePageLayoutView','zoomScaleSheetLayoutView']){
        for(const value of key==='zoomScale'?[0,9,401]:[9,401]){
          const snapshot=doc.ast();
          assert.throws(()=>doc.apply(setView({[key]:value})),/zoom scale/iu);
          assert.equal(doc.ast(),snapshot);
        }
      }
    }finally{doc.close()}
  });
}

// Six P4 reference sites. No password input, authentication or macro execution.
const hexFields=[
  [workbook,'fileSharing','reservationPassword','12aB'],
  [workbook,'workbookProtection','workbookPassword','1D39'],
  [workbook,'workbookProtection','revisionsPassword','aB08'],
  [sheet,'sheetProtection','password',' 0AbC '],
  [sheet,'protectedRange','password','AB08'],
  [chart,'sheetProtection','password','3C5F'],
];
for(const {profile,z,samples} of profiles){
  const entry=stats.profiles[profile];
  test(profile+' / calibration source 39, selected MCE data and isolated ledger editing',()=>{
    const name='xlsx-39-'+profile+'-calibration-schema.xlsx';
    const input=readFileSync(resolve(fx,name));
    const locked='xl/worksheets/locked.xml',ledger='xl/worksheets/ledger.xml';
    const file=unzipSync(input);
    const doc=open(name,input,{preview:false});
    const method=profile==='strict'?'modern':'legacy';
    const {prepareOoxmlSchemaXml}=schemaTools;
    const {namespaces}=ooxmlSchemaProfile(profile);
    const verify=s=>{
      const ws=grid(s);
      assert.equal(ws.protection.verifier.kind,method);
      assert.equal(ws.protectedRanges[0].verifier.kind,method);
      assert.equal(s.ast().workbook.security.protection.lockWindows,true);
    };
    try{
      entry.calibration={file:name,sha256:hash(input),verifier:method,protectedPart:locked,editedPart:ledger};
      verify(doc);
      for(const p of [workbook,locked,ledger]){
        validate(profile,p,text(file[p]));
        samples.push(['calibration-original',p,prepareOoxmlSchemaXml(parseOoxmlXml(text(file[p]),p),namespaces)]);
      }
      for(const stage of ['source','edited']){
        if(stage==='edited')doc.apply({kind:'sheet.setCell',sheet:'workbook:sheet:2',cell:'B5',value:27});
        for(const mode of ['incremental','full']){
          const output=doc.compile({mode}).bytes;
          const parts=unzipSync(output),again=open(name,output,{preview:false});
          try{
            verify(again);
            assert.deepEqual(semantic(parts[locked],locked),semantic(file[locked],locked));
            for(const p of [workbook,locked,ledger]){
              validate(profile,p,text(parts[p]));
              const xml=prepareOoxmlSchemaXml(parseOoxmlXml(text(parts[p]),p),namespaces);
              samples.push(['calibration-'+stage+'-'+mode,p,xml]);
            }
          }finally{again.close()}
        }
      }
    }finally{doc.close()}
  });
  test(profile+' / P4 §15.8.2, hexBinary at six hosts and Strict exclusions',()=>{
    let copy=edit(z,workbook,'<x:workbookPr ','<x:fileSharing userName="Lab"/><x:workbookPr ');
    copy=edit(copy,workbook,'<x:bookViews>','<x:workbookProtection/><x:bookViews>');
    copy=edit(copy,sheet,'<x:customSheetViews>','<x:protectedRanges><x:protectedRange name="Meter" sqref="B4"/></x:protectedRanges><x:customSheetViews>');
    const add=(file,p,tag,key,value)=>edit(file,p,new RegExp('<x:'+tag+'\\b','u'),'$& '+key+'="'+value+'"');
    entry.shortHex=[];
    for(const [p,tag,key,good] of hexFields){
      for(const value of [good,'0000','FFFF','AB','ABCDEF','ZZZZ','A0 0C']){
        const valid=profile==='transitional'&&[good,'0000','FFFF'].includes(value);
        const xml=text(add(copy,p,tag,key,value)[p]);
        validate(profile,p,xml,valid);
        samples.push(['ST_UnsignedShortHex '+tag+'.'+key,p,xml,valid]);
      }
      entry.shortHex.push({tag,key,path:p,accepted:profile==='transitional'?3:0,rejected:profile==='transitional'?4:7});
    }
    if(profile==='strict')return;
    for(const args of hexFields)copy=add(copy,...args);
    const doc=read(copy);
    const verify=s=>{
      const {security,sheets}=s.ast().workbook;
      assert.equal(security.sharing.verifier.hash,'12AB');
      assert.equal(security.protection.workbookVerifier.hash,'1D39');
      assert.equal(security.protection.revisionsVerifier.hash,'AB08');
      assert.equal(grid(s).protection.verifier.hash,'0ABC');
      assert.equal(grid(s).protectedRanges[0].verifier.hash,'AB08');
      assert.equal(sheets[1].specialSheet.protection.verifier,'legacy');
    };
    try{
      verify(doc);
      doc.apply({kind:'workbook.setView',viewId:'workbook:view:0',showSheetTabs:false});
      for(const mode of ['incremental','full']){
        const bytes=doc.compile({mode}).bytes,parts=unzipSync(bytes);
        const again=read(bytes);
        try{
          verify(again);
          for(const p of [workbook,sheet,chart])samples.push(['legacy-'+mode,p,text(parts[p])]);
        }finally{again.close()}
      }
    }finally{doc.close()}
  });
}

for(const {profile,z,samples} of profiles){
  test(profile+' / enum combinations and default selections survive edits and both save paths',()=>{
    const states=['visible','hidden','veryHidden'],objects=['all','placeholders','none'];
    const comments=['commNone','commIndicator','commIndAndComment'],links=['userSet','never','always'];
    const modes=['normal','pageBreakPreview','pageLayout'],panes=['bottomRight','topRight','bottomLeft','topLeft'];
    const paneStates=['split','frozen','frozenSplit'];
    const cases=stats.profiles[profile].enumRoundTrips=[];
    // The chart workbook has no pivot tables. Exercise the third ST_Pane
    // host only on the grouped report in the paired calendar fixtures.
    const file90='xlsx-90-'+profile+'-calendar-lexicals.xlsx';
    const input90=readFileSync(resolve(fx,file90)),report='xl/worksheets/sheet3.xml';
    const rel=profile==='strict'?'http://purl.oclc.org/ooxml/officeDocument/relationships':'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    stats.profiles[profile].pivot={file:file90,sha256:hash(input90),part:report};
    for(const [i,pane] of panes.entries()){
      const idx=i%3;
      const state=states[idx],object=objects[idx],comment=comments[idx],link=links[idx],view=modes[idx],split=paneStates[idx];
      let file=edit(z,workbook,'<x:workbookView ','<x:workbookView visibility="'+state+'" ');
      if(state!=='hidden')file=edit(file,workbook,'state="hidden"','state="'+state+'"');
      file=edit(file,workbook,/showObjects="(?:placeholders|none)"/gu,'showObjects="'+object+'"');
      if(link!=='never')file=edit(file,workbook,'updateLinks="never"','updateLinks="'+link+'"');
      if(comment!=='commNone')file=edit(file,workbook,'showComments="commNone"','showComments="'+comment+'"');
      file=edit(file,sheet,'<x:sheetView ','<x:sheetView view="'+view+'" ');
      file=edit(file,sheet,'<x:customSheetView ','<x:customSheetView state="'+state+'" view="'+view+'" ');
      file=edit(file,sheet,/<x:pane .*?\/><x:selection .*?\/>/u,'<x:pane xSplit="2" ySplit="1" state="'+split+
        '" activePane="'+pane+'"/><x:selection pane="'+pane+'"/>');
      if(state!=='hidden')file=edit(file,chart,'state="hidden"','state="'+state+'"');
      const verify=s=>{
        const book=s.ast().workbook,ws=grid(s),v=ws.views[0],c=book.customWorkbookViews[0];
        assert.deepEqual([book.views[0].visibility,book.sheets[3].state,book.sheets[1].specialSheet.customViews[0].state,
          ws.customViews[0].state],[state,state,state,state]);
        assert.deepEqual([book.properties.showObjects,book.properties.updateLinks,c.showObjects,c.showComments],[object,link,object,comment]);
        assert.deepEqual([v.view,ws.customViews[0].view,v.pane.activePane,v.pane.state],[view,view,pane,split]);
        assert.deepEqual([v.selections[0].pane,v.selections[0].activeCell],[pane,'A1']);
      };
      const doc=read(file);
      try{
        verify(doc);
        doc.apply({kind:'sheet.setCell',sheet:sheetId,cell:'K15',value:50+i});
        for(const mode of ['incremental','full']){
          const bytes=doc.compile({mode}).bytes,again=read(bytes),parts=unzipSync(bytes);
          try{
            verify(again);
            for(const p of [workbook,sheet,chart])samples.push(['enum-'+mode,p,text(parts[p])]);
          }finally{again.close()}
        }
        const selected='<x:sheetViews><x:sheetView workbookViewId="0"><x:pivotSelection pane="'+pane+
          '" xmlns:r="'+rel+'" r:id="rIdGroupedReport"><x:pivotArea/></x:pivotSelection></x:sheetView></x:sheetViews>';
        const pivot=read(edit(unzipSync(input90),report,'<x:sheetFormatPr',selected+'<x:sheetFormatPr'));
        const checkPane=s=>assert.equal(s.ast().workbook.advancedData.pivotSelections[0].properties.pane,pane);
        try{
          checkPane(pivot);
          pivot.apply({kind:'sheet.setCell',sheet:'workbook:sheet:3',cell:'AZ99',value:i+1});
          for(const mode of ['incremental','full']){
            const bytes=pivot.compile({mode}).bytes,again=read(bytes);
            try{
              checkPane(again);
              samples.push(['pivot-'+mode,report,text(unzipSync(bytes)[report])]);
            }finally{again.close()}
          }
        }finally{pivot.close()}
        cases.push({state,object,comment,link,view,pane,split});
      }finally{doc.close()}
    }
  });
}

// Read the actual declarations from the original files. Test full parts;
// never use an engine-produced schema to define the expected result.
const matrix=String.raw`
from pathlib import Path
from copy import deepcopy
from lxml import etree as E
import hashlib,json,sys,xmlschema
profile=sys.argv[3]
folder='schema1' if profile=='strict' else 'schema4'
old,new=[Path(p)/folder/'sml.xsd' for p in sys.argv[1:3]]
xs='{http://www.w3.org/2001/XMLSchema}'
parser=E.XMLParser(no_network=True,resolve_entities=False)
source=E.parse(str(old),parser)
schema=E.XMLSchema(source)
edition=xmlschema.XMLSchema10(str(new),validation='lax',allow='local',use_fallback=False)
diagnostics=[e.message for e in edition.all_errors]
assert len(diagnostics)==7 and sum('xml:space' in m for m in diagnostics)==5,diagnostics
assert all(sum('default value '+repr(v) in d for d in diagnostics)==1 for v in ('true','false'))
ns=source.getroot().get('targetNamespace')
sml='{'+ns+'}'
rel='{'+source.getroot().nsmap['r']+'}'
def decls(doc):return {e.get('name'):e for e in doc.getroot() if e.get('name')}
types=decls(source)
updated=decls(E.parse(str(new),parser))
shared={'s:'+key:e for key,e in decls(E.parse(str(old.parent/'shared-commonSimpleTypes.xsd'),parser)).items()}
def local(node):return E.QName(node).localname
def enum(name):
 if name not in types and name not in shared:return []
 return [e.get('value') for e in (types[name] if name in types else shared[name]).iter(xs+'enumeration')]
def children(t):return {n.get('name'):n for n in types[t].iter(xs+'element')}
def names(t):return {n.get('name')or n.get('ref'):n for n in types[t] if n.tag==xs+'attribute'}
def attribute(key):return rel+'id' if key=='r:id' else key
def typ(a):return a.get('type')or a.get('ref')
target=set('CT_'+n for n in '''Workbook WorkbookPr BookView BookViews Sheets Sheet OleSize CustomWorkbookViews CustomWorkbookView
 Worksheet Dialogsheet Chartsheet SheetPr ChartsheetPr SheetViews ChartsheetViews SheetView ChartsheetView SheetCalcPr SheetFormatPr
 SheetProtection ChartsheetProtection PageSetup CsPageSetup PageMargins HeaderFooter PrintOptions Break PageBreak Pane Selection
 CustomSheetViews CustomSheetView CustomChartsheetViews CustomChartsheetView CustomProperties CustomProperty MergeCell MergeCells
 OutlinePr Row SheetData'''.split())
assert len(target)==42
for key in target:
 assert all(e.tag in {xs+'sequence',xs+'attribute',xs+'annotation'} for e in types[key]),key
assert all(types[n].find(xs+'restriction').get('base')=='xsd:string' for n in ['ST_CellSpan','ST_Ref'])
assert types['ST_CellSpans'].find(xs+'list').get('itemType')=='ST_CellSpan'
rows={};variants=[];defaults={};enums={};done=set();macros=[];extra=[]
def check(root,t,label,valid=True,isoValid=None):
 xml=E.tostring(root,encoding='unicode')
 if isoValid is None:isoValid=valid
 row=rows.setdefault(t,dict(valid=0,invalid=0,isoValid=0,isoInvalid=0,locations=[]))
 if t=='CT_Macrosheet':
  assert probe.validate(root)==valid,(label,str(probe.error_log))
  macros.append([label,valid])
 else:
  assert schema.validate(root)==valid,(t,label,str(schema.error_log))
  e=next(edition.iter_errors(xml,use_defaults=False),None)
  assert (e is None)==isoValid,(t,label,str(e))
  row['isoValid' if isoValid else 'isoInvalid']+=1
  variants.append([path,t,label,xml,valid])
  if isoValid!=valid:extra.append([t,label,valid,isoValid])
 row['valid' if valid else 'invalid']+=1

def attributes(root,node,t):
 attrs=names(t)
 saved=dict(node.attrib)
 def restore():node.attrib.clear();node.attrib.update(saved)
 for k,a in attrs.items():
  if a.get('use')!='required':node.attrib.pop(attribute(k),None)
 if attrs:
  expected={k:a.get('default') for k,a in attrs.items() if a.get('default')!=None}
  defaults[t]=expected
  check(root,t,'no optional attrs')
  restore()
 values={'xsd:boolean':'true','xsd:unsignedByte':'7','xsd:int':'-5','xsd:double':'15','xsd:unsignedInt':'1',
  'xsd:base64Binary':'YWJj','xsd:string':'Name','s:ST_Xstring':'Name','s:ST_PositiveUniversalMeasure':'225mm',
  's:ST_ConformanceClass':profile,'ST_CellRef':'A1','ST_Sqref':'A1 B3','ST_Ref':'A1:B2','ST_CellSpans':'1:3 9:14',
  'ST_UnsignedShortHex':'Ab98','r:id':'rExample'}
 for k,a in attrs.items():
  if attribute(k) not in node.attrib:
   node.set(attribute(k),values.get(typ(a)) or enum(typ(a))[0])
 if attrs:check(root,t,'authored attrs')
 restore()
 bad={'xsd:boolean':'on','xsd:unsignedInt':'4294967296','xsd:unsignedByte':'256','xsd:int':'-2147483649','xsd:double':'two',
  'xsd:base64Binary':'A','s:ST_Guid':'bad','s:ST_PositiveUniversalMeasure':'-2px','ST_UnsignedShortHex':'ABCD00'}
 for k,a in attrs.items():
  name=attribute(k);kind=typ(a)
  if a.get('use')=='required':
   del node.attrib[name];check(root,t,'missing @'+k,False);restore()
  if kind in bad or enum(kind):
   node.set(name,bad.get(kind,'unknown'));check(root,t,'invalid @'+k,False);restore()
  if enum(kind):
   enums.setdefault(kind,{})[t+'@'+k]=enum(kind)
   for v in enum(kind):
    node.set(name,v);check(root,t,k+'='+v)
   restore()
  if kind=='ST_CellSpans':
   for v in ['','1:2','1:3  7:9','2:1','16385:16385','bad']:
    node.set(name,v);check(root,t,'spans='+v)
   restore()
  if k=='paperSize':
   for i in [0,1,47,48,49,50,118,119]:
    node.set(k,str(i));check(root,t,'paperSize='+str(i),True,1<=i<=47 or 50<=i<=118)
   restore()
 if t in ('CT_ChartsheetProtection','CT_SheetProtection'):
  node.set('password','12AB');check(root,t,'legacy password',profile=='transitional');restore()

def visit(root,node,t,location):
 if t not in target and t!='CT_Macrosheet':return
 rules=children(t)
 if t in rows and location in rows[t]['locations']:return
 first=t not in done
 done.add(t)
 check(root,t,'host '+location)
 rows[t]['locations'].append(location)
 if first:
  attributes(root,node,t)
  old=node.text;node.text='unexpected text';check(root,t,'text',False);node.text=old
  node.set('unknown','1');check(root,t,'unknown attribute',False);del node.attrib['unknown']
  if t=='CT_Worksheet' or t=='CT_Dialogsheet' or t=='CT_Chartsheet' or t=='CT_Macrosheet':
   for k in ['legacyDrawing','legacyDrawingHF']:
    place=next((i for i,c in enumerate(node) if local(c) in ['drawingHF','picture','oleObjects','controls','webPublishItems','tableParts','extLst']),len(node))
    extraNode=E.Element(sml+k);extraNode.set(rel+'id','rOld');node.insert(place,extraNode)
    check(root,t,k,profile=='transitional');node.remove(extraNode)
  if rules:
   original=list(node)
   del node[:]
   check(root,t,'empty content',all(e.get('minOccurs')=='0' for e in rules.values()))
   node.extend(original)
   if len(node)>1 and local(node[0])!=local(node[-1]):
    last=node[-1];node.insert(0,last);check(root,t,'order',False);node.append(last)
   seen=set()
   for child in original:
    k=local(child)
    if k in seen:continue
    seen.add(k)
    rule=rules[k];maximum=rule.get('maxOccurs','1')
    duplicate=deepcopy(child);node.insert(node.index(child),duplicate)
    check(root,t,'repeat '+k,maximum!='1');node.remove(duplicate)
    if rule.get('minOccurs')!='0' and len(node.findall(sml+k))==1:
     i=node.index(child);node.remove(child);check(root,t,'omit '+k,False);node.insert(i,child)
   if 'extLst' in rules:
    tail=E.SubElement(node,sml+'extLst')
    check(root,t,'extension at end')
    if original:node.insert(0,tail);check(root,t,'extension at start',False)
    node.remove(tail)
   if t=='CT_HeaderFooter':
    del node[:]
    for k in rules:E.SubElement(node,sml+k).text=' '+k+' '
    check(root,t,'all six text slots')
    for child in node:
     sub=E.SubElement(child,sml+'r');check(root,t,'not plain text '+local(child),False);child.remove(sub)
    del node[:];node.extend(original)
   if t=='CT_SheetView':
    for k in ['selection','pivotSelection']:
     added=[]
     for i in range(5-len(node.findall(sml+k))):
      test=E.SubElement(node,sml+k);added.append(test)
      if k=='pivotSelection':E.SubElement(test,sml+'pivotArea')
      n=len(node.findall(sml+k))
      check(root,t,k+' x '+str(n),n<=4)
     for test in added:node.remove(test)
    pivot=E.SubElement(node,sml+'pivotSelection');E.SubElement(pivot,sml+'pivotArea')
    for v in enum('ST_Pane')+['bad']:
     pivot.set('pane',v);check(root,t,'pivotSelection.pane='+v,v!='bad')
    enums.setdefault('ST_Pane',{})['CT_PivotSelection@pane']=enum('ST_Pane')
    node.remove(pivot)
 E.SubElement(node,sml+'wrongChild');check(root,t,'unexpected child in '+location,False);del node[-1]
 if t=='CT_Macrosheet':return
 for child in node:
  k=local(child)
  visit(root,child,rules[k].get('type'),location+'/'+k)

sources=json.load(sys.stdin)
for label,path,xml,valid in sources:
 part=E.fromstring(xml.encode(),parser)
 check(part,'parts/'+local(part),label,valid)
 if label=='walk':
  visit(part,part,types[local(part)].get('type'),local(part))
  if local(part)=='worksheet':sheet=part
assert target==done,target-done

# CT_Macrosheet is a named complex type without a global element in P1/P4.
# Supply an isolated local declaration for the probe. Do not call it the MS
# namespace or add it to any production registry.
assert 'CT_Macrosheet' not in updated
assert not any(e.get('type')=='CT_Macrosheet' for e in source.getroot().iter())
wrapper=E.fromstring(('<xs:schema xmlns:xs="'+xs[1:-1]+'" xmlns:s="'+ns+'" targetNamespace="'+ns+'">'+
 '<xs:include schemaLocation="'+old.resolve().as_uri()+'"/><xs:element name="probe" type="s:CT_Macrosheet"/></xs:schema>').encode(),parser)
probe=E.XMLSchema(wrapper)
macro=E.Element(sml+'probe',nsmap=sheet.nsmap)
for child in sheet:
 if local(child) in children('CT_Macrosheet'):macro.append(deepcopy(child))
visit(macro,macro,'CT_Macrosheet','probe')
changes={}
for t in target:
 for k,a in names(t).items():
  d=a.get('default');u=edition.types[t].attributes[attribute(k)].default
  if d!=u:changes[t+'.'+k]=[d,u]
assert changes=={'CT_WorkbookPr.defaultThemeVersion':[None,'0'],'CT_Selection.activeCell':[None,'A1']},changes
assert len(extra)==8,extra
for t in ['CT_PageSetup','CT_CsPageSetup']:
 assert next(n for n in updated[t] if n.get('name')=='paperSize').get('type')=='s:ST_PaperSize'
assert all(c.get('type')=='CT_HFText' for c in updated['CT_HeaderFooter'].iter(xs+'element'))
out=dict(ecma=hashlib.sha256(old.read_bytes()).hexdigest(),iso=hashlib.sha256(new.read_bytes()).hexdigest(),
 diagnostics=diagnostics,hosts=rows,defaults=defaults,enumFields=enums,macroProbe=macros,changedDefaults=changes,paperDifferences=extra)
print(json.dumps([out,variants],ensure_ascii=False))
`;

for(const {profile,samples} of profiles){
  test(profile+' / ECMA model matrix, current native validator and ISO 2026 attachment',{
    skip:ecma&&iso?false:'Set MOKREW_XLSX_SCHEMA_ROOT and MOKREW_XLSX_2026_SCHEMA_ROOT'
  },()=>{
    const inputs=samples.map(row=>row.length===4?row:[...row,true]);
    if(profile==='transitional')for(const p of all){
      inputs.push(['original',p,text(raw[p]),p!==workbook],['repaired',p,text(repaired[p]),true]);
    }
    const result=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',matrix,ecma,iso,profile],
      {input:JSON.stringify(inputs),encoding:'utf8',maxBuffer:128*1024*1024});
    assert.equal(result.status,0,result.stderr);
    const [summary,variants]=JSON.parse(result.stdout);
    stats.profiles[profile].schemas=summary;
    for(const [path,t,label,xml,valid] of variants){
      try{validate(profile,path,xml,valid)}
      catch(e){throw new Error([profile,path,t,label,e.message].join(' '))}
    }
    summary.nativeChecks=variants.length;
    assert.equal(Object.keys(summary.hosts).filter(k=>k.startsWith('CT_')).length,43);
    for(const [t,row] of Object.entries(summary.hosts))if(t.startsWith('CT_'))assert.ok(row.valid&&row.invalid,t);
  });
}
after(()=>{
  if(output&&Object.values(stats.profiles).every(p=>p.schemas?.nativeChecks&&p.enumRoundTrips.length===4&&p.compiled.length===6))writeFileSync(output,JSON.stringify(stats,null,2)+'\n');
});
