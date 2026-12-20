import { test } from 'node:test';
import { documentCheck, buildId } from '../document-check.mjs';
// Interchange checks use the current workbook AST. The test fixtures are independent copies.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { sha as hash } from '../xlsx-function-roundtrip.mjs';
import { join } from 'node:path';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import { createXlsxDocumentSession as open } from '../xlsx-session.mjs';

test('Check copy eligibility without changing grid alternatives and review objects', () => {
  const check=documentCheck('xlsx', 'copy-preflight');
  const root=check.fixtures;
  const out=check.output,part='xl/worksheets/locked.xml',cells=['A1','A3','B3','A4','B4'];
  const build=buildId();
  const unsafe={code:'XLSX_UNSAFE_COMPATIBLE_COPY'};
  const inspect=book=>book.readWorkbookView({view:'sheet-compatible-copy',inspect:true});
  const cell=(book,ref)=>book.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:'workbook:sheet:1',cell:ref}}).xlsx.cell;
  const values=book=>cells.map(ref=>cell(book,ref).value);
  function checkCase(name,action) {
    const path=join(controls.includes(name)?out:root,name);
    const input=readFileSync(path);
    const book=open(name,input,{preview:false});
    try{
      const initial=book.state(),report=inspect(book);
      const result=action(book,report);
      if(result.kind==='independent'){
        assert.equal(book.state().dirty,false);
        assert.equal(book.state().revision,initial.revision);
      }else assert.deepEqual(book.state(),initial);
      assert.equal(hash(book.compile().bytes),hash(input));
      assert.equal(hash(readFileSync(path)),hash(input));
      return {name,original:hash(input),report,...result};
    }finally{book.close();}
  }
  const cases=[];
  const controls=[];
  for(const family of ['strict','transitional']){
    const name='xlsx-39-'+family+'-calibration-schema.xlsx';
    const bytes=readFileSync(join(root,name));
    const z=unzipSync(bytes);
    z[part]=strToU8(strFromU8(z[part]).replace('<x:sheetData/>',
      '<x:sheetData><x:row r="9"><x:c r="H9"><x:v>924</x:v></x:c></x:row></x:sheetData>'));
    const changed=zipSync(z,{mtime:new Date(2025,0,1)});
    const control='arch07-grid-'+family+'-'+hash(changed).slice(0,12)+'.xlsx';
    writeFileSync(join(out,control),changed);
    assert.equal(hash(readFileSync(join(out,control))),hash(changed));
    controls.push(control);
    for(const file of [name,control]){
      const blocked=file===control;
      cases.push(checkCase(file,(s,report)=>{
        const before=values(s);
        assert.deepEqual(before,[family.toUpperCase()+' CALIBRATION','Instrument','Readings','Tide gauge',14]);
        const [grid]=report.worksheetOrigins;
        assert.deepEqual(grid.origins,[
          {branch:0,active:true,cells,incomplete:false},
          {branch:'fallback',active:false,cells:blocked?['H9']:[],incomplete:false}]);
        assert.equal(grid.canProject,!blocked);
        assert.equal(cell(s,'H9').value,null);
        const query=s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'compatibility'}});
        assert.deepEqual(query.xlsx.items.find(i=>i.kind==='worksheetBranch').origins,grid.origins);
        const artifacts=[];
        for(const mode of ['full','incremental']){
          for(const target of [undefined,'compatible-copy']){
            const options={mode,target,acceptSheetDataProjection:true};
            if(target && blocked){
              assert.throws(()=>s.compile(options),error=>{
                assert.equal(error.code,unsafe.code);
                assert.deepEqual(error.report.worksheetOrigins[0].origins,grid.origins);
                return true;
              });
              continue;
            }
            const {bytes}=s.compile(options);
            const path=[file.slice(0,-5),mode,target??'ordinary'].join('-')+'.xlsx';
            writeFileSync(join(out,path),bytes);
            const actual=readFileSync(join(out,path));
            const xml=strFromU8(unzipSync(actual)[part]);
            assert.equal(xml.includes('mc:AlternateContent'),!target);
            assert.equal(xml.includes('r="H9"'),blocked);
            const again=open(path,actual,{preview:false});
            try{
              assert.deepEqual(values(again),before);
              assert.equal(again.ast().source.standard.profile,family);
              artifacts.push({mode,target:target??'ordinary',path,output:hash(actual),values:values(again)});
            }finally{again.close();}
          }
        }
        return {blocked,artifacts};
      }));
    }
  }
  const objects=[];
  for(const [kind,name] of [['threads','xlsx-56-notes-and-threaded-review.xlsx'],
    ['linked','xlsx-63-pivot-chart-slicers-and-timeline.xlsx'],['independent','xlsx-121-harbor-pivot-slicers.xlsx'],
    ['image','xlsx-97-native-worksheet-images.xlsx']]){
    objects.push(checkCase(name,(s,plan)=>{
      if(kind==='threads'){
        assert.deepEqual(plan.examples,['Inventory!B8']);
        assert.deepEqual([plan.threadLoss.threads,plan.threadLoss.messages,plan.threadLoss.authors],[1,3,3]);
      }
      if(kind==='linked'){
        assert.deepEqual(plan.examples,['Outline report!B4']);
        assert.deepEqual([plan.pivotLoss.slicers,plan.pivotLoss.charts,plan.pivotLoss.reports],[1,1,2]);
      }
      if(kind==='image'){
        assert.equal(plan.images,1);assert.deepEqual(plan.examples,['Image inventory!B2']);
      }
      if(kind!=='independent'){
        assert.throws(()=>s.compile({target:'compatible-copy'}),unsafe);
        assert.throws(()=>s.readWorkbookView({view:'sheet-compatible-copy',expected:plan.expected,export:true}),unsafe);
      }
      if(kind==='threads'||kind==='linked')return {kind,denied:true};
      if(kind==='independent'){
        const pivotId=s.ast().workbook.advancedData.pivotTables[0].id;
        assert.ok(s.apply({kind:'sheet.insertPivotSlicer',sheetId:'workbook:sheet:2',pivotId,field:0,cell:'D3',caption:'Harbor location'}).changed);
        assert.ok(s.undo());assert.ok(s.redo());
        assert.equal(inspect(s).blocked,0);
      }
      const source=unzipSync(s.compile().bytes);
      const {bytes}=s.compile({target:'compatible-copy',acceptCellImageConversion:true});
      const path=kind+'.xlsx';
      writeFileSync(join(out,path),bytes);
      const saved=readFileSync(join(out,path));
      const again=open(path,saved);
      try {
        const after=inspect(again);
        assert.equal(after.blocked,0);
        assert.equal(after.images,0);
        if(kind==='independent'){
          const names=Object.keys(source).filter(f=>f.match(/slicer/iu));
          assert.ok(names.length>=2);
          const parts=unzipSync(saved);
          for(const f of names)assert.equal(hash(parts[f]),hash(source[f]));
          const controls=again.readWorkbookView({view:'workbench'}).workbook.sheets.find(t=>t.id==='workbook:sheet:2').drawings;
          const {cachePart,name,items}=controls.find(d=>d.kind==='slicer').slicer;
          const choice=items.find(i=>i.value==='South').index;
          assert.ok(again.apply({kind:'sheet.filterPivotSlicer',sheetId:'workbook:sheet:2',cachePart,name,items:[choice]}).changed);
          assert.ok(again.undo());assert.ok(again.redo());
          assert.ok(s.undo());
          return {kind,path,output:hash(saved),parts:names,choice};
        }
        const image=cell(again,'B2').cellImage;
        assert.equal(image.storage,'displayImage');
        const media=hash(again.entries().get(image.partPath));
        assert.equal(media,hash(s.entries().get(cell(s,'B2').cellImage.partPath)));
        return {kind,path,output:hash(saved),media};
      }finally{again.close();}
    }));
  }
  writeFileSync(join(out,'preflight.json'),JSON.stringify({build,cases,objects,controls},null,2)+'\n');
  console.log(controls);
});
